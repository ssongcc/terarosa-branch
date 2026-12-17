# -*- coding: utf-8 -*-
"""
지점 원두 발주서 → 우체국 택배 접수파일 변환 로직 (앱/스크립트 공용)

규칙
  1) [어센틱에스프레소블렌드 1kg] : 지점별 수량(=kg) → 15kg 기준 박스 분할(올림), 박스별 고르게 분배
  2) 그 외 품명 뒤 중량(g/kg)이 붙은 원두 : 지점별 중량 합산 → 12.3kg 기준 박스 분할(올림, 부피 때문에)
  3) 1박스 = 1행, 수취인명 뒤 (박스번호/총박스)  예) (1/3) (2/3) (3/3), 1박스면 (1/1)
  4) 어센틱 박스 품목(F열) = '어센틱에스프레소블렌드1kg 10kg' 처럼 박스별 중량 표기
  5) 강릉 지점(본점·경포·임당·사천·신라모노), 주소파일에 없는 지점은 제외
"""
import io, re, math, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BOX_KG = 15          # 어센틱에스프레소블렌드 1kg 박스 기준
OTHER_BOX_KG = 12.3  # 기타 원두 박스 기준 (부피 때문에 12.3kg, 250g 48봉=12kg · 1022 실측 반영)
# 기타 원두 박스에 쓸 빈 박스 크기: 박스 중량(kg)이 상한 이하이면 그 크기 박스 (분배 인쇄용 접수표 '필요 박스')
BOX_SIZE_RULE = [(2, 2), (2.5, 3), (5, 5), (10, 10), (99, 15)]   # (중량 상한 kg, 박스 크기 kg) — 이하이면 그 박스
NO_BOX = {"본점"}                               # 필요 박스 계산에서 빼는 지점
AUTHENTIC = "어센틱에스프레소블렌드1kg"           # 공백 제거 후 비교
AUTHENTIC_LABEL = "어센틱에스프레소블렌드1kg"     # 송장 품목(F열) 표기
EXCLUDE = {"본점", "경포", "임당", "사천", "신라모노"}
# 발주서 헤더 → 주소파일 수취인명에 포함된 키워드 (헤더와 다를 때만)
ALIAS = {
    "서종": "서종점", "예당": "예술의전당", "양재": "양재역", "포스코": "포스코센터",
    "현대": "국립현대미술관", "중문": "중문", "청계": "청계광장", "구의": "구의역",
    "잠실한강": "잠실한강공원", "역삼": "역삼역", "용산": "용산아이파크",
    "스타필드하남": "스타필드하남", "청주": "청주지웰", "교육서비스": "교육서비스",
    "IFC": "IFC몰", "현대송도": "현대아울렛송도", "현대동대문": "현대아울렛동대문",
    "성수": "성수", "신세계대구": "신세계대구", "청량리": "청량리",
    "여의도": "여의도한강공원",                  # '여의도'만으로는 여의도역점과 겹쳐 중복매칭 → 제외되던 문제
    "성수(교육)": "더서울하우스오브점(성수)",    # 2026-11 신규: 성수(교육) → 더서울하우스오브점(성수) 주소로 발송
}
# 같은 주소로 가는 지점이 둘 이상일 때 송장 수취인명 뒤에 붙여 구분 (예: …더서울하우스오브점(성수)교육(1/1))
RECV_TAG = {"성수(교육)": "교육"}


def _norm(h):
    return h.replace(" ", "").replace("（", "(").replace("）", ")")
WEIGHT_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(kg|g)", re.I)
HEADERS = ["수취인명", "우편번호", "상세주소", "연락처 1 일반전화", "연락처 2 휴대폰", "품목", "메모"]


def s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).replace("\xa0", " ").replace("\n", " ").strip()


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def boxes(kg, cap=BOX_KG):
    kg = round(kg, 6)
    return math.ceil(kg / cap - 1e-9) if kg > 0 else 0


def split_even(kg, n):
    """kg를 n박스에 고르게 분배. 정수 kg면 정수로, 남는 1kg은 앞 박스부터"""
    if n <= 0:
        return []
    kg = round(kg, 6)
    if float(kg).is_integer():
        base, rem = divmod(int(kg), n)
        return [base + (1 if i < rem else 0) for i in range(n)]
    part = round(kg / n, 2)
    return [part] * (n - 1) + [round(kg - part * (n - 1), 2)]


ADDR_KEYS = ["name", "zip", "addr", "tel1", "tel2", "item", "memo"]


def load_addresses(src):
    """src: 경로 / file-like(xlsx) / 주소 리스트(Secrets의 [[addresses]])"""
    if isinstance(src, (list, tuple)):
        rows = []
        for a in src:
            row = [s(a.get(k, "")) for k in ADDR_KEYS] if hasattr(a, "get") else [s(x) for x in list(a)[:7]]
            if row[0]:
                rows.append(row + [""] * (7 - len(row)))
        return rows
    ws = openpyxl.load_workbook(src, data_only=True).worksheets[0]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or not s(r[0]):
            continue
        rows.append([s(r[i]) if i < len(r) else "" for i in range(7)])
    return rows


def match_address(header, addrs):
    key = ALIAS.get(header, ALIAS.get(_norm(header), header))   # '성수 (교육)'·전각 괄호도 인식
    hits = [a for a in addrs if key in a[0].replace("[[원두]테라로사", "")]
    if len(hits) == 1:
        return hits[0], ""
    return None, ("주소 미등록 → 제외" if not hits else "주소 중복매칭 → 확인필요")


def allocate_other(items, n):
    """
    기타 원두를 n박스에 배분 (박스당 OTHER_BOX_KG 이하).
    items: [(품명, 단위kg, 수량)] → [[(품명, 수량, kg), ...], ...]
    같은 품목은 가능한 한 한 박스에 통째로 넣고, 넘칠 때만 나눠 담음. 자리가 없으면 박스 추가.
    """
    cap = int(OTHER_BOX_KG * 1000)
    bx = [dict() for _ in range(max(n, 1))]
    load = [0] * len(bx)
    order = sorted(items, key=lambda x: -round(x[1] * 1000) * x[2])
    for name, w, q in order:
        wg = int(round(w * 1000))
        i = min(range(len(bx)), key=lambda k: load[k])
        if load[i] + wg * q <= cap:
            bx[i][name] = bx[i].get(name, 0) + q
            load[i] += wg * q
            continue
        left = q
        while left > 0:
            room = [k for k in sorted(range(len(bx)), key=lambda k: load[k]) if cap - load[k] >= wg]
            if room:
                k = room[0]
            else:
                bx.append(dict()); load.append(0); k = len(bx) - 1
            take = min(left, (cap - load[k]) // wg)
            bx[k][name] = bx[k].get(name, 0) + take
            load[k] += wg * take
            left -= take
    wmap = {name: w for name, w, _ in items}
    seq = [name for name, _, _ in items]                 # 발주서 순서로 정렬
    out = []
    for b in bx:
        if b:
            out.append([(nm, b[nm], round(b[nm] * wmap[nm], 3)) for nm in seq if nm in b])
    return out


def process(order_src, addr_src):
    """
    반환 dict
      date(date|None), mmdd(str), upload(list[list]), summary(list[list]),
      skipped(list[str]), missing(list[(지점, 어센틱kg, 기타kg)])
    summary 행: [발주서지점, 수취인명, 어센틱kg, 어센틱박스, 기타kg, 기타박스, 총박스, 비고]
    """
    ws = openpyxl.load_workbook(order_src, data_only=True).worksheets[0]

    hrow = next((r for r in range(1, 21)
                 if s(ws.cell(r, 1).value).replace(" ", "") == "품명"), None)
    if hrow is None:
        raise ValueError("발주서에서 '품   명' 헤더행을 찾지 못했습니다. 지점 원두 발주서가 맞는지 확인하세요.")

    # '점포계(EA)' 열 위치로 지점 시작 열을 찾음 (양식마다 열 위치가 달라서 고정값 사용 안 함)
    #   예) 점포계=J → 합계=K, 본점=L  /  점포계=G → 합계=H, 본점=I
    tcol = next((c for c in range(1, ws.max_column + 1)
                 if s(ws.cell(hrow, c).value).replace(" ", "").startswith("점포계")), None)
    if tcol is None:
        raise ValueError("발주서 헤더에서 '점포계(EA)' 열을 찾지 못했습니다.")
    total_col = tcol + 1
    branches = [(c, s(ws.cell(hrow, c).value)) for c in range(tcol + 2, ws.max_column + 1)
                if s(ws.cell(hrow, c).value)]

    auth_rows, other_rows, skipped = [], [], []
    for r in range(hrow + 1, ws.max_row + 1):
        pname = s(ws.cell(r, 1).value)
        if not pname:
            continue
        if pname.replace(" ", "") == AUTHENTIC:
            auth_rows.append(r)
            continue
        m = WEIGHT_RE.search(pname)
        if m:
            w = float(m.group(1)) / (1000 if m.group(2).lower() == "g" else 1)
            other_rows.append((r, w, pname))
        else:
            skipped.append(pname)
    if not auth_rows:
        raise ValueError("발주서에 '어센틱에스프레소블렌드 1kg' 행이 없습니다.")

    addrs = load_addresses(addr_src)

    d = ws.cell(hrow - 2, 1).value
    date = d.date() if isinstance(d, datetime.datetime) else (d if isinstance(d, datetime.date) else None)
    mmdd = date.strftime("%m%d") if date else datetime.date.today().strftime("%m%d")

    auth_name = s(ws.cell(auth_rows[0], 1).value)
    products = [(auth_name, 1.0)] + [(nm, w) for _, w, nm in other_rows]   # 포장표 행 순서
    upload, summary, missing, detail = [], [], [], []
    for c, bname in branches:
        a_kg = round(sum(num(ws.cell(r, c).value) for r in auth_rows), 6)
        o_kg = round(sum(num(ws.cell(r, c).value) * w for r, w, _ in other_rows), 6)
        a_box, o_box = boxes(a_kg), boxes(o_kg, OTHER_BOX_KG)

        # 박스 구성: 어센틱(고르게 분배) → 기타(품목별 배분)  ※ 강릉 지점도 포장표용으로 동일 계산
        a_split = split_even(a_kg, a_box)
        o_items = [(nm, w, int(num(ws.cell(r, c).value))) for r, w, nm in other_rows
                   if num(ws.cell(r, c).value) > 0]
        o_alloc = allocate_other(o_items, o_box) if o_box else []
        o_box = len(o_alloc)
        total = a_box + o_box
        box_list = [("어센틱", [(auth_name, int(q), float(q))], q) for q in a_split] + \
                   [("기타원두", lines, None) for lines in o_alloc]
        boxes_detail = [dict(label=f"({i}/{total})", kind=kind, lines=lines,
                             kg=round(sum(l[2] for l in lines), 3))
                        for i, (kind, lines, _) in enumerate(box_list, 1)]
        qty = {auth_name: a_kg}
        qty.update({nm: q for nm, _, q in o_items})

        if bname in EXCLUDE:
            summary.append([bname, "", a_kg, a_box, o_kg, o_box, 0, "강릉 지점 제외"])
            if total:
                detail.append(dict(branch=bname, recv="", a_kg=a_kg, o_kg=o_kg, local=True,
                                   boxes=boxes_detail, qty=qty))
            continue
        addr, note = match_address(bname, addrs)
        if addr is None:
            if a_kg + o_kg == 0:
                note += " (발주없음)"
            else:
                missing.append((bname + (" (주소 2곳 이상 매칭 — ALIAS 확인)" if "중복" in note else ""), a_kg, o_kg))
            summary.append([bname, "", a_kg, a_box, o_kg, o_box, 0, note])
            continue
        recv = addr[0] + RECV_TAG.get(_norm(bname), "")
        for b, (kind, _, q) in zip(boxes_detail, box_list):
            item = f"{AUTHENTIC_LABEL} {q:g}kg" if kind == "어센틱" else addr[5]
            upload.append([f"{recv}{b['label']}"] + addr[1:5] + [item, addr[6]])
        if total:
            detail.append(dict(branch=bname, recv=recv, a_kg=a_kg, o_kg=o_kg, local=False,
                               boxes=boxes_detail, qty=qty))
        summary.append([bname, recv, a_kg, a_box, o_kg, o_box, total, "" if total else "발주없음"])

    # 검증: 품목별 지점 합계 vs 발주서 점포계 열
    check = []
    for r in auth_rows + [r for r, _, _ in other_rows]:
        want = ws.cell(r, total_col).value
        if not isinstance(want, (int, float)):
            continue
        got = sum(num(ws.cell(r, c).value) for c, _ in branches)
        if abs(got - want) > 1e-6:
            check.append((s(ws.cell(r, 1).value), want, got))

    return dict(date=date, mmdd=mmdd, upload=upload, summary=summary,
                skipped=skipped, missing=missing, detail=detail, products=products,
                check=check, branch_names=[b for _, b in branches])


def build_workbook(res, src_name=""):
    """결과 dict → xlsx bytes"""
    upload, summary, skipped = res["upload"], res["summary"], res["skipped"]
    wb = openpyxl.Workbook()
    f10 = Font(name="맑은 고딕", size=10)

    # ── 업로드용 (우체국 업로드 양식) ──
    ws = wb.active
    ws.title = "업로드용"
    ws.append(HEADERS)
    for row in upload:
        ws.append([v if v != "" else None for v in row])
    for row in ws.iter_rows():
        for cell in row:
            cell.font = f10
            cell.number_format = "@"
            cell.alignment = Alignment(horizontal="left")
    for col, w in zip("ABCDEFG", [38, 8, 70, 16, 16, 32, 40]):
        ws.column_dimensions[col].width = w

    # ── 박스산출내역 (검증용) ──
    TERRA, LINEN, CREAM, OFF, CHAR, STONE = "8B3A2A", "EDE5DC", "FBF8F5", "F5F0EB", "2C2C2C", "D6CEC8"
    bd = Border(*(Side(style="thin", color=STONE),) * 4)
    ws2 = wb.create_sheet("박스산출내역")
    ws2.sheet_view.showGridLines = False
    ws2.merge_cells("A1:H1")
    ws2["A1"] = f"지점 원두 우체국 박스 산출내역  ({src_name})"
    ws2["A1"].font = Font(name="맑은 고딕", size=14, bold=True, color="FFFFFF")
    ws2["A1"].fill = PatternFill("solid", fgColor=TERRA)
    ws2.row_dimensions[1].height = 26
    ws2.merge_cells("A2:H2")
    ws2["A2"] = "기준: 어센틱에스프레소블렌드 1kg 15kg/박스(별도·고르게 분배) · 그 외 중량표기 원두 합산 12.3kg/박스 · 올림"
    ws2["A2"].font = Font(name="맑은 고딕", size=9, color="6B6056")
    ws2.append([])
    ws2.append(["발주서 지점", "수취인명", "어센틱1kg(kg)", "어센틱 박스", "기타원두(kg)", "기타 박스", "총 박스", "비고"])
    hr = ws2.max_row
    for c in range(1, 9):
        cell = ws2.cell(hr, c)
        cell.font = Font(name="맑은 고딕", size=9, bold=True, color=CHAR)
        cell.fill = PatternFill("solid", fgColor=LINEN)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = bd
    start = hr + 1
    for i, row in enumerate(summary):
        ws2.append(row)
        r = ws2.max_row
        fill = PatternFill("solid", fgColor=CREAM if i % 2 == 0 else OFF)
        if "미등록" in row[7] and row[2] + row[4] > 0:
            fill = PatternFill("solid", fgColor="F0DDD7")
        for c in range(1, 9):
            cell = ws2.cell(r, c)
            bold = c == 7 and bool(row[6])
            cell.font = Font(name="맑은 고딕", size=9, bold=bold, color=TERRA if bold else CHAR)
            cell.fill = fill
            cell.border = bd
            if c in (3, 5):
                cell.number_format = "0.##"
            if 3 <= c <= 7:
                cell.alignment = Alignment(horizontal="right")
    end = ws2.max_row
    ws2.append(["합계 (접수대상)", "",
                f'=SUMIFS(C{start}:C{end},G{start}:G{end},">0")', f'=SUMIFS(D{start}:D{end},G{start}:G{end},">0")',
                f'=SUMIFS(E{start}:E{end},G{start}:G{end},">0")', f'=SUMIFS(F{start}:F{end},G{start}:G{end},">0")',
                f"=SUM(G{start}:G{end})", f"업로드용 행수: {len(upload)}"])
    # 강릉 지점 소계 / 전체 총량(강릉 포함)
    ws2.append(["강릉 지점 소계", "",
                f'=SUMIFS(C{start}:C{end},H{start}:H{end},"강릉 지점 제외")', "",
                f'=SUMIFS(E{start}:E{end},H{start}:H{end},"강릉 지점 제외")', "", "", "우체국 접수 제외"])
    ws2.append(["전체 총량 (강릉 포함)", "",
                f"=SUM(C{start}:C{end})", "", f"=SUM(E{start}:E{end})", "", "", "발주서 전 지점 합계"])
    for r in range(ws2.max_row - 2, ws2.max_row + 1):
        for c in range(1, 9):
            cell = ws2.cell(r, c)
            cell.font = Font(name="맑은 고딕", size=10, bold=True, color=TERRA)
            cell.fill = PatternFill("solid", fgColor=LINEN)
            cell.border = bd
            if c in (3, 5):
                cell.number_format = "0.##"
    if skipped:
        ws2.append([])
        ws2.append(["※ 중량표기 없어 제외된 품목: " + ", ".join(skipped)])
        ws2.cell(ws2.max_row, 1).font = Font(name="맑은 고딕", size=8, color="6B6056")
    for col, w in zip("ABCDEFGH", [14, 36, 13, 11, 13, 10, 9, 30]):
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = f"A{start}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ───────────────────────── 포장표 (박스 배분용) ─────────────────────────
def build_packing(res, src_name=""):
    """포장표.xlsx bytes: ① 지점별 포장표(발주서 형태) ② 박스별 구성"""
    from openpyxl.utils import get_column_letter as L
    from openpyxl.worksheet.pagebreak import Break
    TERRA, MID, LINEN, CREAM, OFF, CHAR, GRAY, STONE, PEAK = \
        "8B3A2A", "C4644A", "EDE5DC", "FBF8F5", "F5F0EB", "2C2C2C", "6B6056", "D6CEC8", "F5E8D8"
    thin = Side(style="thin", color=STONE)
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    F = lambda sz=9, b=False, c=CHAR: Font(name="맑은 고딕", size=sz, bold=b, color=c)
    fill = lambda c: PatternFill("solid", fgColor=c)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    det = res["detail"]
    date_txt = res["date"].strftime("%Y-%m-%d") if res["date"] else res["mmdd"]

    wb = openpyxl.Workbook()

    # ── ① 포장표 : 행=원두, 열=지점 (인쇄용으로 지점 14곳씩 블록 분할) ──
    ws = wb.active
    ws.title = "포장표"
    ws.sheet_view.showGridLines = False
    used = [(nm, w) for nm, w in res["products"] if any(d["qty"].get(nm, 0) for d in det)]
    auth_nm = res["products"][0][0]
    nblk = max(1, math.ceil(len(det) / 14))
    PER = max(1, math.ceil(len(det) / nblk))          # 블록당 지점 수(최대 14, 고르게)
    width = 2 + PER + 2
    loc = [d for d in det if d.get("local")]
    shp = [d for d in det if not d.get("local")]
    loc_box = sum(len(d["boxes"]) for d in loc)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    tot_a = sum(d["a_kg"] for d in det); tot_o = sum(d["o_kg"] for d in det)
    ws["A1"] = (f"지점 원두 포장표  ·  발주일 {date_txt}  ·  우체국 {len(shp)}곳 {len(res['upload'])}박스"
                f" + 강릉 {len(loc)}곳 {loc_box}박스  ·  어센틱 {tot_a:g}kg / 기타 {round(tot_o, 3):g}kg")
    ws["A1"].font = F(13, True, "FFFFFF"); ws["A1"].fill = fill(TERRA)
    ws["A1"].alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width)
    ws["A2"] = ("숫자 = 수량(EA)  ·  (강릉) = 강릉권 지점(우체국 접수 제외)  ·  주소 미등록(미오픈) 지점 제외  ·  "
                "박스 구성: 어 = 어센틱 박스별 kg, 기 = 기타 원두 박스별 kg  ·  품목별 상세는 '박스별 구성' 시트")
    ws["A2"].font = F(8, False, GRAY)

    def write_block(top, chunk):
        nb = len(chunk)
        sub1, sub2 = 3 + nb, 4 + nb                # 소계(EA), 소계(kg)
        heads = ["품   명", "규격"] + [d["branch"] + ("\n(강릉)" if d.get("local") else "") for d in chunk] \
                + ["소계\n(EA)", "소계\n(kg)"]
        for c, h in enumerate(heads, 1):
            cell = ws.cell(top, c, h)
            is_loc = 3 <= c < 3 + nb and chunk[c - 3].get("local")
            cell.font = F(9, True, TERRA if is_loc else CHAR)
            cell.fill = fill("F0DDD7" if is_loc else LINEN); cell.alignment = center; cell.border = bd
        ws.row_dimensions[top].height = 30
        r0 = top + 1
        for i, (nm, w) in enumerate(used):
            r = r0 + i
            is_auth = nm == auth_nm
            rf = fill(PEAK) if is_auth else fill(CREAM if i % 2 == 0 else OFF)
            ws.cell(r, 1, nm); ws.cell(r, 2, w)
            for j, d in enumerate(chunk):
                q = d["qty"].get(nm, 0)
                ws.cell(r, 3 + j, q if q else None)
            ws.cell(r, sub1, f"=SUM({L(3)}{r}:{L(2 + nb)}{r})")
            ws.cell(r, sub2, f"={L(sub1)}{r}*B{r}")
            for c in range(1, sub2 + 1):
                cell = ws.cell(r, c)
                cell.border = bd; cell.fill = rf
                cell.font = F(9, is_auth or c >= sub1)
                cell.alignment = Alignment(horizontal=None if c == 1 else "center", vertical="center")
                if c == 2:
                    cell.number_format = '0.##"kg"'
                if c >= sub1:
                    cell.number_format = "0.##"
        rA, rN = r0, r0 + len(used) - 1
        srow = rN + 1
        labels = ["어센틱 1kg (kg)", "기타 원두 (kg)", "총 중량 (kg)", "박스 수", "박스 구성"]
        for k, lab in enumerate(labels):
            r = srow + k
            ws.cell(r, 1, lab)
            for c in range(3, sub1 + 1):
                col, j = L(c), c - 3
                if k == 0:
                    v = f"={col}{rA}"
                elif k == 1:
                    v = f"=SUMPRODUCT({col}{rA + 1}:{col}{rN},$B${rA + 1}:$B${rN})" if rN > rA else 0
                elif k == 2:
                    v = f"={col}{srow}+{col}{srow + 1}"
                elif k == 3:
                    v = len(chunk[j]["boxes"]) if j < nb else f"=SUM({L(3)}{r}:{L(2 + nb)}{r})"
                else:
                    if j < nb:
                        bxs = chunk[j]["boxes"]
                        a = [f"{b['kg']:g}" for b in bxs if b["kind"] == "어센틱"]
                        o = [f"{b['kg']:g}" for b in bxs if b["kind"] != "어센틱"]
                        v = "\n".join(x for x in [("어" + "·".join(a)) if a else "",
                                                   ("기" + "·".join(o)) if o else ""] if x)
                    else:
                        v = None
                ws.cell(r, c, v)
            for c in range(1, sub2 + 1):
                cell = ws.cell(r, c)
                cell.border = bd; cell.fill = fill(LINEN)
                cell.font = F(9 if k < 4 else 8, k in (2, 3), TERRA if k in (2, 3) else CHAR)
                cell.alignment = Alignment(horizontal="center" if c > 1 else None, vertical="center", wrap_text=True)
                if k < 3 and c > 2:
                    cell.number_format = "0.##"
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            if k == 4:
                est = [sum(math.ceil(max(len(seg), 1) / 8) for seg in str(ws.cell(r, c).value or "").split("\n"))
                       for c in range(3, sub1)]
                ws.row_dimensions[r].height = max(30, 12 * max(est + [1]) + 6)
        return srow + 5

    top = 4
    chunks = [det[i:i + PER] for i in range(0, len(det), PER)] or [[]]
    for bi, chunk in enumerate(chunks):
        end = write_block(top, chunk)
        if bi < len(chunks) - 1:
            ws.row_breaks.append(Break(id=end))       # 블록마다 인쇄 페이지 나눔
        top = end + 2

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 6.5
    for c in range(3, 3 + PER):
        ws.column_dimensions[L(c)].width = 7.5
    ws.column_dimensions[L(3 + PER)].width = 7
    ws.column_dimensions[L(4 + PER)].width = 7.5
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4

    # ── ①-2 원두별 분배 : 원두(품명) 하나씩 집어서 지점 박스에 뿌리는 순서 ──
    #   A 지점 · B 수량 · C 확인  |  D 간격  |  E 박스 · F 구분 · G 중량
    wd = wb.create_sheet("원두별 분배")
    wd.sheet_view.showGridLines = False
    wd.merge_cells("A1:G1")
    wd["A1"] = f"원두별 분배표  ·  발주일 {date_txt}"
    wd["A1"].font = F(14, True, "FFFFFF"); wd["A1"].fill = fill(TERRA)
    wd["A1"].alignment = Alignment(vertical="center", indent=1)
    wd.row_dimensions[1].height = 28
    wd.merge_cells("A2:G2")
    wd["A2"] = ("원두 하나씩 꺼내 지점 박스에 나눠 담기  ·  원두 1종 = 1블록  ·  지점 순서는 발주서와 같음  ·  "
                "(강릉) = 강릉권 지점  ·  박스 = 송장 수취인명 뒤 번호  ·  담은 뒤 ☐ 체크")
    wd["A2"].font = F(8, False, GRAY)
    LOCFILL = "F0DDD7"
    COLS = [1, 2, 3, 5, 6, 7]                  # D(4)열은 간격
    per = {}
    for d in det:
        for b in d["boxes"]:
            for nm, q, kg in b["lines"]:
                per.setdefault(nm, []).append((d, b["label"], q, kg))
    r = 4
    ROWS_PER_PAGE = 48                          # A4 세로, 폭 맞춤 기준 대략 행 수
    page_used = 3
    for nm, _w in res["products"]:
        items = per.get(nm)
        if not items:
            continue
        need = len(items) + 3
        if page_used + need > ROWS_PER_PAGE and page_used > 3:
            wd.row_breaks.append(Break(id=r - 1))
            page_used = 0
        tot_q = sum(x[2] for x in items)
        tot_kg = round(sum(x[3] for x in items), 3)
        n_br = len({x[0]["branch"] for x in items})
        # 원두 제목줄: A~C 원두명 / E 총수량 / F 지점수 / G 총중량
        wd.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        wd.cell(r, 1, nm)
        wd.cell(r, 5, f"총 {tot_q:g}개")
        wd.cell(r, 6, f"{n_br}곳")
        wd.cell(r, 7, f"{tot_kg:g}kg")
        bar = TERRA if nm == auth_nm else MID
        for c in COLS:
            cell = wd.cell(r, c)
            cell.fill = fill(bar)
            cell.font = F(13 if c == 1 else 10, True, "FFFFFF")
            cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center",
                                       indent=1 if c == 1 else 0)
        wd.row_dimensions[r].height = 24
        r += 1
        for c, h in zip(COLS, ["지점", "수량(EA)", "확인", "박스", "구분", "중량(kg)"]):
            cell = wd.cell(r, c, h)
            cell.font = F(9, True); cell.fill = fill(LINEN); cell.alignment = center; cell.border = bd
        r += 1
        prev = None
        for i, (d, label, q, kg) in enumerate(items):
            loc = d.get("local")
            same = prev == d["branch"]
            vals = {1: "" if same else d["branch"] + (" (강릉)" if loc else ""), 2: q, 3: "☐",
                    5: label, 6: "강릉" if loc else "우체국", 7: kg}
            rf = fill(LOCFILL if loc else (CREAM if i % 2 == 0 else OFF))
            for c in COLS:
                cell = wd.cell(r, c, vals[c])
                cell.fill = rf; cell.border = bd
                cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center",
                                           indent=1 if c == 1 else 0)
                if c == 2:
                    cell.font = F(13, True, TERRA)
                elif c == 3:
                    cell.font = F(12, False, CHAR)
                elif c == 1:
                    cell.font = F(11, True, CHAR)
                else:
                    cell.font = F(9, False, GRAY)
                if c == 7:
                    cell.number_format = "0.##"
            wd.row_dimensions[r].height = 19
            prev = d["branch"]
            r += 1
        wd.cell(r, 1, "합계"); wd.cell(r, 2, tot_q); wd.cell(r, 7, tot_kg)
        for c in COLS:
            cell = wd.cell(r, c)
            cell.fill = fill(LINEN); cell.border = bd
            cell.font = F(10, True, TERRA)
            cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center",
                                       indent=1 if c == 1 else 0)
            if c == 7:
                cell.number_format = "0.##"
        r += 2
        page_used += need + 1
    for col, w in zip("ABCDEFG", [24, 11, 7, 2, 9, 8, 10]):
        wd.column_dimensions[col].width = w
    wd.freeze_panes = "A4"
    wd.page_setup.orientation = "portrait"
    wd.page_setup.paperSize = wd.PAPERSIZE_A4
    wd.page_setup.fitToWidth = 1
    wd.page_setup.fitToHeight = 0
    wd.sheet_properties.pageSetUpPr.fitToPage = True
    wd.page_margins.top = wd.page_margins.bottom = 0.4

    # ── ①-3 분배 인쇄용(A4) : 원두별 분배의 지점·수량·확인만, A4 세로 한 장에 3단으로 ──
    wp = wb.create_sheet("분배 인쇄용(A4)")
    wp.sheet_view.showGridLines = False
    LANES, P = 3, 50                            # 3단, 한 장당 50행(제목 줄 제외)
    LW = [18, 8, 5, 1.5]                        # 지점 · 수량 · 확인 · 단 간격
    wp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=LANES * 4 + 1)
    wp.cell(1, 1, f"원두별 분배 (인쇄용)  ·  발주일 {date_txt}  ·  분홍 = 강릉")
    wp.cell(1, 1).font = F(11, True, "FFFFFF"); wp.cell(1, 1).fill = fill(TERRA)
    wp.cell(1, 1).alignment = Alignment(vertical="center", indent=1)
    wp.row_dimensions[1].height = 20
    # 블록 → 줄 목록
    blocks = []
    for nm, _w in res["products"]:
        items = per.get(nm)
        if not items:
            continue
        lines = [("title", nm, sum(x[2] for x in items))]
        prev = None
        for d, label, q, kg in items:
            if d.get("local") and prev == d["branch"]:
                # 강릉권은 박스(무게)로 행을 나누지 않고 지점당 1행으로 합산
                kind, nm_, q0, loc0 = lines[-1]
                lines[-1] = (kind, nm_, q0 + q, loc0)
            else:
                lines.append(("row", "" if prev == d["branch"] else d["branch"], q, d.get("local")))
            prev = d["branch"]
        lines.append(("total", "합계", sum(x[2] for x in items)))
        blocks.append(lines)
    # 단(lane)에 순서대로 채우기: 블록이 남은 칸에 안 들어가면 다음 단으로
    slots, page, lane, used = [], 0, 0, 0
    def next_lane():
        nonlocal page, lane, used
        lane += 1; used = 0
        if lane == LANES:
            lane = 0; page += 1
    for blk in blocks:
        if used and used + len(blk) > P:
            next_lane()
        rest, first = list(blk), True
        while rest:
            if not first:                        # 단을 넘어가면 원두 이름을 다시 표시
                rest = [("title", blk[0][1] + " (계속)", blk[0][2])] + rest
            room = P - used
            chunk, rest = rest[:room], rest[room:]
            for k, ln in enumerate(chunk):
                slots.append((page, lane, used + k, ln))
            used += len(chunk)
            if rest:
                next_lane(); first = False
        used += 1                                # 블록 사이 한 줄 띄움
        if used >= P:
            next_lane()
    for pg, ln_, off, ln in slots:
        r = 2 + pg * P + off
        c0 = 1 + ln_ * 4
        kind = ln[0]
        if kind == "title":
            wp.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c0 + 1)
            wp.cell(r, c0, ln[1]); wp.cell(r, c0 + 2, ln[2])
            for c in range(c0, c0 + 3):
                cell = wp.cell(r, c)
                cell.fill = fill(TERRA if ln[1].startswith(auth_nm) else MID)
                cell.font = F(8 if c == c0 else 9, True, "FFFFFF")
                cell.alignment = Alignment(horizontal="left" if c == c0 else "center", vertical="center",
                                           shrink_to_fit=True, indent=0)
        elif kind == "row":
            vals = [ln[1], ln[2], "☐"]
            rf = fill("F0DDD7" if ln[3] else CREAM)
            for k, v in enumerate(vals):
                cell = wp.cell(r, c0 + k, v)
                cell.fill = rf; cell.border = bd
                cell.font = F(9, True, CHAR) if k == 0 else (F(11, True, TERRA) if k == 1 else F(10, False, CHAR))
                cell.alignment = Alignment(horizontal="left" if k == 0 else "center", vertical="center",
                                           shrink_to_fit=(k == 0))
        else:
            for k, v in enumerate(["합계", ln[2], None]):
                cell = wp.cell(r, c0 + k, v)
                cell.fill = fill(LINEN); cell.border = bd
                cell.font = F(9, True, TERRA)
                cell.alignment = Alignment(horizontal="left" if k == 0 else "center", vertical="center")
    last_row = 1 + (page + (1 if used or lane else 0)) * P
    for rr in range(2, last_row + 1):
        wp.row_dimensions[rr].height = 15
    for pg in range(1, page + 1):
        wp.row_breaks.append(Break(id=1 + pg * P))

    # ── 맨 끝(새 페이지): 지점별 박스 접수 요약표 ──
    #   A 지점 · B 총 박스 · C 확인 | E:G 어센틱 박스별 kg | I:J 기타 박스별 kg · K 총 kg · L 기타 kg(어센틱 1kg 제외)
    #   · M 필요 박스(기타 원두 박스 → 5/10/15kg 빈 박스 크기)
    def box_size(kg):
        return next(sz for lim, sz in BOX_SIZE_RULE if kg <= lim + 1e-9)
    need_tot = {}                                # 박스 크기 → 개수 (전체)
    def need_text(d):
        if d["branch"] in NO_BOX:
            return f"{d['branch']} 제외"
        cnt = {}
        for b in d["boxes"]:
            if b["kind"] != "어센틱":
                sz = box_size(b["kg"]); cnt[sz] = cnt.get(sz, 0) + 1
                need_tot[sz] = need_tot.get(sz, 0) + 1
        if not cnt:
            return "-"
        if len(cnt) == 1:
            (sz, n), = cnt.items()
            return f"{sz}" if n == 1 else f"{sz}*{n}"
        return ", ".join(f"{sz}*{n}" for sz, n in sorted(cnt.items(), reverse=True))
    wp.row_breaks.append(Break(id=last_row))
    r = last_row + 1
    wp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
    n_loc = sum(1 for d in det if d.get("local")); n_shp = len(det) - n_loc
    wp.cell(r, 1, f"지점별 박스 접수  ·  우체국 {n_shp}곳 {len(res['upload'])}박스  +  강릉 {n_loc}곳 {loc_box}박스"
                  f"  ·  총 {len(res['upload']) + loc_box}박스")
    wp.cell(r, 1).font = F(11, True, "FFFFFF"); wp.cell(r, 1).fill = fill(MID)
    wp.cell(r, 1).alignment = Alignment(vertical="center", indent=1)
    wp.row_dimensions[r].height = 20
    r += 1
    heads = {1: "지점", 2: "총 박스", 3: "확인", 5: "어센틱 1kg 박스별 (kg)", 9: "기타 원두 박스별 (kg)", 11: "총 kg", 12: "기타 kg", 13: "필요 박스"}
    for c, h in heads.items():
        cell = wp.cell(r, c, h)
        cell.font = F(8, True); cell.fill = fill(LINEN); cell.alignment = center; cell.border = bd
    wp.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    wp.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
    wp.row_dimensions[r].height = 18
    r += 1
    for i, d in enumerate(det):
        loc_ = d.get("local")
        a = [f"{b['kg']:g}" for b in d["boxes"] if b["kind"] == "어센틱"]
        o = [f"{b['kg']:g}" for b in d["boxes"] if b["kind"] != "어센틱"]
        vals = {1: d["branch"] + (" (강릉)" if loc_ else ""), 2: len(d["boxes"]), 3: "☐",
                5: " · ".join(a) if a else "-", 9: " · ".join(o) if o else "-",
                11: round(d["a_kg"] + d["o_kg"], 3), 12: round(d["o_kg"], 3),
                13: need_text(d)}
        rf = fill("F0DDD7" if loc_ else (CREAM if i % 2 == 0 else OFF))
        for c in (1, 2, 3, 5, 6, 7, 9, 10, 11, 12, 13):
            cell = wp.cell(r, c, vals.get(c))
            cell.fill = rf; cell.border = bd
            cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center",
                                       shrink_to_fit=c in (1, 5, 9, 13), indent=0)
            cell.font = F(11, True, TERRA) if c == 2 else (F(9, True, CHAR) if c in (1, 13) else F(9, False, CHAR))
            if c in (11, 12):
                cell.number_format = "0.##"
        wp.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
        wp.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        wp.row_dimensions[r].height = 16
        r += 1
    tot_kg_all = round(sum(d["a_kg"] + d["o_kg"] for d in det), 3)
    tot_o_all = round(sum(d["o_kg"] for d in det), 3)
    n_need = sum(need_tot.values())
    for c, v in {1: "합계", 2: sum(len(d["boxes"]) for d in det), 11: tot_kg_all, 12: tot_o_all,
                 13: f"{n_need}개"}.items():
        wp.cell(r, c, v)
    for c in (1, 2, 3, 5, 6, 7, 9, 10, 11, 12, 13):
        cell = wp.cell(r, c)
        cell.fill = fill(LINEN); cell.border = bd; cell.font = F(10, True, TERRA)
        cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center")
        if c in (11, 12):
            cell.number_format = "0.##"
    wp.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    wp.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
    wp.row_dimensions[r].height = 18
    # 필요 박스 크기별 합계 (빈 박스 준비용)
    r += 1
    wp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
    sizes = "   ·   ".join(f"{sz}kg 박스 {need_tot[sz]}개" for sz in sorted(need_tot))
    wp.cell(r, 1, f"필요 박스 (기타 원두, {'·'.join(sorted(NO_BOX))} 제외)   :   {sizes}   =   총 {n_need}개")
    wp.cell(r, 1).font = F(11, True, "FFFFFF"); wp.cell(r, 1).fill = fill(TERRA)
    wp.cell(r, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    wp.row_dimensions[r].height = 22
    last_row = r

    for k in range(LANES * 4):
        wp.column_dimensions[L(k + 1)].width = LW[k % 4]
    wp.column_dimensions["K"].width = 7
    wp.column_dimensions["L"].width = 7          # 접수표 기타 kg 열
    wp.column_dimensions["M"].width = 10         # 접수표 필요 박스 열
    wp.print_title_rows = "1:1"
    wp.print_area = f"A1:{L(LANES * 4 + 1)}{last_row}"
    wp.page_setup.orientation = "portrait"
    wp.page_setup.paperSize = wp.PAPERSIZE_A4
    wp.page_setup.fitToWidth = 1
    wp.page_setup.fitToHeight = 0
    wp.sheet_properties.pageSetUpPr.fitToPage = True
    wp.page_margins.left = wp.page_margins.right = 0.4
    wp.page_margins.top = wp.page_margins.bottom = 0.35
    wp.page_margins.header = wp.page_margins.footer = 0.2

    # ── ①-4 지점별 체크표(A4) : 예비 박스(지점당 1개) 체크 → 출고 박스로 옮기기 ──
    wc = wb.create_sheet("지점별 체크표(A4)")
    wc.sheet_view.showGridLines = False
    CL, CP = 2, 46                               # 2단, 한 장당 46행 (A4 한 장에 들어가는 높이)
    CW = [37, 8, 6, 2]                           # 품명 · 수량 · 확인 · 간격
    wc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=CL * 4 - 1)
    wc.cell(1, 1, f"지점별 체크표 (예비 박스 확인)  ·  발주일 {date_txt}  ·  담은 사람 ≠ 확인한 사람")
    wc.cell(1, 1).font = F(11, True, "FFFFFF"); wc.cell(1, 1).fill = fill(TERRA)
    wc.cell(1, 1).alignment = Alignment(vertical="center", indent=1)
    wc.row_dimensions[1].height = 20
    cards = []
    for d in det:
        agg = {}
        for b in d["boxes"]:
            for nm, q, kg in b["lines"]:
                agg[nm] = agg.get(nm, 0) + q
        lines = [(nm, agg[nm]) for nm, _ in res["products"] if nm in agg]
        a = [f"{b['kg']:g}" for b in d["boxes"] if b["kind"] == "어센틱"]
        o = [f"{b['kg']:g}" for b in d["boxes"] if b["kind"] != "어센틱"]
        parts = ([f"어센틱 {' · '.join(a)}"] if a else []) + ([f"기타 {' · '.join(o)}"] if o else [])
        cards.append(dict(name=d["branch"] + (" (강릉)" if d.get("local") else ""), local=d.get("local"),
                          bag=sum(agg.values()), nbox=len(d["boxes"]),
                          boxes=" / ".join(parts) + " kg", lines=lines))
    slots, pg_, ln_, used_ = [], 0, 0, 0
    def _next():
        nonlocal pg_, ln_, used_
        ln_ += 1; used_ = 0
        if ln_ == CL:
            ln_ = 0; pg_ += 1
    for cd in cards:
        need = len(cd["lines"]) + 3              # 제목 + 박스구성 + 품목 + 확인자
        if used_ and used_ + need > CP:
            _next()
        slots.append((pg_, ln_, used_, cd))
        used_ += need + 1
        if used_ >= CP:
            _next()
    for pg, ln, off, cd in slots:
        r = 2 + pg * CP + off
        c0 = 1 + ln * 4
        bar = fill("A0622A" if cd["local"] else TERRA)
        wc.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c0 + 1)
        wc.cell(r, c0, f"{cd['name']}   ·   총 {cd['bag']:g}봉")
        wc.cell(r, c0 + 2, "☐")
        for c in range(c0, c0 + 3):
            cell = wc.cell(r, c)
            cell.fill = bar; cell.font = F(12 if c == c0 else 11, True, "FFFFFF")
            cell.alignment = Alignment(horizontal="left" if c == c0 else "center", vertical="center",
                                       indent=1 if c == c0 else 0)
        wc.row_dimensions[r].height = 20
        r1 = r + 1
        wc.merge_cells(start_row=r1, start_column=c0, end_row=r1, end_column=c0 + 2)
        wc.cell(r1, c0, f"출고 {cd['nbox']}박스  ·  {cd['boxes']}")
        for c in range(c0, c0 + 3):
            cell = wc.cell(r1, c)
            cell.fill = fill(PEAK); cell.border = bd; cell.font = F(9, True, TERRA)
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, shrink_to_fit=True)
        for i, (nm, q) in enumerate(cd["lines"]):
            rr = r1 + 1 + i
            rf = fill("F0DDD7" if cd["local"] else (CREAM if i % 2 == 0 else OFF))
            for k, v in enumerate([nm, q, "☐"]):
                cell = wc.cell(rr, c0 + k, v)
                cell.fill = rf; cell.border = bd
                cell.font = F(10, False, CHAR) if k == 0 else (F(12, True, TERRA) if k == 1 else F(11, False, CHAR))
                cell.alignment = Alignment(horizontal="left" if k == 0 else "center", vertical="center",
                                           shrink_to_fit=(k == 0), indent=1 if k == 0 else 0)
            wc.row_dimensions[rr].height = 17
        rf_ = r1 + 1 + len(cd["lines"])
        wc.merge_cells(start_row=rf_, start_column=c0, end_row=rf_, end_column=c0 + 2)
        wc.cell(rf_, c0, "확인자 :  ______________")
        for c in range(c0, c0 + 3):
            cell = wc.cell(rf_, c)
            cell.fill = fill(LINEN); cell.border = bd; cell.font = F(10, True, CHAR)
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        wc.row_dimensions[rf_].height = 20
    c_last = 1 + (pg_ + (1 if used_ or ln_ else 0)) * CP
    for rr in range(2, c_last + 1):
        if wc.row_dimensions[rr].height is None:
            wc.row_dimensions[rr].height = 15
    for pg in range(1, pg_ + 1):
        wc.row_breaks.append(Break(id=1 + pg * CP))
    for k in range(CL * 4):
        wc.column_dimensions[L(k + 1)].width = CW[k % 4]
    wc.print_title_rows = "1:1"
    wc.print_area = f"A1:{L(CL * 4 - 1)}{c_last}"
    wc.page_setup.orientation = "portrait"
    wc.page_setup.paperSize = wc.PAPERSIZE_A4
    wc.page_setup.fitToWidth = 1
    wc.page_setup.fitToHeight = 0
    wc.sheet_properties.pageSetUpPr.fitToPage = True
    wc.page_margins.left = wc.page_margins.right = 0.4
    wc.page_margins.top = wc.page_margins.bottom = 0.35
    wc.page_margins.header = wc.page_margins.footer = 0.2

    # ── ② 박스별 구성 ──
    ws2 = wb.create_sheet("박스별 구성")
    ws2.sheet_view.showGridLines = False
    ws2.merge_cells("A1:H1")
    ws2["A1"] = f"박스별 구성  ·  발주일 {date_txt}  ·  우체국 {len(res['upload'])}박스 + 강릉 {loc_box}박스"
    ws2["A1"].font = F(14, True, "FFFFFF"); ws2["A1"].fill = fill(TERRA)
    ws2["A1"].alignment = Alignment(vertical="center", indent=1)
    ws2.row_dimensions[1].height = 28
    hd = ["지점", "박스", "구분", "품명", "수량(EA)", "중량(kg)", "박스 중량(kg)", "확인"]
    ws2.append([]); ws2.append(hd)
    for c in range(1, 9):
        cell = ws2.cell(3, c)
        cell.font = F(9, True); cell.fill = fill(LINEN); cell.alignment = center; cell.border = bd
    r = 4
    for bi, d in enumerate(det):
        for k, b in enumerate(d["boxes"]):
            bfill = fill(CREAM if k % 2 == 0 else OFF)
            for li, (nm, q, kg) in enumerate(b["lines"]):
                vals = [(d["branch"] + ("(강릉)" if d.get("local") else "")) if (k == 0 and li == 0) else None,
                        b["label"] if li == 0 else None,
                        b["kind"] if li == 0 else None,
                        nm, q, kg,
                        b["kg"] if li == 0 else None,
                        "☐" if li == 0 else None]
                for c, v in enumerate(vals, 1):
                    cell = ws2.cell(r, c, v)
                    cell.fill = bfill
                    cell.font = F(9, c in (1, 2, 7) and v is not None, TERRA if c == 7 else CHAR)
                    cell.alignment = Alignment(horizontal="left" if c == 4 else "center", vertical="center")
                    top = Side(style="medium", color=TERRA) if (k == 0 and li == 0) else \
                          (Side(style="thin", color=GRAY) if li == 0 else thin)
                    cell.border = Border(left=thin, right=thin, top=top, bottom=thin)
                    if c in (6, 7):
                        cell.number_format = "0.##"
                r += 1
    ws2.cell(r + 1, 1, "※ 어센틱 박스 15kg 이하 · 기타 원두 박스 12.3kg 이하 · 같은 원두는 가능한 한 한 박스에 담도록 배분").font = F(8, False, GRAY)
    for col, w in zip("ABCDEFGH", [15, 7, 9, 34, 9, 9, 12, 6]):
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = "A4"
    ws2.page_setup.orientation = "portrait"
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0
    ws2.sheet_properties.pageSetUpPr.fitToPage = True
    ws2.print_title_rows = "3:3"

    # 시트 순서: 분배 인쇄용(A4) → 지점별 체크표(A4) → 원두별 분배 → 박스별 구성 → 포장표
    wb._sheets = [wp, wc, wd, ws2, ws]
    wb.active = 0
    for sh in wb.worksheets:
        sh.sheet_view.tabSelected = sh is wp

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
