# -*- coding: utf-8 -*-
"""변환 로직 테스트 — 모든 데이터는 가상 데이터(실제 투숙객·카드 정보 아님)."""
import datetime as dt
import json
import os
import sys

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, Side

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import converters as cv  # noqa: E402

BDATE = "2026-10-22"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


@pytest.fixture
def cfg():
    with open(os.path.join(ROOT, "config.json"), encoding="utf-8") as f:
        return json.load(f)


@pytest.fixture(autouse=True)
def no_templates(monkeypatch, tmp_path):
    """기본은 양식 파일이 없는 상태로 테스트 (저장소의 templates/ 영향 받지 않게)."""
    monkeypatch.setattr(cv, "app_dir", lambda: str(tmp_path / "app"))
    monkeypatch.setattr(cv, "bundled_dir", lambda: str(tmp_path / "app"))
    monkeypatch.setattr(cv, "_settings_path", lambda: str(tmp_path / "settings" / "settings.json"))
    return tmp_path / "app"


def _xlsx(path, rows):
    wb = Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    return str(path)


def _values(path):
    ws = load_workbook(path).active
    return ws, [[c.value for c in row] for row in ws.iter_rows()]


INCOME = [
    ["매출구분", "투숙객명", "도착일", "출발일", "객실타입", "거래처", "객실#", "회원번호", "RATE", "DC", "입력자",
     "입력일시", "객실수", "NET", "봉사료", "부가세", "예수금", "매출", "입금"],
    ["ROOM", "가상손님B", "2026-10-22", "2026-10-23", "D/T", "가상여행", "0305", "", 105000, 6, "", "", 1, 90000, 0,
     9000, 0, 99000, 0],
    ["ROOM", "가상손님A", "2026-10-22", "2026-10-23", "F/T", "가상회사", "0302", "", 125000, 0, "", "", 1, 80000, 0,
     8000, 0, 88000, 0],
    ["ROOM", "가상단체", "2026-10-22", "2026-10-23", "D/T", "가상회사", "1030", "", 0, 0, "", "", 1, 0, 0,
     0, 0, 50000, 0],
]
CARD = [
    ["영업일자", "순번", "빌번호[업장]", "Acct#[객실]", "구분", "카드번호", "할부기간", "부가세", "승인금액", "실정산금액",
     "사업자번호", "응답", "발급사", "매입사", "가맹점번호", "승인일시", "승인번호", "거래번호"],
    [BDATE, 1, 0, "A001", "카드승인", "1111-xxxx-xxxx-xxxx", 0, 9000, 99000, 99000, "0000000000", "성공", "가상발급",
     "가상카드", "123", "", "11111111", "1SN"],
    [BDATE, 2, 0, "", "카드승인", "", 0, 9000, 99000, 0, "0000000000", "실패", "", "", "", "", "", ""],
    [BDATE, 3, 0, "A002", "현금영수증", "", 0, 1000, 11000, 11000, "0000000000", "성공", "", "", "", "", "222", ""],
    [None, 3, None, None, None, None, None, None, 209000, None, None, None, None, None, None, None, None, None],
]
CREDIT = [
    ["지점명", "업장명", "빌번호", "객실번호", "입금종류", "입금일자", "고객명", "도착일", "출발일", "거래처", "입금액", "카드번호"],
    ["가상호텔", "ROOM", 1, "0609", "대외후불", BDATE, "가상손님C", BDATE, "2026-10-23", "가상여행", 150000, ""],
    ["가상호텔", "ROOM", 1, "0313", "대외후불", BDATE, "가상손님D", BDATE, "2026-10-23", "가상예약", 80402, ""],
    ["계", 2, None, None, None, None, None, None, None, None, 230402, None],
]
BREAKFAST = [
    ["순번", "예약자", "연락처", "비고", "고객명", "객실번호", "인원수[성인]", "인원수[소인]"],
    [1, "가", "", "2인 조식 포함", "가상손님E", "0503", 2, 0],
    [2, "나", "", "룸온리", "가상손님F", "0601", 1, 0],
    [3, "다", "", "조포", "가상손님G", "0412", 1, 1],
    [4, "라", "", "1인 조포", "가상악단", "0601", 1, 0],
    [5, "라", "", "1인 조포", "가상악단", "0602", 1, 0],
    [6, "라", "", "1인 조포", "가상악단", "0702", 1, 0],
    [7, "마", "", "1인 조포", "가상그룹-Kim", "0703", 1, 0],
    [8, "마", "", "2인 조포", "가상그룹-Lee", "0704", 2, 0],
    [9, "바", "", "조포", "가상단체계정", "1287", 1, 0],
]


def test_income(cfg, tmp_path):
    src = _xlsx(tmp_path / "수입.xlsx", INCOME)
    res = cv.convert_file("income", src, str(tmp_path / "out"), BDATE, cfg)
    ws, v = _values(res["output"])
    assert v[0][0] == "수 입 일 보 (10/22)"
    assert [r[0] for r in v[2:5]] == ["0302", "0305", "1030"]  # 객실 순 정렬, 앞자리 0 유지
    assert v[2][7] == 88000  # 매출 = 부가세 포함 금액 (NET 아님)
    assert v[2][8] == "=H3*G3"  # 누계 = 매출 × 숙박수 (호텔 실제 일보, 자기 자신을 가리키면 순환 참조)
    assert v[5][6] == "계" and v[5][7] == "=SUM(H3:H5)" and v[5][8] == "=SUM(I3:I5)"
    # 사용자 지시 2026-11-03: 수입일보는 노란 칸 없음 + 컬러 인쇄 (지출 위 회색 줄이 종이에도 나오게)
    assert ws["F3"].fill.fill_type in (None, "none") and not ws.page_setup.blackAndWhite
    dvs = {str(dv.sqref): dv for dv in ws.data_validations.dataValidation}
    assert dvs["F3:F5"].formula1 == '"카.선,현.선,후,온라인결제"'  # 선/후는 목록에서 고르는 노란 칸 (직접 써도 됨)
    assert not dvs["F3:F5"].showErrorMessage
    assert [v[2][6], v[3][6]] == [1, 1]  # 숙박수 = 출발일 - 도착일 (자동)
    assert not ws["G3"].fill.fgColor.rgb.endswith("FFF2B3")
    assert not ws.page_setup.blackAndWhite  # 수입일보는 컬러 인쇄 (2026-11-03, 회색 줄이 종이에 나오게)
    assert ws["B3"].font.name == "굴림" and ws["B3"].font.sz == 20 and ws["A1"].font.sz == 26  # 글자 20 (2026-11-14)
    assert os.path.basename(res["output"]) == "수입일보 2026-10-22.xlsx"
    # 수입일보는 매출이 잡힌 줄은 객실 범위 밖(1030 외부 조식 등)도 모두 집계 (2026-10-28)
    assert v[4][0] == "1030" and v[4][7] == 50000
    assert not any("범위" in w for w in res["warnings"])
    # 표 전체에 검은 선 (바깥 굵게, 안쪽 가늘게), A4 너비 맞춤
    for ref in ("A2", "E3", "I6", "B4"):
        b = ws[ref].border
        assert all(getattr(b, s).style for s in ("left", "right", "top", "bottom")), ref
        assert b.left.color.rgb == "FF000000"  # 불투명 검정
    assert ws["A3"].border.left.style == "medium" and ws["I3"].border.right.style == "medium"
    assert ws["E6"].border.bottom.style == "medium" and ws["E4"].border.bottom.style == "thin"
    # 노란 입력 칸도 다른 칸과 같은 가는 선 (2026-11-02: 인쇄 시 노란 칸 테두리만 진하게 나와 제거)
    assert ws["F3"].border.right.style == "thin" and ws["G3"].border.left.style == "thin"
    assert ws["F3"].border.left.style == "thin" and ws["E3"].border.right.style == "thin"
    assert ws["F3"].fill.fill_type in (None, "none")
    ps = ws.page_setup
    assert int(ps.paperSize) == 9 and ps.orientation == "landscape" and ps.fitToWidth == 1 and ps.fitToHeight == 0  # A4 너비 1장, 줄 높이는 11/01 표준 그대로(장 수 제한 없음)
    assert ws.print_options.horizontalCentered and ws.print_title_rows == "$1:$2"


def test_card(cfg, tmp_path):
    src = _xlsx(tmp_path / "카드.xlsx", CARD)
    res = cv.convert_file("card", src, str(tmp_path / "out"), BDATE, cfg)
    _, v = _values(res["output"])
    assert len(v) == 9  # 제목, 머리글, 성공 1건, 한벽루 빈 줄 4, 현금영수증, 계
    assert v[2][1] == "1111-XXXX-XXXX-XXXX"
    assert v[2][3] == "가상카드"  # 발급사가 아니라 매입사
    # 11/01 샘플 양식(구분 열 없음, 2026-11-02): 현금영수증·계 라벨은 승인번호 칸, 금액은 G열
    assert v[7][5] == "현금영수증" and v[7][6] == 11000
    assert v[8][5] == "계" and v[8][6] == "=SUM(G3:G7)+G8"
    ws = load_workbook(res["output"]).active
    assert ws["A3"].fill.fgColor.rgb.endswith("FFF2B3")  # 객실은 Acct#를 보고 직접 입력하는 노란 칸


def test_credit(cfg, tmp_path):
    src = _xlsx(tmp_path / "후불.xlsx", CREDIT)
    res = cv.convert_file("credit", src, str(tmp_path / "out"), BDATE, cfg)
    _, v = _values(res["output"])
    assert v[0][0] == "대외후불리스트(10/22)"
    assert [r[0] for r in v[2:4]] == ["0313", "0609"]
    assert v[4][4] == "계" and v[4][5] == "=SUM(F3:F4)"
    assert not any("합계" in w and "다릅니다" in w for w in res["warnings"])  # 원본 합계와 일치
    assert os.path.basename(res["output"]) == "10월22일 대외후불리스트.xlsx"


def test_breakfast(cfg, tmp_path):
    src = _xlsx(tmp_path / "inhouse.xlsx", BREAKFAST)
    res = cv.convert_file("breakfast", src, str(tmp_path / "out"), BDATE, cfg)
    ws, v = _values(res["output"])
    rows = [r for r in v[2:] if r[0] and r[0].isdigit()]
    # 룸온리 제외, 인원 = N인 또는 성인+소인. 단체도 묶지 않고 모든 방을 객실 순서대로 한 줄씩 (2026-10-26 변경)
    assert [r[0] for r in rows] == ["0412", "0503", "0601", "0602", "0702", "0703", "0704"]
    assert [r[2] for r in rows] == [2, 2, 1, 1, 1, 1, 2]
    assert not any(r[0] == "단체" for r in v)
    assert not any(r[0] == "1287" for r in v)
    assert ws["B3"].font.name == "맑은 고딕" and ws["B3"].font.sz < 18  # 조식명단만 A4 너비에 맞게 줄임


def test_wrong_file_message(cfg, tmp_path):
    src = _xlsx(tmp_path / "아무거나.xlsx", [["가", "나"], [1, 2]])
    with pytest.raises(cv.ConversionError) as e:
        cv.convert_file("credit", src, str(tmp_path / "out"), BDATE, cfg)
    assert "필수 항목" in str(e.value)


def test_detect_type(cfg, tmp_path):
    assert cv.detect_type(_xlsx(tmp_path / "a.xlsx", CARD), cfg) == "card"
    assert cv.detect_type(_xlsx(tmp_path / "b.xlsx", CREDIT), cfg) == "credit"
    assert cv.detect_type(_xlsx(tmp_path / "c.xlsx", BREAKFAST), cfg) == "breakfast"
    assert cv.detect_type(_xlsx(tmp_path / "d.xlsx", INCOME), cfg) == "income"


def test_template_keeps_hotel_format(cfg, tmp_path, no_templates):
    """가상 호텔 양식을 넣으면 양식의 폰트·행 높이·열 너비·병합·인쇄 방향이 그대로 유지된다."""
    thin = Side(style="thin")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "대외후불리스트(10/01)"
    ws["A1"].font = Font(name="굴림", size=16)
    ws.merge_cells("A1:F1")
    for i, h in enumerate(["객실", "고객명", "도착일", "출발일", "거래처", "금액"], 1):
        ws.cell(2, i, h).border = box
        ws.cell(3, i).font = Font(name="굴림", size=10)
        ws.cell(3, i).border = box
        ws.cell(4, i).border = box
    ws["E4"] = "계"
    ws.column_dimensions["B"].width = 9.5
    ws.row_dimensions[3].height = 21.75
    ws.page_setup.orientation = "landscape"
    os.makedirs(no_templates / "templates")
    wb.save(no_templates / "templates" / "대외후불리스트.xlsx")

    src = _xlsx(tmp_path / "후불.xlsx", CREDIT)
    res = cv.convert_file("credit", src, str(tmp_path / "out"), BDATE, cfg)
    assert not any("양식 파일" in w for w in res["warnings"])
    ws, v = _values(res["output"])
    assert v[0][0] == "대외후불리스트(10/22)" and ws["A1"].font.sz == 16
    assert ws["B3"].font.sz == 10 and ws.row_dimensions[4].height == 21.75
    assert ws.column_dimensions["B"].width == 9.5
    assert ws.page_setup.orientation == "landscape"
    assert v[4][4] == "계" and v[4][5] == "=SUM(F3:F4)"


@pytest.mark.parametrize("kind,data,title_size,body_size,font", [
    ("income", INCOME, 26, 20, "굴림"),  # 본문 20 (사용자 지시 2026-11-14)
    ("card", CARD, 26, 20, "굴림"),
    ("credit", CREDIT, 28, 20, "굴림"),
    ("breakfast", BREAKFAST, 26, 18, "맑은 고딕"),
])
def test_repo_templates(cfg, tmp_path, monkeypatch, kind, data, title_size, body_size, font):
    """저장소의 호텔 빈 양식(templates/)으로 변환하면 호텔 양식의 글꼴·크기·열 너비가 그대로 나온다."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    tpl = load_workbook(os.path.join(ROOT, cfg["converters"][kind]["template"])).active
    src = _xlsx(tmp_path / f"{kind}.xlsx", data)
    res = cv.convert_file(kind, src, str(tmp_path / "out"), BDATE, cfg)
    assert not any("양식 파일" in w for w in res["warnings"])
    ws, v = _values(res["output"])
    # 조식명단만 A4 너비에 맞게 열 너비·글자 크기를 같은 비율로, 행 높이로 A4 1~2장을 꽉 채움 (2026-10-27·11-10).
    # 나머지 서류는 글자·열·행 모두 양식(샘플) 그대로 (2026-11-09)
    f = ws.column_dimensions["B"].width / tpl.column_dimensions["B"].width if kind == "breakfast" else 1
    near = lambda a, b: abs(a - b) <= 0.5
    assert ws["A1"].font.name == font and near(ws["A1"].font.sz, title_size * f)
    body = cfg["converters"]["breakfast"]["body_font"] if kind == "breakfast" else body_size * f  # 조식 본문 14 (2026-11-10)
    assert ws["B3"].font.name == font and near(ws["B3"].font.sz, body) and ws["B3"].font.b
    for col in "ABCD":
        assert abs(ws.column_dimensions[col].width - tpl.column_dimensions[col].width * f) < 0.01
    if kind != "breakfast":
        assert ws.row_dimensions[3].height == tpl.row_dimensions[3].height
    import datetime as dt
    expect = dt.date.today().strftime("%m/%d") if kind == "breakfast" else "10/22"  # 조식은 서류 만드는 날
    assert expect in v[0][0]
    # 깨끗한 표준 서식만: 옛 .xls 색상표·흰색 채우기 없음, 표의 모든 칸 네 변에 불투명 검정 선
    import re
    import zipfile
    styles = zipfile.ZipFile(res["output"]).read("xl/styles.xml").decode()
    # 호텔 PC 프로그램은 '테두리 적용' 표시가 없으면 선을 그리지 않는다 (빌드 16에서 확인됨) → 모든 셀 서식에 필수
    xfs = re.findall(r"<xf [^>]*>", re.search(r"<cellXfs.*?</cellXfs>", styles, re.S).group(0))
    assert xfs and all('applyBorder="1"' in x and 'applyFill="1"' in x and 'applyFont="1"' in x for x in xfs)
    fills = re.search(r"<fills.*?</fills>", styles, re.S).group(0)
    assert "FFFFFF\"" not in fills  # 흰색 채우기 없음 (노란 입력 칸만)
    last_row = max(r for r in range(1, ws.max_row + 1) if any(ws.cell(r, c).value is not None for c in range(1, 4)))
    right = {"income": 9, "card": 7, "credit": 6, "breakfast": 5}[kind]
    for r in range(2, last_row + 1):
        for c in range(1, right + 1):
            b = ws.cell(r, c).border
            merged = next((m for m in ws.merged_cells.ranges if (r, c) in m.cells), None)
            for s in ("left", "right", "top", "bottom"):
                if merged and {"left": c > merged.min_col, "right": c < merged.max_col,
                               "top": r > merged.min_row, "bottom": r < merged.max_row}[s]:
                    continue  # 병합 칸 안쪽 변은 보이지 않으므로 건너뜀
                sd = getattr(b, s)
                assert sd.style in ("thin", "medium") and sd.color.rgb == "FF000000", (r, c, s)
    assert ws["B3"].border.bottom.style and ws["B3"].border.bottom.color.rgb == "FF000000"
    assert ws["B3"].fill.fill_type in (None, "none")  # 흰색 채우기 없음
    if kind in ("income", "card", "credit"):  # 금액은 세 자리마다 콤마
        money = {"income": "H", "card": "G", "credit": "F"}[kind]
        nums = [c for c in ws[money][2:] if isinstance(c.value, (int, float)) or str(c.value).startswith("=")]
        assert nums and all("#,##0" in c.number_format for c in nums), [c.number_format for c in nums]
    if kind == "breakfast":
        firsts = [r[0] for r in v]
        assert "외부식사" not in firsts and any(str(x).startswith("조식 명단에") for x in firsts)
        total = next(r for r in v if r[0] == "합계")  # 외부식사 대신 합계 행 + 인원 합 수식
        n = len([r for r in v[2:] if r[0] and (str(r[0]).isdigit() or r[0] == "단체")])
        assert total[2] == f"=SUM(C3:C{2 + n})"
        assert ws["E3"].border.right.style == "medium"  # 병합된 Sign 칸의 오른쪽 열도 테두리 유지
        assert ws.auto_filter.ref.startswith("A2:E")


def test_output_folder_is_program_folder(cfg, tmp_path, monkeypatch):
    """결과는 원본 옆이 아니라 프로그램(exe) 폴더 안의 '마감결과'에 모인다 (한희 폴더)."""
    prog = tmp_path / "한희"
    monkeypatch.setattr(cv, "app_dir", lambda: str(prog))
    # 사용자 지시 2026-11-03: 기본 결과 폴더 = 프론트 공유폴더 '마감파일' (config output_dir), 빈칸이면 프로그램 폴더\마감결과
    assert cfg["output_dir"].startswith("\\\\") and cfg["output_dir"].endswith("마감파일")
    assert cv.default_out_dir(str(tmp_path / "다운로드" / "erp.xlsx"), {**cfg, "output_dir": ""}) == str(prog / "마감결과")
    assert cv.default_out_dir(None, {**cfg, "output_dir": "결과모음"}) == str(prog / "결과모음")
    assert cv.default_out_dir(None, {**cfg, "output_dir": str(tmp_path / "X")}) == str(tmp_path / "X")


def test_unwritable_program_folder_falls_back(cfg, tmp_path, monkeypatch):
    """공용폴더처럼 프로그램 폴더에 쓸 수 없으면 내 PC 폴더(문서\\마감결과 등)에 저장하고 알려 준다."""
    alt = tmp_path / "문서" / "마감결과"
    real = cv._can_write
    monkeypatch.setattr(cv, "_can_write", lambda folder: False if "공용" in str(folder) else real(folder))
    monkeypatch.setattr(cv, "fallback_dir", lambda: str(alt))
    src = _xlsx(tmp_path / "후불.xlsx", CREDIT)
    res = cv.convert_file("credit", src, str(tmp_path / "공용" / "한희" / "마감결과"), BDATE, cfg)
    assert os.path.dirname(res["output"]) == str(alt) and os.path.exists(res["output"])
    assert any("권한" in w for w in res["warnings"])


def test_error_log(tmp_path, monkeypatch):
    monkeypatch.setattr(cv, "app_dir", lambda: str(tmp_path))
    try:
        raise ValueError("시험 오류")
    except ValueError:
        path = cv.write_error_log("시험")
    with open(path, encoding="utf-8") as f:
        assert path and "ValueError" in f.read()


def test_chosen_save_folder_wins(cfg, tmp_path, monkeypatch):
    """바탕화면에서 실행해도 '저장 위치 변경'으로 고른 한희 폴더에 결과가 모인다 (설정은 내 PC에 기억)."""
    monkeypatch.setattr(cv, "app_dir", lambda: str(tmp_path / "바탕화면"))
    cfg = {**cfg, "output_dir": ""}
    assert cv.default_out_dir(None, cfg) == str(tmp_path / "바탕화면" / "마감결과")
    cv.save_user_setting("output_dir", str(tmp_path / "공용" / "한희" / "마감결과"))
    assert cv.load_user_settings()["output_dir"].endswith("마감결과")
    assert cv.default_out_dir(None, cfg) == str(tmp_path / "공용" / "한희" / "마감결과")


@pytest.mark.parametrize("raw,masked", [
    ("홍길동", "홍0동"), ("김철", "김0"), ("남궁민수", "남00수"), ("정*영", "정0영"),
    ("진양그룹-Noah Raymond", "진양그룹-Noah Raymond"), ("CHRISTOPH", "CHRISTOPH"),
    ("Zhu bao jun / Lin jia hao", "Zhu bao jun / Lin jia hao"), ("코원필오케스트라", "코원필오케스트라"), ("", ""),
    # 4글자는 두 글자 성일 때만 사람 이름 — 회사 이름은 그대로 (2026-10-27 '가상소재' → '가00재' 문제)
    ("가상소재", "가상소재"), ("한빛여행", "한빛여행"), ("삼성전자", "삼성전자"), ("황보영희", "황00희"),
    ("제갈공명", "제00명"), ("김영희철", "김영희철"), ("대한항공", "대한항공"), ("하나투어", "하나투어"),
])
def test_mask_korean_name(raw, masked):
    assert cv.mask_korean_name(raw) == masked


def test_names_masked_in_documents(cfg, tmp_path):
    rows = [CREDIT[0], CREDIT[1][:6] + ["홍길동"] + CREDIT[1][7:], CREDIT[2][:6] + ["Kim Minsu"] + CREDIT[2][7:]]
    src = _xlsx(tmp_path / "후불.xlsx", rows)
    _, v = _values(cv.convert_file("credit", src, str(tmp_path / "out"), BDATE, cfg)["output"])
    assert sorted(r[1] for r in v[2:4]) == ["Kim Minsu", "홍길동"]  # 대외후불·수입일보는 이름 그대로 (2026-10-26)
    bf = [BREAKFAST[0], [1, "가", "", "1인 조포", "홍길동", "0503", 1, 0], [2, "나", "", "1인 조포", "Kim Minsu", "0504", 1, 0]]
    _, v = _values(cv.convert_file("breakfast", _xlsx(tmp_path / "bf.xlsx", bf), str(tmp_path / "out"), BDATE, cfg)["output"])
    assert [r[1] for r in v[2:4]] == ["홍0동", "Kim Minsu"]  # 조식명단에만 가운데 0


def test_many_rows_fit_two_a4_pages(cfg, tmp_path, monkeypatch):
    """객실이 많아도 행 높이는 샘플 그대로 고정 (수입일보 2026-11-02, 모든 서류 2026-11-09)."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)  # 실제 호텔 양식 사용
    rows = [INCOME[0]] + [["ROOM", f"손님{i}", BDATE, "2026-10-23", "D/T", "회사", f"{300 + (i % 13) + 1 + (i // 13) * 100:04d}",
                           "", 0, 0, "", "", 1, 0, 0, 0, 0, 99000, 0] for i in range(65)]
    ws, _ = _values(cv.convert_file("income", _xlsx(tmp_path / "수입.xlsx", rows), str(tmp_path / "out"), BDATE, cfg)["output"])
    assert ws.row_dimensions[1].height == 72.75 and all(ws.row_dimensions[r].height == 45 for r in range(2, 68))
    assert ws["B3"].font.sz == 20 and ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 0
    head = CREDIT[0]
    many = [head] + [["가상호텔", "ROOM", 1, f"{300 + (i % 13) + 1 + (i // 13) * 100:04d}", "대외후불", BDATE, f"손님{i}",
                      BDATE, "2026-10-23", "가상여행", 10000, ""] for i in range(65)]
    ws2, _ = _values(cv.convert_file("credit", _xlsx(tmp_path / "후불.xlsx", many), str(tmp_path / "out"), BDATE, cfg)["output"])
    # 대외후불도 줄이지 않음 (사용자 지시 2026-11-09: 모든 결과물의 행 높이는 샘플 그대로) → 쪽 수만 늘어남
    assert ws2.page_setup.fitToHeight == 0 and all(ws2.row_dimensions[r].height == 45 for r in range(2, 69))


@pytest.mark.parametrize("remark,ok,pax", [
    ("1인 조포", True, 1), ("2인 조식 포함", True, 2), ("조식포함", True, None), ("조식 2인", True, 2),
    ("2인실 1인 조포", True, 1), ("조식추가 1명", True, 1), ("B/F 포함", True, None),
    ("조식 포함\n\n현장 결제\n\n2인 1실 조식 추가 비용 13,000원", True, None),  # 추가요금 안내의 '2인'은 인원 아님
    ("룸온니\n\n대외후불", False, None), ("가예약\n\n조식 포함\n\n현장 결제", True, None),
    ("룸온리", False, None), ("룸 온리", False, None), ("RO", False, None), ("Room Only", False, None),
    ("조식불포함", False, None), ("조식 미포함", False, None), ("조식X", False, None), ("조식 없음", False, None),
    ("노조식", False, None), ("", False, None), ("늦은 체크인", False, None),
])
def test_breakfast_remark_rules(cfg, remark, ok, pax):
    """실제 조식 47명인데 59명으로 집계된 문제(2026-10-26): '조식불포함' 같은 표현이 조식으로 잡히면 안 된다."""
    got_ok, got_pax, _ = cv._bf_people(remark, cfg["converters"]["breakfast"])
    assert (got_ok, got_pax) == (ok, pax)


def test_breakfast_same_room_counted_once(cfg, tmp_path):
    rows = [BREAKFAST[0],
            [1, "가", "", "2인 조식 포함", "홍길동", "0503", 2, 0],
            [2, "가", "", "2인 조식 포함", "홍길순", "0503", 2, 0],   # 같은 방 동숙자 줄
            [3, "나", "", "조식불포함", "김철수", "0504", 1, 0],
            [4, "다", "", "룸온리", "이영희", "0505", 1, 0]]
    src = _xlsx(tmp_path / "inhouse.xlsx", rows)
    res = cv.convert_file("breakfast", src, str(tmp_path / "out"), BDATE, cfg)
    _, v = _values(res["output"])
    rooms = [r[0] for r in v[2:] if r[0] and str(r[0]).isdigit()]
    assert rooms == ["0503"]
    assert any("1객실 2명" in w for w in res["warnings"]) and any("한 번만" in w for w in res["warnings"])


def test_income_sections_like_hotel_report(cfg, tmp_path):
    """수입일보 = 호텔 실제 일보 모양 (2026-10-28): 매출구분 묶음마다 계(앞 묶음까지 합산), 매출 0·소계 줄 제외,
    ROOM은 객실마다 한 줄 · 숙박수 = 이번 달 묵은 날 · 누계 = 매출×숙박수, 다른 묶음은 이름(구분) · 누계 = 매출."""
    def row(room, sales, kind="ROOM", arr="2026-10-26", dep="2026-10-30", guest="손님"):
        return [kind, guest, arr, dep, "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, sales, 0]
    tot = lambda label, amt: [label] + [""] * 16 + [amt, 0]
    rows = [INCOME[0], row("0303", 100000), row("0302", 0), row("0302", 99000, arr="2026-08-25"),
            row("0304", 0), tot("ROOM 소계", 199000),
            row("0302", 5000, "Extra-Charge"), tot("Extra-Charge 소계", 5000),
            row("1030", 13000, "조식", arr="2019-06-30", dep="2027-12-31", guest="외부"), tot("조식 소계", 13000),
            row("0303", 0, "카드"), tot("카드 소계", 0), tot("계", 217000)]
    res = cv.convert_file("income", _xlsx(tmp_path / "수입.xlsx", rows), str(tmp_path / "out"), "2026-10-28", cfg)
    assert not any("원본 합계" in w for w in res["warnings"])  # 소계를 두 번 세지 않음 → ERP 계와 같음
    _, v = _values(res["output"])
    body = [r[:9] for r in v[2:]]
    assert [r[0] for r in body] == ["0302", "0303", None, "0302", None, "1030", None]
    assert body[0][6] == 65 and body[1][6] == 3  # 거래내역이 없으면 도착일부터: 8/25 → 65, 10/26 → 3
    assert body[0][8] == "=H3*G3"
    assert body[2][6:9] == ["계", "=SUM(H3:H4)", "=SUM(I3:I4)"]
    # 11/01 표준: 이름 그대로, 거래처 칸에 매출구분
    assert body[3][1] == "손님" and body[3][2] == "Extra-Charge" and body[3][6] is None and body[3][8] == "=H6"
    assert body[4][6:9] == ["계", "=H5+SUM(H6:H6)", "=I5+SUM(I6:I6)"]
    assert body[5][1] == "외부" and body[5][2] == "조식" and body[6][7] == "=H7+SUM(H8:H8)"
    assert any("0인 줄" in w for w in res["warnings"])


@pytest.mark.parametrize("arr,dep,bd,n", [("2026-10-26", "2026-10-29", "2026-10-28", 3),
                                          ("2026-08-25", "2026-11-13", "2026-10-28", 65),
                                          ("2026-10-28", "2026-10-29", "2026-10-28", 1),
                                          ("", "2026-10-29", "2026-10-28", None)])
def test_nights_so_far(arr, dep, bd, n):
    assert cv._nights_so_far(arr, dep, dt.date.fromisoformat(bd)) == n


@pytest.mark.parametrize("arr,dep,n", [("2026-10-22", "2026-10-23", 1), ("2026-10-11", "2026-10-23", 12),
                                       ("2026-10-22", "2026-10-22", 0), ("", "2026-10-23", None), ("2026-10-23", "2026-10-22", None)])
def test_nights(arr, dep, n):
    assert cv._nights(arr, dep) == n


@pytest.mark.parametrize("kind", ["income", "card", "credit", "breakfast"])
def test_print_area_is_table_only(cfg, tmp_path, monkeypatch, kind):
    """인쇄 범위 = 표 안의 내용만 (제목 ~ 표 마지막 줄, 표 크기에 맞춰). 표 밖 메모·참고 열은 인쇄 안 함 (사용자 지시 2026-11-14)"""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    data = {"income": INCOME, "card": CARD, "credit": CREDIT, "breakfast": BREAKFAST}[kind]
    res = cv.convert_file(kind, _xlsx(tmp_path / f"{kind}.xlsx", data), str(tmp_path / "out"), BDATE, cfg)
    ws = load_workbook(res["output"]).active
    area = str(ws.print_area).split("!")[-1].replace("$", "")
    last_col = {"income": "I", "card": "G", "credit": "F", "breakfast": "E"}[kind]
    # 표의 마지막 줄 = 테두리가 있는 마지막 행
    last_row = max(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).border.left.style)
    assert area == f"A1:{last_col}{last_row}", area
    assert ws.print_title_rows  # 쪽마다 제목·머리글 반복


def test_names_count_western_comma():
    """영문 '성, 이름'은 한 사람 (사용자 보고 2026-11-08: 301·411·508이 1명인데 2명으로 잡힘)"""
    assert cv._names_count("Smith, Anna") is None
    assert cv._names_count("Lee, Ming Hua") is None
    assert cv._names_count("홍길동, 김철") == 2
    assert cv._names_count("홍길동/김철") == 2
    assert cv._names_count("Smith John/Kim Lee") == 2
    rec = {"guest": "Smith, Anna", "adults": 1, "children": 0}
    assert cv._pax_fallback(rec)[0] == 1


@pytest.mark.parametrize("raw,want", [
    ("주간 - 홍길동", "홍0동"), ("야간_김철", "김0"), ("(주간)홍길동", "홍0동"), ("가상회사 주간-홍길동", "홍0동"),
    ("세금계산서 발행 - 홍길동", "홍0동"), ("홍길동 세금계산서", "홍0동"), ("홍길동 외 2명", "홍0동"), ("홍길동(VIP)", "홍0동"),
    ("가상상사 홍길동", "홍0동"), ("가상협회 - 홍길동, 김철", "홍0동/김0"), ("1월2일 ABC (홍길동)", "홍0동"),
    ("가상그룹-Noah Kim", "Noah Kim"), ("가상상사 Mr. Anna Smith", "Anna Smith"), ("가상상사 - 504호 SMITH, ANNA", "SMITH, ANNA"),
    ("Smith, Anna", "Smith, Anna"), ("가상상사JOHN DOE", "JOHN DOE"),
    ("가상협회(경기도)", "가상협회(경기도)"), ("가상 코리아", "가상 코리아"), ("가상상사 - 504호", "가상상사"),
    ("가상상사-내국인", "가상상사"), ("가상상사 외국인 10/20까지", "가상상사"), ("ABC", "ABC"),
])
def test_breakfast_person_name_only(cfg, raw, want):
    """조식명단 이름 칸에는 사람 이름만, 한국 이름은 가운데 0 (사용자 지시 2026-11-08: 주간·야간·세금계산서 같은 말은 빼기)"""
    assert cv.breakfast_guest(raw, cfg, cfg["converters"]["breakfast"]) == want


def _bf_fill_ratio(ws):
    """조식명단 본문이 N쪽 공간을 얼마나 채우는지 (1.0 = 꽉 참)"""
    m = ws.page_margins
    total_w = sum(cv._col_points(ws.column_dimensions[c].width) for c in "ABCDE")
    scale = min(1, (595 - (m.left + m.right) * 72) / total_w)
    repeat = sum(ws.row_dimensions[r].height for r in (1, 2))
    per_page = (842 - (m.top + m.bottom) * 72) / scale - repeat
    body = sum(ws.row_dimensions[r].height or 15 for r in range(3, ws.max_row + 1))
    return body / (ws.page_setup.fitToHeight * per_page)


@pytest.mark.parametrize("n_rooms,pages", [(3, 1), (12, 1), (25, 2), (45, 2), (80, 2)])
def test_breakfast_fills_a4(cfg, tmp_path, monkeypatch, n_rooms, pages):
    """조식명단만: 1장 분량이면 1장, 넘치면 2장을 꽉 채운다 (최대 2장, 2026-10-27)."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    rooms = [f"0{f}{n:02d}" for f in range(3, 8) for n in range(1, 14)]
    rows = [BREAKFAST[0]] + [[i, "가", "", "1인 조포", f"손님{i}", rooms[i % 65], 1, 0] for i in range(n_rooms)]
    res = cv.convert_file("breakfast", _xlsx(tmp_path / "bf.xlsx", rows), str(tmp_path / "out"), BDATE, cfg)
    ws = load_workbook(res["output"]).active
    assert ws.page_setup.fitToHeight == pages
    ratio = _bf_fill_ratio(ws)
    if n_rooms <= 45:
        assert 0.9 <= ratio <= 1.0, ratio  # 꽉 참 (넘치지 않음)
    # 가로도 A4 너비에 맞춤: 넉넉한 width_px 계산으로도 너비 안 (2026-10-27 Sign 열 잘림 수정)
    usable_w = 595 - (ws.page_margins.left + ws.page_margins.right) * 72
    total_w = sum(cv._col_points(ws.column_dimensions[c].width, cfg["converters"]["breakfast"]["width_px"]) for c in "ABCDE")
    assert 0.95 * usable_w <= total_w <= usable_w, (total_w, usable_w)
    assert ws["B3"].font.sz < 18 and ws["B2"].font.sz < 18  # 열과 같은 비율로 글자도 줄임
    assert ws.page_setup.scale in (None, 100)


def test_other_documents_not_stretched(cfg, tmp_path, monkeypatch):
    """조식명단 외 서류는 늘리지 않는다 (짧으면 양식 높이 그대로)."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    res = cv.convert_file("credit", _xlsx(tmp_path / "c.xlsx", CREDIT), str(tmp_path / "out"), BDATE, cfg)
    ws = load_workbook(res["output"]).active
    assert ws.row_dimensions[3].height == 45  # 행 45 고정 (2026-11-14)


@pytest.mark.parametrize("n_rooms", [20, 30, 43, 55, 58, 65])  # 58 이상: 2026-11-10 실제 58객실에서 2쪽이 짧던 문제
def test_breakfast_two_pages_same_size(cfg, tmp_path, monkeypatch, n_rooms):
    """조식명단 2장: 두 장을 나란히 놓으므로 표 크기가 똑같고 맨 아래 줄이 딱 맞아야 한다 (2026-10-27, 2026-11-10 다시 확인).
    조식명단에만 적용 — 행 높이로 맞춘다 (다른 서류는 샘플 행 높이 고정)."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    rooms = [f"0{f}{n:02d}" for f in range(3, 8) for n in range(1, 14)]
    rows = [BREAKFAST[0]] + [[i, "가", "", "1인 조포", "손님", rooms[i], 1, 0] for i in range(n_rooms)]
    res = cv.convert_file("breakfast", _xlsx(tmp_path / "bf.xlsx", rows), str(tmp_path / "out"), BDATE, cfg)
    ws = load_workbook(res["output"]).active
    breaks = [b.id for b in ws.row_breaks.brk]
    assert len(breaks) == 1 and ws.sheet_properties.pageSetUpPr.fitToPage is False and ws.page_setup.scale
    cut, last = breaks[0], ws.max_row
    page1 = sum(ws.row_dimensions[r].height for r in range(3, cut + 1))
    page2 = sum(ws.row_dimensions[r].height for r in range(cut + 1, last + 1))
    assert abs(page1 - page2) < 0.5, (page1, page2)
    # 엑셀이 픽셀 단위로 반올림해도 넘치지 않게 칸 높이는 1.5pt 단위, 제목·머리글 + 본문 = 쪽 높이의 98.5% 이상 (2026-11-08)
    assert all(ws.row_dimensions[r].height % cv.ROW_STEP == 0 for r in range(3, last))
    usable = 842 - (ws.page_margins.top + ws.page_margins.bottom) * 72
    used = ws.row_dimensions[1].height + ws.row_dimensions[2].height + page1
    assert usable * 0.97 <= used <= usable, (used, usable)
    assert ws.cell(last, 1).value.startswith("조식 명단에")  # 안내 문구가 2쪽 맨 아래
    # 본문 글자 14pt 고정 (사용자 지시 2026-11-10: 글씨가 너무 작다), 인원이 많아도(65객실) 줄이지 않음
    assert all(ws.cell(r, 2).font.sz == 14 for r in range(3, last))


@pytest.mark.parametrize("kind", ["income", "card", "credit"])
def test_all_row_heights_locked_to_samples(cfg, tmp_path, monkeypatch, kind):
    """⚠ 사용자 지시 2026-11-09: 결과물의 행 높이는 저장소의 샘플 양식(templates/)과 똑같이, 버전이 바뀌어도 고정.
    조식명단만 예외 (2026-11-10: A4 1~2장 꽉 채우기는 조식명단에만 → 행 높이를 조정).
    줄이 아주 많아도(90줄) 표 안의 모든 행 높이가 양식의 제목·머리글·본문·합계·안내 행 높이 중 하나여야 한다."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    tpl = load_workbook(os.path.join(ROOT, cfg["converters"][kind]["template"])).active
    allowed = {tpl.row_dimensions[r].height for r in range(1, tpl.max_row + 1)}
    rooms = [f"{300 + (i % 13) + 1 + (i // 13) * 100:04d}" for i in range(90)]
    if kind == "income":
        rows = [INCOME[0]] + [["ROOM", f"손님{i}", BDATE, "2026-10-23", "D/T", "회사", rooms[i], "", 0, 0, "", "", 1,
                               0, 0, 0, 0, 99000, 0] for i in range(90)]
    elif kind == "credit":
        rows = [CREDIT[0]] + [["가상호텔", "ROOM", 1, rooms[i], "대외후불", BDATE, f"손님{i}", BDATE, "2026-10-23",
                               "가상여행", 10000, ""] for i in range(90)]
    elif kind == "card":
        rows = [CARD[0]] + [[BDATE, i, 0, f"A{i}", "카드승인", "1111-xxxx-xxxx-xxxx", 0, 0, 1000, 1000, "0", "성공",
                             "", "가상카드", "1", "", str(i), ""] for i in range(90)]
    else:
        rows = [BREAKFAST[0]] + [[i, "가", "", "1인 조포", "손님", rooms[i % 65], 1, 0] for i in range(90)]
    res = cv.convert_file(kind, _xlsx(tmp_path / f"{kind}.xlsx", rows), str(tmp_path / "out"), BDATE, cfg)
    ws = load_workbook(res["output"]).active
    data_h = tpl.row_dimensions[3].height
    heights = [ws.row_dimensions[r].height for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value is not None
               or r <= 2 or ws.row_dimensions[r].height]
    assert set(heights) <= allowed, (set(heights) - allowed)
    assert ws.row_dimensions[1].height == tpl.row_dimensions[1].height
    assert ws.row_dimensions[2].height == tpl.row_dimensions[2].height
    assert sum(1 for h in heights if h == data_h) >= 60
    assert ws["B3"].font.sz == tpl["B3"].font.sz and ws["A1"].font.sz == tpl["A1"].font.sz


# ---------------------------------------------------------------- 조식 인원수 (내일 아침, 2026-10-27)
INHOUSE = [
    ["순번", "비고", "고객명", "객실번호", "도착일", "출발일", "인원수[성인]", "인원수[소인]"],
    [1, "2인 조식 포함", "가상손님A", "0301", "2026-10-21", "2026-10-24", 2, 0],
    [2, "룸온리", "가상손님B", "0302", "2026-10-22", "2026-10-23", 1, 0],
    [3, "조포", "가상손님C", "0303", "2026-10-22", "2026-10-23", 2, 1],      # 인원 없음 → 성인+소인 3
    [4, "1인 조포", "가상손님D", "0304", "2026-10-20", "2026-10-22", 1, 0],  # 오늘 출발 → 내일 조식 없음
    [5, "1인 조포", "단체", "1030", "2026-10-22", "2026-10-23", 1, 0],      # 가상 객실 → 제외
]
RESERVE = [
    ["예약번호", "예약상태", "고객명", "객실번호", "도착일", "출발일", "객실수", "성인", "소인", "비고"],
    ["R1", "투숙", "가상손님C", "0303", "2026-10-22", "2026-10-23", 1, 2, 1, "조포"],  # 이미 체크인
    ["R2", "예약", "가상손님E", "0401", "2026-10-22", "2026-10-24", 1, 2, 0, "2인 조식 포함"],
    ["R3", "예약", "가상손님F", "", "2026-10-22", "2026-10-23", 1, 1, 0, "1인 조포"],  # 객실 미배정
    ["R4", "취소", "가상손님G", "", "2026-10-22", "2026-10-23", 1, 2, 0, "2인 조포"],
    ["R5", "예약", "가상손님H", "", "2026-10-23", "2026-10-24", 1, 2, 0, "2인 조포"],  # 내일 도착
    ["R6", "예약", "가상손님I", "", "2026-10-22", "2026-10-23", 1, 2, 0, "룸온리"],
    ["R7", "예약", "가상손님A", "0301", "2026-10-21", "2026-10-24", 1, 2, 0, "2인 조식 포함"],
]


def test_breakfast_count(cfg, tmp_path):
    """투숙 중 + 오늘 도착 예정(체크인 전)을 합쳐 내일 아침 조식 인원만 센다."""
    res = cv.breakfast_count(_xlsx(tmp_path / "ih.xlsx", INHOUSE), _xlsx(tmp_path / "rv.xlsx", RESERVE),
                             str(tmp_path / "out"), BDATE, cfg)
    assert res["bf_date"] == "2026-10-23"
    assert res["inhouse"] == 2 + 3          # 0301 2명 + 0303 3명 (0302 룸온리, 0304 오늘 출발, 1030 제외)
    assert res["arrivals"] == 2 + 1         # R2 2명 + R3 1명 (R1 체크인, R4 취소, R5 내일, R6 룸온리, R7 다른 날 도착)
    assert res["total"] == 8 and res["count"] == 4
    assert res["warnings"][0].startswith("10/23 아침 조식 8명")
    ws, v = _values(res["output"])
    assert ws["C2"].value == 8
    kinds = [r[0] for r in v[6:]]
    assert kinds.count("투숙 중") == 2 and kinds.count("도착 예정") == 2
    assert "미배정" in [r[1] for r in v[6:]]


def test_breakfast_count_no_status_column(cfg, tmp_path):
    """예약상태 열이 없어도 같은 객실·같은 이름이면 이미 체크인한 손님으로 보고 한 번만 센다."""
    rv = [[c for i, c in enumerate(r) if i != 1] for r in RESERVE]
    res = cv.breakfast_count(_xlsx(tmp_path / "ih.xlsx", INHOUSE), _xlsx(tmp_path / "rv.xlsx", rv),
                             str(tmp_path / "out"), BDATE, cfg)
    # 상태가 없으니 R4(취소)도 들어감 → 2+1+2
    assert res["inhouse"] == 5 and res["arrivals"] == 5
    assert any("예약상태" in w for w in res["warnings"])


def test_breakfast_count_ignores_zero_fee_column(cfg, tmp_path):
    """실제 객실 예약 리스트(2026-10-28)의 '조식요금[총액]' 열(모두 0)을 조식 여부로 읽어 0명이 되던 문제 → 비고로 판단."""
    rv = [["Acct#", "객실#", "도착일자", "출발일자", "Adult", "Child", "객실", "투숙객명", "상태", "비고", "조식요금[총액]"],
          ["A1", "", "2026-10-22", "2026-10-24", 1, 0, 1, "가상손님E", "확정", "1인조포\n\n현장결제예정", 0],
          ["A2", "", "2026-10-22", "2026-10-23", 1, 0, 1, "가상단체", "확정", "룸온니", 0]]
    res = cv.breakfast_count(_xlsx(tmp_path / "ih.xlsx", INHOUSE), _xlsx(tmp_path / "rv.xlsx", rv),
                             str(tmp_path / "out"), BDATE, cfg)
    assert res["arrivals"] == 1


def test_card_manual_rows_for_other_terminal(cfg, tmp_path):
    """카드: ERP와 연동 안 되는 한벽루 단말기 승인 건을 적는 노란 빈 줄 4개, 계에 포함. 승인 실패는 제외 (2026-10-28)."""
    res = cv.convert_file("card", _xlsx(tmp_path / "카드.xlsx", CARD), str(tmp_path / "out"), BDATE, cfg)
    ws, v = _values(res["output"])
    data = v[2:]
    assert [r[1] for r in data[:1]] == ["1111-XXXX-XXXX-XXXX"] and not any(r[5] == "실패" for r in data)
    manual = [i for i, r in enumerate(data) if r[7] == "한벽루 단말기 (직접 입력)"]
    # 빈 줄: 값은 없고 자동 채우기 수식만 (카드번호를 적으면 채워짐)
    assert len(manual) == 4 and all(not v or str(v).startswith("=") for i in manual for v in data[i][:7])
    assert ws.cell(3 + manual[0], 7).fill.fgColor.rgb.endswith("FFF2B3")
    cash_row, total_row = 3 + manual[-1] + 1, 3 + manual[-1] + 2
    assert v[cash_row - 1][5] == "현금영수증"
    assert v[total_row - 1][6] == f"=SUM(G3:G{cash_row - 1})+G{cash_row}"  # 빈 줄까지 계에 포함


def test_card_room_fill_from_reservation_list(cfg, tmp_path):
    """카드 객실 자동 채우기: 객실 예약 리스트(CHECK IN)의 Acct# → 객실# (2026-10-28).
    한 Acct#에 객실이 여러 개면 승인금액 = 일일요금×일수인 객실, 그래도 모르면 후보를 모두 적고 노란 칸."""
    head = CARD[0]
    def card(acct, amt, no):
        return [BDATE, no, 0, acct, "카드승인", "1111-xxxx-xxxx-xxxx", 0, 0, amt, amt, "0000000000", "성공",
                "", "가상카드", "1", "", str(no), ""]
    cards = [head, card("A1", 198000, 1), card("A2", 210000, 2), card("A2", 250000, 3), card("A3", 440000, 4),
             card("A9", 130000, 5)]
    rv = [["NS", "Acct#", "객실#", "도착일자", "일수", "출발일자", "투숙객명", "일일요금", "상태"],
          [0, "A1", "0307", "2026-10-26", 2, "2026-10-28", "가상A", 99000, "CHECK IN"],
          [0, "A2", "0501", "2026-10-28", 2, "2026-10-30", "가상B", 105000, "CHECK IN"],
          [0, "A2", "0708", "2026-10-28", 2, "2026-10-30", "가상B", 125000, "CHECK IN"],
          [0, "A3", "0301", "2026-10-28", 2, "2026-10-30", "가상C", 110000, "CHECK IN"],
          [0, "A3", "0310", "2026-10-28", 2, "2026-10-30", "가상C", 110000, "CHECK IN"]]
    res = cv.convert_file("card", _xlsx(tmp_path / "c.xlsx", cards), str(tmp_path / "out"), BDATE, cfg,
                          room_source=_xlsx(tmp_path / "rv.xlsx", rv))
    ws, v = _values(res["output"])
    rows = [(r[0], r[6]) for r in v[2:7]]
    assert rows == [("301/310", 440000), ("307", 198000), ("501", 210000), ("708", 250000), (None, 130000)]
    assert ws["A3"].fill.fgColor.rgb.endswith("FFF2B3") and not ws["A4"].fill.fgColor.rgb.endswith("FFF2B3")
    assert any("A9" in w for w in res["warnings"]) and any("301/310" in w for w in res["warnings"])


def test_breakfast_group_total_remark_not_per_room(cfg, tmp_path):
    """단체 비고 '조식 포함 (35명)'은 단체 전체 인원 → 객실마다 35명으로 세지 않고 투숙객명 수로 센다 (2026-10-29: 632명 문제)."""
    rv = [["Acct#", "객실#", "도착일자", "출발일자", "Adult", "Child", "투숙객명", "상태", "비고"]]
    for i in range(3):
        rv.append(["G1", f"040{i + 1}", "2026-10-22", "2026-10-23", 1, 0, "가상갑/가상을", "확정", "조식 포함 (5명)\n현장 결제"])
    rv.append(["G1", "0404", "2026-10-22", "2026-10-23", 1, 0, "가상병", "확정", "조식 포함 (5명)\n현장 결제"])
    res = cv.breakfast_count(_xlsx(tmp_path / "ih.xlsx", INHOUSE), _xlsx(tmp_path / "rv.xlsx", rv),
                             str(tmp_path / "out"), BDATE, cfg)
    assert res["arrivals"] == 7  # 2+2+2+1 (비고의 5명은 단체 전체 — 여기선 이름 수 7과 다름 → 경고)
    assert any("단체 비고" in w and "다름" in w for w in res["warnings"])
    ok, n, why = cv._bf_people("조식 포함 (35명)", cfg["converters"]["breakfast"])
    assert ok and n is None and "단체 35명" in why
    assert cv._bf_people("2인 조식 포함", cfg["converters"]["breakfast"])[1] == 2


def test_mask_multiple_names():
    assert cv.mask_korean_name("홍길동/김철") == "홍0동/김0"
    assert cv.mask_korean_name("Zhu bao jun / Lin jia hao") == "Zhu bao jun / Lin jia hao"


def test_breakfast_count_makes_hotel_form_list(cfg, tmp_path, monkeypatch):
    """5번 조식 인원수: 투숙 중 + 도착 예정을 합친 호텔 양식 조식명단도 만든다 (2026-10-29). 미배정 객실은 맨 아래."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    res = cv.breakfast_count(_xlsx(tmp_path / "ih.xlsx", INHOUSE), _xlsx(tmp_path / "rv.xlsx", RESERVE),
                             str(tmp_path / "out"), BDATE, cfg)
    assert os.path.basename(res["list"]) == "조식명단(예약포함) 2026-10-23.xlsx" and res["sanity_ok"]
    ws, v = _values(res["list"])
    assert v[0][0] == "조 식 명 단(10/23)" and ws["B3"].font.name == "맑은 고딕"
    body = [r for r in v[2:] if r[0] and (str(r[0]).isdigit() or r[0] == "미배정")]
    assert [r[0] for r in body] == ["0301", "0303", "0401", "미배정"]
    total = next(r for r in v if r[0] == "합계")
    assert total[2].startswith("=SUM(")


def test_pax_sanity_warns_on_big_room(cfg):
    """안전장치: 한 객실 인원이 최대 인원(4)을 넘으면 맨 위에 '확인 필요' 경고 (632명 사고 재발 방지)."""
    w = ["요약"]
    assert not cv._pax_sanity([{"room": "0302", "pax": 35}, {"room": "0303", "pax": 2}], cfg["converters"]["breakfast"], w)
    assert w[0].startswith("⚠ 확인 필요") and "0302(35명)" in w[0]
    assert cv._pax_sanity([{"room": "0303", "pax": 4}], cfg["converters"]["breakfast"], [])


def test_find_daily_files(cfg, tmp_path):
    """오늘 마감 한 번에: ERP원본 폴더의 '약칭+MMDD' 파일 (수입1022, 카드1022 …), 날짜가 다른 파일은 무시 (2026-10-29)."""
    d = tmp_path / "ERP원본"
    d.mkdir()
    _xlsx(d / "수입1022.xlsx", INCOME)
    _xlsx(d / "수입1021.xlsx", INCOME)
    _xlsx(d / "카드1022.xlsx", CARD)
    _xlsx(d / "인하1022.xlsx", INHOUSE)
    _xlsx(d / "객실 1022.xlsx", RESERVE)
    (d / "~$수입1022.xlsx").write_bytes(b"")  # 엑셀 임시 파일은 무시
    jobs, notes, found = cv.daily_jobs(str(d), BDATE, cfg)
    assert {k: os.path.basename(v) for k, v in found.items()} == {
        "income": "수입1022.xlsx", "card": "카드1022.xlsx", "inhouse": "인하1022.xlsx", "rooms": "객실 1022.xlsx"}
    assert [(k, os.path.basename(p)) for k, p, e in jobs] == [
        ("income", "수입1022.xlsx"), ("card", "카드1022.xlsx"), ("bf_count", "인하1022.xlsx")]
    # 파일끼리 연결: 카드 ← 객실조회(Acct#→객실) + 수입일보 결제 금액, 조식 ← 객실조회
    card_extra = jobs[1][2]
    assert os.path.basename(card_extra["room_source"]) == "객실 1022.xlsx"
    assert os.path.basename(card_extra["income_source"]) == "수입1022.xlsx"
    assert os.path.basename(jobs[2][2]) == "객실 1022.xlsx"
    assert any("대외1022" in n for n in notes)


def test_breakfast_count_late_checkin_counted(cfg, tmp_path):
    """IN HOUSE LIST를 받은 뒤 체크인한 손님(객실조회에는 CHECK IN, IN HOUSE에는 없음)은 투숙 중으로 센다 (2026-10-29)."""
    rv = [["Acct#", "객실#", "도착일자", "출발일자", "Adult", "Child", "투숙객명", "상태", "비고"],
          ["A1", "0501", "2026-10-22", "2026-10-24", 1, 0, "가상갑", "CHECK IN", "1인 조포"],
          ["A2", "0301", "2026-10-21", "2026-10-24", 2, 0, "가상손님A", "CHECK IN", "2인 조식 포함"]]  # IN HOUSE에 있음
    res = cv.breakfast_count(_xlsx(tmp_path / "ih.xlsx", INHOUSE), _xlsx(tmp_path / "rv.xlsx", rv),
                             str(tmp_path / "out"), BDATE, cfg)
    assert res["inhouse"] == 5 + 1 and res["arrivals"] == 0
    assert any("뒤 체크인한 1객실" in w and "0501" in w for w in res["warnings"])


FOLIO_HEAD = ["", "영업일자", "Bill#", "Room#", "구분#", "항목", "매출", "입금", "적요"]


def _folio(path, room, days, rate, settle_until=None):
    """가상 객실별 거래내역: days = [날짜…], settle_until까지는 매일 같은 금액을 빼서(빌이체·정산) 잔액 0"""
    rows = [FOLIO_HEAD]
    for d in days:
        rows.append(["", d, 1, room, "객실", "ROOM", rate, 0, ""])
        if settle_until and d <= settle_until:
            rows.append(["", d, 1, room, "객실", "ROOM", -rate, 0, ""])
    rows.append(["", "", "", "", "", len(days), rate * len(days), 0, ""])
    return _xlsx(path, rows)


def test_folio_balance_running_total(cfg, tmp_path):
    """누계 = 현재 잔액 (사용자 지시 2026-11-01): 어제까지 잔액 + 오늘 매출, 정산해서 0이 되면 다시 센다.
    실제 10/28 일보로 검산한 규칙 — 장기(정산 뒤 10/1부터) 28박, 매일 빌이체 객실은 1박."""
    days = [f"2026-09-{d:02d}" for d in range(25, 31)] + [f"2026-10-{d:02d}" for d in range(1, 29)]
    room, e = cv.read_folio(_folio(tmp_path / "a.xlsx", "0602", days, 99000, settle_until="2026-09-30"))
    assert room == "0602" and cv.folio_balance(e, dt.date(2026, 10, 28)) == (27 * 99000, 28)
    room, e = cv.read_folio(_folio(tmp_path / "b.xlsx", "0604", ["2026-10-27", "2026-10-28"], 90000, "2026-10-28"))
    assert cv.folio_balance(e, dt.date(2026, 10, 28)) == (0, 1)
    assert cv.read_folio(_xlsx(tmp_path / "c.xlsx", INCOME)) is None  # 거래내역이 아닌 파일

    def row(room, sales, arr):
        return ["ROOM", "손님", arr, "2026-11-05", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, sales, 0]
    inc = [INCOME[0], row("0602", 99000, "2026-09-25"), row("0604", 90000, "2026-10-27"), row("0303", 100000, "2026-10-26"),
           row("0612", 99000, "2026-09-01")]
    res = cv.convert_file("income", _xlsx(tmp_path / "수입.xlsx", inc), str(tmp_path / "out"), "2026-10-28", cfg,
                          folios=[str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")])
    _, v = _values(res["output"])
    got = {r[0]: (r[6], r[8]) for r in v[2:6]}
    assert got["0602"] == (28, "=H4*G4") and got["0604"] == (1, "=H5*G5") and got["0303"] == (3, "=H3*G3")
    assert any("장기 투숙" in w and "0612" in w for w in res["warnings"])  # 거래내역 없는 장기 투숙은 경고


def test_daily_jobs_finds_folios(cfg, tmp_path):
    d = tmp_path / "ERP원본"
    d.mkdir()
    _xlsx(d / "수입1022.xlsx", INCOME)
    _folio(d / "406_가상손님.xlsx", "0406", ["2026-10-20", "2026-10-21"], 110000)
    jobs, notes, _ = cv.daily_jobs(str(d), BDATE, cfg)
    assert jobs[0][0] == "income" and [os.path.basename(p) for p in jobs[0][2]["folios"]] == ["406_가상손님.xlsx"]


def test_card_manual_rows_auto_fill_learned(cfg, tmp_path):
    """한벽루 줄 자동 채우기 (2026-11-01): 지난 결과 파일에 근무자가 적은 한벽루 줄과 ERP 승인 건에서
    카드번호 앞 4자리 → 매입사, 사업자번호|매입사 → 가맹점번호, 한벽루 사업자번호를 익혀 수식으로 채운다 (가상 번호)."""
    out = tmp_path / "out"
    first = cv.convert_file("card", _xlsx(tmp_path / "c1.xlsx", CARD), str(out), "2026-10-21", cfg)
    wb = load_workbook(first["output"])
    ws = wb.active
    r = next(c.row for c in ws["H"] if c.value == "한벽루 단말기 (직접 입력)")
    for col, v in zip("BCDEFG", ["9999-XXXX-XXXX-XXXX", "9000000000", "가상한벽카드", "777", "1", 5000]):
        ws[f"{col}{r}"] = v  # 근무자가 한벽루 줄을 직접 적어 저장
    wb.save(first["output"])
    res = cv.convert_file("card", _xlsx(tmp_path / "c2.xlsx", CARD), str(out), BDATE, cfg)
    wb2 = load_workbook(res["output"])
    ws2 = wb2.active
    r2 = next(c.row for c in ws2["H"] if c.value == "한벽루 단말기 (직접 입력)")
    assert ws2[f"C{r2}"].value == f'=IF(B{r2}="","","9000000000")'  # 한벽루 사업자번호 기본
    assert "VLOOKUP(LEFT(B" in ws2[f"D{r2}"].value and "카드목록" in ws2[f"E{r2}"].value
    look = wb2["카드목록"]
    assert look.sheet_state == "hidden"
    table = {look.cell(i, 1).value: look.cell(i, 2).value for i in range(2, look.max_row + 1) if look.cell(i, 1).value}
    assert table == {"1111": "가상카드", "9999": "가상한벽카드"}
    merch = {look.cell(i, 4).value: look.cell(i, 5).value for i in range(2, look.max_row + 1) if look.cell(i, 4).value}
    assert merch["9000000000|가상한벽카드"] == "777" and merch["0000000000|가상카드"] == "123"
    dvs = [dv for dv in ws2.data_validations.dataValidation if f"C{r2}" in str(dv.sqref)]
    assert dvs and dvs[0].formula1 == '"9000000000,0000000000"'


def test_folio_partial_payment(cfg, tmp_path):
    """중간 정산·부분 입금: 잔액이 매출의 정수배면 숙박수 = 남은 박 수, 아니면 누계 = 잔액 그대로(수식) + 확인 경고."""
    rows = [FOLIO_HEAD] + [["", f"2026-10-{d:02d}", 1, "0612", "객실", "ROOM", 99000, 0, ""] for d in range(1, 28)]
    rows.append(["", "2026-10-15", 1, "0612", "객실", "CASH", 0, 99000 * 10, ""])  # 10박만 입금
    _xlsx(tmp_path / "a.xlsx", rows)
    rows2 = [FOLIO_HEAD] + [["", f"2026-10-{d:02d}", 1, "0613", "객실", "ROOM", 99000, 0, ""] for d in range(20, 28)]
    rows2.append(["", "2026-10-25", 1, "0613", "객실", "CASH", 0, 50000, ""])  # 일부 금액만 입금
    _xlsx(tmp_path / "b.xlsx", rows2)
    def row(room):
        return ["ROOM", "손님", "2026-10-01", "2026-11-05", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, 99000, 0]
    res = cv.convert_file("income", _xlsx(tmp_path / "수입.xlsx", [INCOME[0], row("0612"), row("0613")]), str(tmp_path / "out"),
                          "2026-10-28", cfg, folios=[str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")])
    _, v = _values(res["output"])
    assert v[2][0] == "0612" and v[2][6] == 18 and v[2][8] == "=H3*G3"  # 27박 - 10박 입금 = 17 + 오늘 1
    assert v[3][0] == "0613" and v[3][8] == f"={99000 * 8 - 50000}+H4"
    assert any("나누어떨어지지" in w and "0613" in w for w in res["warnings"])


def test_folio_partner_room(cfg, tmp_path):
    """같은 회사 동료 객실(612)의 파일에 대표 객실(602) 거래내역이 들어 있으면, 대표 객실의 정산 시점부터 센다 (2026-11-01)."""
    days = [f"2026-09-{d:02d}" for d in range(20, 31)] + [f"2026-10-{d:02d}" for d in range(1, 28)]
    a = _folio(tmp_path / "602_가상A.xlsx", "0602", days, 99000, settle_until="2026-09-30")
    b = _folio(tmp_path / "612_가상B.xlsx", "0602", days, 99000, settle_until="2026-09-30")
    def row(room, arr):
        return ["ROOM", "손님", arr, "2026-11-20", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, 99000, 0]
    res = cv.convert_file("income", _xlsx(tmp_path / "수입.xlsx", [INCOME[0], row("0602", "2026-09-20"), row("0612", "2026-09-22")]),
                          str(tmp_path / "out"), "2026-10-28", cfg, folios=[a, b])
    _, v = _values(res["output"])
    assert (v[2][0], v[2][6]) == ("0602", 28) and (v[3][0], v[3][6]) == ("0612", 28)
    assert any("0612(동료 0602호 정산 기준 28박)" in w for w in res["warnings"])
    # 대표 객실이 매일 빌이체(그날 잔액 0)면 동료 객실은 도착일부터 (실제 10/28: 604는 1박, 613은 2박)
    c = _folio(tmp_path / "613_가상C.xlsx", "0604", ["2026-10-27", "2026-10-28"], 90000, settle_until="2026-10-28")
    res2 = cv.convert_file("income", _xlsx(tmp_path / "수입2.xlsx", [INCOME[0], row("0613", "2026-10-27")]),
                           str(tmp_path / "out2"), "2026-10-28", cfg, folios=[c])
    assert _values(res2["output"])[1][2][6] == 2


def test_income_carries_previous_report(cfg, tmp_path):
    """어제 일보 이어받기 (2026-11-01): 누계 = 어제 누계 + 오늘 매출, 숙박수 = 어제 + 1. 도착일이 다르면(새 손님) 이어받지 않음.
    ① 결과 폴더의 프로그램 일보(수식만 있고 계산값 없음) ② ERP원본 폴더의 수작업 '일보MMDD'(값)가 우선."""
    def row(room, sales, arr):
        return ["ROOM", "손님", arr, "2026-11-20", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, sales, 0]
    out = tmp_path / "out"
    day1 = [INCOME[0], row("0301", 100000, "2026-10-01"), row("0302", 90000, "2026-10-20")]
    cv.convert_file("income", _xlsx(tmp_path / "d1.xlsx", day1), str(out), "2026-10-21", cfg)
    day2 = [INCOME[0], row("0301", 100000, "2026-10-01"), row("0302", 90000, "2026-10-22"), row("0303", 80000, "2026-10-22")]
    res = cv.convert_file("income", _xlsx(tmp_path / "d2.xlsx", day2), str(out), BDATE, cfg)
    _, v = _values(res["output"])
    got = {r[0]: (r[6], r[8]) for r in v[2:5]}
    assert got["0301"] == (22, "=H3*G3")  # 어제(21박) + 1 — 도착일부터 셌어도 22지만 어제 값을 따름
    assert got["0302"][0] == 1  # 도착일이 바뀜 = 새 손님 → 이어받지 않음
    assert any("이어받은 객실 1개" in w for w in res["warnings"])
    # 수작업 일보(값) — 중간 정산으로 0301은 5박 500,000, 근무자가 적은 값이 우선
    erp = tmp_path / "ERP원본"
    erp.mkdir()
    monkey = {"daily": {"folder": str(erp), "names": cfg["daily"]["names"]}}
    manual = [["수 입 일 보 (10/21)"], ["객실", "투숙객명", "거래처", "도착일", "출발일", "선/후", "숙박수", "매출", "누계"],
              ["301", "손님", "회사", "2026-10-01", "2026-11-20", "후", 5, 100000, 500000],
              [None, None, None, None, None, None, "계", 100000, 500000]]
    _xlsx(erp / "일보1021.xlsx", manual)
    res2 = cv.convert_file("income", _xlsx(tmp_path / "d3.xlsx", day2), str(out), BDATE, dict(cfg, **monkey))
    _, v2 = _values(res2["output"])
    assert (v2[2][0], v2[2][6], v2[2][8]) == ("0301", 6, "=H3*G3")
    assert any("일보1021" in w for w in res2["warnings"])


def test_income_nights_never_exceed_arrival(cfg, tmp_path):
    """사용자 보고 2026-12-24: 0702(12/09 도착)·0710(12/13 도착)이 18박·14박으로 나옴(맞는 값 16·12).
    어제 일보의 숙박수가 이미 2박 많았던 것을 +1로 이어받음 → 숙박수는 도착일부터 묵은 날을 넘을 수 없다."""
    def row(room, arr):
        return ["ROOM", "가상손님", arr, "2026-12-25", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, 90000, 0]
    erp = tmp_path / "ERP원본"
    erp.mkdir()
    manual = [["수 입 일 보 (12/23)"], ["객실", "투숙객명", "거래처", "도착일", "출발일", "선/후", "숙박수", "매출", "누계"],
              ["0702", "가상손님", "회사", "2026-12-09", "2026-12-25", "후", 17, 90000, 90000 * 17],
              ["0705", "가상손님", "회사", "2026-12-02", "2026-12-27", "후", 22, 90000, 90000 * 22],
              ["0710", "가상손님", "회사", "2026-12-13", "2026-12-25", "후", 13, 90000, 90000 * 13],
              [None, None, None, None, None, None, "계", 270000, 0]]
    _xlsx(erp / "일보1223.xlsx", manual)
    day = [INCOME[0], row("0702", "2026-12-09"), row("0705", "2026-12-02"), row("0710", "2026-12-13")]
    res = cv.convert_file("income", _xlsx(tmp_path / "d.xlsx", day), str(tmp_path / "out"), "2026-12-24",
                          dict(cfg, daily={"folder": str(erp), "names": cfg["daily"]["names"]}))
    _, v = _values(res["output"])
    got = {r[0]: (r[6], r[8]) for r in v[2:5]}
    assert got["0702"] == (16, "=H3*G3") and got["0710"] == (12, "=H5*G5")  # 누계도 매출×고친 숙박수
    assert got["0705"][0] == 23  # 맞는 객실은 그대로 이어받음
    assert any(w.startswith("⚠ 숙박수가") and "0702" in w and "0710" in w and "0705" not in w for w in res["warnings"])


def test_income_same_room_lines_kept_separate(cfg, tmp_path):
    """같은 객실 ROOM 줄이 둘이면 합치지 않고 ERP 그대로 두 줄 (사용자 지시 2026-11-08: payment가 2개면 계정이 따로일 수 있음).
    어제 일보도 두 줄이면 줄마다(매출이 같은 줄) 이어받는다."""
    def row(room, guest, sales, arr="2026-10-20"):
        return ["ROOM", guest, arr, "2026-11-20", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, sales, 0]
    out = tmp_path / "out"
    day1 = [INCOME[0], row("0301", "가상손님A", 100000), row("0301", "가상손님B", 50000)]
    cv.convert_file("income", _xlsx(tmp_path / "d1.xlsx", day1), str(out), "2026-10-21", cfg)
    day2 = [INCOME[0], row("0301", "가상손님B", 50000), row("0301", "가상손님A", 100000)]
    res = cv.convert_file("income", _xlsx(tmp_path / "d2.xlsx", day2), str(out), BDATE, cfg)
    _, v = _values(res["output"])
    lines = [(r[0], r[1], r[6], r[7]) for r in v[2:4]]
    assert sorted(lines) == [("0301", "가상손님A", 3, 100000), ("0301", "가상손님B", 3, 50000)]
    assert any("합치지 않고" in w for w in res["warnings"])


def test_income_prepost_prefill(cfg, tmp_path):
    """선/후 미리 채우기 (2026-11-02): 오늘 결제 줄(카드→카.선, CASH→현.선, 대외후불→온라인결제), 계속 묵는 손님은 어제 값.
    서식은 11/01 수작업 일보 표준(제목 57 · 줄 39, 2026-11-10)."""
    def row(kind, room, sales, pay=0, arr="2026-10-22"):
        return [kind, "손님", arr, "2026-10-25", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, sales, pay]
    rows = [INCOME[0], row("ROOM", "0301", 100000), row("ROOM", "0302", 90000), row("ROOM", "0303", 90000),
            row("ROOM", "0304", 90000), row("카드", "0301", 0, 100000), row("대외후불", "0302", 0, 90000)]
    res = cv.convert_file("income", _xlsx(tmp_path / "수입.xlsx", rows), str(tmp_path / "out"), BDATE, cfg)
    ws, v = _values(res["output"])
    assert [r[5] for r in v[2:6]] == ["카.선", "온라인결제", "후", "후"]  # 빈칸은 '후' (사용자 지시 2026-11-08)
    assert ws["F5"].fill.fill_type in (None, "none")  # 수입일보는 노란 칸 없음 (2026-11-03)


def test_card_room_from_income_payment(cfg, tmp_path):
    """카드 객실 채우기 2단계 (2026-11-02): 객실조회로 못 정한 건은 수입일보 ERP의 '카드' 결제 줄(객실·금액)로 찾는다."""
    def card(acct, amt, no):
        return [BDATE, no, 0, acct, "카드승인", "1111-xxxx-xxxx-xxxx", 0, 0, amt, amt, "0000000000", "성공",
                "", "가상카드", "1", "", str(no), ""]
    cards = [CARD[0], card("A9", 130000, 1), card("A3", 440000, 2), card("A3", 440000, 3)]
    def pay(room, amt):
        return ["카드", "손님", BDATE, "2026-10-23", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, 0, amt]
    inc = [INCOME[0], pay("0302", 130000), pay("0301", 440000), pay("0310", 440000),
           ["ROOM", "손님", BDATE, "2026-10-23", "D/T", "회사", "0301", "", 0, 0, "", "", 1, 0, 0, 0, 0, 440000, 0]]
    res = cv.convert_file("card", _xlsx(tmp_path / "c.xlsx", cards), str(tmp_path / "out"), BDATE, cfg,
                          income_source=_xlsx(tmp_path / "inc.xlsx", inc))
    _, v = _values(res["output"])
    assert sorted(r[0] for r in v[2:5]) == ["301", "302", "310"]


def test_all_reports_sorted_by_room(cfg, tmp_path):
    """모든 보고서는 객실 순 (사용자 확인 2026-11-02): 수입일보·대외후불·조식명단, 카드도 객실을 아는 건은 객실 순."""
    def inc(room):
        return ["ROOM", "손님", BDATE, "2026-10-23", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, 90000, 0]
    _, v = _values(cv.convert_file("income", _xlsx(tmp_path / "i.xlsx", [INCOME[0], inc("0713"), inc("0301"), inc("0502")]),
                                   str(tmp_path / "o"), BDATE, cfg)["output"])
    assert [r[0] for r in v[2:5]] == ["0301", "0502", "0713"]
    def card(acct, amt, no):
        return [BDATE, no, 0, acct, "카드승인", "1111-xxxx-xxxx-xxxx", 0, 0, amt, amt, "0000000000", "성공",
                "", "가상카드", "1", "", str(no), ""]
    def pay(room, amt):
        return ["카드", "손님", BDATE, "2026-10-23", "D/T", "회사", room, "", 0, 0, "", "", 1, 0, 0, 0, 0, 0, amt]
    cards = [CARD[0], card("A1", 30000, 1), card("A2", 10000, 2), card("A3", 20000, 3)]
    payments = [INCOME[0], pay("0713", 10000), pay("0301", 20000)]
    _, v = _values(cv.convert_file("card", _xlsx(tmp_path / "c.xlsx", cards), str(tmp_path / "o"), BDATE, cfg,
                                   income_source=_xlsx(tmp_path / "p.xlsx", payments))["output"])
    assert [r[0] for r in v[2:5]] == ["301", "713", None]  # 객실 순, 못 찾은 건은 맨 아래


def test_sample_1101_sizes(cfg, tmp_path, monkeypatch):
    """수입일보·카드는 11/01 샘플과 열 너비·행 높이·글자 크기·여백이 똑같아야 한다 (사용자 지시 2026-11-02)."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    inc = load_workbook(cv.convert_file("income", _xlsx(tmp_path / "i.xlsx", INCOME), str(tmp_path / "o"), BDATE, cfg)["output"]).active
    assert [inc.column_dimensions[c].width for c in "ABCDEFGHI"] == [13.83, 47.66, 31.83, 24.83, 24.83, 20.5, 13.83, 24.83, 24.83]
    assert inc.row_dimensions[1].height == 72.75 and inc.row_dimensions[3].height == 45  # 2026-11-14
    assert (round(inc.page_margins.left, 3), round(inc.page_margins.top, 3)) == (0.748, 0.394)
    card = load_workbook(cv.convert_file("card", _xlsx(tmp_path / "c.xlsx", CARD), str(tmp_path / "o"), BDATE, cfg)["output"]).active
    assert [card.cell(2, c).value for c in range(1, 8)] == ["객실", "카드번호", "사업자번호", "매입사", "가맹점번호", "승인번호", "승인금액"]
    assert [card.column_dimensions[c].width for c in "ABCDEFG"] == [33.16, 47.16, 28.16, 18.66, 27.16, 23.5, 28.16]
    assert card.row_dimensions[1].height == 39.95 and card.row_dimensions[3].height == 45  # 2026-11-14
    assert card["A1"].font.sz == 26 and card["B3"].font.sz == 20 and card["A1"].value.startswith("카드승인내역 (")
    assert (round(card.page_margins.left, 3), round(card.page_margins.top, 3)) == (0.748, 0.984)


@pytest.mark.parametrize("raw,shown", [
    ("가상회사 주간-홍길동", "홍0동"), ("주간-홍길동", "홍0동"), ("야간_김철", "김0"), ("(주간)홍길동", "홍0동"),
    ("주간-홍길동/야간-김철", "홍0동/김0"), ("주간-정*영", "정0영"), ("진양그룹-Noah", "진양그룹-Noah"), ("가상회사 주간", "가상회사 주간"),
])
def test_breakfast_name_label_stripped(raw, shown):
    """조식명단: '회사 주간-이름'처럼 꼬리표가 붙은 이름은 순수한 한국 이름만, 가운데는 0 (사용자 지시 2026-11-03, 가상 이름)."""
    assert cv.mask_korean_name(raw) == shown


def test_breakfast_group_extra_row(cfg, tmp_path, monkeypatch):
    """단체 비고 '30명 조식 포함'인데 객실마다 1명으로 세어 모자라면 '단체 추가' 줄로 합계를 비고 인원에 맞춘다
    (사용자 지시 2026-11-03: 17실 30명 → +13). 가상 단체 3실 10명."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    head = BREAKFAST[0]
    rows = [head] + [[i, "가", "", "10명 조식 포함\n현장 결제", "가상협회(경기도)", f"030{i}", 1, 0] for i in (2, 3, 4)] \
        + [[9, "나", "", "1인 조포", "주간 - 홍길동", "0501", 1, 0]]
    res = cv.convert_file("breakfast", _xlsx(tmp_path / "bf.xlsx", rows), str(tmp_path / "out"), BDATE, cfg)
    _, v = _values(res["output"])
    body = [r for r in v[2:] if r[0] and r[0] != "합계" and not str(r[0]).startswith("조식")]
    assert body[-1][0] == "단체" and body[-1][1] == "가상협회(경기도) 추가" and body[-1][2] == 7
    assert [r[1] for r in body[:3]] == ["가상협회(경기도)"] * 3  # 지역 이름 '(경기도)'는 사람 이름으로 가리지 않음
    assert body[3][1] == "홍0동" and sum(r[2] for r in body) == 11
    assert not any(w.startswith("⚠") for w in res["warnings"])  # 추가 줄은 객실 인원 검사(4명 초과)에서 뺌
    # 5번도 같은 단체 추가 인원을 합계에 넣는다
    rv = [["Acct#", "객실#", "도착일자", "출발일자", "Adult", "Child", "투숙객명", "상태", "비고"]] + \
         [["G1", f"040{i}", BDATE, "2026-10-23", 1, 0, "가상협회", "확정", "10명 조식 포함"] for i in (1, 2, 3)]
    res = cv.breakfast_count(_xlsx(tmp_path / "ih.xlsx", INHOUSE), _xlsx(tmp_path / "rv.xlsx", rv),
                             str(tmp_path / "out"), BDATE, cfg)
    assert res["total"] == res["inhouse"] + res["arrivals"] + 7 and "단체 추가 인원 7명" in res["warnings"][0]


def test_breakfast_group_note_rooms_people(cfg, tmp_path, monkeypatch):
    """근무자가 ERP 비고에 '단체이름/방 갯수/인원수'를 적으면 단체 전체 조식 인원으로 반영 (사용자 지시 2026-11-03, 가상 단체)."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    assert cv.group_note("가상협회/3/7") == ("가상협회", 3, 7)
    assert cv.group_note("가상협회 / 3실 / 7명") == ("가상협회", 3, 7)
    assert cv.group_note("2026/11/01 입금") is None and cv.group_note("가상손님2026/11/01~") is None
    head = BREAKFAST[0]
    rows = [head] + [[i, "가", "", "가상협회/4/7\n현장 결제", "가상협회", f"030{i}", 1, 0] for i in (2, 3, 4)]
    res = cv.convert_file("breakfast", _xlsx(tmp_path / "bf.xlsx", rows), str(tmp_path / "out"), BDATE, cfg)
    _, v = _values(res["output"])
    body = [r for r in v[2:] if r[0] and r[0] != "합계" and not str(r[0]).startswith("조식")]
    assert body[-1] == ("단체", "가상협회 추가", 4, None)[:len(body[-1])] or (body[-1][0], body[-1][2]) == ("단체", 4)
    assert sum(r[2] for r in body) == 7
    assert any("적힌 방 갯수 4실" in w for w in res["warnings"])  # 방 수가 다르면 확인 요청


def test_daily_named_and_shared_folder_default(cfg):
    """공유폴더(사용자 지시 2026-11-03): 기본 ERP 원본 폴더 = 프론트 공유폴더, 다른 날짜 마감 파일은 거래내역으로 열지 않음."""
    assert cfg["daily"]["folder"].lower().endswith("erp 원본") and cfg["daily"]["folder"].startswith("\\\\")
    assert cv.daily_named("수입1102", cfg) and cv.daily_named("인하 1103", cfg)
    assert not cv.daily_named("612_거래내역", cfg) and not cv.daily_named("객실조회", cfg)


def test_print_plan_order(cfg, tmp_path):
    """마감서류 인쇄 (사용자 요청 2026-11-03): 결과 폴더에서 영업일자 서류를 대외 → 카드 → 수입 → 일일업무일지 순으로 찾는다."""
    import time as _t
    for name in ["11월3일 대외후불리스트.xlsx", "카드 승인내역 2026-11-03.xlsx", "수입일보 2026-11-03.xlsx",
                 "수입일보 2026-11-02.xlsx", "일일업무일지 1103.xlsx", "일일업무일지 1102.xlsx", "~$수입일보 2026-11-03.xlsx"]:
        (tmp_path / name).write_bytes(b"x")
    _t.sleep(0.01)
    (tmp_path / "카드 승인내역 2026-11-03 (2).xlsx").write_bytes(b"x")  # 나중에 저장한 것
    plan = cv.print_plan(str(tmp_path), "2026-11-03", cfg)
    assert [l for l, _ in plan] == ["대외후불리스트", "카드승인내역", "수입일보", "일일업무일지"]
    assert [os.path.basename(p) for _, p in plan] == ["11월3일 대외후불리스트.xlsx", "카드 승인내역 2026-11-03 (2).xlsx",
                                                      "수입일보 2026-11-03.xlsx", "일일업무일지 1103.xlsx"]
    assert cfg["print"]["reverse"] is True
    assert [p for _, p in cv.print_plan(str(tmp_path), "2026-11-05", cfg)] == [None] * 4
    # 사용자 2026-11-03: 마감서류 폴더의 이름 = 제목 앞 두 글자 + 날짜 (대외1103, 카드1103, 수입1103, 일일1103)
    short = tmp_path / "마감서류"
    short.mkdir()
    for name in ["일일1103.xlsx", "수입1103.xls", "카드1103.xlsx", "대외 1103.xlsx", "수입1102.xlsx", "카드11031.xlsx"]:
        (short / name).write_bytes(b"x")
    assert [os.path.basename(p) for _, p in cv.print_plan(str(short), "2026-11-03", cfg)] == \
        ["대외 1103.xlsx", "카드1103.xlsx", "수입1103.xls", "일일1103.xlsx"]
    assert cfg["print"]["folder"].endswith("마감파일")  # 사용자 확인 2026-11-03: 마감서류 = 공유폴더 마감파일


def test_income_expenses_and_thick_total_lines(cfg, tmp_path, monkeypatch):
    """수입일보 (사용자 지시 2026-11-03): 계 줄 아래 굵은 선, 지출이 있는 날만 마지막 계 아래에 회색 빈 줄 + 지출 줄 (가상 지출)."""
    monkeypatch.setattr(cv, "app_dir", lambda: ROOT)
    src = _xlsx(tmp_path / "수입.xlsx", INCOME)
    plain = load_workbook(cv.convert_file("income", src, str(tmp_path / "o1"), BDATE, cfg)["output"]).active
    assert not any(str(plain.cell(r, 1).value) == "지출" for r in range(1, plain.max_row + 1))  # 지출 없는 날 = 표시 없음
    totals = [r for r in range(1, plain.max_row + 1) if plain.cell(r, 7).value == "계"]
    assert totals and all(plain.cell(r, 2).border.bottom.style == "medium" for r in totals)
    res = cv.convert_file("income", src, str(tmp_path / "o2"), BDATE, cfg,
                          expenses=[{"item": "건전지 외", "vendor": "가상마트", "amount": 35000}])
    ws = load_workbook(res["output"]).active
    last_total = max(r for r in range(1, ws.max_row + 1) if ws.cell(r, 7).value == "계")
    gap, row = last_total + 1, last_total + 2
    assert ws.cell(gap, 1).value is None and ws.cell(gap, 3).fill.fgColor.rgb == "FF969696"
    assert [ws.cell(row, c).value for c in (1, 2, 3, 4, 8)] == ["지출", "건전지 외", "가상마트", BDATE, 35000]
    assert ws.cell(row, 8).number_format == "#,##0" and ws.cell(row, 9).value is None
    assert "SUM" in str(ws.cell(last_total, 8).value)  # 계에는 지출을 더하지 않음
