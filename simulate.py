"""월별 OP 폴더 + 고객사별 SPC 템플릿 폴더 생성 (데모용 가짜 데이터).

실 워크플로 모사:
- 작업자가 i-measure 측정 → 월별 폴더에 OP 엑셀 누적
- 출하 시 모델·고객사 폴더의 SPC 양식에 값 옮겨 적기
"""
from __future__ import annotations
import random
import shutil
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).parent
DATA_DIR = ROOT / "sample_data"
OP_DIR = DATA_DIR / "OP_archive"
SPC_TEMPLATE_DIR = DATA_DIR / "SPC_templates"
SPC_OUTPUT_DIR = DATA_DIR / "SPC_output"

# 모델 정의 (mapping_meta.yaml과 동기화)
MODELS = {
    "300AN": {
        "customer": "LG이노텍",
        "customer_folder": "(신규)5. LG이노텍",
        "base_top": 27.5, "base_bot": 25.0, "n_tcodes": 5,
    },
    "300G6": {
        "customer": "MURATA",
        "customer_folder": "(신규)1-2. MURATA",
        "base_top": 30.0, "base_bot": 28.0, "n_tcodes": 5,
    },
    "500AL": {
        "customer": "QUALCOMM",
        "customer_folder": "(신규)110. QUALCOMM",
        "base_top": 50.0, "base_bot": 48.0, "n_tcodes": 4,
    },
    "600D7": {
        "customer": "TSMC",
        "customer_folder": "(신규)6. TSMC",
        "base_top": 60.0, "base_bot": 58.0, "n_tcodes": 5,
    },
    "600K7": {
        "customer": "INTEL",
        "customer_folder": "(신규)9. INTEL",
        "base_top": 65.0, "base_bot": 63.0, "n_tcodes": 4,
    },
}

MONTHS = ["2026-03", "2026-04", "2026-05"]
# 월별 총 LOT 수 (시연에서 월 바꿀 때 셀 개수가 동적으로 변하는 것을 보여주기 위해 다르게 설정)
LOTS_BY_MONTH = {"2026-03": 6, "2026-04": 7, "2026-05": 8}
SUB_CODES = ["KMA0", "KMA1", "KMC1", "KMD0", "KMD1", "KMH0"]

# 통합 양식의 시점·종류 영역 (PDF 유첨1 대응. 갯수는 모델별 동적 가능)
SECTIONS_DEFAULT = [
    ("COMP", "초품"), ("COMP", "중품"), ("COMP", "말품"),
    ("SOLD", "초품"), ("SOLD", "중품"), ("SOLD", "말품"),
]
UNIFIED_DEMO_DIR = DATA_DIR / "unified_demo"

THIN = Side(border_style="thin", color="888888")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def make_op_excel(month: str, model_code: str, sub: str,
                  lot_id: str, meta: dict) -> Path:
    """OP 엑셀 1개 생성 (i-measure 출력 흉내)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "i-measure_output"
    ws["A1"] = "Idx"
    ws["B1"] = "Top size"
    ws["C1"] = "Bottom size"
    for c in "ABC":
        ws[f"{c}1"].font = Font(bold=True)
        ws[f"{c}1"].fill = PatternFill("solid", fgColor="DDDDDD")

    row = 2
    for t in range(meta["n_tcodes"]):
        for p in range(5):
            ws.cell(row=row, column=1, value=f"T{t+1:03d}-P{p+1}")
            ws.cell(row=row, column=2,
                    value=round(meta["base_top"] + random.uniform(-1.2, 1.2), 2))
            ws.cell(row=row, column=3,
                    value=round(meta["base_bot"] + random.uniform(-1.5, 1.5), 2))
            row += 1
    for col in range(1, 4):
        ws.column_dimensions[get_column_letter(col)].width = 14

    filename = f"SPSCE{model_code}.{sub}({lot_id}).xlsx"
    out_dir = OP_DIR / month
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / filename
    wb.save(out)
    return out


def make_spc_template(model_code: str, meta: dict) -> Path:
    """SPC 양식 1개 (고객사 폴더 안에)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SPC"

    ws["A1"] = f"SPC 성적서 - {model_code} ({meta['customer']})"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:H1")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["A2"] = f"고객사: {meta['customer']}"
    ws["A3"] = f"모델: {model_code}"

    header_row = 4
    ws.cell(row=header_row, column=1, value="T-Code")
    ws.cell(row=header_row, column=2, value="구분")
    for i in range(5):
        ws.cell(row=header_row, column=3 + i, value=f"P{i+1}")
    ws.cell(row=header_row, column=8, value="판정")
    for col in range(1, 9):
        c = ws.cell(row=header_row, column=col)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFE699")
        c.border = BORDER
        c.alignment = Alignment(horizontal="center")

    n_t = meta["n_tcodes"]
    row = header_row + 1
    for t in range(n_t):
        tcode = f"T-{t+1:03d}"
        ws.cell(row=row, column=1, value=tcode).font = Font(bold=True)
        ws.cell(row=row, column=2, value="Top")
        for i in range(5):
            ws.cell(row=row, column=3 + i).border = BORDER
        col_letters = [get_column_letter(3 + i) for i in range(5)]
        judge = ws.cell(row=row, column=8)
        judge.value = (
            f'=IF(COUNT({col_letters[0]}{row}:{col_letters[-1]}{row})=0,"",'
            f'IF(AND(AVERAGE({col_letters[0]}{row}:{col_letters[-1]}{row})>={meta["base_top"]-2},'
            f'AVERAGE({col_letters[0]}{row}:{col_letters[-1]}{row})<={meta["base_top"]+2}),"PASS","FAIL"))'
        )
        judge.border = BORDER
        judge.alignment = Alignment(horizontal="center")
        row += 1

        ws.cell(row=row, column=2, value="Bottom")
        for i in range(5):
            ws.cell(row=row, column=3 + i).border = BORDER
        judge2 = ws.cell(row=row, column=8)
        judge2.value = (
            f'=IF(COUNT({col_letters[0]}{row}:{col_letters[-1]}{row})=0,"",'
            f'IF(AND(AVERAGE({col_letters[0]}{row}:{col_letters[-1]}{row})>={meta["base_bot"]-2.5},'
            f'AVERAGE({col_letters[0]}{row}:{col_letters[-1]}{row})<={meta["base_bot"]+2.5}),"PASS","FAIL"))'
        )
        judge2.border = BORDER
        judge2.alignment = Alignment(horizontal="center")
        row += 1

    for col in range(1, 9):
        ws.column_dimensions[get_column_letter(col)].width = 12
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 10

    pass_fill = PatternFill("solid", fgColor="C6EFCE")
    fail_fill = PatternFill("solid", fgColor="FFC7CE")
    rng = f"H{header_row+1}:H{row-1}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal",
                                                   formula=['"PASS"'], fill=pass_fill))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal",
                                                   formula=['"FAIL"'], fill=fail_fill))

    out_dir = SPC_TEMPLATE_DIR / meta["customer_folder"]
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"{model_code}_template.xlsx"
    wb.save(out)
    return out


def make_unified_lot_excel(out_path: Path, model_code: str, meta: dict,
                           sections=SECTIONS_DEFAULT, filled: bool = False) -> Path:
    """한 LOT의 통합 OP 양식 — 시점·종류별 6 영역 가로 배치 (PDF 유첨1 형태).

    filled=False: 헤더만, 빈 양식 (작업 시작 전 상태)
    filled=True : 데이터 채워진 양식 (i-measure 측정 누적 후 상태)
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "통합_OP"

    ws["A1"] = f"통합 OP 성적서 - {model_code} ({meta['customer']})"
    ws["A1"].font = Font(bold=True, size=14)
    n_t = meta["n_tcodes"]
    n_p = 5
    block_w = 2 + n_p  # T-Code + 구분 + P1~P5

    for s_idx, (group, time_label) in enumerate(sections):
        c0 = 1 + s_idx * block_w
        # 영역 제목
        title_cell = ws.cell(row=3, column=c0, value=f"{group} {time_label}")
        title_cell.font = Font(bold=True)
        title_cell.fill = PatternFill("solid", fgColor="FFE699")
        title_cell.alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=3, start_column=c0,
                       end_row=3, end_column=c0 + block_w - 1)
        # 헤더
        ws.cell(row=4, column=c0, value="T-Code").font = Font(bold=True)
        ws.cell(row=4, column=c0 + 1, value="구분").font = Font(bold=True)
        for p in range(n_p):
            ws.cell(row=4, column=c0 + 2 + p, value=f"P{p+1}").font = Font(bold=True)
        for col in range(c0, c0 + block_w):
            c = ws.cell(row=4, column=col)
            c.fill = PatternFill("solid", fgColor="DDDDDD")
            c.alignment = Alignment(horizontal="center")
            c.border = BORDER
        # 데이터 행
        r = 5
        for t in range(n_t):
            ws.cell(row=r, column=c0, value=f"T{t+1:03d}").font = Font(bold=True)
            ws.cell(row=r, column=c0 + 1, value="Top")
            ws.cell(row=r + 1, column=c0 + 1, value="Bottom")
            for p in range(n_p):
                top_cell = ws.cell(row=r, column=c0 + 2 + p)
                bot_cell = ws.cell(row=r + 1, column=c0 + 2 + p)
                top_cell.border = BORDER
                bot_cell.border = BORDER
                if filled:
                    top_cell.value = round(meta["base_top"] + random.uniform(-1.2, 1.2), 2)
                    bot_cell.value = round(meta["base_bot"] + random.uniform(-1.5, 1.5), 2)
            r += 2

    # 컬럼 폭
    for col in range(1, len(sections) * block_w + 1):
        ws.column_dimensions[get_column_letter(col)].width = 8

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def make_unified_demo_data() -> dict[str, dict[str, Path]]:
    """app.py 시연용 — 모델별 (빈/채움) 통합 양식 두 쌍 일괄 생성."""
    UNIFIED_DEMO_DIR.mkdir(parents=True, exist_ok=True)
    pairs: dict[str, dict[str, Path]] = {}
    for model_code, meta in MODELS.items():
        empty = UNIFIED_DEMO_DIR / f"{model_code}_empty.xlsx"
        filled = UNIFIED_DEMO_DIR / f"{model_code}_filled.xlsx"
        make_unified_lot_excel(empty, model_code, meta, filled=False)
        make_unified_lot_excel(filled, model_code, meta, filled=True)
        pairs[model_code] = {"empty": empty, "filled": filled}
    return pairs


def setup_initial_state():
    """앱 시작 시 1회. before 화면 골격 보장:
    - OP_archive 월별 폴더만 (빈)
    - SPC_templates 양식 완성 (backend, 변환에 사용)
    - SPC_output 고객사 폴더 골격만 (빈)
    """
    OP_DIR.mkdir(parents=True, exist_ok=True)
    for month in MONTHS:
        (OP_DIR / month).mkdir(exist_ok=True)

    spc_templates_ready = (
        SPC_TEMPLATE_DIR.exists()
        and any(SPC_TEMPLATE_DIR.rglob("*.xlsx"))
    )
    if not spc_templates_ready:
        shutil.rmtree(SPC_TEMPLATE_DIR, ignore_errors=True)
        SPC_TEMPLATE_DIR.mkdir(parents=True)
        for model_code, meta in MODELS.items():
            make_spc_template(model_code, meta)

    SPC_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    for meta in MODELS.values():
        (SPC_OUTPUT_DIR / meta["customer_folder"]).mkdir(exist_ok=True)


def reset_op_archive():
    """좌측 버튼 직전 — 월별 폴더의 OP 파일만 비움 (폴더 골격 유지)."""
    for month in MONTHS:
        month_dir = OP_DIR / month
        month_dir.mkdir(parents=True, exist_ok=True)
        for f in month_dir.iterdir():
            if f.is_file():
                f.unlink()


def accumulate_op_only() -> list[Path]:
    """좌측 버튼 동작 — 월별 폴더에 OP 파일들 누적. 월별 LOT 수가 다름(시연용)."""
    random.seed(20260515)
    reset_op_archive()
    op_files: list[Path] = []
    model_codes = list(MODELS.keys())
    for month in MONTHS:
        n_lots = LOTS_BY_MONTH[month]
        for _ in range(n_lots):
            model_code = random.choice(model_codes)
            meta = MODELS[model_code]
            sub = random.choice(SUB_CODES)
            lot_id = f"MGP{random.randint(361000000, 362999999)}-{random.randint(1, 3)}"
            op_files.append(make_op_excel(month, model_code, sub, lot_id, meta))
    return op_files


def reset_spc_output():
    """우측 버튼 직전 — SPC_output 안 변환 결과 비움 (고객사 폴더 골격 유지)."""
    if not SPC_OUTPUT_DIR.exists():
        SPC_OUTPUT_DIR.mkdir(parents=True)
    for cust_folder in SPC_OUTPUT_DIR.iterdir():
        if cust_folder.is_dir():
            for f in cust_folder.iterdir():
                if f.is_file():
                    f.unlink()


def main():
    """CLI 일괄 — 전체 데이터 세팅 (setup + OP 누적 + 통합양식)."""
    setup_initial_state()
    op_files = accumulate_op_only()
    pairs = make_unified_demo_data()

    print(f"OP 파일: {len(op_files)}개")
    print(f"SPC 템플릿: {sum(1 for _ in SPC_TEMPLATE_DIR.rglob('*.xlsx'))}개")
    print(f"고객사 폴더: {len(set(m['customer_folder'] for m in MODELS.values()))}개")
    print(f"통합 양식 시연: {len(pairs)}모델 × (빈/채움) = {len(pairs)*2}개")


if __name__ == "__main__":
    main()
