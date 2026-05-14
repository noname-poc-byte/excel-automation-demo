"""성적서 자동화 데모 — 원클릭 자동화 시연용."""
from __future__ import annotations
import io
import random
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

import converter
import simulate

ROOT = Path(__file__).parent
OP_DIR = ROOT / "sample_data" / "OP_archive"
SPC_OUTPUT_DIR = ROOT / "sample_data" / "SPC_output"

SECTIONS_COMP = ["COMP 초품", "COMP 중품", "COMP 말품"]
SECTIONS_SOLD = ["SOLD 초품", "SOLD 중품", "SOLD 말품"]

st.set_page_config(
    page_title="성적서 자동화 데모",
    page_icon="📊",
    layout="wide",
)


# ---------- helpers ----------

def folder_tree_text(root: Path, max_files: int = 8) -> str:
    if not root.exists():
        return "(폴더 없음)"
    lines = [f"📂 {root.name}/"]

    def walk(p: Path, prefix: str):
        items = sorted(p.iterdir(), key=lambda x: (x.is_file(), x.name))
        dirs = [x for x in items if x.is_dir()]
        files = [x for x in items if x.is_file()]
        for i, d in enumerate(dirs):
            last_dir = (i == len(dirs) - 1) and (len(files) == 0)
            connector = "└─ " if last_dir else "├─ "
            lines.append(f"{prefix}{connector}📁 {d.name}/")
            child_prefix = prefix + ("   " if last_dir else "│  ")
            walk(d, child_prefix)
        shown = files[:max_files]
        for j, f in enumerate(shown):
            connector = "└─ " if j == len(shown) - 1 else "├─ "
            lines.append(f"{prefix}{connector}📄 {f.name}")
        if len(files) > max_files:
            lines.append(f"{prefix}└─ … 외 {len(files) - max_files}개")

    walk(root, "")
    return "\n".join(lines)


def zip_folder(root: Path) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in root.rglob("*"):
            if p.is_file():
                zf.write(p, p.relative_to(root.parent))
    return buf.getvalue()


def list_op_months() -> list[str]:
    if not OP_DIR.exists():
        return []
    return sorted([p.name for p in OP_DIR.iterdir() if p.is_dir()])


def count_lots_in_month(month: str) -> int:
    p = OP_DIR / month
    if not p.exists():
        return 0
    return len(list(p.rglob("*.xlsx")))


def make_empty_lot_df(n_lots: int) -> pd.DataFrame:
    """비어있는 영역 표 — LOT 수만큼 행."""
    rows = []
    for i in range(n_lots):
        rows.append({"LOT": f"L{i+1}", "측정 평균": "", "Ratio": ""})
    return pd.DataFrame(rows)


def make_filled_lot_df(seed_str: str, base: float, n_lots: int) -> pd.DataFrame:
    """채워진 영역 표 — LOT별 측정 평균·Ratio."""
    rng = random.Random(hash(seed_str) & 0xFFFF)
    rows = []
    for i in range(n_lots):
        avg = round(base + rng.uniform(-1.5, 1.5), 2)
        ratio = round(rng.uniform(85, 99), 1)
        rows.append({"LOT": f"L{i+1}", "측정 평균": avg, "Ratio": f"{ratio}%"})
    return pd.DataFrame(rows)


def render_status_boxes(filled: bool, n: int):
    """완료/대기 박스 가로 배치."""
    if filled:
        html = "".join(
            '<span style="display:inline-block;background:#FF6666;color:white;'
            'padding:4px 10px;margin:2px;border-radius:3px;font-weight:bold;'
            'font-size:12px;">완료</span>'
            for _ in range(n)
        )
    else:
        html = "".join(
            '<span style="display:inline-block;background:#EEEEEE;color:#999;'
            'padding:4px 10px;margin:2px;border-radius:3px;font-size:12px;">대기</span>'
            for _ in range(n)
        )
    st.markdown(html, unsafe_allow_html=True)


# ---------- state ----------

if "batch_result" not in st.session_state:
    st.session_state.batch_result = None
if "unified_filled" not in st.session_state:
    st.session_state.unified_filled = False

if "initial_setup_done" not in st.session_state:
    simulate.setup_initial_state()
    simulate.accumulate_op_only()
    simulate.reset_spc_output()
    st.session_state.initial_setup_done = True


# ---------- header ----------

st.title("📊 성적서 자동화 데모")


# ---------- 이해한 흐름 (3 플로우 + 핵심 메시지) ----------

flow1, flow2, flow3 = st.columns(3)

with flow1:
    st.markdown(
        """
        <div style="background:#F5F7FA;border-left:4px solid #4A90E2;
        padding:12px 14px;border-radius:4px;height:140px;">
        <b>① 이해한 흐름</b><br/>
        <span style="color:#555;font-size:13px;">
        i-measure 측정 → OP 엑셀이 월별 폴더에 누적 →
        출하 시 고객사·모델별 SPC 양식으로 사람이 Ctrl+V<br/>
        <b style="color:#D63031;">LOT 당 20분 수작업</b>
        </span>
        </div>
        """,
        unsafe_allow_html=True,
    )

with flow2:
    st.markdown(
        """
        <div style="background:#F5F7FA;border-left:4px solid #00B894;
        padding:12px 14px;border-radius:4px;height:140px;">
        <b>② 오른쪽 버튼</b><br/>
        <span style="color:#555;font-size:13px;">
        월 선택 → 한 번의 클릭으로 OP 파일들이
        <b>고객사별 폴더에 자동 분류·SPC 변환</b>
        </span>
        </div>
        """,
        unsafe_allow_html=True,
    )

with flow3:
    st.markdown(
        """
        <div style="background:#F5F7FA;border-left:4px solid #FDCB6E;
        padding:12px 14px;border-radius:4px;height:140px;">
        <b>③ 아래 버튼</b><br/>
        <span style="color:#555;font-size:13px;">
        통합 OP 양식 (COMP/SOLD × 초·중·말품 6영역)에
        <b>LOT 수만큼 측정값이 동적으로 일괄 입력</b>
        </span>
        </div>
        """,
        unsafe_allow_html=True,
    )

st.markdown(
    """
    <div style="background:#FFF9E6;border:1px solid #FDCB6E;
    padding:10px 14px;border-radius:4px;margin-top:10px;">
    <b>📌 핵심:</b> 파일명·폴더 구조·양식 layout에 <b>정해진 룰</b>만 있다면,
    동적 파일 분류·값 저장 모두 가능. VBA 제약 없이 어떤 수정도 즉시 반영.
    </div>
    """,
    unsafe_allow_html=True,
)

st.divider()


# ---------- 월 선택 ----------

months = list_op_months()
if not months:
    st.warning("OP 데이터 없음 - footer의 '데모 초기화'에서 누적 실행")
    sel_month = None
    n_lots = 0
else:
    mc1, mc2 = st.columns([3, 7])
    with mc1:
        st.markdown("### 🗓 처리할 월")
        sel_month = st.selectbox(
            "월별 폴더", months, index=len(months) - 1,
            label_visibility="collapsed",
        )
    n_lots = count_lots_in_month(sel_month)
    with mc2:
        st.markdown(f"### 📦 `{sel_month}` 폴더에 **{n_lots} LOT**")

st.divider()


# ---------- Before (OP) + 변환 버튼 (작게, 우측) ----------

col_before, col_btn = st.columns([7, 3])

with col_before:
    st.markdown(f"#### ⬅ Before — OP 아카이브 ({sel_month or '전체'})")
    if sel_month:
        st.code(folder_tree_text(OP_DIR / sel_month, max_files=20), language="text")
    else:
        st.code(folder_tree_text(OP_DIR, max_files=4), language="text")

with col_btn:
    st.markdown("#### 🚀 변환")
    st.markdown(
        '<span style="color:#666;font-size:13px;">'
        '월 폴더의 모든 OP → 고객사별 SPC 폴더로 자동 분류</span>',
        unsafe_allow_html=True,
    )
    # 좁은 컬럼 안에서 추가로 한 번 더 좁히기
    _, btn_inner, _ = st.columns([1, 5, 1])
    with btn_inner:
        if sel_month and n_lots > 0:
            if st.button(f"▶ 변환 ({n_lots} LOT)",
                         type="primary", use_container_width=True,
                         key="btn_classify"):
                with st.spinner("변환 중..."):
                    st.session_state.batch_result = converter.batch_convert(
                        OP_DIR, month=sel_month)
                st.rerun()

    # 결과 (변환 직후 같은 컬럼에 After 트리)
    if st.session_state.batch_result:
        r = st.session_state.batch_result
        st.success(
            f"✅ {r['n_ok']}/{r['n_ok']+r['n_failed']} LOT, "
            f"**{r['total_ms']:.0f} ms**"
        )

# After 폴더 트리 (변환 결과)
if st.session_state.batch_result:
    st.markdown("#### After ➡ SPC 출력 (고객사별 자동 분류)")
    st.code(folder_tree_text(SPC_OUTPUT_DIR, max_files=4), language="text")

    if SPC_OUTPUT_DIR.exists():
        zip_bytes = zip_folder(SPC_OUTPUT_DIR)
        zc1, _ = st.columns([3, 7])
        with zc1:
            st.download_button(
                label=f"⬇ 결과 zip ({len(zip_bytes)/1024:.0f} KB)",
                data=zip_bytes,
                file_name="SPC_output.zip",
                mime="application/zip",
                use_container_width=True,
            )

st.divider()


# ---------- 통합 OP 양식 (6영역, LOT 수 동적) ----------

st.markdown(f"### 📋 통합 OP 양식 — 한 모델의 시점·종류 6 영역 (`{n_lots}` LOT 동적)")

filled = st.session_state.unified_filled

# 미리보기 모델 선택 (기본: 첫 모델)
preview_model = list(simulate.MODELS.keys())[0]
if filled and st.session_state.batch_result:
    ok = [x for x in st.session_state.batch_result["results"]
          if x.get("status") == "ok"]
    if ok:
        preview_model = ok[0]["model"]

# 좌측 상태 박스 + 6영역 가로 배치
left_label, table_area = st.columns([1, 9])

with left_label:
    st.markdown("&nbsp;", unsafe_allow_html=True)
    st.markdown(f"**COMP** ({n_lots})")
    render_status_boxes(filled, n_lots)
    st.markdown("&nbsp;", unsafe_allow_html=True)
    st.markdown(f"**SOLD** ({n_lots})")
    render_status_boxes(filled, n_lots)

with table_area:
    sec_cols = st.columns(6)
    all_sections = SECTIONS_COMP + SECTIONS_SOLD
    meta = simulate.MODELS[preview_model]
    for i, sec in enumerate(all_sections):
        with sec_cols[i]:
            st.markdown(f"**{sec}**")
            base = meta["base_top"] if "초품" in sec else meta["base_bot"]
            if filled:
                df = make_filled_lot_df(
                    f"{preview_model}_{sec}_{sel_month}",
                    base, n_lots,
                )
            else:
                df = make_empty_lot_df(n_lots)
            st.dataframe(df, hide_index=True, use_container_width=True,
                         height=min(35 * (n_lots + 1) + 5, 320))

# 아래 버튼 (작게)
st.markdown("")
_, btn_below, _ = st.columns([3, 4, 3])
with btn_below:
    if not filled:
        if n_lots > 0 and st.button(
            f"📥 측정 데이터 일괄 입력 ({n_lots} LOT × 6영역)",
            type="primary", use_container_width=True,
            key="btn_fill_unified",
        ):
            st.session_state.unified_filled = True
            st.rerun()
    else:
        if st.button("🔄 양식 비우기", use_container_width=True,
                     key="btn_clear_unified"):
            st.session_state.unified_filled = False
            st.rerun()


st.divider()


# ---------- 결과 표 (변환된 LOT별) ----------

if st.session_state.batch_result:
    r = st.session_state.batch_result
    with st.expander(f"📋 변환 상세 ({r['n_ok']}/{r['n_ok']+r['n_failed']} LOT)"):
        df = pd.DataFrame(r["results"])
        if "elapsed_ms" in df.columns:
            df["elapsed_ms"] = df["elapsed_ms"].round(1)
        show_cols = [c for c in ["file", "model", "customer", "out",
                                  "filled_cells", "elapsed_ms", "status"]
                     if c in df.columns]
        st.dataframe(df[show_cols], use_container_width=True,
                     hide_index=True, height=300)


# ---------- footer ----------

with st.expander("🗺 매핑 메타 (mapping_meta.yaml)"):
    with open(ROOT / "mapping_meta.yaml", encoding="utf-8") as f:
        st.code(f.read(), language="yaml")

with st.expander("🔄 데모 초기화"):
    if st.button("처음 상태로 (모든 데이터 삭제)"):
        simulate.setup_initial_state()
        st.session_state.batch_result = None
        st.session_state.unified_filled = False
        st.rerun()
    if st.button("OP 데이터만 다시 누적 (월별 폴더)"):
        simulate.accumulate_op_only()
        simulate.reset_spc_output()
        st.session_state.batch_result = None
        st.session_state.unified_filled = False
        st.rerun()
