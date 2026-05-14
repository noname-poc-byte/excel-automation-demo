# 제품 성적서 엑셀 양식 자동화 (데모)

i-measure 측정값(OP 성적서) → 모델·고객사별 매핑 메타 적용 → 출하용 SPC 성적서 자동 변환.

**수작업 약 20분 / LOT → 1초 이내.**

---

## 한 화면 데모

1. **이해한 흐름** — 현재 작업 방식 / 오른쪽 버튼 / 아래 버튼 + 핵심 메시지
2. **월 선택** — 월별 폴더의 LOT 수가 동적으로 반영됨
3. **Before(OP 아카이브)** + **변환 버튼** — 한 클릭으로 고객사별 폴더에 SPC 자동 분류
4. **통합 OP 양식 (6 영역, LOT 수 동적)** — COMP/SOLD × 초·중·말품, 영역별 row 수가 월별 LOT 수에 맞춰 변함
5. **일괄 입력 버튼** — 6 영역에 측정값을 한 번에 채움

---

## 실행

```bash
pip install -r requirements.txt
python -m streamlit run app.py
```

> 첫 실행 시 `simulate.py`가 자동으로 가짜 OP 엑셀·SPC 양식·고객사 폴더를 생성한다.

---

## 핵심 구성

```
mapping_meta.yaml   # 모델 → 고객사·양식 매핑 (신규 모델은 이 파일 한 블록 추가)
simulate.py         # 가짜 OP 엑셀 · SPC 양식 · 통합 양식 생성
converter.py        # OP → SPC 변환 엔진 (단일 + 폴더 일괄)
app.py              # Streamlit UI (한 화면 시연)
```

---

## 신규 모델·고객사 추가

`mapping_meta.yaml`에 한 블록 추가만으로 즉시 반영 (layout 동일하면 cell 좌표 자동 계산):

```yaml
"NEW_CODE":
  customer: "고객사명"
  customer_folder: "(신규)N. 고객사명"
  spc_template: "NEW_CODE_template.xlsx"
  spc_sheet: "SPC"
  n_tcodes: 5
  n_points: 5
  op_top_col: "B"
  op_bot_col: "C"
  spc_header_row: 4
  spc_first_data_col: "C"
```

`n_tcodes` / `n_points` / `spc_first_data_col`만 바꾸면 행·열이 모델별로 동적이다.

---

## 실 적용 시 확장 옵션 (협상 가능)

- 양식 등록 UI (드래그·드롭으로 매핑 정의)
- PDF / 인쇄 (reportlab · win32com)
- 인도 형태: Streamlit 웹 · PyQt6 + PyInstaller exe (현장 단독 실행) · Excel Add-in
- 다국어 SPC 양식 / 다국가 고객사 / 분기·연단위 layout 변경 대응

---

## 라이선스

데모 목적 코드. 실 인도 시 별도 협의.
