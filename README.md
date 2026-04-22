# MW 모형 주거 수요 분석 대시보드

MW 모형 기준 데이터를 바탕으로 `점유면적`을 종속변수로, `dummy1~dummy5`를 독립변수로 하는 OLS 회귀분석 대시보드입니다. (상수항 제외 모형, R lm() 결과와 완전 동일)

## 주요 기능
- 기초지자체 멀티 선택 필터
- 점유형태(1.자가 / 2.임대 / 3.전체) 선택
- `statsmodels` OLS 회귀분석 (상수항 제외)
- R 호환 비중심 R² 표시 (R의 `Multiple R-squared`와 동일)
- P-value 소수 5자리 표기 + 유의수준별 색상 코딩

## 기술 스택
- Streamlit (다크 테마)
- pandas / numpy / statsmodels
- pyarrow (parquet 고속 로드)

## 실행
```bash
pip install -r requirements.txt
streamlit run app.py
```

## 데이터
- `data.parquet` (필수, 약 0.12MB)
- `data.xlsx` (선택, parquet 없을 때 폴백용)
