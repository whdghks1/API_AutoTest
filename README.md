# 🧪 Excel 기반 테스트 자동화 시스템

테스트 케이스를 Excel로 작성한 뒤,  
해당 내용을 자동으로 `.feature` 파일로 변환하고,  
`Behave`로 테스트를 실행한 후, 결과를 다시 Excel에 반영하는 자동화 시스템입니다.

---

## 🎯 프로젝트를 만든 이유

과거 금융 서비스 QA 자동화 업무를 수행하면서  
- 테스트 케이스 문서와 자동화 코드가 따로 존재하고,  
- 유지보수 시 두 문서를 동시에 수정해야 했으며,  
- 테스트 실행 결과도 수동으로 기입해야 했던  
비효율적인 운영 구조를 경험했습니다.

그래서 "작성한 테스트 케이스가 곧 자동화 시나리오가 된다면 어떨까?"라는 아이디어에서  
실행 → 검증 → 결과 반영까지 자동으로 이어지는 구조를 구현하고자 이 프로젝트를 진행하게 되었습니다.

---

## 🚀 실행 순서 요약

1. 가상환경 및 패키지 설치  
2. `.env` 설정 파일 구성  
3. Excel → `.feature` 변환  
4. 자동화 테스트 실행 (`behave`)  
5. 결과를 기존 Excel 파일에 자동 반영



### 1) 설치
```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
```

### 2) Excel → Feature 생성
```bash
python excel_to_feature.py \
  --input "../스푼_TC.xlsx" \
  --sheet "API 테스트" \
  --output "features/generated_from_excel.feature"
```

### 3) 실행
```bash
behave
```

### 4) 실행 결과를 기존 엑셀에 반영
```bash
python apply_results_to_excel.py \
  --input "../스푼_TC.xlsx" \
  --sheet "API 테스트" \
  --result_col L \
  --report reports/behave_results.xlsx \
  --output "스푼_TC_자동화적용.xlsx"
```


## 💡 사용 기술
 - Python
 - Behave (Gherkin 기반 테스트 프레임워크)


## 📂 프로젝트 구조
```bash
├── excel_to_feature.py
├── apply_results_to_excel.py
├── features/
│   └── generated_from_excel.feature
├── reports/
│   └── behave_results.xlsx
├── .env.example
├── README.md
└── requirements.txt
```



본 프로젝트는 실무 경험 기반의 테스트 자동화 개선 아이디어를 바탕으로
직접 기획, 개발, 구조 설계, 개선을 반복하며 완성한 결과물입니다.
GPT의 도움을 받아 전체 자동화 구조를 고도화했습니다.