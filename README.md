# 샘플견적서 자동생성기

스타벅스 샘플견적서 엑셀 파일에 점포 정보, 공사 일정, 면적 계산 결과, 공정 선택값을 자동 입력하는 오프라인 GUI 프로그램입니다.

## 주요 기능

- `.xls`, `.xlsx` 샘플견적서 파일 선택
- 점포명, 점포구분 입력
- 착공일, 준공일, 오픈일 입력 및 공사기간 자동 계산
- 1층부터 4층까지 층별 면적 입력
- 컨디먼트바 자동 계산
- 화장실 세분화 입력
- 급배수, 공조, 소방, 화장실 공정 선택
- 엑셀 결과파일 생성
- 입력값과 체크값을 남기는 히스토리 txt 자동 생성

## 실행 방법

배포용 exe는 `release` 폴더의 압축파일을 풀어서 실행합니다.

```text
release/샘플견적서_자동생성기_exe_히스토리포함.zip
```

압축을 풀고 `SampleEstimateCalculator.exe`를 더블클릭하면 됩니다.

## 개발 실행

Python이 설치된 PC에서는 아래 명령으로 실행할 수 있습니다.

```powershell
pip install -r requirements.txt
python src/starbucks_estimate_calculator.py
```

## exe 빌드

```powershell
.\build_exe.ps1
```

빌드 결과는 `dist/SampleEstimateCalculator.exe`에 생성됩니다.

## 주의사항

- Python 없이 사용하려면 `release` 폴더의 exe 배포본을 사용하세요.
- `.xls` 파일을 `.xlsx`로 변환하려면 실행 컴퓨터에 Microsoft Excel이 설치되어 있어야 합니다.
- 결과 엑셀과 히스토리 txt는 선택한 원본 엑셀 파일과 같은 폴더에 생성됩니다.
