# StatConvert
천원 등 단위 변환과 행·열·소계 합계 보정 기능을 제공하는 한국어 기반 로컬 엑셀 검수 프로그램입니다.

## 주요 기능
- 단위 구분(금액·길이·넓이·무게·부피)에 따른 원본 단위와 변환 단위 선택
- 금액, 미터법 길이·넓이·무게·부피 및 평 단위 변환
- 소수점 자릿수 선택
- 전체 숫자 범위 한 번에 선택
- 열 전체와 행 전체 합계 관계 자연어 입력
- 중간 소계 및 개별 합계 관계 지정
- 원본 엑셀은 수정하지 않고 검수용·제출용 파일 별도 생성
- 모든 처리는 로컬 PC에서 실행

## 실행
```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## 테스트
```powershell
python -m unittest -v
```

## Windows 독립 설치 프로그램 생성
1. Inno Setup 6을 설치합니다.
2. 다음 빌드 스크립트를 실행합니다.

```powershell
.\build_windows.ps1
```

스크립트는 테스트를 실행하고 PyInstaller 패키지를 생성한 뒤 Inno Setup이 설치된 경우 `build\dist\StatConvert_Setup.exe`를 생성합니다.

생성된 설치 파일은 바탕화면 및 시작 메뉴 바로가기를 만들며 프로그램 제거 기능을 제공합니다.
Excel 데이터는 외부 서버로 전송되지 않습니다.
