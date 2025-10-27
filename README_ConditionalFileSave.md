# 조건부 파일 저장 매크로 (ConditionalFileSave)

## 개요
이 VBA 매크로는 활성 엑셀 파일의 A2 셀 값과 시트 조건에 따라 자동으로 파일을 저장하는 기능을 제공합니다.

## 주요 기능

### 시나리오 1: "3-"로 시작하고 "Level"로 끝나는 경우
**조건:**
- A2 값이 "3-"로 시작
- A2 값이 "Level"로 끝남
- 시트 이름이 "보고서"

**동작:**
- 파일명: `A1값_A2값.xlsx`
- 저장 위치: `savePathonly` 경로
- 중복 처리: 같은 이름의 파일이 있으면 `_YYMMDD-HHMMSS` 형식의 타임스탬프 추가
  - 예: `보고서_3-A-Level_250127-143525.xlsx`

### 시나리오 2: "KEPC-"로 시작하는 경우
**조건:**
- A2 값이 "KEPC-"로 시작

**동작:**
- B2부터 마지막 행까지 검사
- 각 셀의 첫 번째 문자에 따라 파일 생성:
  - **T** → Top: `Query-Top-원래파일명.xlsx`
  - **P** → Plant: `Query-Plant-원래파일명.xlsx`
  - **S** → SSC: `Query-SSC-원래파일명.xlsx`
  - **F** → FCI: `Query-FCI-원래파일명.xlsx`
- 같은 prefix는 한 번만 저장 (중복 방지)
- 저장 위치: `savePathonly` 경로

## 사용 방법

### 1. VBA 코드 가져오기
1. Excel에서 `Alt + F11`을 눌러 VBA 편집기 열기
2. `파일` > `파일 가져오기` 선택
3. `ConditionalFileSave.bas` 파일 선택

### 2. 저장 경로 설정
코드에서 `savePathonly` 변수를 실제 저장할 경로로 변경:
```vba
savePathonly = "C:\Reports\"  ' 원하는 경로로 변경
```

### 3. 매크로 실행
1. `Alt + F8`을 눌러 매크로 대화상자 열기
2. `SaveFileConditionally` 선택 후 실행

또는 리본에 버튼을 추가하거나 단축키를 설정할 수 있습니다.

## 예제

### 시나리오 1 예제
**데이터:**
- A1: "월간보고서"
- A2: "3-A-Level"
- 시트명: "보고서"

**결과:**
- 최초 저장: `C:\Reports\월간보고서_3-A-Level.xlsx`
- 중복 시: `C:\Reports\월간보고서_3-A-Level_250127-143525.xlsx`

### 시나리오 2 예제
**데이터:**
- A2: "KEPC-2024-001"
- B2: "Top-Level"
- B3: "Plant-A"
- B4: "SSC-Main"
- B5: "FCI-Core"

**결과:**
- `C:\Reports\Query-Top-원본파일명.xlsx`
- `C:\Reports\Query-Plant-원본파일명.xlsx`
- `C:\Reports\Query-SSC-원본파일명.xlsx`
- `C:\Reports\Query-FCI-원본파일명.xlsx`

## 함수 설명

### SaveFileConditionally()
- 메인 함수
- A2 값과 시트명을 확인하여 적절한 시나리오 실행

### SaveScenario1()
- 시나리오 1 처리
- 파일명 생성 및 중복 체크
- 타임스탬프 추가

### SaveScenario2()
- 시나리오 2 처리
- B열 데이터 순회
- prefix별 파일 생성
- 중복 prefix 방지

### CleanFileName()
- 파일명에서 사용할 수 없는 문자 제거
- `\ / : * ? " < > |` → `_`로 변환

### EnsurePathExists()
- 저장 경로 존재 여부 확인
- 없으면 자동 생성

## 오류 처리
- 파일 저장 실패 시 오류 메시지 표시
- 경로가 없으면 자동 생성 시도
- 조건 불일치 시 안내 메시지 표시

## 주의사항
1. `savePathonly` 경로를 반드시 실제 경로로 설정해야 합니다
2. 저장 경로에 대한 쓰기 권한이 필요합니다
3. 시트명은 정확히 "보고서"여야 합니다 (대소문자 구분)
4. A1, A2 셀에 값이 있어야 합니다
5. B열의 빈 셀은 자동으로 건너뜁니다

## 커스터마이징
필요에 따라 다음을 수정할 수 있습니다:
- 저장 경로 (`savePathonly`)
- 시트명 조건 ("보고서")
- prefix 매핑 (T→Top, P→Plant 등)
- 타임스탬프 형식 (`Format(Now, "YYMMDD-HHMMSS")`)
- 파일 확장자 (`.xlsx`)
