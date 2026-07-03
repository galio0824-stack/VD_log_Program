# ARM Log Converter

## EXE 다운로드 방법 (GitHub Actions 이용)

### 1단계: GitHub 계정 만들기
- https://github.com 에서 무료 계정 생성

### 2단계: 이 폴더를 GitHub에 올리기
1. https://github.com/new 에서 새 저장소(repository) 만들기
   - Repository name: arm-log-converter (아무 이름이나 가능)
   - Public 선택
   - "Create repository" 클릭

2. 저장소 페이지에서 "uploading an existing file" 클릭
3. 이 폴더의 파일 전체를 끌어다 놓기
   - log_to_excel.py
   - .github/workflows/build.yml  ← 이 경로 그대로 올려야 함
4. "Commit changes" 클릭

### 3단계: EXE 다운로드
1. 저장소 페이지 상단의 "Actions" 탭 클릭
2. "Build Windows EXE" 워크플로우 클릭
3. 가장 최근 실행 항목 클릭
4. 하단 "Artifacts" 섹션에서 "ARM_Log_Converter" 클릭하면 zip으로 다운로드
5. 압축 풀면 ARM_Log_Converter.exe 완성!

## EXE 사용 방법
- 로그 파일을 ARM_Log_Converter.exe 위로 드래그 앤 드롭
- 또는 같은 폴더에 logs 폴더를 만들고 .log 파일을 넣은 뒤 더블클릭
- output 폴더에 결과 엑셀 파일이 생성됨
