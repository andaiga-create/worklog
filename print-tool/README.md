# 작업일지 PDF 출력 (PC 프로그램)

- `작업일지_출력.py`: 프로그램 소스. Code.gs의 `action=export`로 일지를 받아 PDF를 만든다.
- 출력 종류: 개인별(1인 1일 1장), 일별(하루 전체를 A4 표 한 장, 작업 구분별)
- exe 만들기: GitHub Actions `print-tool exe`가 이 폴더가 바뀔 때 윈도우용 exe를 만들고 시험 출력까지 한다. 결과는 실행 기록의 Artifacts에 있다.
- 배포할 때는 exe, `읽어보세요.txt`, `작업일지_양식.xlsx`를 한 폴더에 넣는다. 양식 파일은 공개 저장소에 올리지 않는다.
