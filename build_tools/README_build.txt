이 폴더는 "설치 파일(AutoPaperCollectorSetup.exe)을 새로 만드는 도구"입니다.
프로그램을 쓰기만 할 때는 필요 없습니다. 코드를 고쳐서 다시 배포할 때만 씁니다.

[언제 쓰나]
프로그램을 수정한 뒤, 그 수정본을 다른 PC에도 배포하고 싶을 때.

[준비물 - 처음 한 번만]
Inno Setup 설치. PowerShell에서:
    winget install JRSoftware.InnoSetup

[만드는 방법]
파일을 옮길 필요 없습니다. 이 폴더에 있는 그대로 실행하면 됩니다.

1) 프로그램 폴더의 파이썬 코드나 화면 파일을 수정합니다.
   예) webapp\templates\index.html, collect_papers_generic.py ...

2) PowerShell을 열고 이 폴더의 build.ps1 을 실행:
       powershell -ExecutionPolicy Bypass -File "이 폴더 경로\build.ps1"

   (탐색기에서 이 폴더를 연 뒤 주소창에 powershell 이라고 치고 Enter를 누르면
    이 위치에서 PowerShell이 열립니다. 그다음  .\build.ps1  실행)

3) 만들어진 AutoAutoPaperCollectorSetup.exe 는 아래 위치에 생깁니다:
       ...\auto-paper-collector\webapp\static\downloads\AutoAutoPaperCollectorSetup.exe

4) 배포하려면 GitHub 저장소의 Releases 에 새 릴리스를 만들고(태그 예: v1.0.0)
   이 파일을 첨부합니다. 별도 배포 사이트는 필요 없습니다.

[주의]
- 시험 삼아 임시 폴더에 설치했다가 제거하면, 기존에 정상 설치된 것의
  바탕화면 아이콘과 프로그램 목록 등록정보까지 함께 지워집니다.
  (설치 프로그램이 같은 AppId로 같은 프로그램이라고 판단하기 때문)
  내용을 확인만 하고 싶다면 build.ps1 실행 후 생기는 staging 폴더를 보세요.

- 자세한 설명은 저장소의 README.md / README.ko.md 를 참고하세요.
