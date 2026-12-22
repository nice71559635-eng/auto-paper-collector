; 논문 수집 자동화 — Windows 설치 마법사 (Inno Setup)
; 빌드: installer\build.ps1 이 이 파일을 컴파일한다 (ISCC.exe 필요).
; 이미 Python이 깔려 있으면 그 단계는 건너뛰고, 나머지(라이브러리·Playwright·Chrome 버전 동기화)는
; 기존 Download_program_for_thesis.py --yes 를 그대로 호출해 재사용한다.

#define MyAppName "Auto Paper Collector"
; 버전은 build.ps1 이 webapp\app_version.py 에서 읽어 /DMyAppVersion=... 으로 넘겨준다.
; 여기 적힌 값은 ISCC를 직접 손으로 돌릴 때만 쓰이는 예비값이다(정상 빌드에서는 덮어써짐).
#ifndef MyAppVersion
  #define MyAppVersion "0.0-manual"
#endif
#define MyAppPublisher "DONGHYUN HAN"
#define MyAppExeName "실행.bat"
#define StagingDir "staging"

[Setup]
AppId={{7A7D4820-2D41-4E91-9A81-BC75997F8968}
; ↑ 원본 앱과 다른 AppId — 같은 PC에 원본이 설치돼 있어도 서로 덮어쓰거나 지우지 않는다.
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={userpf}\AutoPaperCollector
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\webapp\static\downloads
OutputBaseFilename=AutoPaperCollectorSetup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
SetupIconFile=..\webapp\static\app_icon.ico
UninstallDisplayIcon={app}\webapp\static\app_icon.ico

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "바탕화면에 바로가기 만들기"; GroupDescription: "추가 아이콘:"

[Files]
; 프로그램 본체 — 업데이트할 때마다 최신으로 덮어쓴다. (설정 파일만 예외로 뺀다)
Source: "{#StagingDir}\*"; DestDir: "{app}"; Excludes: "pipeline_config.py"; Flags: ignoreversion recursesubdirs createallsubdirs

; 설정 파일은 '없을 때만' 설치한다(onlyifdoesntexist).
; 여기에 사용자가 화면에서 입력한 주제·키워드·목표 편수·이메일이 저장되므로,
; 덮어쓰면 업데이트할 때마다 설정이 초기화된다. 첫 설치 때만 기본값을 깔아준다.
Source: "{#StagingDir}\pipeline_config.py"; DestDir: "{app}"; Flags: onlyifdoesntexist

; IconFilename을 지정하지 않으면 .bat의 기본 아이콘(톱니바퀴)이 쓰여 '설정'처럼 보인다.
[Icons]
Name: "{group}\Auto Paper Collector"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\webapp\static\app_icon.ico"
Name: "{autodesktop}\Auto Paper Collector"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\webapp\static\app_icon.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "설치 후 바로 실행 (Launch now)"; Flags: postinstall nowait skipifsilent shellexec

[Code]
var
  EnvPage: TOutputProgressWizardPage;

function PythonOnPath(): Boolean;
var
  ResultCode: Integer;
begin
  { `where python` 을 쓰면 안 된다. Windows 10/11 은 Python 이 설치돼 있지 않아도
    Microsoft Store 로 유도하는 0바이트짜리 껍데기 python.exe 를
    %LOCALAPPDATA%\Microsoft\WindowsApps 에 넣어 PATH 에 노출시킨다.
    그래서 where 는 Python 이 없는 PC 에서도 성공하고, 설치 프로그램이 "Python 있음"으로
    잘못 판단해 안내를 건너뛴다(실제로 그 사고가 있었다).
    껍데기는 실행하면 실패(코드 9009)하므로, 직접 실행해 보고 판단해야 정확하다. }
  Result := Exec('cmd.exe', '/c python --version >nul 2>nul', '', SW_HIDE,
    ewWaitUntilTerminated, ResultCode) and (ResultCode = 0);
end;

function WingetAvailable(): Boolean;
var
  ResultCode: Integer;
begin
  Result := Exec('cmd.exe', '/c winget --version >nul 2>nul', '', SW_HIDE,
    ewWaitUntilTerminated, ResultCode) and (ResultCode = 0);
end;

function InstallPythonViaWinget(): Boolean;
var
  ResultCode: Integer;
begin
  { 크롬을 winget 으로 무인 설치하는 기존 방식(Download_program_for_thesis.py)과 동일하게 맞춘다.
    --override 로 공식 설치 관리자 옵션을 직접 지정하는 이유는 PrependPath=1 때문이다.
    이 값이 없으면 Python 은 깔리지만 PATH 에 등록되지 않아 `python` 명령을 못 찾고,
    결국 사용자가 겪었던 것과 똑같은 증상이 된다(설치 화면의 'Add python.exe to PATH'와 같은 뜻). }
  Result := Exec('cmd.exe',
    '/c winget install --id Python.Python.3.12 --exact --silent ' +
    '--accept-source-agreements --accept-package-agreements ' +
    '--override "/quiet InstallAllUsers=0 PrependPath=1 Include_pip=1"',
    '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0);
end;

function FindPythonExe(): String;
var
  Bases: array[0..1] of String;
  Vers: array[0..4] of String;
  i, j: Integer;
  Candidate: String;
begin
  { 방금 설치한 Python 은 PATH 로 찾을 수 없다. 설치 프로그램은 시작할 때의 환경변수를
    그대로 들고 있어서, 설치 도중에 바뀐 PATH 가 이 프로세스에는 반영되지 않기 때문이다.
    그래서 알려진 설치 위치를 직접 뒤진다. (사용자가 나중에 바탕화면 아이콘으로 실행할 때는
    새 프로세스라 PATH 가 정상 반영되므로 문제가 없다.) }
  Result := '';
  Bases[0] := ExpandConstant('{localappdata}') + '\Programs\Python\Python';
  Bases[1] := 'C:\Program Files\Python';
  Vers[0] := '313'; Vers[1] := '312'; Vers[2] := '311'; Vers[3] := '310'; Vers[4] := '314';
  for i := 0 to 1 do
    for j := 0 to 4 do
    begin
      Candidate := Bases[i] + Vers[j] + '\python.exe';
      if FileExists(Candidate) then
      begin
        Result := Candidate;
        Exit;
      end;
    end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  ResultCode: Integer;
  HasPython: Boolean;
  SetupCode: Integer;
  PyCmd: String;
  PyExe: String;
begin
  if CurStep = ssPostInstall then
  begin
    EnvPage := CreateOutputProgressPage('환경 설정',
      '이 PC에 필요한 프로그램이 이미 있으면 건너뛰고, 없는 것만 설치합니다.');
    EnvPage.Show;
    SetupCode := 0;
    PyCmd := 'python';
    try
      EnvPage.SetText('Python 설치 여부 확인 중...', '');
      EnvPage.SetProgress(10, 100);
      HasPython := PythonOnPath();

      { 없으면 직접 설치한다 — 사용자가 python.org에 가서 손으로 깔게 만들지 않는 것이 목표다. }
      if not HasPython and WingetAvailable() then
      begin
        EnvPage.SetText('Python 설치 중...',
          'Python이 없어 자동으로 설치합니다. 몇 분 걸릴 수 있으니 기다려 주세요.');
        EnvPage.SetProgress(20, 100);
        InstallPythonViaWinget();

        { 설치 직후에는 이 프로세스의 PATH 에 반영되지 않으므로 실제 파일 경로를 찾아 쓴다. }
        PyExe := FindPythonExe();
        if PyExe <> '' then
        begin
          HasPython := True;
          PyCmd := '"' + PyExe + '"';
        end
        else
          HasPython := PythonOnPath();   { 혹시 PATH 로 잡히면 그것도 인정 }
      end;

      if HasPython then
      begin
        EnvPage.SetText('라이브러리 · Playwright · Chrome 버전 확인/설치 중...',
          '처음 설치라면 몇 분 정도 걸릴 수 있습니다. (이미 설치된 항목은 자동으로 건너뜁니다)');
        EnvPage.SetProgress(60, 100);
        Exec('cmd.exe', '/c ' + PyCmd + ' "' + ExpandConstant('{app}') +
          '\Download_program_for_thesis.py" --yes', ExpandConstant('{app}'), SW_HIDE,
          ewWaitUntilTerminated, SetupCode);
        EnvPage.SetProgress(100, 100);
      end;
    finally
      EnvPage.Hide;
    end;

    { 안내창은 진행 페이지를 닫은 뒤에 띄운다(페이지를 두 번 Hide 하지 않기 위함). }
    if not HasPython then
    begin
      { 진행바 문구로만 알리면 곧 사라져 놓치기 쉽다. 이 단계를 놓치면 프로그램이 아예
        실행되지 않으므로, 확인을 눌러야 넘어가는 창으로 확실히 알린다. }
      MsgBox('Python 자동 설치가 되지 않았습니다.' + #13#10#13#10 +
             '직접 설치해 주세요:' + #13#10 +
             '1) 곧 열리는 python.org에서 Python 3.10 이상을 내려받아 설치' + #13#10 +
             '2) 설치 화면 맨 아래 "Add python.exe to PATH"를 반드시 체크' + #13#10 +
             '3) 설치가 끝나면 이 설치 파일을 한 번 더 실행' + #13#10 +
             '   (그래야 필요한 라이브러리까지 자동으로 준비됩니다)',
             mbInformation, MB_OK);
      ShellExec('open', 'https://www.python.org/downloads/', '', '', SW_SHOWNORMAL, ewNoWait, ResultCode);
    end
    else if SetupCode <> 0 then
    begin
      { 준비 작업이 실패해도 예전에는 아무 말 없이 넘어가, 사용자는 정상 설치된 줄 알고
        나중에 엉뚱한 오류를 만났다. 실패하면 그 자리에서 알린다. }
      MsgBox('필요한 라이브러리 설치가 완료되지 못했습니다(코드 ' + IntToStr(SetupCode) + ').' + #13#10#13#10 +
             '인터넷 연결을 확인한 뒤, 설치 폴더의 "진단_실행.bat"을 실행해 원인을 확인하거나' + #13#10 +
             '이 설치 파일을 다시 한 번 실행해 주세요.',
             mbError, MB_OK);
    end;
  end;
end;
