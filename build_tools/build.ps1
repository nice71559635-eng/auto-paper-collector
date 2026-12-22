# 논문 수집 자동화 - 설치 프로그램(exe) 빌드 스크립트
# 실행: installer 폴더 안에서 `powershell -ExecutionPolicy Bypass -File build.ps1`
# 결과물: webapp/static/downloads/AutoPaperCollectorSetup.exe (웹 대시보드가 그대로 서빙)

$ErrorActionPreference = "Stop"
# 콘솔에 한글이 깨져 나오지 않도록 출력 인코딩을 UTF-8로 맞춘다.
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$Root = Split-Path -Parent $PSScriptRoot  # website_version/
$InstallerDir = $PSScriptRoot             # website_version/installer/
$Staging = Join-Path $InstallerDir "staging"

Write-Host "1) staging 폴더 초기화..."
if (Test-Path $Staging) { Remove-Item $Staging -Recurse -Force }
New-Item -ItemType Directory -Path $Staging | Out-Null

Write-Host "2) 배포할 파일 복사..."
Get-ChildItem -Path $Root -Filter "*.py" -File | Copy-Item -Destination $Staging
Get-ChildItem -Path $Root -Filter "*.bat" -File | Copy-Item -Destination $Staging
Copy-Item -Path (Join-Path $Root "MD") -Destination $Staging -Recurse
Copy-Item -Path (Join-Path $Root "webapp") -Destination $Staging -Recurse
foreach ($f in "LICENSE", "README.md", "README.ko.md") {
    $fp = Join-Path $Root $f
    if (Test-Path $fp) { Copy-Item -Path $fp -Destination $Staging }
}
Get-ChildItem -Path $Staging -Recurse -Filter "__pycache__" -Directory | Remove-Item -Recurse -Force
$StagingDownloads = Join-Path $Staging "webapp\static\downloads"
if (Test-Path $StagingDownloads) { Remove-Item $StagingDownloads -Recurse -Force }

# 배포본에서 개발자 이메일을 지운다 (staging 사본만 — 내 PC의 원본 설정은 건드리지 않는다).
# 이유 두 가지:
#   ① 인스톨러는 사이트 비밀번호와 무관하게 받을 수 있어, 이메일이 공개 파일에 담겨 돌아다닌다.
#   ② 이 값은 OpenAlex에 '요청자 신원'으로 전송된다. 여러 사람이 같은 주소를 쓰면
#      그 주소가 속도 제한·차단 대상이 될 수 있다.
# 사용자는 첫 실행 때 화면에서 자기 이메일을 넣게 된다.
$CfgPath = Join-Path $Staging "pipeline_config.py"
$cfg = [System.IO.File]::ReadAllText($CfgPath)
$cfg = [regex]::Replace($cfg, '(?m)^USER_EMAIL\s*=\s*"[^"]*"', 'USER_EMAIL = ""')
[System.IO.File]::WriteAllText($CfgPath, $cfg, (New-Object System.Text.UTF8Encoding $false))
if ($cfg -notmatch 'USER_EMAIL\s*=\s*""') { throw "pipeline_config.py 의 이메일을 비우지 못했습니다(배포 중단)." }
Write-Host "   배포본 이메일 비움 (내 PC 설정은 그대로)"

# 빌드 도구(setup.iss / build.ps1) 자체도 함께 배포한다.
# 이것이 없으면 "설치본은 있는데 새 설치 파일을 만들 수 없는" 상태가 되어,
# 원본 폴더를 잃는 순간 재배포가 영영 막힌다. 크기는 8KB 남짓이라 부담이 없다.
$Tools = Join-Path $Staging "build_tools"
New-Item -ItemType Directory -Path $Tools | Out-Null
Copy-Item -Path (Join-Path $InstallerDir "setup.iss") -Destination $Tools
Copy-Item -Path (Join-Path $InstallerDir "build.ps1") -Destination $Tools
Copy-Item -Path (Join-Path $InstallerDir "README_build.txt") -Destination $Tools -ErrorAction SilentlyContinue

Write-Host "3) Inno Setup(ISCC.exe) 탐색..."
$Iscc = Get-ChildItem -Path "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe", `
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe", `
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $Iscc) {
    throw "ISCC.exe를 찾지 못했습니다. Inno Setup이 설치돼 있는지 확인하세요 (winget install JRSoftware.InnoSetup)."
}

Write-Host "4) 컴파일: $($Iscc.FullName)"
$DownloadsDir = Join-Path $Root "webapp\static\downloads"
if (-not (Test-Path $DownloadsDir)) { New-Item -ItemType Directory -Path $DownloadsDir | Out-Null }

# 버전은 webapp\app_version.py 한 곳에만 적혀 있다. 여기서 읽어 설치 파일에 넘겨야
# '코드는 1.1.0인데 설치 파일은 1.0'처럼 어긋나는 일이 생기지 않는다.
$VersionFile = Join-Path $Root "webapp\app_version.py"
# UTF-8 파일을 그대로 읽는다. Select-String 이나 환경변수를 거치면 한글이 깨져(mojibake)
# 사용자에게 보이는 '수정 내역'이 알아볼 수 없게 되는 일이 실제로 있었다.
$VersionSrc = [System.IO.File]::ReadAllText($VersionFile, [System.Text.Encoding]::UTF8)
$mv = [regex]::Match($VersionSrc, '(?m)^APP_VERSION\s*=\s*"([^"]*)"')
if (-not $mv.Success -or -not $mv.Groups[1].Value) { throw "app_version.py 에서 APP_VERSION을 읽지 못했습니다." }
$AppVersion = $mv.Groups[1].Value
$mn = [regex]::Match($VersionSrc, '(?m)^RELEASE_NOTES\s*=\s*"([^"]*)"')
$ReleaseNotes = if ($mn.Success) { $mn.Groups[1].Value } else { "" }
Write-Host "   버전: $AppVersion (app_version.py 기준)"
if ($ReleaseNotes) { Write-Host "   수정 내역: $ReleaseNotes" }

& $Iscc.FullName "/DMyAppVersion=$AppVersion" (Join-Path $InstallerDir "setup.iss")
if ($LASTEXITCODE -ne 0) { throw "설치 파일 컴파일 실패(코드 $LASTEXITCODE)." }

$Built = Join-Path $DownloadsDir "AutoPaperCollectorSetup.exe"
Write-Host "완료: $Built"

# 5) 배포 안내 — 공개판은 별도 배포 사이트 없이 GitHub Releases 에 올린다.
Write-Host ""
Write-Host "5) 배포 방법 (GitHub Releases)"
Write-Host "   1. GitHub 저장소 -> Releases -> Draft a new release"
Write-Host "   2. 태그: v$AppVersion  (webapp\app_version.py 의 APP_VERSION 과 맞춤)"
Write-Host "   3. 아래 파일을 첨부한 뒤 Publish"
Write-Host "        $Built"
if ($ReleaseNotes) { Write-Host "   릴리스 노트 예시: $ReleaseNotes" }
