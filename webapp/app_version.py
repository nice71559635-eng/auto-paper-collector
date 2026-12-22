"""이 프로그램의 버전과 배포 주소 — ★ 버전은 여기 한 곳에서만 고친다.

예전에는 버전 문자열이 setup.iss·index.html·tutorial.html 세 군데에 흩어져 있어서
손으로 맞춰야 했고, 실제로 전부 "1.0"에 멈춘 채 여러 번 재배포되는 일이 있었다.
이제는 이 파일만 고치면 아래가 전부 따라온다:

  - 설치 파일 버전(Windows '앱 및 기능'에 뜨는 값)  <- build.ps1이 여기서 읽어 ISCC에 넘김
  - 앱 화면 하단의 버전 표시                        <- app.py가 여기서 읽음
  - GitHub Releases에 올릴 때의 태그(v1.0.0 등)도 이 값과 맞춘다

버전 올리는 규칙(권장): 기능이 늘면 가운데 자리, 버그 수정만이면 마지막 자리를 올린다.
"""

APP_VERSION = "1.0.1"

# 이번 버전에서 무엇이 바뀌었는지 한 줄. 업데이트 알림 배너에 그대로 표시된다.
# (환경변수로 넘기면 한글이 깨지는 일이 있어, 버전과 같은 파일에 함께 둔다.)
RELEASE_NOTES = "버그 수정: 최신 Claude 앱의 Claude Code 인식, English 화면의 편수 표시"



def parse_version(text):
    """'1.10.2' -> (1, 10, 2). 문자열로 비교하면 '1.10'이 '1.9'보다 작다고 나오므로 숫자로 바꾼다.

    숫자가 아닌 조각이나 빈 값이 섞여도 죽지 않고 0으로 처리한다(알림 기능 때문에
    프로그램이 멈추는 일은 없어야 한다).
    """
    parts = []
    for chunk in str(text or "").strip().split("."):
        digits = "".join(c for c in chunk if c.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts) if parts else (0,)


def is_newer(remote, local=APP_VERSION):
    """remote 가 local 보다 높은 버전이면 True.

    자릿수가 달라도(예: '1.1' vs '1.1.0') 짧은 쪽을 0으로 채워 올바르게 비교한다.
    """
    r, l = parse_version(remote), parse_version(local)
    length = max(len(r), len(l))
    r += (0,) * (length - len(r))
    l += (0,) * (length - len(l))
    return r > l
