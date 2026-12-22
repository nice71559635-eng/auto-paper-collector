"""파이프라인 자동 실행기(오케스트레이터).

이 파일 하나만 실행하면 아래 SCRIPTS에 적힌 순서대로 파이썬 스크립트를
자동으로 하나씩 실행한다. 앞 스크립트가 끝나야 다음 스크립트를 실행하고,
어느 하나가 오류(0이 아닌 종료코드)로 끝나면 거기서 멈춘다.

실행 (이 파일이 어느 폴더에 있든, 같은 폴더의 스크립트를 찾아 실행함):
    python run_pipeline.py
    또는  python <이 파일의 전체경로>
"""
import subprocess
import sys
import time
from pathlib import Path

# 이 스크립트가 있는 폴더를 자동으로 기준 폴더로 사용한다.
# → 폴더를 통째로 옮기거나 이름을 바꿔도 경로가 자동으로 최신화되어 그대로 작동한다.
BASE = Path(__file__).resolve().parent

# 여기에 실행할 스크립트를 원하는 순서대로 적는다. (인자가 필요하면 뒤에 띄어쓰기로 추가)
# 줄 앞에 #을 붙이면 그 스크립트는 실행하지 않는다.
SCRIPTS = [
    "collect_papers_generic.py",
    "collect_pdfs_generic.py",
    # "collect_pdfs.py --use-browser",   # requests 실패분을 브라우저로 재시도하려면 이 줄 사용
     "collect_pdfs_landing_generic.py",
     "merge_and_update_generic.py",
     "download_oa_pdf_generic.py",
]


def main():
    print("=" * 60)
    print("파이프라인 자동 실행 시작")
    print("=" * 60)
    start_all = time.time()

    for i, entry in enumerate(SCRIPTS, start=1):
        parts = entry.split()
        script_path = BASE / parts[0]
        extra_args = parts[1:]

        if not script_path.exists():
            print(f"\n[오류] '{script_path}' 파일이 없어 중단합니다.")
            sys.exit(1)

        print(f"\n{'='*60}")
        print(f"[{i}/{len(SCRIPTS)}] 실행: {entry}")
        print(f"{'='*60}")
        start = time.time()

        # 같은 파이썬으로 자식 프로세스 실행. 출력/입력은 현재 콘솔에 그대로 연결.
        result = subprocess.run([sys.executable, str(script_path), *extra_args])
        elapsed = time.time() - start

        if result.returncode != 0:
            print(f"\n[중단] '{entry}' 이(가) 오류(exit {result.returncode})로 종료되었습니다.")
            print("       이후 스크립트는 실행하지 않습니다.")
            sys.exit(result.returncode)

        print(f"\n[완료] '{entry}'  (소요 {elapsed:.1f}초)")

    total = time.time() - start_all
    print(f"\n{'='*60}")
    print(f"전체 파이프라인 완료  (총 {total:.1f}초 / {total/60:.1f}분)")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
