# -*- coding: utf-8 -*-
"""
unblock_excel.py — 다른 PC 에서 복사해 온 엑셀 파일의 '차단' 표시를 푼다.

왜 필요한가 (2026-09-04 에 이것 때문에 반나절 잡아먹었다)
    다른 PC·네트워크에서 복사한 파일에는 Windows 가 **Mark-of-the-Web**
    (`Zone.Identifier` 라는 대체 데이터 스트림)을 붙인다. 엑셀은 그런 파일을
    **보호된 보기**로 여는데, 이 상태에서는
        · 통합문서가 ROT 에는 **정상 등록**되고 (그래서 열려 있는 것처럼 보이고)
        · **모든 COM 자동화 호출이 거부**된다  → RPC_E_CALL_REJECTED (-2147418111)
    리더는 이걸 pywin32 가 삼켜 `AttributeError: Excel.Application.Workbooks` 로
    뱉기 때문에, 원인이 전혀 엉뚱해 보인다. serve.py 콘솔이 이 에러로 도배되면
    십중팔구 이것이다.

  ─────────────────────────────────────────────────────────────────────────
  차단 해제만으로는 부족할 수 있다. **엑셀에서 신뢰할 수 있는 위치도 등록**할 것:

      파일 → 옵션 → 보안 센터 → 보안 센터 설정 → 신뢰할 수 있는 위치
        → [새 위치 추가]
        → 경로: C:\\server\\web_monitor
        → **[이 위치의 하위 폴더도 신뢰할 수 있음] 체크**      ← 이게 핵심
      * C:\\server\\ 만 넣고 하위 폴더를 안 켜면 C:\\server\\web_monitor\\ 의
        파일에는 적용되지 않는다. 1차 시도가 이것 때문에 실패했다.
      * 설정 후 **엑셀을 완전히 닫았다 다시 열 것.** 신뢰 판정은 파일을 여는
        시점에 한 번만 한다 — 이미 열린 문서에는 소급 적용되지 않는다.

  같은 일을 명령줄로 하려면 (PowerShell):

      Unblock-File 'C:\\server\\web_monitor\\GlobalMM_Realtime_Monitoring_V2.xlsb'

      * 이미 열린 PowerShell 창 안에서는 `-Command` 를 붙이면 안 된다.
        `-Command` 는 powershell.exe 에 넘기는 인자라서, 창 안에서 치면
        CommandNotFoundException 이 난다.
      * cmd 에서 한 줄로 하려면:
        powershell -Command "Unblock-File 'C:\\server\\web_monitor\\*.xlsb'"
      * 차단 여부 확인:
        Get-Item '<파일>' -Stream *      → Zone.Identifier 가 보이면 차단 상태
  ─────────────────────────────────────────────────────────────────────────

사용:
    python unblock_excel.py                 # 이 스크립트가 있는 폴더를 훑는다
    python unblock_excel.py C:\\server       # 그 폴더(하위 포함)를 훑는다
    python unblock_excel.py <파일경로>       # 그 파일 하나만
    python unblock_excel.py --check         # 지우지 않고 차단된 것만 보여준다

PowerShell 이 막힌 환경에서도 되도록 파이썬 표준 기능만 쓴다.
"""

import os
import sys

# 엑셀이 보호된 보기로 여는 대상. 필요하면 늘리면 된다.
EXTS = (".xlsb", ".xlsm", ".xlsx", ".xls", ".xlam", ".xltx", ".xltm")

STREAM = ":Zone.Identifier"          # Mark-of-the-Web 이 붙는 대체 데이터 스트림


def is_blocked(path):
    """차단 표시(Zone.Identifier)가 붙어 있는지."""
    try:
        return os.path.exists(path + STREAM)
    except OSError:                   # NTFS 가 아니거나 권한 없음
        return False


def unblock(path):
    """차단 표시를 지운다. (지웠으면 True)"""
    if not is_blocked(path):
        return False
    os.remove(path + STREAM)          # 스트림만 지운다 — 원본 파일은 안 건드린다
    return True


def targets(root):
    """대상 파일 목록. 파일을 주면 그 하나, 폴더면 하위까지 훑는다."""
    if os.path.isfile(root):
        return [root]
    out = []
    for dirpath, dirnames, filenames in os.walk(root):
        # 뒤져봐야 소용없는 폴더는 건너뛴다
        dirnames[:] = [d for d in dirnames
                       if d not in (".git", "__pycache__", "log", "archive")]
        for fn in filenames:
            if fn.lower().endswith(EXTS):
                out.append(os.path.join(dirpath, fn))
    return out


def main(argv):
    check_only = "--check" in argv
    args = [a for a in argv if not a.startswith("-")]
    root = args[0] if args else os.path.dirname(os.path.abspath(__file__))

    if not os.path.exists(root):
        print(f"[unblock] 경로가 없습니다: {root}")
        return 1

    files = targets(root)
    print(f"[unblock] 대상: {root}")
    print(f"[unblock] 엑셀 파일 {len(files)}개 검사")

    blocked = [f for f in files if is_blocked(f)]
    if not blocked:
        print("[unblock] 차단된 파일 없음 — 보호된 보기 때문은 아닙니다.")
        return 0

    print(f"[unblock] 차단된 파일 {len(blocked)}개:")
    for f in blocked:
        print(f"    {f}")

    if check_only:
        print("[unblock] --check 라서 지우지 않았습니다.")
        return 0

    done, failed = 0, []
    for f in blocked:
        try:
            if unblock(f):
                done += 1
        except OSError as e:
            failed.append((f, e))

    print(f"[unblock] 해제 {done}개")
    for f, e in failed:
        print(f"    실패: {f} — {e}")
        print("           엑셀에서 그 파일이 열려 있으면 닫고 다시 실행하세요.")

    if done:
        print()
        print("  ※ 엑셀이 이미 그 파일을 열어둔 상태라면 **완전히 닫았다 다시 열어야**")
        print("     반영됩니다. 신뢰 판정은 파일을 여는 시점에 합니다.")
        print("  ※ 그래도 COM 이 거부되면 위 주석의 '신뢰할 수 있는 위치'를")
        print("     등록하세요. 하위 폴더 체크를 빠뜨리지 말 것.")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
