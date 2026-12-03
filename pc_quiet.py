# -*- coding: utf-8 -*-
"""PC 가 숨 쉴 자리를 남긴다 : 메모리가 바닥이면 무거운 회차가 스스로 물러난다.

왜 생겼나 (2026-11-21 형님 지시)
--------------------------------
형님 지시: "마우스 드래그하면 맨날 뚝뚝 귾겨서 캡처 하기가 너무 불편하고 다른
작업 하기 불편한데 팝업창 띄우지 말고 전부 백그라운드에서 띄워서 작업하게
알고리즘 구현해"

★ 먼저 재고 나서 만들었다([67]) : **팝업은 우리 것이 아니었다.** 실측 2026-11-21:
  · 본체 코드에서 자식을 띄우면서 창 숨기기를 안 거치는 자리 **0곳**
    (2026-08-14 지시 [270] 이 지켜지고 있다)
  · 우리 python 은 전부 `pythonw`(콘솔 없는 실행파일)
  · 안 죽고 남은 우리 좀비 **0개**
  곧 **창을 더 숨길 자리가 없었다** : 문제 없는 것을 고치지 않는다([172]).

★ 진짜 원인은 **메모리 바닥**이었다. 같은 시각 실측:
  총 32,328MB 중 **남은 것 1,061MB**. 메모리가 차면 윈도우가 디스크로 스왑하고
  그때 마우스 드래그·화면 캡처가 끊긴다. 먹고 있던 것(합 16.3GB):
  Claude 앱 32프로세스 8,764MB · node 20개 3,262MB · 헤드리스 크롬 9개 1,861MB ·
  powershell 25개 1,553MB · conhost 99개 852MB.
  그 node·헤드리스 크롬의 명령줄에 쿠팡 경로는 **0개**였다 : 다른 프로젝트 것이다.

그래서 이 파일이 하는 일은 하나다 : **우리가 형님 작업을 방해하지 않는 것.**
남의 프로세스를 죽이지 않고([104]), 우리 회차가 **스스로 뒤로 물러난다.**

계약
----
- **판정은 한 곳이다**([162]). 회차마다 제 문턱을 적으면 언젠가 갈린다.
- ★ **못 재면 막지 않는다**([169] 를 이 자리에 맞게). 메모리를 못 읽었다고 회차를
  멈추면 **그날 대조가 조용히 안 돈다** : 물러나는 값은 형님 PC 가 잠깐 버벅이는
  것이고, 잘못 막는 값은 **업무 자료가 안 들어오는 것**이다([417] 주차 판정과 같은 방향).
- ★ **미루기만 하는 문은 없는 문과 같다**([293]·[219]). 같은 단계가 `STARVE_HOURS`
  넘게 계속 밀렸으면 **그때는 돈다** : 그리고 그 사실을 자국에 남긴다.
- ★ **사람이 지금 명령한 것은 안 막는다**(`human=True`). 형님이 치신 명령을 메모리
  때문에 거절하면 그것은 도움이 아니다.
- ★ **조용히 미루지 않는다**([169]) : 미룬 횟수·남은 메모리를 숫자로 적는다.
- **되돌리기 한 줄**: `COUPANG_PC_QUIET=0` ([126] 과 같은 보호장치).
  문턱을 바꾸려면 `COUPANG_PC_QUIET_LOW_MB`(기본 1536).

쓰는 법
-------
    python pc_quiet.py                 # 지금 PC 가 얼마나 숨 쉬고 있나
    python pc_quiet.py --reap          # 부모가 죽은 콘솔 껍데기만 본다(미리보기)
    python pc_quiet.py --reap --apply  # 실제로 거둔다

회차에서:
    import pc_quiet
    go, why = pc_quiet.check("정기점검 내용 조사")
    if not go:
        return   # 이번엔 물러난다. 자국은 pc_quiet 가 남겼다.
"""

import json
import os
import subprocess
import sys
import time
from pathlib import Path

BASE = Path(__file__).resolve().parent
MARK = BASE / "reports" / "PC조용.json"

# 남은 메모리가 이 밑이면 '바닥' : 무거운 단계는 다음 회차로.
LOW_MB = int(os.environ.get("COUPANG_PC_QUIET_LOW_MB") or 2048)
# 이 밑이면 '빠듯' : 돌긴 하되 자국에 적는다.
TIGHT_MB = LOW_MB * 2
# 같은 단계가 이 시간을 넘게 밀렸으면 그때는 돈다(굶주림).
STARVE_HOURS = float(os.environ.get("COUPANG_PC_QUIET_STARVE_H") or 6)

_ORPHAN_PS = (
    "$c = Get-CimInstance Win32_Process -Filter \"Name='conhost.exe'\"\n"
    "$res = foreach($p in $c){\n"
    "  if($null -eq (Get-Process -Id $p.ParentProcessId -ErrorAction SilentlyContinue)){\n"
    "    $me = Get-Process -Id $p.ProcessId -ErrorAction SilentlyContinue\n"
    "    if($me){ [pscustomobject]@{pid=$p.ProcessId; parent=$p.ParentProcessId;"
    " mb=[int]($me.WorkingSet64/1MB)} }\n"
    "  }\n"
    "}\n"
    "if($res){ $res | ConvertTo-Json -Compress } else { '[]' }"
)

_EATERS_PS = (
    "$g = Get-Process | Group-Object ProcessName | ForEach-Object {\n"
    "  [pscustomobject]@{name=$_.Name; n=$_.Count;"
    " mb=[int](($_.Group|Measure-Object WorkingSet64 -Sum).Sum/1MB)}\n"
    "}\n"
    "$r = $g | Sort-Object mb -Descending | Select-Object -First %d\n"
    "if($r){ $r | ConvertTo-Json -Compress } else { '[]' }"
)


def enabled():
    """사람이 껐으면 아무것도 막지 않는다([126])."""
    flag = (os.environ.get("COUPANG_PC_QUIET") or "1").strip()
    return flag not in ("0", "false", "False", "no")


def _ps(cmd, timeout=20):
    """PowerShell 한 줄. **검은 창을 절대 띄우지 않는다**([272] · 2026-08-14 지시).

    ⚠ 깃발을 **변수에 담아 `**kw` 로 넘기지 말 것.** 처음에 그렇게 썼다가 관문
      `[272]` 이 바로 잡았다 — 감사기(`tools/window_audit`)는 **이름만 읽고 값을
      계산하지 않으므로**(`[169]` — 모르는 것을 안다고 하지 않는다) 변수에 담긴
      깃발은 '모름'이 된다. 그래서 `creationflags` 를 **이 자리에 그대로 적는다.**
      · 이 파일은 콘솔 없는 부모(`pythonw`)가 부르므로, 깃발이 없으면 윈도우가
        **자식에게 새 콘솔을 할당한다** — 그 번쩍임이 형님 작업을 끊는다.
    ★ `startupinfo`(SW_HIDE)는 `proc_guard` 에서 빌린다([162]) — 못 빌리면
      `creationflags` 하나로 간다(둘 중 하나만 있어도 콘솔은 안 뜬다).
    """
    hide = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    sinfo = None
    if os.name == "nt":
        try:
            import proc_guard
            sinfo = proc_guard.background_popen_kwargs().get("startupinfo")
        except Exception:
            sinfo = None
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", cmd],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=timeout, creationflags=hide, startupinfo=sinfo,
        )
        return out.stdout or ""
    except Exception:
        return ""


def _json_rows(raw):
    """PowerShell 이 준 JSON 을 목록으로. 못 읽으면 빈 목록(지어내지 않는다)."""
    try:
        rows = json.loads((raw or "").strip() or "[]")
    except Exception:
        return []
    if isinstance(rows, dict):
        return [rows]
    return rows if isinstance(rows, list) else []


_MEM_CACHE = {"때": 0.0, "값": None}
# 이 초 안에 또 물으면 방금 잰 값을 준다. 회차 한 번 안에서 여러 번 묻기 때문이다.
MEM_CACHE_SEC = float(os.environ.get("COUPANG_PC_QUIET_CACHE_SEC") or 3)


def mem_state(fresh=False):
    """지금 메모리. 못 읽으면 `못읽음` 에 이유를 담는다([169] : 0 으로 뭉개지 않는다).

    ★ **몇 초는 캐시한다**([168] — 비싼 탐색은 캐시 검사 뒤에 온다).
      실측 2026-11-21: 이것은 PowerShell 을 한 번 띄우므로 수백 ms 가 든다.
      그런데 `check` 는 판정에 한 번, 자국에 한 번 — **한 회차에 두 번** 물었다.
      그 지연이 관문 `[209]`(동시 중복 인스턴스) 를 깨뜨렸다 : 회차 앞에 왕복을
      심으면 타이밍에 민감한 자리가 같이 흔들린다. **안 막을 때까지 비싸면 안 된다.**
    """
    now = time.time()
    if not fresh and _MEM_CACHE["값"] is not None \
            and (now - _MEM_CACHE["때"]) < MEM_CACHE_SEC:
        return _MEM_CACHE["값"]
    got = _mem_state_raw()
    _MEM_CACHE["때"], _MEM_CACHE["값"] = now, got
    return got


def _mem_state_raw():
    if os.name != "nt":
        return {"못읽음": "윈도우가 아니다"}
    raw = _ps("$o=Get-CimInstance Win32_OperatingSystem;"
              "'{0} {1}' -f [int]($o.TotalVisibleMemorySize/1024),"
              "[int]($o.FreePhysicalMemory/1024)")
    parts = raw.split()
    if len(parts) < 2:
        return {"못읽음": "Win32_OperatingSystem 을 못 읽었다"}
    try:
        total, free = int(parts[0]), int(parts[1])
    except ValueError:
        return {"못읽음": "숫자가 아니다: %r" % raw[:60]}
    if free < LOW_MB:
        verdict = "바닥"
    elif free < TIGHT_MB:
        verdict = "빠듯"
    else:
        verdict = "넉넉"
    return {"총MB": total, "남음MB": free,
            "여유율": round(free * 100.0 / max(total, 1), 1), "판정": verdict}


def _read_mark():
    try:
        return json.loads(MARK.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _write_mark(data):
    try:
        MARK.parent.mkdir(parents=True, exist_ok=True)
        tmp = MARK.with_name(MARK.name + ".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(str(tmp), str(MARK))
    except Exception:
        pass   # 자국을 못 남겨도 회차를 죽이지 않는다([169]).


def should_yield(step, weight="heavy", human=False):
    """(물러날까, 이유). 자국은 안 남긴다 : `guard` 가 남긴다([162] 한 자리).

    weight: "heavy"(Z: 스캔·엑셀 등) · "light"(읽기만). light 는 안 막는다.
    """
    if not enabled():
        return False, "사람이 껐다(COUPANG_PC_QUIET=0)"
    if human:
        return False, "형님이 지금 명령한 것이라 안 막는다"
    if weight != "heavy":
        return False, "가벼운 단계라 안 막는다"

    m = mem_state()
    if "못읽음" in m:
        # ★ 모를 때 기우는 방향 : 막지 않는다([169]·[417]).
        return False, "메모리를 못 재서 안 막는다(%s)" % m["못읽음"]
    if m["판정"] != "바닥":
        return False, "메모리 %dMB 남음(%s)" % (m["남음MB"], m["판정"])

    # 굶주림 : 계속 밀렸으면 그때는 돈다([293]·[219]).
    rec = (_read_mark().get("미룬단계") or {}).get(step) or {}
    first = rec.get("처음밀린때")
    if first:
        try:
            hours = (time.time() - float(first)) / 3600.0
        except (TypeError, ValueError):
            hours = 0.0
        if hours >= STARVE_HOURS:
            return False, ("메모리 %dMB 로 바닥이지만 이 단계가 %.1f시간 밀렸다"
                           " : 더 미루면 영영 안 돈다" % (m["남음MB"], hours))
    return True, ("메모리가 %dMB 밖에 안 남아 물러난다(한도 %dMB)"
                  " : 형님 화면이 끊기지 않게" % (m["남음MB"], LOW_MB))


def check(step, weight="heavy", human=False):
    """(돌아도 되나, 이유). 회차 단계 맨 앞에서 부른다.

    물러날 때마다 자국을 남긴다([293]) : 매일 물러나기만 하는 단계를 찾기 위해서다.
    ★ 자국을 남기는 자리는 **여기 하나다**([162]) : 두 번 부르면 횟수가 두 배로 쌓인다.
    ★ **메모리를 여기서 다시 재지 않는다**([168]). 자국에는 `should_yield` 가 이미
      잰 값만 적고, 안 쟀으면 **'안 쟀다'고 적는다**([169] — 지어내지 않는다).
      처음에 자국에 `mem_state()` 를 또 불렀더니 **안 막는 갈래에서도 PowerShell
      왕복이 생겨** 관문 `[209]` 가 깨졌다.
    """
    yielded, why = should_yield(step, weight=weight, human=human)
    cached = _MEM_CACHE["값"] if _MEM_CACHE["값"] is not None else {"안쟀다": "안 막는 갈래라 재지 않았다"}
    mark = _read_mark()
    steps = mark.setdefault("미룬단계", {})
    rec = steps.setdefault(step, {})
    now = time.time()
    if yielded:
        rec["횟수"] = int(rec.get("횟수") or 0) + 1
        rec.setdefault("처음밀린때", now)
        rec["마지막밀린때"] = now
    else:
        # 돌았으면 굶주림 시계를 되돌린다 :
        # 안 지우면 한 번 밀린 단계가 영영 '굶었다'로 남는다.
        rec.pop("처음밀린때", None)
        rec["마지막돈때"] = now
    rec["왜"] = why
    mark["마지막판정"] = {"때": time.strftime("%Y-%m-%d %H:%M:%S"), "단계": step,
                          "물러남": yielded, "왜": why, "메모리": cached}
    _write_mark(mark)
    return not yielded, why


def guard(step, weight="heavy", human=False):
    """`check` 의 앞값만 돌려준다. 자국은 `check` 한 곳이 남긴다([162]).

    ⚠ 두 번 묻지 말 것 : `check` 를 부르고 또 `guard` 를 부르면 자국이 두 번 쌓여
      '몇 번 밀렸나'가 두 배로 적힌다. 이유까지 쓸 곳은 `check` 를 쓴다.
    """
    return check(step, weight=weight, human=human)[0]


def orphan_consoles():
    """부모가 죽은 콘솔 껍데기(conhost) 목록.

    ★ 살아 있는 부모 것은 **절대 세지 않는다**([104]) : 그것을 거두면 그 창이 깨진다.
    """
    if os.name != "nt":
        return []
    return _json_rows(_ps(_ORPHAN_PS))


def reap_orphan_consoles(apply=False):
    """부모가 죽은 콘솔 껍데기만 거둔다. 업무가 없는 껍데기라 되돌릴 수 있다."""
    rows = orphan_consoles()
    got, failed = [], []
    if apply:
        for r in rows:
            pid = r.get("pid")
            if not pid:
                continue
            out = _ps("try{ Stop-Process -Id %d -Force -ErrorAction Stop; 'ok' }"
                      "catch{ 'no' }" % int(pid))
            (got if "ok" in out else failed).append(pid)
    return {"찾음": len(rows),
            "메모리MB": sum(int(r.get("mb") or 0) for r in rows),
            "거둠": got, "못거둠": failed, "적용": bool(apply)}


def big_eaters(top=6):
    """메모리를 많이 먹는 프로그램. 보여 주기만 한다 : 아무것도 죽이지 않는다."""
    if os.name != "nt":
        return []
    return _json_rows(_ps(_EATERS_PS % int(top)))


def report():
    """사람이 읽는 한 장. 숫자를 그대로 적는다([169])."""
    lines = []
    m = mem_state()
    if "못읽음" in m:
        lines.append("메모리: 못 읽었다 : %s (그래서 아무 회차도 막지 않는다)"
                     % m["못읽음"])
    else:
        lines.append("메모리: 총 %dMB 중 남음 %dMB (%.1f%%) : %s"
                     % (m["총MB"], m["남음MB"], m["여유율"], m["판정"]))
        lines.append("  한도: %dMB 밑이면 무거운 회차가 물러난다"
                     " (끄려면 COUPANG_PC_QUIET=0)" % LOW_MB)
    if not enabled():
        lines.append("  ※ 지금 꺼져 있다(COUPANG_PC_QUIET=0) : 아무것도 막지 않는다")

    orph = orphan_consoles()
    lines.append("부모가 죽은 콘솔 껍데기: %d개 · %dMB  (거두려면 --reap --apply)"
                 % (len(orph), sum(int(r.get("mb") or 0) for r in orph)))

    eaters = big_eaters()
    if eaters:
        lines.append("메모리를 많이 쓰는 것 (죽이지 않는다 · 참고만):")
        for e in eaters:
            lines.append("  %-24s %3d개 · %5dMB"
                         % (e.get("name"), e.get("n") or 0, e.get("mb") or 0))

    steps = {k: v for k, v in (_read_mark().get("미룬단계") or {}).items()
             if v.get("처음밀린때")}
    if steps:
        lines.append("지금 밀려 있는 단계:")
        for k, v in sorted(steps.items(), key=lambda x: -(x[1].get("횟수") or 0)):
            try:
                hours = (time.time() - float(v["처음밀린때"])) / 3600.0
            except (TypeError, ValueError, KeyError):
                hours = 0.0
            lines.append("  %s : %d번 · %.1f시간 (%.0f시간 넘으면 그때는 돈다)"
                         % (k, v.get("횟수") or 0, hours, STARVE_HOURS))
    else:
        lines.append("밀려 있는 단계: 없음")
    return "\n".join(lines)


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="PC 가 숨 쉴 자리를 본다")
    ap.add_argument("--reap", action="store_true",
                    help="부모가 죽은 콘솔 껍데기를 본다")
    ap.add_argument("--apply", action="store_true",
                    help="--reap 과 함께: 실제로 거둔다")
    args = ap.parse_args(argv)

    if args.reap:
        r = reap_orphan_consoles(apply=args.apply)
        if args.apply:
            print("콘솔 껍데기 %d개 중 %d개를 거뒀습니다"
                  " (못 거둔 것 %d개 · 합 %dMB 였다)"
                  % (r["찾음"], len(r["거둠"]), len(r["못거둠"]), r["메모리MB"]))
        else:
            print("부모가 죽은 콘솔 껍데기 %d개 · %dMB"
                  " : 거두려면 --apply 를 붙이십시오" % (r["찾음"], r["메모리MB"]))
        return 0

    print(report())
    return 0


if __name__ == "__main__":
    sys.exit(main())
