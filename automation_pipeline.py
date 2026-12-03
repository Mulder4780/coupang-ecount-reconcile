# -*- coding: utf-8 -*-
"""Incremental, event-driven source -> app DB -> Excel archive automation.

KakaoTalk is the only intentionally human-fed source: the user or Ryu Ji-young
exports a text file and drops/uploads it.  Band and ERP collectors still obey
their login boundary, but every step after authenticated collection is fully
automatic and idempotent.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import tempfile
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Mapping, Optional, Sequence, Tuple

from app_store import AppStore, default_store
from archive_export import ArchiveExporter, COVERAGE_CONTRACT_VERSION
import pid_alive


ROOT = Path(__file__).resolve().parent
REPORT_DIR = ROOT / "reports"
STATE_PATH = REPORT_DIR / "automation_pipeline_state.json"
LOCK_PATH = REPORT_DIR / ".automation_pipeline.lock"
KAKAO_DROP = ROOT / "kakao" / "dropbox"
MAX_KAKAO_BYTES = 30_000_000
PIPELINE_VERSION = 1

StageRunner = Callable[[str, Sequence[str], int], Mapping[str, Any]]


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _newest_iso(*values: Any) -> Optional[str]:
    """Return the newest valid timestamp without moving freshness backwards."""

    parsed: List[Tuple[datetime, str]] = []
    for value in values:
        if not value:
            continue
        try:
            stamp = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
            if stamp.tzinfo is None:
                stamp = stamp.replace(tzinfo=timezone.utc)
            parsed.append((stamp.astimezone(timezone.utc), str(value)))
        except (TypeError, ValueError):
            continue
    return max(parsed, key=lambda item: item[0])[1] if parsed else None


def _atomic_json(path: Path, payload: Mapping[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(f".{path.name}.{os.getpid()}.tmp")
    with temp.open("w", encoding="utf-8", newline="") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=1, default=str)
        handle.flush()
        os.fsync(handle.fileno())
    os.replace(temp, path)


def _read_json(path: Path, default: Any) -> Any:
    try:
        with path.open(encoding="utf-8") as handle:
            value = json.load(handle)
        return value
    except (OSError, ValueError, TypeError):
        return default


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_name(name: str) -> str:
    base = os.path.basename(str(name or "").replace("\x00", ""))
    base = re.sub(r"[^0-9A-Za-z._()\-가-힣 ]+", "_", base).strip(" .")
    return (base or "KakaoTalk_upload.txt")[:180]


def submit_kakao_file(
    filename: str,
    data: bytes,
    *,
    drop_dir: Optional[os.PathLike[str] | str] = None,
) -> Dict[str, Any]:
    """Atomically enqueue one Kakao export; identical content is a no-op."""

    if not isinstance(data, (bytes, bytearray)) or not data:
        raise ValueError("카카오톡 파일 내용이 비었습니다")
    if len(data) > MAX_KAKAO_BYTES:
        raise ValueError("카카오톡 파일은 30MB 이하여야 합니다")
    safe = _safe_name(filename)
    if Path(safe).suffix.lower() != ".txt":
        raise ValueError("카카오톡 내보내기 .txt 파일만 등록할 수 있습니다")
    raw = bytes(data)
    # Reject obvious binary uploads early, without requiring one exact Kakao
    # version/locale string that could change later.
    if b"\x00" in raw[:4096]:
        raise ValueError("텍스트 파일이 아닙니다")
    digest = _sha256_bytes(raw)
    target_dir = Path(drop_dir or KAKAO_DROP)
    target_dir.mkdir(parents=True, exist_ok=True)
    for existing in target_dir.glob("*.txt"):
        try:
            if _sha256_file(existing) == digest:
                return {
                    "ok": True,
                    "duplicate": True,
                    "path": str(existing),
                    "sha256": digest,
                    "size": len(raw),
                }
        except OSError:
            continue
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    target = target_dir / f"{stamp}_{safe}"
    temp = target.with_name(f".{target.name}.{os.getpid()}.tmp")
    with temp.open("wb") as handle:
        handle.write(raw)
        handle.flush()
        os.fsync(handle.fileno())
    os.replace(temp, target)
    return {
        "ok": True,
        "duplicate": False,
        "path": str(target),
        "sha256": digest,
        "size": len(raw),
    }


def _pid_alive(
    pid: int,
    born_before: Optional[float] = None,
    pid_started_at: Optional[float] = None,
) -> bool:
    """Conservative shared PID verdict: only a certain death is reclaimable."""

    # Windows ``os.kill(pid, 0)`` is not the process-liveness contract used by
    # the rest of this project.  ``pid_alive`` checks the actual exit code and
    # deliberately returns None when access/API state is inconclusive.  A live
    # owner's lock is more valuable than an eager retry, so unknown means live.
    # ``born_before`` (잠금이 쓰인 시각): 그보다 뒤에 태어난 프로세스는 pid 가
    # 재사용된 남이다 — 번호만 보고 살아 있다고 오판하지 않는다(검증 [210]).
    return pid_alive.owner_alive(
        pid, pid_started_at=pid_started_at, born_before=born_before
    ) is not False


def pipeline_lock_status(path: Path = LOCK_PATH) -> Dict[str, Any]:
    """Read and verify the current pipeline lock without changing it.

    New lock lines are ``pid claim_time token run_id pid_started_at``.  The
    fifth field is optional so four-field locks already on disk remain valid.
    """
    lock_path = Path(path)
    try:
        words = lock_path.read_text(encoding="ascii").split()
        stat = lock_path.stat()
    except FileNotFoundError:
        return {"exists": False, "alive": False, "path": str(lock_path)}
    except OSError:
        return {"exists": True, "alive": None, "path": str(lock_path)}
    try:
        owner_pid = int(words[0]) if words else 0
    except (TypeError, ValueError):
        owner_pid = 0
    try:
        claimed_at = float(words[1]) if len(words) >= 2 else stat.st_mtime
    except (TypeError, ValueError):
        claimed_at = stat.st_mtime
    try:
        owner_started_at = float(words[4]) if len(words) >= 5 else None
    except (TypeError, ValueError):
        owner_started_at = None
    verdict = (
        pid_alive.owner_alive(
            owner_pid,
            pid_started_at=owner_started_at,
            born_before=claimed_at,
        )
        if owner_pid > 0
        else None
    )
    return {
        "exists": True,
        "alive": verdict,
        "pid": owner_pid,
        "claimed_at": claimed_at,
        "pid_started_at": owner_started_at,
        "token": words[2] if len(words) >= 3 else "",
        "run_id": words[3] if len(words) >= 4 else "",
        "age_seconds": max(0.0, time.time() - stat.st_mtime),
        "path": str(lock_path),
    }


def daily_run_lock_status(path: Path) -> Dict[str, Any]:
    """Verify the daily reconciliation owner without reclaiming its lock."""

    lock_path = Path(path)
    try:
        owner = json.loads(lock_path.read_text(encoding="utf-8"))
        stat = lock_path.stat()
    except FileNotFoundError:
        return {"exists": False, "alive": False, "path": str(lock_path)}
    except (OSError, ValueError, TypeError):
        return {"exists": True, "alive": None, "path": str(lock_path)}
    try:
        started_at = datetime.fromisoformat(str(owner.get("started_at") or "")).timestamp()
    except (TypeError, ValueError):
        started_at = stat.st_mtime
    try:
        pid = int(owner.get("pid") or 0)
    except (TypeError, ValueError):
        pid = 0
    verdict = (
        pid_alive.owner_alive(
            pid,
            pid_started_at=owner.get("pid_started_at"),
            born_before=started_at,
        )
        if pid > 0
        else None
    )
    return {"exists": True, "alive": verdict, "pid": pid, "path": str(lock_path)}


class LockOwnershipLost(RuntimeError):
    """The current round no longer owns the lock capability."""


class PipelineLock:
    def __init__(self, path: Path) -> None:
        self.path = path
        self.owned = False
        self.token: Optional[str] = None
        self.run_id: Optional[str] = None
        self.pid_started_at: Optional[float] = None

    def _owner_words(self) -> Tuple[int, str, str, Optional[float]]:
        status = pipeline_lock_status(self.path)
        return (
            int(status.get("pid") or 0),
            str(status.get("token") or ""),
            str(status.get("run_id") or ""),
            status.get("pid_started_at"),
        )

    def acquire(self, run_id: str) -> Optional[str]:
        run_id = str(run_id or "").strip()
        if not run_id:
            raise ValueError("pipeline run_id is required")
        self.path.parent.mkdir(parents=True, exist_ok=True)
        owner_identity = pid_alive.identity()
        owner_started_at = owner_identity.get("pid_started_at")
        for _attempt in range(2):
            token = uuid.uuid4().hex
            try:
                fd = os.open(self.path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="ascii") as handle:
                    fields = [str(os.getpid()), f"{time.time():.3f}", token, run_id]
                    if owner_started_at is not None:
                        fields.append(f"{float(owner_started_at):.7f}")
                    handle.write(" ".join(fields) + "\n")
                    handle.flush()
                    os.fsync(handle.fileno())
                self.owned = True
                self.token = token
                self.run_id = run_id
                self.pid_started_at = owner_started_at
                return token
            except FileExistsError:
                status = pipeline_lock_status(self.path)
                pid = int(status.get("pid") or 0)
                age = float(status.get("age_seconds") or 999999)
                if pid and status.get("alive") is not False:
                    return None
                if age < 60:
                    return None
                try:
                    self.path.unlink()
                except OSError:
                    return None
        return None

    def is_owner(self, token: Optional[str], run_id: Optional[str]) -> bool:
        if not self.owned or not token or not run_id:
            return False
        pid, disk_token, disk_run_id, disk_started_at = self._owner_words()
        return (
            pid == os.getpid()
            and pid_alive.owner_alive(
                pid,
                pid_started_at=disk_started_at,
            ) is True
            and (
                self.pid_started_at is None
                or disk_started_at is None
                or abs(float(self.pid_started_at) - float(disk_started_at))
                <= pid_alive.FINGERPRINT_TOLERANCE_S
            )
            and token == self.token == disk_token
            and run_id == self.run_id == disk_run_id
        )

    def heartbeat(self, token: Optional[str], run_id: Optional[str]) -> bool:
        if not self.is_owner(token, run_id):
            self.owned = False
            return False
        try:
            os.utime(self.path, None)
            return True
        except OSError:
            return False

    def release(self, token: Optional[str], run_id: Optional[str]) -> bool:
        if not self.is_owner(token, run_id):
            self.owned = False
            self.token = None
            self.run_id = None
            self.pid_started_at = None
            return False
        released = False
        try:
            self.path.unlink()
            released = True
        except OSError:
            released = False
        self.owned = False
        self.token = None
        self.run_id = None
        self.pid_started_at = None
        return released


def _metadata_signature(paths: Iterable[Path]) -> Tuple[str, Optional[float], int]:
    rows: List[Tuple[str, int, int]] = []
    latest: Optional[float] = None
    for path in paths:
        try:
            stat = path.stat()
        except OSError:
            continue
        rows.append((str(path), int(stat.st_mtime_ns), int(stat.st_size)))
        latest = stat.st_mtime if latest is None else max(latest, stat.st_mtime)
    rows.sort()
    digest = hashlib.sha256(
        json.dumps(rows, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ).hexdigest()
    return digest, latest, len(rows)


def _local_files(folder: Path, pattern: str) -> List[Path]:
    try:
        return [path for path in folder.glob(pattern) if path.is_file()]
    except OSError:
        return []


def _unique_paths(paths: Iterable[Path]) -> List[Path]:
    """Return existing candidates once without touching their contents."""

    found: Dict[str, Path] = {}
    for raw in paths:
        path = Path(raw)
        try:
            key = str(path.resolve()).lower()
        except OSError:
            key = str(path.absolute()).lower()
        found.setdefault(key, path)
    return list(found.values())


def _content_marker_signature(paths: Iterable[Path]) -> Tuple[str, Optional[float], int]:
    """Fingerprint deterministic semantic outputs by bytes, never by rewrite time.

    Some collectors rewrite their derived JSON even when the underlying ERP rows
    did not change.  Metadata-only fingerprints therefore made the pipeline
    trigger itself forever.  A content digest is safe for the small deterministic
    markers used here: an identical rewrite stays identical, while a real row
    change still wakes the pipeline.
    """

    rows: List[Tuple[str, str, int]] = []
    latest: Optional[float] = None
    for path in _unique_paths(paths):
        try:
            stat = path.stat()
            digest = hashlib.sha256(path.read_bytes()).hexdigest()
        except OSError:
            continue
        rows.append((path.name.lower(), digest, int(stat.st_size)))
        latest = stat.st_mtime if latest is None else max(latest, stat.st_mtime)
    rows.sort()
    digest = hashlib.sha256(
        json.dumps(rows, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ).hexdigest()
    return digest, latest, len(rows)


def _kakao_applied_signature(path: Path) -> Tuple[str, Optional[float], int]:
    """Semantic Kakao history signal, ignoring the timestamp of repeated runs."""

    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
        latest = path.stat().st_mtime
    except (OSError, ValueError, TypeError):
        return hashlib.sha256(b"[]").hexdigest(), None, 0
    names = sorted(
        {
            Path(str(name)).name.lower()
            for run in payload if isinstance(payload, list) and isinstance(run, Mapping)
            for name in (run.get("받은파일") or [])
            if str(name).lower().endswith(".txt")
        }
    )
    digest = hashlib.sha256(
        json.dumps(names, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ).hexdigest()
    return digest, latest, len(names)


def _combine_signatures(*parts: Tuple[str, Optional[float], int]) -> Tuple[str, Optional[float], int]:
    rows = [(signature, int(count)) for signature, _latest, count in parts]
    latest_values = [latest for _signature, latest, _count in parts if latest is not None]
    return (
        hashlib.sha256(
            json.dumps(rows, separators=(",", ":")).encode("utf-8")
        ).hexdigest(),
        max(latest_values) if latest_values else None,
        sum(int(count) for _signature, _latest, count in parts),
    )


def _band_input_files(root: Path) -> List[Path]:
    """Only browser/API input dumps; canonical cache outputs are not inputs."""

    cache = root / "band" / "cache"
    return _unique_paths(
        [*_local_files(cache, "dump_*.json"), *_local_files(cache, "raw*.json")]
    )


def _erp_drop_files(root: Path, *, include_user_drop: bool) -> List[Path]:
    """Cheap ERP intake edges only; never recurse through the 160k-file archive."""

    files: List[Path] = []
    for suffix in ("*.xlsx", "*.xlsm", "*.xls", "*.csv"):
        files.extend(_local_files(root / "inbox", suffix))
    if include_user_drop:
        try:
            import source_dirs as _source_dirs

            for folder in _source_dirs.upload_dirs():
                for suffix in ("*.xlsx", "*.xlsm", "*.xls", "*.csv"):
                    files.extend(_local_files(Path(folder), suffix))
        except Exception:
            pass
    return _unique_paths(files)


def _desktop_download_files(pattern: str) -> List[Path]:
    home = Path.home()
    folders = (
        home / "Desktop",
        home / "Downloads",
        home / "OneDrive" / "Desktop",
        home / "OneDrive" / "바탕 화면",
    )
    found: Dict[str, Path] = {}
    cutoff = time.time() - 7 * 86400
    for folder in folders:
        for path in _local_files(folder, pattern):
            try:
                if path.stat().st_mtime >= cutoff:
                    found[str(path.resolve()).lower()] = path
            except OSError:
                continue
    return list(found.values())


def _desktop_band_dumps() -> List[Path]:
    """다운로드의 밴드 덤프 — 제 이름(`dump_*.json`)과 이름 없는 `.tmp` 둘 다([451]).

    앱 내장 브라우저는 덤프를 `<uuid>.tmp` 로 남긴다(2026-09-21 실측). 신호가 이름만
    보면 그 회차는 깨어나지도 않고 **조용히** 넘어간다([165]). 내용 판정은
    `download_intake.tmp_band_dump` 한 곳에서 빌린다([162]) — 못 빌리면 옛 동작 그대로다.
    """
    files = _desktop_download_files("dump_*.json")
    try:
        from download_intake import tmp_band_dump
    except Exception:  # noqa: BLE001 - 빌리지 못하면 이름으로 찾던 옛 동작만 남긴다
        return files
    files.extend(p for p in _desktop_download_files("*.tmp") if tmp_band_dump(p))
    return files


def _user_drop_enabled(root: Path = ROOT) -> bool:
    """사람이 브라우저로 내려받는 폴더(바탕화면·다운로드)를 볼 것인가.

    ★ 판정을 한 곳에 둔다([162]) — 신호를 만드는 쪽과 그것을 옮기는 단계를 고르는
      쪽이 **서로 다르게 판단하면**, 신호에는 잡히는데 옮기는 단계는 안 붙는
      2026-08-26 사고가 모양만 바꿔 되풀이된다.
    """
    return (
        Path(root).resolve() == ROOT.resolve()
        and os.environ.get("CSOS_SYNTHETIC") != "1"
        and os.environ.get("COUPANG_SYNTHETIC_MODE") != "1"
    )


def source_signals(root: Path = ROOT) -> Dict[str, Dict[str, Any]]:
    include_user_drop = _user_drop_enabled(root)
    kakao_files = _local_files(root / "kakao" / "dropbox", "*.txt")
    if include_user_drop:
        kakao_files.extend(_desktop_download_files("KakaoTalk*.txt"))
    kakao_files = _unique_paths(kakao_files)
    # The full canonical folder can contain years of cumulative exports and is
    # a network share.  Scanning it every five minutes took over 30 seconds.
    # The apply history already records which canonical files were absorbed;
    # fingerprint its normalized filenames and watch only the live intake edge.
    kakao_sig, kakao_latest, kakao_count = _combine_signatures(
        _metadata_signature(kakao_files),
        _kakao_applied_signature(root / "reports" / "카톡_반영회차.json"),
    )
    # Canonical ``84789192.json`` / ``90610953.json`` are outputs of
    # convert_dump.  Watching them made every successful run look like a new
    # input.  Only raw browser/API dumps belong to the change signal.
    band_files = _band_input_files(root)
    if include_user_drop:
        band_files.extend(_desktop_band_dumps())
    band_sig, band_latest, band_count = _metadata_signature(band_files)
    # Intake status JSON and reconciliation CSV are pipeline outputs and carry
    # a fresh timestamp on every run.  They must never be used as input clocks.
    # The sales index is deterministic business content, so hash its bytes and
    # combine it with the actual intake edges instead of its mtime.
    erp_files = _erp_drop_files(root, include_user_drop=include_user_drop)
    from erp_sales_index import CANON_INDEX_NAME   # 정본 이름은 한 곳([162])
    erp_content_markers = [root / "reports" / CANON_INDEX_NAME]
    erp_name = re.compile(
        r"(?i)^(?:[A-Za-z0-9]{12,20}|E[A-Z]*\d{3,6}[A-Z]?|ECTAX\d+[A-Z]?)\.xlsx$"
    )
    if include_user_drop:
        erp_files.extend(
            path for path in _desktop_download_files("*.xlsx") if erp_name.fullmatch(path.name)
        )
    erp_files = _unique_paths(erp_files)
    erp_sig, erp_latest, erp_count = _combine_signatures(
        _metadata_signature(erp_files),
        _content_marker_signature(erp_content_markers),
    )

    def row(signature: str, latest: Optional[float], count: int) -> Dict[str, Any]:
        return {
            "fingerprint": signature,
            "latest_mtime": (
                datetime.fromtimestamp(latest, timezone.utc).isoformat(timespec="seconds")
                if latest
                else None
            ),
            "count": count,
        }

    return {
        "kakao": {**row(kakao_sig, kakao_latest, kakao_count), "files": [str(p) for p in kakao_files]},
        "band": row(band_sig, band_latest, band_count),
        "erp": row(erp_sig, erp_latest, erp_count),
    }


def _real_stage_runner(name: str, args: Sequence[str], timeout: int) -> Dict[str, Any]:
    from proc_guard import run_tree

    env = dict(os.environ)
    env.update(
        {
            "PYTHONIOENCODING": "utf-8",
            "PYTHONUTF8": "1",
            "COUPANG_UNATTENDED": "1",
        }
    )
    result = run_tree(
        [sys.executable, *map(str, args)],
        cwd=str(ROOT),
        env=env,
        timeout=timeout,
        drain_timeout=30,
        output_limit=160_000,
    )
    output = "\n".join(part for part in (result.stdout or "", result.stderr or "") if part)
    return {
        "name": name,
        "ok": result.returncode == 0 and not result.timed_out,
        "returncode": int(result.returncode),
        "timed_out": bool(result.timed_out),
        "stuck_pid": int(result.stuck_pid or 0),
        "summary": "\n".join([line for line in output.splitlines() if line.strip()][-12:])[-3000:],
    }


_STAGE_REASON_MAX = 400


#: 한 회차에 몇 번까지 공유폴더를 찔러 보나.  죽은 Z: 는 `isdir` 한 번이
#: 40~156초라([443]) 여러 번 물면 그 회차를 더 밀어낸다.
_SHARE_PROBE_MAX = 2
_SHARE_SLOW_MS = 60_000          # 이보다 오래 걸린 단계 뒤에만 잰다
_SHARE_PROBES = 0


def _share_note(stage: Mapping[str, Any]) -> str:
    """느리게 죽은 단계 뒤에 '그때 공유폴더 응답' 을 한 줄 붙인다.

    ★ 무엇이 있었나 (2026-08-27 실측).  `밴드 앱 DB 신규·변경등록` 이
      **636회** `시간초과(903초)` 로 죽는 동안 남은 것은 **그 한 줄뿐**이었다.
      조용할 때 재 보니 그 단계는 **41초**이고 쓸 것도 하나도 없었다(그대로 1,733).
      같은 회차의 다른 단계들은 같은 날 **51초 ~ 1,980초**로 널뛴다.
      곧 그 903초는 코드가 아니라 **그때 공유폴더가 느렸던 것**으로 보이는데,
      **자국이 없어 확언할 수 없었다** — 그래서 사람이 멀쩡한 코드를 뒤지러 간다([172]).

    ★ **판정하지 않는다**([162]·[169]) — 숫자와 닿았는지만 적는다.  '느리다'
      '멀쩡하다' 를 여기서 단정하면 그 낱말이 `gate_share_note` 와 갈린다.

    ★ **느렸을 때만·회차당 %d번까지**.  안 그러면 이 자국이 회차를 더 밀어낸다.
    ★ 못 재면 **아무 말도 안 한다**([169]) — 빈 문자열이다.
    """ % _SHARE_PROBE_MAX
    global _SHARE_PROBES
    try:
        slow = bool(stage.get("timed_out")) or (stage.get("elapsed_ms") or 0) >= _SHARE_SLOW_MS
        if not slow or _SHARE_PROBES >= _SHARE_PROBE_MAX:
            return ""
        import source_dirs as _sd
        got = _sd.probe_share()
        if not got:
            return ""
        _SHARE_PROBES += 1
        secs, alive = got
        if not alive:
            return " · 그때 공유폴더에 **닿지 못했다**(%.1f초)" % secs
        return " · 그때 공유폴더 응답 **%.1f초**" % secs
    except Exception:
        return ""                    # 자국 하나로 회차를 안 죽인다


def _stage_reason(stage: Mapping[str, Any], limit: int = _STAGE_REASON_MAX) -> str:
    """실패한 단계 → **비지 않는** 한 줄. 만드는 자리는 여기 하나다([162]).

    ★ 무엇이 있었나 (2026-08-20 실측) — `_run_source` 가 `stage["summary"]` 하나만
      담았다. 그 summary 는 자식의 **출력 꼬리**라, `ERP 판매·세금 대조` 가
      **20분 시간초과(rc=-9)** 로 끊긴 회차의 사유가 파일 이름 3,000자로 나갔다:
      `… ESD007E (36).xlsx→sale, … 판매 8781건 / 세금계산서 0건` + openpyxl 경고 둘.
      **겉은 경보인데 왜인지는 못 읽는다**([169]) — '시간초과' 라는 말이 한 글자도
      안 나오므로 사람은 멀쩡한 코드를 뒤지러 간다([172]).

    ★ 그래서 **비지 않는 것을 먼저 세운다**([292] 와 같은 규칙): 단계 이름과
      시간초과/종료코드는 절대 비지 않는다. 읽는 쪽이 앞부분만 자르므로([325])
      사유가 **맨 앞**에 와야 살아남는다.

    ★ 출력 꼬리는 버리지 않는다 — 진짜 트레이스백은 그 **끝**에 있다. 그래서
      뒤에서부터 싣고 자른 만큼을 숫자로 말한다([169]·[273]).
    """
    name = str(stage.get("name") or "이름 없는 단계")
    if stage.get("timed_out"):
        secs = round((stage.get("elapsed_ms") or 0) / 1000)
        head = "%s 실패 — 시간초과(%d초)" % (name, secs)
    else:
        head = "%s 실패 — 종료코드 %s" % (name, stage.get("returncode"))
    tail = " ".join(str(stage.get("summary") or "").split())
    room = limit - len(head) - 3
    if not tail or room <= 0:
        return head[:limit]
    if len(tail) > room:
        keep = max(0, room - 24)
        if not keep:
            return head[:limit]
        tail = "…(출력 %d자 중 뒤만) %s" % (len(tail), tail[-keep:])
    return (head + " · " + tail)[:limit]

def _default_state() -> Dict[str, Any]:
    return {
        "version": PIPELINE_VERSION,
        "running": False,
        "active_run_id": None,
        "lock_token": None,
        "sources": {
            name: {
                "status": "never",
                "fingerprint": "",
                "last_success_at": None,
                "latest_record_at": None,
                "attempts": 0,
                "error": "",
            }
            for name in ("kakao", "band", "erp")
        },
        "last_run": None,
        "history": [],
    }


class AutomationPipeline:
    def __init__(
        self,
        *,
        root: Path = ROOT,
        state_path: Optional[Path] = None,
        lock_path: Optional[Path] = None,
        store: Optional[AppStore] = None,
        stage_runner: Optional[StageRunner] = None,
    ) -> None:
        self.root = Path(root)
        self.state_path = Path(state_path or (self.root / "reports" / STATE_PATH.name))
        self.lock = PipelineLock(Path(lock_path or (self.root / "reports" / LOCK_PATH.name)))
        self.store = (store or default_store()).initialize()
        self.stage_runner = stage_runner or _real_stage_runner
        self.state = _read_json(self.state_path, _default_state())
        if not isinstance(self.state, dict) or self.state.get("version") != PIPELINE_VERSION:
            self.state = _default_state()
        self.run_record: Dict[str, Any] = {}
        self._lock_token: Optional[str] = None
        self._run_id: Optional[str] = None

    def _reload_state(self) -> None:
        fresh = _read_json(self.state_path, _default_state())
        self.state = (
            fresh
            if isinstance(fresh, dict) and fresh.get("version") == PIPELINE_VERSION
            else _default_state()
        )

    def _acquire_run(self) -> bool:
        run_id = uuid.uuid4().hex
        token = self.lock.acquire(run_id)
        if not token:
            return False
        self._run_id = run_id
        self._lock_token = token
        # Another AutomationPipeline object may have been constructed before a
        # prior round finished.  Reload only after this round owns the lock so a
        # stale in-memory history/fingerprint cannot overwrite the newer state.
        self._reload_state()
        self._note_prev_crash()
        return True

    # ★ 앞 회차가 **도중에 사라졌으면** 그 사실을 자국으로 남긴다 (2026-09-15 · 분담판 [302]).
    #   2026-08-31 실측: running=True · last_run.status=running 으로 5시간 굳었는데
    #   history 는 완주해야 쌓이고 `*_오류.json` 도 없어 **왜인지 물을 데가 없었다**([228]).
    #   `except Exception` 은 프로세스가 밖에서 죽는 것(작업 제한·taskkill·전원)을 못 받는다.
    #   근거는 지어낼 것이 없다 — 잠금을 새로 잡았는데 상태가 아직 '실행 중'이면 앞 주인은
    #   끝을 못 본 것이다(정상·예외 갈래는 둘 다 running=False 로 닫는다).
    #   이름은 `*_오류.json` 이라 `schedule_watch.traces()` 가 인계까지 저절로 싣는다([304]).
    CRASH_TRACE_NAME = "파이프라인_오류.json"

    def _crash_trace_path(self) -> Path:
        return self.root / "reports" / self.CRASH_TRACE_NAME

    def _note_prev_crash(self) -> None:
        prev = self.state.get("last_run") if isinstance(self.state.get("last_run"), dict) else {}
        if not (self.state.get("running") and prev.get("status") == "running"):
            return
        stage = str(prev.get("current_stage") or "알 수 없음")
        started = str(prev.get("started_at") or "")
        seen = str(prev.get("updated_at") or started)
        try:
            _atomic_json(self._crash_trace_path(), {
                "시각": _now(),
                "작업": "CSOS_AutomationPipeline",
                "무엇": f"증분 파이프라인이 '{stage}' 단계에서 끝을 못 보고 사라졌다(시작 {started} · 마지막 기록 {seen})",
                "어떻게": f"'{stage}' 단계가 그 시각 무엇을 기다렸는지 본다 — 공유폴더(Z:) 응답·작업 제한시간·PC 절전. "
                          "다음 회차가 성공하면 이 자국은 저절로 지워진다.",
                "앞회차": {"run_id": prev.get("run_id"), "시작": started,
                          "단계": stage, "마지막기록": seen},
            })
        except OSError:
            pass                      # 자국을 못 남겨도 새 회차는 돈다 — 회차를 막으면 더 나쁘다
        # ★ history 에도 남긴다 — 완주해야만 쌓이면 죽는 회차는 통째로 안 보인다([180]).
        gone = dict(prev)
        gone.update({"status": "interrupted", "finished_at": None,
                     "summary": f"'{stage}' 단계에서 끝을 못 봄(다음 회차가 발견)"})
        history = list(self.state.get("history") or [])
        history.insert(0, gone)
        self.state["history"] = history[:30]
        self.state["running"] = False
        self.state["last_run"] = gone

    def _clear_crash_trace(self) -> None:
        """성공한 회차는 앞 자국을 지운다([228]) — 남겨 두면 고친 뒤에도 매일 경보가 뜬다([170])."""
        try:
            self._crash_trace_path().unlink()
        except OSError:
            pass

    def _owns_run(self) -> bool:
        return self.lock.is_owner(self._lock_token, self._run_id)

    def _release_run(self) -> bool:
        released = self.lock.release(self._lock_token, self._run_id)
        self._lock_token = None
        self._run_id = None
        return released

    def _save(self) -> None:
        if not self._owns_run():
            raise LockOwnershipLost(
                f"automation round {self._run_id or '-'} no longer owns its lock"
            )
        _atomic_json(self.state_path, self.state)

    def _stage(self, name: str, args: Sequence[str], timeout: int) -> Dict[str, Any]:
        if not self.lock.heartbeat(self._lock_token, self._run_id):
            raise LockOwnershipLost(
                f"automation round {self._run_id or '-'} lost its lock before {name}"
            )
        self.run_record["current_stage"] = name
        self.run_record["updated_at"] = _now()
        self.state["last_run"] = self.run_record
        self._save()
        started = time.monotonic()
        try:
            result = dict(self.stage_runner(name, args, timeout))
        except Exception as exc:
            result = {
                "name": name,
                "ok": False,
                "returncode": -1,
                "timed_out": False,
                "summary": f"{type(exc).__name__}: {exc}",
            }
        result["elapsed_ms"] = round((time.monotonic() - started) * 1000)
        result["finished_at"] = _now()
        self.run_record.setdefault("stages", []).append(result)
        self._save()
        return result

    def _run_source(
        self,
        source: str,
        signal: Mapping[str, Any],
        commands: Sequence[Tuple[str, Sequence[str], int]],
    ) -> bool:
        source_state = self.state["sources"].setdefault(source, {})
        source_state.update(
            {
                "status": "running",
                "latest_record_at": signal.get("latest_mtime"),
                "attempts": int(source_state.get("attempts") or 0) + 1,
                "error": "",
            }
        )
        self._save()
        for name, args, timeout in commands:
            stage = self._stage(name, args, timeout)
            if not stage.get("ok"):
                source_state.update(
                    {
                        "status": "error",
                        "error": _stage_reason(stage) + _share_note(stage),
                        "last_attempt_at": _now(),
                    }
                )
                self._save()
                return False
        # Commands may move an intake file or rebuild a deterministic cache.
        # Store the signal *after* that work.  Keeping the pre-run signal made
        # the very next scheduler tick see our own move/rewrite as new input
        # and start the same 75-minute chain again.
        try:
            settled_signal = source_signals(self.root).get(source, signal)
        except Exception:
            settled_signal = signal
        source_state.update(
            {
                "status": "ok",
                "fingerprint": settled_signal.get("fingerprint") or "",
                "latest_record_at": (
                    settled_signal.get("latest_mtime") or signal.get("latest_mtime")
                ),
                "last_success_at": _now(),
                "last_attempt_at": _now(),
                "error": "",
            }
        )
        self._save()
        return True

    def _commands_for(
        self, source: str, signal: Mapping[str, Any]
    ) -> List[Tuple[str, Sequence[str], int]]:
        root = self.root
        if source == "kakao":
            files = [str(path) for path in signal.get("files") or []]
            if not files:
                return []
            return [
                ("카카오톡 원본 흡수·신규등록", [str(root / "kakao_apply.py"), *files], 1500),
                ("카카오톡 대조", [str(root / "kakao" / "kakao_reconcile.py")], 900),
                ("카톡·밴드 교차신호", [str(root / "cross_signal.py")], 900),
                # 카톡 완료 글도 band_extract가 같은 업무 레코드로 읽는다. 신규 접수만
                # 원장에 넣고 이 단계를 빼면 대표보고만 완료로 바뀌고 담당자 업무센터의
                # AppStore 상태는 계속 접수로 남는다 — 화면별 판정이 갈리는 사고다.
                ("카톡 앱 DB 신규·변경등록", [str(root / "band_canonical.py")], 900),
                # 카톡 접수 글도 `band_extract.load_records()` 가 같은 양식으로 읽는다 —
                # 캠프 담당자가 카톡으로만 바뀌는 날이 있어 여기서도 다시 뽑는다.
                ("캠프 담당자", [str(root / "camp_contacts.py"), "--write"], 900),
            ]
        if source == "band":
            commands: List[Tuple[str, Sequence[str], int]] = []
            # ★ **다운로드 폴더의 덤프를 Z: 로 옮기는 자리가 없었다**(2026-08-26 실사고).
            #   `source_signals` 는 `~/Downloads` 의 `dump_*.json` 을 **신호에는 담는다**
            #   — 그래서 이 갈래가 깨어난다.  그런데 옮기는 단계(`download_intake`)는
            #   **ERP 갈래에만** 있었다.  그러면 회차가 '봤다'고 지문만 갱신하고
            #   덤프는 **09:50 까지 그대로 남는다** — 형님이 낮에 붙여넣은 수확이
            #   하루를 기다리는데 **어느 화면에도 안 뜬다**([169]).
            #   실측 2026-08-26: 09:53·10:22 에 받은 덤프 둘이 12:02 회차를 그냥
            #   지나갔고 `밴드 덤프 흡수` 는 '신규·변경 0개' 라고 적었다.
            # ⚠ **덤프가 실제로 있을 때만** 붙인다 — 이 단계는 실측 **93초**라
            #   (Z: 를 훑어 갈 자리를 정한다) Z: 쪽만 바뀐 회차에 매번 달면
            #   그만큼 회차가 길어진다([168]).
            # ⚠ **맨 앞이어야 한다** — 뒤에 두면 `밴드 덤프 흡수` 가 옮기기 **전의**
            #   Z: 를 읽어 이번 회차도 '0개' 로 끝난다(그러면 고친 뜻이 없다).
            if _user_drop_enabled(root) and _desktop_band_dumps():
                commands.append(
                    ("다운로드 원본 흡수",
                     [str(root / "download_intake.py"), "--apply"], 900))
            if (root / "band" / ".band_token.json").is_file():
                commands.append(("밴드 인증수집", [str(root / "band" / "band_sync.py")], 1200))
            commands.extend(
                [
                    ("밴드 덤프 흡수", [str(root / "band" / "convert_dump.py")], 900),
                    # ★ 흡수 **바로 뒤**에 대기열을 다시 만든다 (2026-08-20 지시:
                    #   "자료 변경이나 업로드 및 추가가 반영되면 실시간으로 백그라운드에서
                    #   대기하고 있다가 긁어오는 알고리즘"). 방금 들어온 글은 대기열에서
                    #   빠지고 새로 생긴 구멍은 들어간다 — 그러면 로그인된 밴드 탭의
                    #   유저스크립트가 다음 폴링에서 그것을 그대로 받아 간다([182]).
                    #   09:50 에만 만들면 하루를 기다린다(바로 아래 캠프 담당자와 같은 이유).
                    #   실측 0.7초 — 캐시만 읽고 Z: 는 안 훑는다([168]).
                    ("밴드 수집대기열", [str(root / "band" / "collect_queue.py"), "--write"], 300),
                    ("밴드 앱 DB 신규·변경등록", [str(root / "band_canonical.py")], 900),
                    ("밴드 대조", [str(root / "band" / "band_reconcile.py")], 1200),
                    ("카톡·밴드 교차신호", [str(root / "cross_signal.py")], 900),
                    # 캠프 담당자는 **밴드 접수 글 본문**에서 나온다([295]). 09:50 에만
                    # 뽑으면 새 접수로 번호가 바뀌어도 하루를 기다린다 — 새 자료가 들어온
                    # 이 회차에서 같이 다시 뽑는다(2026-08-18 "추가·변경시 자동으로 반영").
                    # 사람이 앱에서 고친 값은 앱 DB 에 따로 있어 이 덮어쓰기에 안 지워진다.
                    ("캠프 담당자", [str(root / "camp_contacts.py"), "--write"], 900),
                ]
            )
            return commands
        if source == "erp":
            return [
                ("다운로드 원본 흡수", [str(root / "download_intake.py"), "--apply"], 900),
                ("업로드함 원본 분류", [str(root / "upload_intake.py"), "--apply"], 900),
                ("ERP 판매·세금 대조", [str(root / "ecount_reconcile.py")], 1200),
                ("ERP 판매 프로젝트 색인", [str(root / "erp_sales_index.py")], 900),
                ("ERP 매출서류 대조", [str(root / "erp_docs_check.py")], 1200),
                ("쿠팡 PO 대조", [str(root / "po_reconcile.py")], 900),
                ("입금 대조", [str(root / "receipt_fill.py"), "--queue"], 900),
                ("청구상태 대조", [str(root / "billing_status.py"), "--queue"], 900),
            ]
        return []

    def _common_commands(self) -> List[Tuple[str, Sequence[str], int]]:
        root = self.root
        return [
            ("입력 큐 DB 흡수", [str(root / "ledger_db.py"), "--intake"], 600),
            # 밴드·카톡의 명시 접수취소를 원천업무 AppStore에 즉시 반영한다.
            # Excel은 건드리지 않고 아래 archive 회차가 검증된 보관본을 만든다.
            ("접수취소·원격해결 DB 동기화", [str(root / "cancel_watch.py"), "--sync"], 900),
            ("객관완료 판정", [str(root / "complete_verified.py"), "--queue"], 900),
            ("정산 객관완료", [str(root / "settlement_completion.py"), "--sync"], 1200),
            ("담당자 객관완료", [str(root / "staff_completion.py"), "--sync"], 600),
            ("앱 DB 정본 동기화", [str(root / "canonical_sync.py")], 900),
        ]

    def _needs_archive(self) -> bool:
        status = self.store.status()
        last_export = status.get("last_export") or {}
        need = bool(
            int(status.get("outbox_pending") or 0) > 0
            or int(last_export.get("snapshot_seq") or 0) < int(status.get("change_seq") or 0)
            or last_export.get("status") != "verified"
        )
        if not need:
            return False
        # ★ 자동 생성 금지(2026-09-08 지시) - 이 회차는 **5분마다** 불리므로
        #   여기서 막지 않으면 "사람이 누를 때만"이 그냥 거짓이 된다([169]).
        #   판정은 `ledger_db` 한 곳에서 빌린다([162]) - 여기서 따로 세면
        #   스케줄러 경로와 언젠가 갈린다.
        #   ⚠ 못 읽으면 **예전처럼 만든다**: 보관본이 하나 더 생기는 것은 되돌릴 수
        #     있지만, 그 스냅샷이 통째로 없는 것은 되돌릴 수 없다.
        try:
            import ledger_db as _ldb
            _, _, _done = _ldb.counts()
            if _ldb.auto_archive_blocked(datetime.now(), _done):
                return False
        except Exception:
            pass
        return need

    def _ack_archived_outbox(self) -> Dict[str, Any]:
        status = self.store.status()
        export = status.get("last_export") or {}
        export_status = str(export.get("status") or "")
        if export_status not in {"verified", "partial"}:
            return {"acked": 0, "complete": False, "reason": "검증된 보관본 없음"}
        local_path = str(export.get("local_path") or "").strip()
        if not local_path:
            return {
                "acked": 0,
                "complete": False,
                "reason": "보관본 경로 없음",
            }
        artifact = Path(local_path).resolve()
        if not artifact.is_dir() or artifact.parent.name != "exports":
            return {
                "acked": 0,
                "complete": False,
                "reason": "보관본 경로 없음 또는 spool 구조 불일치",
            }
        try:
            exporter = ArchiveExporter(self.store, artifact.parent.parent)
            verification = exporter.verify_export(
                artifact, require_verified=export_status == "verified"
            )
            if not verification.get("ok"):
                raise ValueError(f"artifact verification failed: {verification.get('errors')}")
            manifest = _read_json(artifact / "manifest.json", {})
            if str(manifest.get("status") or "") != export_status:
                raise ValueError("DB export status differs from manifest")
            contract = manifest.get("coverage_contract") or {}
            if int(contract.get("version") or 0) < COVERAGE_CONTRACT_VERSION:
                raise ValueError("record coverage contract missing or obsolete")
            proof = _read_json(artifact / "adapter-result.json", {})
        except Exception as exc:
            return {
                "acked": 0,
                "complete": False,
                "reason": f"보관본 coverage 검증 실패: {type(exc).__name__}: {exc}"[:1000],
            }

        snapshot_seq = int(manifest.get("snapshot", {}).get("change_seq") or 0)
        if snapshot_seq != int(export.get("snapshot_seq") or 0):
            return {
                "acked": 0,
                "complete": False,
                "reason": "DB export snapshot_seq와 manifest 불일치",
            }
        covered: Dict[str, int] = {}
        covered_outcomes: Dict[str, str] = {}
        for entry in proof.get("record_coverage") or []:
            if not isinstance(entry, Mapping):
                continue
            work_id = str(entry.get("work_id") or "")
            outcome = str(entry.get("outcome") or "")
            try:
                revision = int(entry.get("record_version") or 0)
            except (TypeError, ValueError):
                continue
            if work_id and revision > 0 and outcome in {
                "applied",
                "unchanged",
                "archived_sidecar",
            }:
                if revision >= covered.get(work_id, 0):
                    covered[work_id] = revision
                    covered_outcomes[work_id] = outcome

        total = 0
        work_acked = 0
        snapshot_acked = 0
        deferred_newer = 0
        deferred_uncovered = 0
        for _batch in range(20):
            token, messages = self.store.lease_outbox(limit=1000, lease_seconds=300)
            if not messages:
                break
            ready: List[int] = []
            future: List[int] = []
            uncovered: List[int] = []
            batch_work = 0
            batch_snapshot = 0
            for message in messages:
                message_id = int(message["id"])
                payload = message.get("payload") or {}
                event_seq = int(payload.get("event_seq") or 0)
                if event_seq > snapshot_seq:
                    future.append(message_id)
                    continue
                aggregate_type = str(message.get("aggregate_type") or "")
                topic = str(message.get("topic") or "")
                if aggregate_type != "work_item" or topic != "work.changed":
                    # Settings, completion evidence and public-id reservations
                    # are semantically preserved by the independently verified
                    # canonical JSON/SQLite snapshot.  They do not claim Excel
                    # row coverage and therefore cannot mask a work conflict.
                    ready.append(message_id)
                    batch_snapshot += 1
                    continue
                record = payload.get("record") or {}
                work_id = str(record.get("id") or payload.get("aggregate_key") or "")
                try:
                    revision = int(record.get("record_version") or 0)
                except (TypeError, ValueError):
                    revision = 0
                if revision > 0 and covered.get(work_id, 0) >= revision:
                    ready.append(message_id)
                    batch_work += 1
                else:
                    uncovered.append(message_id)
            total += self.store.ack_outbox(token, ready)
            work_acked += batch_work
            snapshot_acked += batch_snapshot
            if future:
                self.store.fail_outbox(
                    token,
                    future,
                    "아직 검증된 보관본 스냅샷보다 새로운 이벤트",
                    retry_after_seconds=30,
                )
                deferred_newer += len(future)
            if uncovered:
                self.store.fail_outbox(
                    token,
                    uncovered,
                    "Excel 보관본의 주 시트/검증 sidecar 레코드 coverage에 포함되지 않음",
                    retry_after_seconds=30,
                )
                deferred_uncovered += len(uncovered)
        return {
            "acked": total,
            "work_acked": work_acked,
            "snapshot_acked": snapshot_acked,
            "snapshot_seq": snapshot_seq,
            "export_status": export_status,
            "covered_work_records": len(covered),
            "covered_outcomes": {
                "applied": sum(1 for value in covered_outcomes.values() if value == "applied"),
                "unchanged": sum(
                    1 for value in covered_outcomes.values() if value == "unchanged"
                ),
                "archived_sidecar": sum(
                    1
                    for value in covered_outcomes.values()
                    if value == "archived_sidecar"
                ),
            },
            "deferred_newer": deferred_newer,
            "deferred_uncovered": deferred_uncovered,
            "complete": export_status == "verified" and deferred_uncovered == 0,
        }

    def prime(self, *, trigger: str = "deployment") -> Dict[str, Any]:
        """Record the current source fingerprints without claiming ingestion.

        This is an explicit one-time deployment operation.  It prevents the
        first five-minute scheduler tick from replaying every historical raw
        file after the canonical DB has already been cut over and archived.
        ``last_success_at`` is deliberately left untouched: a baseline is not
        presented to operators as a successful collection run.
        """

        if not self._acquire_run():
            return {
                "ok": True,
                "status": "already_running",
                "message": "자동화가 이미 실행 중입니다",
            }
        try:
            signals = source_signals(self.root)
            primed: List[str] = []
            primed_at = _now()
            for source in ("kakao", "band", "erp"):
                signal = signals[source]
                source_state = self.state["sources"].setdefault(source, {})
                newest_observation = _newest_iso(
                    source_state.get("latest_record_at"),
                    source_state.get("last_success_at"),
                    signal.get("latest_mtime"),
                )
                source_state.update(
                    {
                        "status": "baseline",
                        "fingerprint": signal.get("fingerprint") or "",
                        # A deployment baseline is not a collection event.  An
                        # old raw file left at the intake edge must not make a
                        # source that succeeded this morning look six days old.
                        "latest_record_at": newest_observation,
                        "baseline_at": primed_at,
                        "error": "",
                    }
                )
                primed.append(source)
            record = {
                "status": "primed",
                "run_id": self._run_id,
                "trigger": trigger,
                "started_at": primed_at,
                "finished_at": primed_at,
                "summary": "현재 원본을 증분 자동화 기준선으로 등록했습니다",
                "current_stage": "기준선 등록 완료",
                "changed_sources": [],
                "failures": [],
                "primed_sources": primed,
                "stages": [],
            }
            self.state["running"] = False
            self.state["active_run_id"] = None
            self.state["lock_token"] = None
            self.state["last_run"] = record
            history = list(self.state.get("history") or [])
            history.insert(0, dict(record))
            self.state["history"] = history[:30]
            self._save()
            return {"ok": True, **record}
        except LockOwnershipLost as exc:
            return {
                "ok": False,
                "status": "lost_lock",
                "run_id": self._run_id,
                "summary": str(exc),
            }
        except Exception as exc:
            return {
                "ok": False,
                "status": "failed",
                "run_id": self._run_id,
                "summary": f"{type(exc).__name__}: {exc}",
            }
        finally:
            self._release_run()

    def run_once(self, *, trigger: str = "scheduler", force: bool = False) -> Dict[str, Any]:
        # Daily reconciliation is the reporting gate and gets disk priority.
        # Starting this pipeline three minutes after that gate began made both
        # jobs contend on the same network workbooks; a normally 15.8-minute
        # synthetic check then hit its 25-minute timeout.  Unknown ownership is
        # conservatively busy, just like the pipeline lock itself.
        daily = daily_run_lock_status(self.root / "reports" / ".daily_run.lock")
        if daily.get("exists") and daily.get("alive") is not False:
            return {
                "ok": True,
                "status": "deferred_daily",
                "message": "일일대조가 원본을 읽는 중이라 증분 갱신을 다음 회차로 미룹니다",
            }
        # 형님 PC 메모리가 바닥이면 이 회차를 다음으로 미룬다(2026-11-21 지시).
        # 이 회차는 Z:(SMB) 를 긁어서, 메모리가 꽉 찬 PC 에서는 윈도우가 디스크로
        # 스왑하고 그때 마우스 드래그·화면 캡처가 끊긴다 — 사람 작업이 먼저다.
        # 판정은 pc_quiet 한 곳이 한다([162]) · force(사람 명령)는 안 막는다.
        try:
            import pc_quiet as _pq
            _go, _why = _pq.check("증분 자동화 회차", human=force)
        except Exception as exc:
            # 못 빌려도 회차를 안 죽인다 — 모를 때는 도는 쪽이다([169]).
            # ⚠ 오타·import 실패도 여기 걸리므로 조용히 넘기지 않고 자국에 적는다([355]).
            _go, _why = True, "pc_quiet 를 못 불렀다(%s) — 막지 않는다" % exc
            self.state["pc_quiet_error"] = _why
        if not _go:
            return {"ok": True, "status": "deferred_memory", "message": _why}
        if not self._acquire_run():
            return {"ok": True, "status": "already_running", "message": "자동화가 이미 실행 중입니다"}
        started = _now()
        self.run_record = {
            "status": "running",
            "run_id": self._run_id,
            "trigger": trigger,
            "started_at": started,
            "finished_at": None,
            "summary": "",
            "current_stage": "변경 감지",
            "stages": [],
        }
        failures: List[str] = []
        changed: List[str] = []
        try:
            self.state["running"] = True
            self.state["active_run_id"] = self._run_id
            self.state["lock_token"] = self._lock_token
            self.state["last_run"] = self.run_record
            self._save()
            signals = source_signals(self.root)
            for source in ("kakao", "band", "erp"):
                signal = signals[source]
                previous = str(self.state["sources"].get(source, {}).get("fingerprint") or "")
                has_input = int(signal.get("count") or 0) > 0
                if not force and (not has_input or signal.get("fingerprint") == previous):
                    continue
                commands = self._commands_for(source, signal)
                if not commands:
                    # A semantic marker may be written by another completed
                    # collector while there is no local drop left to ingest.
                    # Acknowledge that observed baseline; otherwise every
                    # five-minute tick rediscovers the same no-op forever.
                    source_state = self.state["sources"].setdefault(source, {})
                    source_state.update(
                        {
                            "fingerprint": signal.get("fingerprint") or "",
                            "latest_record_at": signal.get("latest_mtime"),
                            "error": "",
                        }
                    )
                    self._save()
                    continue
                changed.append(source)
                if not self._run_source(source, signal, commands):
                    failures.append(source)

            app_status = self.store.status()
            must_finalize = bool(changed or int(app_status.get("outbox_pending") or 0))
            if must_finalize:
                for name, args, timeout in self._common_commands():
                    stage = self._stage(name, args, timeout)
                    if not stage.get("ok"):
                        failures.append(name)
                        break
                # Refresh because canonical_sync and objective decisions create
                # events that must be present in the same archive snapshot.
                if not failures and self._needs_archive():
                    worker = self.root / "archive_worker.py"
                    if worker.is_file():
                        archive = self._stage(
                            "Excel 보관본 생성·검증", [str(worker), "--run"], 1800
                        )
                        if archive.get("ok"):
                            outbox_result = self._ack_archived_outbox()
                            self.run_record["outbox"] = outbox_result
                            if not outbox_result.get("complete"):
                                failures.append("Excel 보관본 일부충돌·coverage 미완료")
                        else:
                            failures.append("Excel 보관본 생성·검증")
                    else:
                        failures.append("archive_worker.py 없음")

            status = "success" if not failures else ("partial" if changed else "failed")
            self.run_record.update(
                {
                    "status": status,
                    "finished_at": _now(),
                    "current_stage": "완료" if not failures else "실패 확인",
                    "summary": (
                        f"변경원천 {', '.join(changed) if changed else '없음'} · "
                        f"실패 {len(failures)}건"
                    ),
                    "changed_sources": changed,
                    "failures": failures,
                }
            )
            self.state["running"] = False
            self.state["active_run_id"] = None
            self.state["lock_token"] = None
            self.state["last_run"] = self.run_record
            history = list(self.state.get("history") or [])
            history.insert(0, dict(self.run_record))
            self.state["history"] = history[:30]
            self._save()
            if status == "success":
                self._clear_crash_trace()     # [302] 성공했으면 앞 자국은 끝난 이야기다
            return {"ok": not failures, **self.run_record}
        except LockOwnershipLost as exc:
            # A successor owns the shared state now.  Keep this result local;
            # writing even a truthful failure here would overwrite that round.
            self.run_record.update(
                {
                    "status": "lost_lock",
                    "finished_at": _now(),
                    "current_stage": "잠금 소유권 상실",
                    "summary": str(exc),
                    "failures": ["LockOwnershipLost"],
                }
            )
            return {"ok": False, **self.run_record}
        except Exception as exc:
            self.run_record.update(
                {
                    "status": "failed",
                    "finished_at": _now(),
                    "current_stage": "예외 종료",
                    "summary": f"{type(exc).__name__}: {exc}",
                    "failures": [type(exc).__name__],
                }
            )
            if self._owns_run():
                self.state["running"] = False
                self.state["active_run_id"] = None
                self.state["lock_token"] = None
                self.state["last_run"] = self.run_record
                self._save()
            return {"ok": False, **self.run_record}
        finally:
            self._release_run()


def _age_days(value: Optional[str]) -> Optional[float]:
    if not value:
        return None
    try:
        stamp = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if stamp.tzinfo is None:
            stamp = stamp.replace(tzinfo=timezone.utc)
        return max(0.0, (datetime.now(timezone.utc) - stamp).total_seconds() / 86400)
    except (TypeError, ValueError):
        return None


def _band_content_age(root: Path = ROOT):
    """밴드는 **글 작성일과 '없음 확인' 시각**으로 잰다 — 원본 파일 mtime 이 아니다.

    ★ 왜 필요한가 (2026-09-01 실사고). 화면 [전체 자동화 상태] 의 밴드 칸이 매일
      **'로그인 필요'** 딱지를 달았다. 그런데 그 판정은
      `login_required = name in {"band","erp"} and stale` 이라
      **로그인을 한 번도 안 본다** — 순전히 나이 검사다(`[172]` 틀린 지목).
      형님이 다시 로그인하셔도 그 딱지는 안 없어진다.
    ★ 그 나이도 틀린 값을 보고 있었다. `latest_record_at` 은
      `_band_input_files`(로컬 `band/cache` 의 원본 덤프) mtime 인데, **새 덤프는
      흡수되면 Z: 로 옮겨진다**(`[442]`). 곧 **수집이 잘 될수록 낡아 보인다** —
      실측 2026-09-01: 캐시의 글은 8/31 인데 신호는 **8/18**(14일)이었다.
      값이 비면 사람이 알아채지만 **그럴듯한 옛 날짜는 안 띈다**(`[169]`).
    ★ **판정을 새로 만들지 않는다**(`[162]`) — 글 작성일은
      `session_handoff.band_latest_days()`, '더 받을 것이 없다'는
      `band_quiet()`(= `convert_dump._record_probe` 가 남긴 `밴드_확인시각.json`)를
      그대로 빌린다. 여기서 다시 세면 인계 문서와 화면이 갈린다.
    ★ **밴드마다 따로 보고 가장 뒤처진 것을 쓴다**(`[131]`) — 합쳐서 최댓값을 쓰면
      뒤처진 밴드가 가려진다(2026-08-06 실사고: 쿠팡AS 가 8/4 에 멈춰 있었다).
    ★ **못 읽으면 `None`**(`[169]`) — 그때는 부르는 쪽이 예전 그대로 잰다.
      모름을 '최신'으로도 '밀림'으로도 치지 않는다.
    ⚠ 실측 **0.3초**다(캐시 json 두 개의 `created_at` 만 훑는다) — 웹 요청에서
      불러도 화면이 안 선다(`[168]`). 이 값이 커지면 회차가 재 둔 것을 읽는 쪽으로 옮긴다.

    돌려주는 값: (나이 일수 또는 None, 사람이 읽는 한 줄)
    """
    import datetime as _dt

    try:
        import session_handoff as _sh          # 순환을 피해 함수 안에서 늦게
    except Exception:
        return None, ""
    try:
        quiet = _sh.band_quiet() or {}
    except Exception:
        quiet = {}
    if not quiet:
        return None, ""
    try:
        days = _sh.band_latest_days() or {}
    except Exception:
        days = {}

    now = _dt.datetime.now()
    worst_age = None
    parts = []
    for no, rec in sorted(quiet.items()):
        if not isinstance(rec, dict):
            continue
        stamp = str(rec.get("확인시각") or "")[:16]
        if not stamp:
            continue
        try:
            when = _dt.datetime.strptime(stamp, "%Y-%m-%d %H:%M")
        except ValueError:
            continue
        age = max(0.0, (now - when).total_seconds() / 86400.0)
        worst_age = age if worst_age is None else max(worst_age, age)
        label = str(rec.get("이름") or "").strip() or str(no)
        post_day = days.get(label) or days.get(str(no)) or ""
        parts.append("%s 글 %s" % (label[:14], post_day or "?"))
    if worst_age is None:
        return None, ""
    note = " · ".join(parts)
    return worst_age, note


def status(
    *,
    root: Path = ROOT,
    state_path: Optional[Path] = None,
    store: Optional[AppStore] = None,
) -> Dict[str, Any]:
    state = _read_json(Path(state_path or (root / "reports" / STATE_PATH.name)), _default_state())
    store_obj = (store or default_store()).initialize()
    app = store_obj.status()
    sources: Dict[str, Any] = {}
    gates: List[Dict[str, str]] = []
    limits = {"kakao": 2, "band": 1, "erp": 7}
    labels = {"kakao": "카카오톡", "band": "밴드", "erp": "ERP"}
    for name in ("kakao", "band", "erp"):
        raw = dict((state.get("sources") or {}).get(name) or {})
        latest = raw.get("latest_record_at") or raw.get("last_success_at")
        age = _age_days(latest)
        band_note = ""
        if name == "band":
            # ★ 밴드만 **글 기준**으로 다시 잰다([321]) — 원본 덤프는 흡수되면
            #   Z: 로 옮겨져 파일 mtime 이 구조적으로 낡는다([442]).
            #   못 재면 위에서 잰 값 그대로다([169]).
            band_age, band_note = _band_content_age(root)
            if band_age is not None:
                age = band_age
        stale = age is None or age > limits[name]
        # ★ **밴드에는 '로그인 필요' 딱지를 안 붙인다**([169]). 이 판정은 로그인을
        #   한 번도 안 보므로 그렇게 부를 근거가 없고, 그 말을 믿은 사람은
        #   **이미 된 로그인을 또 한다**([172]). 밀렸으면 아래에서 `stale` 로
        #   내려가 화면이 '갱신 필요'라 적는다 — 그것이 참이다.
        # ⚠ ERP 는 **안 건드린다**([172]) — 재 보지 않았다. 좁히는 것도 고장이다.
        login_required = bool(name == "erp" and stale)
        source_status = raw.get("status") or "never"
        if raw.get("error"):
            source_status = "error"
        elif stale:
            source_status = "stale"
        detail = raw.get("error") or (
            f"최신 자료 {age:.1f}일 전" if age is not None else "처리된 자료 기록 없음"
        )
        # ★ 무엇을 보고 그렇게 말하는지 같이 적는다([169]) — 근거 없는 '밀림'은
        #   사람을 엉뚱한 데로 보낸다. ⚠ '로그인' 이라는 낱말을 여기 쓰지 않는다 —
        #   화면 `autoStateOf` 가 detail 글자에서도 그 낱말을 찾아 딱지를 붙인다.
        if name == "band" and band_note:
            detail = "%s (%s)" % (detail, band_note)
        sources[name] = {
            "status": source_status,
            "last_success_at": raw.get("last_success_at"),
            "latest_record_at": latest,
            "detail": detail,
            "login_required": login_required,
            "stale": stale,
            "error": raw.get("error") or "",
        }
        if name == "kakao" and stale:
            gates.append(
                {
                    "source": "kakao",
                    "kind": "upload",
                    "message": "형님 또는 류지영 매니저가 오늘 카카오톡 내보내기 파일을 올려 주세요.",
                }
            )
        elif name == "band" and stale:
            # ★ 조치는 갈래마다 다르다([289]). 밴드가 밀린 것은 로그인 문제가
            #   아니라 **탭이 앞에 없어 수집기가 못 돈 것**이다([111] — 탭을
            #   앞으로 꺼내는 클릭 한 번은 끝까지 사람 몫이다).
            # ⚠ `kind` 와 문구에 '로그인'·'login'·'auth' 를 쓰지 않는다 —
            #   화면이 그 글자를 보고 다시 '로그인 필요'로 되돌린다([165]).
            gates.append(
                {
                    "source": "band",
                    "kind": "collect",
                    "message": (
                        "밴드 글이 아직 안 들어왔습니다 — 밴드 탭을 앞으로 "
                        "꺼내 두시면 자동으로 받습니다."
                    ),
                }
            )
        elif login_required:
            gates.append(
                {
                    "source": name,
                    "kind": "login",
                    "message": (
                        "로그인된 밴드 탭과 자동수집 유저스크립트를 확인해 주세요."
                        if name == "band"
                        else "ERP 로그인 세션을 확인해 주세요. 로그인 뒤 내보내기부터는 자동 처리됩니다."
                    ),
                }
            )
    excel: Dict[str, Any]
    try:
        import archive_worker

        # 상태 카드는 이미 전체 검증을 통과해 승격된 last-good 증명서만 읽는다.
        # 여기서 보관본 전체를 다시 해시하면 매 화면마다 8~9초가 걸린다. 실제 회차와
        # 복구 도구는 archive_worker.status 기본값(True)으로 계속 전체 검증한다.
        excel = archive_worker.status(
            root=root, store=store_obj, verify_last_good=False,
        )
    except Exception as exc:
        last = app.get("last_export") or {}
        excel = {
            "status": last.get("status") or "missing",
            "last_good_at": last.get("finished_at"),
            "snapshot_seq": last.get("snapshot_seq"),
            "path": last.get("local_path") or "",
            "error": str(exc)[:300] if not last else "",
        }
    last_run = state.get("last_run") or {}
    return {
        "ok": True,
        "generated_at": _now(),
        "running": bool(state.get("running")),
        "last_run": {
            "status": last_run.get("status") or "never",
            "started_at": last_run.get("started_at"),
            "finished_at": last_run.get("finished_at"),
            "summary": last_run.get("summary") or "실행 기록 없음",
            "current_stage": last_run.get("current_stage") or "",
        },
        "sources": sources,
        "app_db": {
            "status": "ok" if app.get("ok") else "error",
            "last_sync_at": last_run.get("finished_at"),
            "change_seq": int(app.get("change_seq") or 0),
            "pending": int(app.get("import_conflicts_open") or 0),
            "outbox_pending": int(app.get("outbox_pending") or 0),
            "work_active": int(app.get("work_active") or 0),
            "completion_evidence": int(app.get("completion_evidence_active") or 0),
            "detail": f"업무 {int(app.get('work_active') or 0):,}건 · 객관근거 {int(app.get('completion_evidence_active') or 0):,}건",
        },
        "excel": excel,
        "human_gates": gates,
    }


def self_test() -> bool:
    # ★ 주 1회 문([417])을 이 검사 안에서만 연다 — 2026-08-25 실사고.
    #   `_needs_archive` 는 합성 root·store 를 받고도 **진짜 `ledger_db`** 를 읽는다
    #   (`_ldb.counts()` 는 모듈에 굳은 db 경로다). 그래서 이번 주 보관본이 한 번
    #   만들어지면 그 뒤로 이 검사가 **요일에 따라** 빨개졌다 — 형님이 시킨 일을
    #   했다고 관문이 빨개지는 자리다([170]). 그 관문은 `daily_run` 의 **0단계**라
    #   그날 아침 대조가 통째로 안 돈다(실측 2026-08-25 09:59). 그리고 검사는
    #   실측 증거를 읽지 않는다([247]) — [227] 과 같은 모양이고 자리만 다르다.
    # ★ 재는 것을 바꾸지 않았다([172]): 여기서 묻는 것은 "자료가 바뀌면 단계가 도는가"
    #   이고 주 1회 규칙은 다른 축이다. 그 규칙은 [417] 이 따로 잰다.
    # ⚠ 모듈 전역이라 프로세스 전체의 것이다 — finally 로 되돌린다([371]).
    _weekly_guard_isolated = None
    try:
        import ledger_db as _ldb_iso
        _weekly_guard_isolated = _ldb_iso.auto_archive_blocked
        _ldb_iso.auto_archive_blocked = lambda *a, **k: False
    except Exception:
        _ldb_iso = None
    try:
        return _self_test_body()
    finally:
        if _ldb_iso is not None and _weekly_guard_isolated is not None:
            _ldb_iso.auto_archive_blocked = _weekly_guard_isolated


def _self_test_body() -> bool:
    with tempfile.TemporaryDirectory(prefix="automation-pipeline-") as temp:
        root = Path(temp)
        for folder in (
            root / "reports",
            root / "kakao" / "dropbox",
            root / "band" / "cache",
        ):
            folder.mkdir(parents=True, exist_ok=True)
        (root / "archive_worker.py").write_text("# synthetic marker\n", encoding="utf-8")
        upload = submit_kakao_file(
            "KakaoTalk_test.txt", "테스트 카카오톡 대화\n2026-08-09\n".encode("utf-8"),
            drop_dir=root / "kakao" / "dropbox",
        )
        duplicate = submit_kakao_file(
            "another.txt", "테스트 카카오톡 대화\n2026-08-09\n".encode("utf-8"),
            drop_dir=root / "kakao" / "dropbox",
        )
        assert upload["ok"] and not upload["duplicate"] and duplicate["duplicate"]
        store = AppStore(root / "app.db").initialize()
        calls: List[str] = []

        def fake(name: str, args: Sequence[str], timeout: int) -> Mapping[str, Any]:
            calls.append(name)
            return {"name": name, "ok": True, "returncode": 0, "timed_out": False, "summary": "ok"}

        prime_pipe = AutomationPipeline(
            root=root,
            store=store,
            stage_runner=fake,
            state_path=root / "reports" / "prime-state.json",
            lock_path=root / "reports" / ".prime-lock",
        )
        primed = prime_pipe.prime(trigger="self-test")
        assert primed["ok"] and primed["status"] == "primed"
        assert all(
            item.get("status") == "baseline"
            for item in prime_pipe.state["sources"].values()
        )
        after_prime = prime_pipe.run_once(trigger="self-test")
        assert after_prime["ok"] and not calls

        pipe = AutomationPipeline(
            root=root,
            store=store,
            stage_runner=fake,
            state_path=root / "reports" / "state.json",
            lock_path=root / "reports" / ".lock",
        )
        result = pipe.run_once(trigger="self-test")
        assert not result["ok"] and "kakao" in result["changed_sources"]
        assert not result["outbox"]["complete"]
        assert calls[:3] == ["카카오톡 원본 흡수·신규등록", "카카오톡 대조", "카톡·밴드 교차신호"]
        before = len(calls)
        again = pipe.run_once(trigger="self-test")
        assert again["ok"] and len(calls) == before
        api = status(root=root, state_path=root / "reports" / "state.json", store=store)
        assert set(api["sources"]) == {"kakao", "band", "erp"}
        assert "app_db" in api and "excel" in api and "human_gates" in api

        # Only work revisions explicitly covered in a main worksheet or the
        # semantically verified AppDB sidecar may be acknowledged.  A partial
        # artifact can still ACK its covered records and snapshot-only metadata
        # while leaving unresolved conflicts and newer events.
        import shutil

        from archive_export import _make_minimal_xlsx, sha256_file, sha256_json

        ack_store = AppStore(root / "ack.db").initialize()
        covered_work = ack_store.create_work(
            kind="돌발AS",
            business_key="ACK-COVERED",
            fields={"진행상태": "접수"},
            actor="selftest",
            source="selftest",
            evidence="covered outbox self-test",
            idempotency_key="ack-covered",
        )["work"]
        conflicted_work = ack_store.create_work(
            kind="돌발AS",
            business_key="ACK-CONFLICT",
            fields={"진행상태": "접수"},
            actor="selftest",
            source="selftest",
            evidence="conflicted outbox self-test",
            idempotency_key="ack-conflict",
        )["work"]
        ack_store.set_setting(
            "ack.selftest",
            {"value": 1},
            expected_version=0,
            actor="selftest",
            source="selftest",
            evidence="snapshot-only event self-test",
            idempotency_key="ack-setting",
        )
        ack_template = root / "ack-template.xlsx"
        _make_minimal_xlsx(ack_template)
        ack_exporter = ArchiveExporter(ack_store, root / "ack-spool")

        def partial_adapter(
            plan_path: Path, template_copy: Path, output_path: Path
        ) -> Mapping[str, Any]:
            plan = _read_json(plan_path, {})
            shutil.copyfile(template_copy, output_path)
            covered_record = next(
                item for item in plan["records"] if item["work_id"] == covered_work["id"]
            )
            conflict_record = next(
                item
                for item in plan["records"]
                if item["work_id"] == conflicted_work["id"]
            )
            return {
                "status": "partial",
                "snapshot_sha256": plan["snapshot"]["sha256"],
                "command_plan_sha256": sha256_json(plan),
                "rows_considered": len(plan["records"]),
                "record_coverage": [
                    {
                        "work_id": covered_record["work_id"],
                        "business_key": covered_record["business_key"],
                        "record_version": covered_record["record_version"],
                        "outcome": "applied",
                    }
                ],
                "conflicts": [
                    {
                        "work_id": conflict_record["work_id"],
                        "business_key": conflict_record["business_key"],
                        "record_version": conflict_record["record_version"],
                        "reason": "synthetic-conflict",
                    }
                ],
                "errors": [],
                "output_sha256": sha256_file(output_path),
            }

        partial_export = ack_exporter.run_local(
            template_path=ack_template,
            adapter=partial_adapter,
            dry_run=False,
        )
        assert partial_export["status"] == "partial"
        ack_store.update_work(
            covered_work["id"],
            expected_version=int(covered_work["record_version"]),
            patch={"status": "작업중"},
            actor="selftest",
            source="selftest",
            evidence="future event self-test",
            idempotency_key="ack-future",
        )
        ack_pipe = AutomationPipeline(
            root=root,
            store=ack_store,
            state_path=root / "reports" / "ack-state.json",
            lock_path=root / "reports" / ".ack-lock",
        )
        ack_result = ack_pipe._ack_archived_outbox()
        assert ack_result["acked"] == 2
        assert ack_result["work_acked"] == 1
        assert ack_result["snapshot_acked"] == 1
        assert ack_result["deferred_uncovered"] == 1
        assert ack_result["deferred_newer"] == 1
        assert ack_result["complete"] is False
        with ack_store.reader() as conn:
            outbox_status = {
                row["aggregate_key"]: row["status"]
                for row in conn.execute("SELECT aggregate_key,status FROM outbox ORDER BY id")
            }
        assert outbox_status[conflicted_work["id"]] == "failed"
        assert outbox_status["ack.selftest"] == "done"
    return True


def _print_json(payload: Mapping[str, Any], *, indent: Optional[int] = None) -> None:
    """Write JSON even when Windows stdout is CP949 or absent.

    The scheduled task normally uses ``pythonw`` without a console, while
    manual checks often inherit CP949.  Completed work must not be reported as
    failed merely because an operator-facing em dash cannot be encoded.
    """

    stream = sys.stdout
    if stream is None:
        return
    try:
        stream.write(
            json.dumps(payload, ensure_ascii=False, indent=indent, default=str) + "\n"
        )
    except UnicodeEncodeError:
        stream.write(
            json.dumps(payload, ensure_ascii=True, indent=indent, default=str) + "\n"
        )


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="CSOS incremental automation pipeline")
    parser.add_argument("--once", action="store_true")
    parser.add_argument("--watch", action="store_true")
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--prime", action="store_true")
    parser.add_argument("--trigger", default="command")
    parser.add_argument("--status", action="store_true")
    parser.add_argument("--self-test", action="store_true")
    parser.add_argument("--interval", type=int, default=30)
    args = parser.parse_args(argv)
    if args.self_test:
        self_test()
        print("automation_pipeline self-test: OK")
        return 0
    if args.status:
        _print_json(status(), indent=1)
        return 0
    pipeline = AutomationPipeline()
    if args.prime:
        result = pipeline.prime(trigger=args.trigger or "deployment")
        _print_json(result, indent=1)
        return 0 if result.get("ok") else 1
    if args.watch:
        interval = max(10, min(60, int(args.interval)))
        while True:
            result = pipeline.run_once(trigger=args.trigger or "watch", force=args.force)
            _print_json(result)
            time.sleep(interval)
    result = pipeline.run_once(trigger=args.trigger, force=args.force)
    _print_json(result, indent=1)
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
