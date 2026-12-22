#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""odometer-photo-log (계기판 사진 기록) 로컬 서버.

app/odo-log.html을 이 PC 안(127.0.0.1)에서만 열고, 페이지가 다음을 할 수 있게 돕습니다.

- 계기판 숫자 판독: 사용자의 Anthropic API 키로 Claude API(Messages API)에 사진을 몇 장씩 묶어 보내 읽습니다.
  키는 환경 변수 ANTHROPIC_API_KEY나 프로젝트 맨 위의 .env 파일에서 서버만 읽고, 브라우저로 보내지 않습니다.
  키나 anthropic 패키지가 없으면 판독 없이 열리고, 숫자는 표에 직접 입력합니다.
- HEIC 변환: Windows HEIF 코덱으로 JPG를 만들어 미리보기와 판독에 씁니다 (Windows 전용).
- 기록 저장: data 폴더(또는 ODOLOG_DATA_DIR)에 records.json, CSV, 엑셀을 씁니다.

판독 말고는 표준 라이브러리만 씁니다. 실행은 run.bat을 더블클릭하면 됩니다.
브라우저 창을 닫고 3분이 지나면 저절로 끝납니다.
"""
from __future__ import annotations

import base64
import hashlib
import html
import importlib.util
import http.server
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
import zipfile
from urllib.parse import parse_qs, unquote, urlparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_standalone import build_page  # noqa: E402
import carlog_import  # noqa: E402
from xlsx_read import attr as _attr, col_index as _col_index, number as _num, si_text as _si_text  # noqa: E402
from xlsx_read import sheet_names, sheet_parts as _sheet_parts  # noqa: E402

APP_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(APP_DIR)
PAGE_SRC = os.path.join(APP_DIR, "odo-log.html")
ENV_FILE = os.path.join(ROOT, ".env")
# records, previews, backups and exports; put the car-log export in its 차계부 folder
DATA_DIR = os.path.abspath(os.environ.get("ODOLOG_DATA_DIR") or os.path.join(ROOT, "data"))
CARLOG_DIR = os.path.join(DATA_DIR, "차계부")
RECORDS = os.path.join(DATA_DIR, "records.json")
ENTERED = os.path.join(DATA_DIR, "entered.json")   # "입력함" marks of the 차계부에 빠진 기록 panel (docs/data-format.md)
PREVIEW_MAX_BYTES = 8 * 1024 * 1024
PREVIEW_NAME = re.compile(r"^[\w\-]{1,100}\.jpg$")
HEIC_PS1 = os.path.join(APP_DIR, "heic_to_jpg.ps1")

VERSION = "1.0"
TOKEN = secrets.token_urlsafe(24)
# The model names the page offers -> Claude API model IDs. Change models here only.
MODEL_IDS = {"sonnet": "claude-sonnet-5-5", "haiku": "claude-haiku-5-5", "opus": "claude-opus-5-5"}
MODELS = tuple(MODEL_IDS)
# On a policy decline the API retries the request on another model in the same call; Haiku has no such fallback.
FALLBACK_MODELS = {"sonnet", "opus"}
MAX_TOKENS = 16000
READ_DEADLINE = 300  # seconds for one reading call in all, retries included
MAX_BODY = 80 * 1024 * 1024
MAX_PHOTOS = 8
IDLE_EXIT_SECONDS = 180
PORTS = [int(os.environ["ODOLOG_PORT"])] if os.environ.get("ODOLOG_PORT", "").isdigit() else range(8560, 8590)
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)

SYSTEM_PROMPT = "You read values from photos of car instrument clusters. You reply with JSON only, no prose."
READ_PROMPT = """The photos above (Photo 1 to Photo {n}) show a car instrument cluster with a Korean-language display (Kia / Hyundai style). For each photo, read these values exactly as shown:

- screen: the title of the info screen in the centre display, exactly as written, for example "주행 정보", "누적 정보" or "주행 후 정보". null if there is no such title.
- distance_km: the number in the "거리" row of that screen, in km (for example 48.3).
- odometer_km: the total odometer, the whole number followed by "km" along the bottom edge of the centre display, usually 5 to 7 digits. Do not confuse it with 주행가능거리 (range) at the top, or with the speed.
- fuel_economy_kmpl: the "연비" row, in km/L.
- drive_time: the "시간" row, as "HH:MM".
- range_km: the "주행가능거리" value (distance to empty, next to the fuel pump icon at the top), in km.

Use null for any value that is not on the screen. If a photo is blurry, still give your best reading of every digit and set confidence to "low". Set is_cluster to false if a photo is not a car instrument cluster.

Reply with only a JSON array of {n} objects, one per photo in order, each with exactly these keys:
{"index": photo number, "is_cluster": boolean, "screen": string or null, "distance_km": number or null, "odometer_km": integer or null, "fuel_economy_kmpl": number or null, "drive_time": "HH:MM" or null, "range_km": integer or null, "confidence": "high" | "medium" | "low", "note": string}

"note" is a short Korean remark (under 40 characters) about anything uncertain, or "" when everything is clear."""

# bad_key: fingerprint of a key the API rejected (kept in this process only, never sent anywhere)
state = {"last_seen": time.time(), "port": None, "backed_up": False, "inflight": 0, "cancel_gen": 0, "bad_key": None}
lock = threading.Lock()


def say(msg: str) -> None:
    try:
        print(msg, flush=True)
    except Exception:
        pass


def api_key() -> str | None:
    """The user's Anthropic API key: ANTHROPIC_API_KEY, else that line in the .env file at the top of the project.
    Only this server reads it; it never goes to the page, the records or the exports."""
    key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
    if key:
        return key
    try:
        with open(ENV_FILE, encoding="utf-8-sig") as f:
            for line in f:
                name, sep, value = line.strip().partition("=")
                if sep and name.strip() == "ANTHROPIC_API_KEY":
                    return value.strip().strip('"').strip("'") or None
    except OSError:
        pass
    return None


def _key_fp(key: str) -> str:
    return hashlib.sha256(key.encode("utf-8")).hexdigest()


def reader_status() -> dict:
    """What the page needs to know about number reading, without the key itself.
    keyBad: the API rejected this same key; it clears when the key in .env or the environment changes."""
    key = api_key()
    return {"sdk": importlib.util.find_spec("anthropic") is not None, "key": bool(key),
            "keyBad": bool(key) and state["bad_key"] == _key_fp(key)}


def parse_results(text: str):
    text = (text or "").strip()
    fence = re.search(r"```(?:json)?\s*(.*?)```", text, re.S)
    candidates = [text] + ([fence.group(1)] if fence else [])
    a, b = text.find("["), text.rfind("]")
    if a >= 0 and b > a:
        candidates.append(text[a:b + 1])
    for c in candidates:
        try:
            v = json.loads(c)
        except Exception:
            continue
        if isinstance(v, dict) and isinstance(v.get("results"), list):
            return v["results"]
        if isinstance(v, dict):
            return [v]
        if isinstance(v, list):
            return v
    return None


def read_photos(photos: list, model: str) -> dict:
    try:
        import anthropic
    except ImportError:
        return {"error": "no_sdk"}
    key = api_key()
    if not key:
        return {"error": "no_key"}
    content = []
    for i, ph in enumerate(photos, 1):
        # only a running number: file names can hold places or people's names, so they never leave this PC (#10)
        content.append({"type": "text", "text": f"Photo {i}"})
        data = ph.get("data")
        if not isinstance(data, str):  # a saved preview: read it from the 미리보기 folder
            path = preview_path(ph.get("preview"))
            if not path or not os.path.isfile(path):
                return {"error": "failed", "message": f"미리보기 파일이 없습니다: {ph.get('preview')}"}
            with open(path, "rb") as f:
                data = base64.b64encode(f.read()).decode("ascii")
        content.append({"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": data}})
    content.append({"type": "text", "text": READ_PROMPT.replace("{n}", str(len(photos)))})
    params = {"model": MODEL_IDS[model], "max_tokens": MAX_TOKENS, "system": SYSTEM_PROMPT,
              "messages": [{"role": "user", "content": content}]}
    # The key is passed explicitly, so the SDK does not fall back to ANTHROPIC_AUTH_TOKEN or a saved login profile.
    client = anthropic.Anthropic(api_key=key, timeout=300.0, max_retries=2)
    # Streamed, so that 판독 중지 can close a call already sent (#9). The SDK's timeout only limits each wait
    # between bytes of a stream, so READ_DEADLINE limits the whole call.
    reading = _Reading()
    timer = threading.Timer(READ_DEADLINE, reading.stop, ("deadline",))
    timer.daemon = True
    with lock:
        state["inflight"] += 1
        gen = state["cancel_gen"]
        readings.add(reading)
    resp = None
    try:
        timer.start()
        try:
            if model in FALLBACK_MODELS:
                manager = client.beta.messages.stream(betas=["server-side-fallback-2026-07-01"], fallbacks="default", **params)
            else:
                manager = client.messages.stream(**params)
            with manager as stream:
                reading.attach(stream)
                for _ in stream:
                    if reading.why or state["cancel_gen"] != gen:
                        break
                else:
                    resp = stream.get_final_message()
        except Exception:
            if not (reading.why or state["cancel_gen"] != gen):
                raise  # a closed stream can fail in any way; that is not an error here
    except (anthropic.AuthenticationError, anthropic.PermissionDeniedError):
        state["bad_key"] = _key_fp(key)
        return {"error": "bad_key", "message": "API 키가 맞지 않거나 권한이 없습니다. 키를 확인해 주세요."}
    except anthropic.RateLimitError:
        return {"error": "usage_limit", "message": "요청 한도에 걸렸습니다. 잠시 뒤 다시 읽어 주세요."}
    except anthropic.APIStatusError as e:  # messages from the API never contain the key
        if e.status_code >= 500:  # overloaded or a passing server error: not the key's fault
            return {"error": "busy", "message": f"Claude API가 잠시 응답하지 못했습니다 ({e.status_code}). 잠시 후 다시 읽어 주세요."}
        return {"error": "failed", "message": f"Claude API 오류 {e.status_code}: {str(e.message)[:200]}"}
    except anthropic.APIConnectionError:
        return {"error": "failed", "message": "Claude API에 연결하지 못했습니다. 인터넷 연결을 확인해 주세요."}
    except Exception as e:  # the connection broke while the answer was streaming in
        return {"error": "failed", "message": f"Claude API 응답을 받다가 끊겼습니다 ({type(e).__name__}). 다시 읽어 주세요."}
    finally:
        timer.cancel()
        with lock:
            state["inflight"] -= 1
            readings.discard(reading)
            was_cancelled = state["cancel_gen"] != gen
    if was_cancelled or reading.why == "cancelled":
        return {"error": "cancelled"}
    if reading.why == "deadline":
        return {"error": "failed", "message": f"Claude API 응답이 {READ_DEADLINE // 60}분 넘게 걸려 끊었습니다. 다시 읽어 주세요."}
    if state["bad_key"] == _key_fp(key):  # the key works after all
        state["bad_key"] = None
    if resp.stop_reason == "refusal":
        return {"error": "failed", "message": "Claude가 이 사진들을 읽지 않았습니다. 숫자를 직접 입력해 주세요."}
    text = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text")
    arr = parse_results(text)
    if arr is None:
        # After a decline partway through, the fallback model continues the text already streamed, so the
        # joined text is the answer. If it started over instead, its own text after the fallback block is.
        last = max((i for i, b in enumerate(resp.content) if getattr(b, "type", "") == "fallback"), default=-1)
        if last >= 0:
            arr = parse_results("".join(b.text for b in resp.content[last + 1:] if getattr(b, "type", "") == "text"))
    if arr is None:
        return {"error": "invalid_json", "message": text[:300]}
    return {"results": arr, "model": model}


class _Reading:
    """One call to the Claude API in progress, so that a stop or the time limit can close its stream (#9)."""

    def __init__(self):
        self.stream = None
        self.why = None  # "cancelled" or "deadline" once it is being closed

    def attach(self, stream) -> None:
        with lock:
            self.stream = stream
            close = self.why is not None
        if close:  # stopped while the call was still being sent
            self._close()

    def stop(self, why: str) -> None:
        with lock:
            if self.why is None:
                self.why = why
        self._close()

    def _close(self) -> None:
        stream = self.stream
        if stream is not None:
            try:
                stream.close()
            except Exception:
                pass


readings: set = set()


def cancel_all() -> int:
    """Stop every call in progress by closing its stream (#9); its answer is no longer received.
    Returns how many calls were cut. They may still be billed, at least for what was used before the cut."""
    with lock:
        state["cancel_gen"] += 1
        cut = list(readings)
    for reading in cut:
        reading.stop("cancelled")
    return len(cut)


def heic_to_jpg(data: bytes) -> bytes:
    work = tempfile.mkdtemp(prefix="odolog-heic-")
    try:
        src = os.path.join(work, "in.heic")
        dst = os.path.join(work, "out.jpg")
        with open(src, "wb") as f:
            f.write(data)
        p = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                            "-File", HEIC_PS1, "-Source", src, "-Target", dst],
                           capture_output=True, text=True, encoding="utf-8", errors="replace",
                           timeout=120, creationflags=NO_WINDOW)
        if p.returncode != 0 or not os.path.exists(dst):
            raise RuntimeError((p.stderr or "").strip()[-300:] or f"exit {p.returncode}")
        with open(dst, "rb") as f:
            return f.read()
    finally:
        shutil.rmtree(work, ignore_errors=True)


def preview_dir() -> str:
    return os.path.join(DATA_DIR, "미리보기")


def preview_path(name) -> str | None:
    """Full path of a preview image, or None if the name is not one this app makes."""
    if not isinstance(name, str) or not PREVIEW_NAME.match(name):
        return None
    base = preview_dir()
    path = os.path.join(base, name)
    return path if os.path.dirname(os.path.abspath(path)) == os.path.abspath(base) else None


def save_preview(row_id: str, original: str, data: bytes) -> str:
    """Store the reduced copy of one photo as 미리보기/<원본이름>_<id>.jpg and return that file name."""
    if not re.fullmatch(r"[a-z0-9]{4,24}", row_id or ""):
        raise ValueError("bad id")
    if not data.startswith(b"\xff\xd8") or len(data) > PREVIEW_MAX_BYTES:
        raise ValueError("not a JPEG preview")
    stem = re.sub(r"[^\w\-]+", "_", os.path.splitext(os.path.basename(original or "photo"))[0]).strip("_")[:60] or "photo"
    name = f"{stem}_{row_id}.jpg"
    os.makedirs(preview_dir(), exist_ok=True)
    path = preview_path(name)
    tmp = path + ".tmp"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, path)
    return name


def prune_previews() -> int:
    """Remove previews of photos that are no longer in records.json (deleted rows, cleared logs)."""
    d = preview_dir()
    if not os.path.isdir(d) or not os.path.exists(RECORDS):
        return 0
    try:
        with open(RECORDS, encoding="utf-8") as f:
            keep = {r.get("preview") for r in json.load(f).get("rows", []) if isinstance(r, dict)}
    except Exception:
        return 0  # unreadable records: keep everything
    removed = 0
    for name in os.listdir(d):
        if PREVIEW_NAME.match(name) and name not in keep:
            try:
                os.remove(os.path.join(d, name))
                removed += 1
            except OSError:
                pass
    return removed


records_lock = threading.Lock()  # one save at a time, so two windows cannot both pass the rev check


# Record format (docs/data-format.md). A save in an older format than the file is refused (old_version),
# so a window of an earlier version cannot write over fields it does not know; a format newer than this
# server's is refused too (bad_version).
FORMAT_VERSION = 3
# The kinds the page shows. 모두 지우기 clears these only; rows of other kinds are passed through as they are.
SHOWN_KINDS = ("trip", "fuel")
OLD_VERSION_MESSAGE = "이 창은 이전 판입니다. 새로 고침한 뒤 다시 저장해 주세요."
BAD_VERSION_MESSAGE = "이 서버가 모르는 기록 형식입니다. 앱을 최신 판으로 바꿔 주세요."


class FormatRefused(Exception):
    """A save in a record format other than this file's (old_version) or this server's (bad_version)."""
    def __init__(self, status: int, body: dict):
        super().__init__(body.get("error"))
        self.status, self.body = status, body


def _version_of(d, missing: int) -> int:
    v = d.get("version") if isinstance(d, dict) else None
    return v if isinstance(v, int) and not isinstance(v, bool) and v >= 1 else missing


def _shown_count(rows) -> int:
    """Rows the page shows: trip and fuel, and rows without a kind (v1 rows, read as trip or fuel)."""
    return sum(1 for r in rows if isinstance(r, dict) and (r.get("kind") is None or r.get("kind") in SHOWN_KINDS)) \
        if isinstance(rows, list) else 0


class SaveConflict(Exception):
    """Another window saved since this one last read or saved the records (issue #11)."""
    def __init__(self, rev: int):
        super().__init__(rev)
        self.rev = rev


def _is_rev(v) -> bool:
    return isinstance(v, int) and not isinstance(v, bool) and v >= 0


def _read_json(path: str) -> dict | None:
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else None
    except Exception:
        return None


def _read_records() -> dict | None:
    return _read_json(RECORDS)


def save_records(payload: dict) -> tuple[int, str | None]:
    """Write records.json and return its new rev and the name of the dated copy left in 백업 (None if none).
    payload["rev"] is the rev the window last read or saved; a file without rev counts as 0.
    If the file has moved on since then, nothing is written and SaveConflict carries the file's rev.
    The record format is checked first, so a window of an earlier version is refused at once (FormatRefused)
    instead of merging after a conflict: a save without version counts as 2, a file without one as 1."""
    with records_lock:
        os.makedirs(DATA_DIR, exist_ok=True)
        current = _read_records() if os.path.exists(RECORDS) else None
        sent, held = _version_of(payload, 2), _version_of(current, 1)
        if sent > FORMAT_VERSION:
            raise FormatRefused(400, {"error": "bad_version", "message": BAD_VERSION_MESSAGE})
        if sent < held:
            raise FormatRefused(409, {"error": "old_version", "fileVersion": held, "message": OLD_VERSION_MESSAGE})
        rev = current.get("rev") if current else 0
        rev = rev if _is_rev(rev) else 0
        base = payload.get("rev")
        if (base if _is_rev(base) else 0) != rev:
            raise SaveConflict(rev)
        if not state["backed_up"] and os.path.exists(RECORDS):
            shutil.copy2(RECORDS, os.path.join(DATA_DIR, "records.prev.json"))
            state["backed_up"] = True
        backup_dir = os.path.join(DATA_DIR, "백업")
        # the save that turns an older file (v2, or v1 without version) into this format keeps it as v2_records_..., once.
        # The backup rotation below deletes only records_..., so this copy stays until the owner removes it.
        if os.path.exists(RECORDS) and held < FORMAT_VERSION == sent:
            old_rows = current.get("rows") if current else None
            os.makedirs(backup_dir, exist_ok=True)
            shutil.copy2(RECORDS, os.path.join(backup_dir,
                         f"v2_records_{time.strftime('%Y%m%d_%H%M%S')}_{len(old_rows) if isinstance(old_rows, list) else 0}건.json"))
        # a save that drops many rows, or every row (모두 지우기 and the like), keeps a dated copy first.
        # Rows of kinds this page does not show are passed through, so "every row" is counted on the shown kinds too.
        backup = None
        if os.path.exists(RECORDS):
            old_rows = current.get("rows") if current else None
            before, after = len(old_rows) if isinstance(old_rows, list) else 0, len(payload.get("rows", []))
            shown_before, shown_after = _shown_count(old_rows), _shown_count(payload.get("rows"))
            if before - after >= 5 or (before and not after) or (shown_before and not shown_after):
                os.makedirs(backup_dir, exist_ok=True)
                backup = f"records_{time.strftime('%Y%m%d_%H%M%S')}_{before}건.json"
                shutil.copy2(RECORDS, os.path.join(backup_dir, backup))
                old = sorted(f for f in os.listdir(backup_dir) if f.startswith("records_") and f.endswith(".json"))
                for f in old[:-10]:  # keep the ten most recent (records_ only: v2_records_ copies are not rotated)
                    try:
                        os.remove(os.path.join(backup_dir, f))
                    except OSError:
                        pass
        payload["rev"] = rev + 1
        tmp = RECORDS + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        os.replace(tmp, RECORDS)
        return rev + 1, backup


# ---------- Excel export in the same layout as the car-log workbook ----------
SHEET_INFO, SHEET_FUEL, SHEET_REPAIR, SHEET_OTHER, SHEET_DRIVE = "내차정보", "주유(충전)", "정비", "기타", "주행"
# Record format v2 fields, added as the last columns of the 주유(충전) and 주행 sheets (docs/data-format.md)
ROW_DEFAULTS = {"vehicle_id": "default", "energy_type": "gasoline", "unit": "L"}
ENERGY_TYPES = ("gasoline", "diesel", "lpg", "electric", "hydrogen", "hybrid")
UNITS = ("L", "kWh", "kg")
EXTRA_HEADERS = ["차량", "에너지 종류", "단위"]
HEADERS = {
    SHEET_FUEL: ["날짜", "구분", "금액", "단가", "주유량", "연료게이지", "누적주행거리", " 장소명", "구간거리", "구간연비", "메모"] + EXTRA_HEADERS,
    SHEET_REPAIR: ["날짜", "구분", "정비항목", "금액", "누적주행거리", " 장소명", "메모"],
    SHEET_OTHER: ["날짜", "구분", "지출항목", "금액", "누적주행거리", " 장소명", "메모"],
    SHEET_DRIVE: ["날짜", "구분", "누적주행거리", "메모"] + EXTRA_HEADERS,
}


def _v2_fields(r: dict) -> dict:
    """차량 / 에너지 종류 / 단위 of one record, with the v1 defaults when missing."""
    vid = r.get("vehicle_id") if isinstance(r.get("vehicle_id"), str) and r.get("vehicle_id") else ROW_DEFAULTS["vehicle_id"]
    energy = r.get("energy_type") if r.get("energy_type") in ENERGY_TYPES else ROW_DEFAULTS["energy_type"]
    unit = r.get("unit") if r.get("unit") in UNITS else ROW_DEFAULTS["unit"]
    return {"차량": vid[:40], "에너지 종류": energy, "단위": unit}


def _is_template(path: str) -> bool:
    """A workbook the export can copy: one with the 주유(충전) and 주행 sheets."""
    names = sheet_names(path)
    return SHEET_FUEL in names and SHEET_DRIVE in names


def find_template() -> str | None:
    """The workbook to copy the layout from: the newest car-log .xlsx (one with 주유(충전) and 주행 sheets)
    in data/서식, else in data/차계부. Other spreadsheets there, like an import template, are skipped."""
    for d in (os.path.join(DATA_DIR, "서식"), CARLOG_DIR):
        if not os.path.isdir(d):
            continue
        found = [os.path.join(d, f) for f in os.listdir(d)
                 if f.lower().endswith(".xlsx") and not f.startswith("~$") and os.path.isfile(os.path.join(d, f))]
        found = [f for f in found if _is_template(f)]
        if found:
            return max(found, key=os.path.getmtime)
    return None


def _int_str(v, comma: bool = False) -> str:
    x = _num(v)
    if x is None:
        return ""
    n = int(round(x))
    return f"{n:,}" if comma and abs(n) >= 1000 else str(n)


def _dec_str(v, digits: int = 2) -> str:
    x = _num(v)
    if x is None:
        return ""
    s = f"{x:.{digits}f}".rstrip("0").rstrip(".")
    return s or "0"


def _date_str(s) -> str:
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", str(s or ""))
    return f"{m.group(1)}.{m.group(2)}.{m.group(3)}" if m else ""


def _xml_text(s) -> str:
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(s))
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace(chr(13), "&#13;")


def _col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def find_carlog() -> str | None:
    """The car-log export to show beside the photo records: the newest .xlsx in data/차계부 that one of
    the importers in carlog_import.py recognises. data/서식 is only for the Excel export's layout."""
    if not os.path.isdir(CARLOG_DIR):
        return None
    found = [os.path.join(CARLOG_DIR, f) for f in os.listdir(CARLOG_DIR)
             if f.lower().endswith(".xlsx") and not f.startswith("~$") and os.path.isfile(os.path.join(CARLOG_DIR, f))]
    found = [f for f in found if carlog_import.importer_for(f)]
    return max(found, key=os.path.getmtime) if found else None


_carlog_cache: dict = {"key": None, "data": None}


def carlog_data() -> dict:
    """The rows of the newest car-log export (find_carlog), in the common form, for showing them
    beside the photo records. Read only; cached until the file changes."""
    path = find_carlog()
    if not path:
        return {"ok": True, "file": None, "mtime": None, "rows": []}
    key = (path, os.path.getmtime(path))
    if _carlog_cache["key"] == key:
        return _carlog_cache["data"]
    try:
        rows = carlog_import.read_rows(path)
    except (zipfile.BadZipFile, KeyError, OSError, ValueError) as e:
        return {"ok": False, "error": "bad_carlog", "file": os.path.basename(path), "message": str(e), "rows": []}
    data = {"ok": True, "file": os.path.basename(path), "mtime": key[1], "rows": rows}
    _carlog_cache.update(key=key, data=data)
    return data


# ---------- "입력함" marks (data/entered.json, issue #13) ----------
ENTERED_VERSION = 1
MARK_UNITS = ("day", "week", "month", "photo")
entered_lock = threading.Lock()  # separate from records_lock: the two files never block each other


class EnteredUnreadable(Exception):
    """data/entered.json exists but is not valid JSON; it is left as it is, never overwritten."""


def _clean_marks(marks) -> list:
    """The marks worth keeping: an id, a known unit and at least one photo id each; the first of an id wins."""
    out, seen = [], set()
    for m in marks if isinstance(marks, list) else []:
        if not isinstance(m, dict):
            continue
        mid, unit, photos = m.get("id"), m.get("unit"), m.get("photos")
        if not (isinstance(mid, str) and 0 < len(mid) <= 160 and unit in MARK_UNITS and isinstance(photos, list)) or mid in seen:
            continue
        photos = [x for x in photos if isinstance(x, str) and 0 < len(x) <= 100][:5000]
        if not photos:
            continue
        seen.add(mid)
        at = m.get("at")
        out.append({"id": mid, "unit": unit, "photos": photos, "at": at[:40] if isinstance(at, str) else None})
    return out


def read_entered() -> dict:
    """The marks file as the page reads it; an empty one (rev 0) when there is no file yet."""
    if not os.path.exists(ENTERED):
        return {"version": ENTERED_VERSION, "rev": 0, "savedAt": None, "marks": []}
    d = _read_json(ENTERED)
    if d is None:
        raise EnteredUnreadable()
    rev = d.get("rev")
    return {"version": ENTERED_VERSION, "rev": rev if _is_rev(rev) else 0,
            "savedAt": d.get("savedAt") if isinstance(d.get("savedAt"), str) else None, "marks": _clean_marks(d.get("marks"))}


def save_entered(payload: dict) -> int:
    """Write data/entered.json and return its new rev, with the same rev check as save_records:
    payload["rev"] is the rev the window last read or saved, and a file that has moved on raises SaveConflict."""
    with entered_lock:
        os.makedirs(DATA_DIR, exist_ok=True)
        rev = read_entered()["rev"]
        base = payload.get("rev")
        if (base if _is_rev(base) else 0) != rev:
            raise SaveConflict(rev)
        out = {"version": ENTERED_VERSION, "rev": rev + 1, "savedAt": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
               "marks": _clean_marks(payload.get("marks"))}
        tmp = ENTERED + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False)
        os.replace(tmp, ENTERED)
        return rev + 1


def _field(r: dict, name: str, old: str):
    """A v3 field, or its v2 name (fuel -> efficiency, liters -> quantity) for a row sent by an older window."""
    return r.get(name) if r.get(name) is not None else r.get(old)


def _fuel_and_drive_rows(records) -> tuple[list, list, int, int]:
    usable, skipped = [], 0
    for r in records if isinstance(records, list) else []:
        if not isinstance(r, dict) or r.get("kind") not in ("fuel", "trip"):
            continue
        if not _date_str(r.get("date")) or _num(r.get("odo")) is None:
            skipped += 1
            continue
        usable.append(r)
    # several photos of the same moment (same kind, day and odometer) go in once
    seen, unique, dupes = set(), [], 0
    for r in sorted(usable, key=lambda r: (str(r.get("date")), _num(r.get("odo")) or 0)):
        key = (r["kind"], _date_str(r.get("date")), _int_str(r.get("odo")))
        if key in seen:
            dupes += 1
            continue
        seen.add(key)
        unique.append(r)
    usable = unique
    usable.sort(key=lambda r: (str(r.get("date")), _num(r.get("odo")) or 0), reverse=True)  # newest first, like the app
    # 구간거리 as the car-log app computes it: this fill-up's odometer minus the previous fill-up's.
    # The oldest fill-up has no previous one, so its 구간거리 (and 구간연비) stay empty.
    segs, prev = {}, None
    for r in reversed(usable):
        if r["kind"] != "fuel":
            continue
        odo = _num(r.get("odo"))
        if prev is not None and odo - prev > 0:
            segs[id(r)] = odo - prev
        prev = odo
    fuel, drive = [], []
    for r in usable:
        if r["kind"] == "fuel":
            fill = r.get("fillType") if r.get("fillType") in ("가득주유", "부분주유") else "가득주유"
            cost, price, liters = _num(r.get("cost")), _num(r.get("price")), _num(_field(r, "quantity", "liters"))
            if liters is None and cost and price:
                liters = cost / price
            if cost is None and price and liters:
                cost = price * liters
            seg = segs.get(id(r))
            eff = (round(seg) / liters) if seg is not None and liters else None
            gauge = _num(r.get("gauge"))
            eff_shown = _field(r, "efficiency", "fuel")
            # memo: only what the dashboard showed, e.g. "계기판 누적 559.4 km · 계기판 연비 14.2 km/L"
            memo = " · ".join([b for b in (
                f"계기판 누적 {_dec_str(r.get('dist'), 1)} km" if _num(r.get("dist")) is not None else "",
                f"계기판 연비 {_dec_str(eff_shown, 1)} km/L" if _num(eff_shown) is not None else "") if b])
            fuel.append({
                "날짜": _date_str(r.get("date")), "구분": fill,
                "금액": _int_str(cost), "단가": _int_str(price), "주유량": _dec_str(liters),
                "연료게이지": _int_str(gauge) if gauge is not None else ("100" if fill == "가득주유" else ""),
                "누적주행거리": _int_str(r.get("odo")), "장소명": str(r.get("place") or "")[:80],
                "구간거리": _int_str(seg, comma=True), "구간연비": f"{eff:.2f}" if eff else "", "메모": memo,
                **_v2_fields(r),
            })
        else:
            eff_shown = _field(r, "efficiency", "fuel")
            bits = [f"구간 {_dec_str(r.get('dist'), 1)} km" if _num(r.get("dist")) is not None else "",
                    f"연비 {_dec_str(eff_shown, 1)} km/L" if _num(eff_shown) is not None else "",
                    str(r.get("time") or "")]
            drive.append({
                "날짜": _date_str(r.get("date")), "구분": "주행", "누적주행거리": _int_str(r.get("odo")),
                "메모": " · ".join(b for b in bits if b),   # e.g. "구간 35.7 km · 연비 15.2 km/L · 00:47"
                **_v2_fields(r),
            })
    return fuel, drive, skipped, dupes


def export_xlsx(records: list) -> dict:
    """Copy the car-log workbook used as the template and replace the rows of its record sheets
    with this app's photo records. 내차정보 is kept as is; 정비 and 기타 keep only their header."""
    tpl = find_template()
    if not tpl:
        return {"error": "no_template", "message": "서식으로 쓸 차계부 엑셀(.xlsx)이 없습니다. data 폴더의 '차계부'나 '서식' 폴더에 넣어 주세요."}
    fuel, drive, skipped, dupes = _fuel_and_drive_rows(records)
    stem = f"계기판주행기록_{time.strftime('%Y.%m.%d')}"
    res = write_workbook(tpl, {SHEET_FUEL: fuel, SHEET_DRIVE: drive, SHEET_REPAIR: [], SHEET_OTHER: []},
                         os.path.join(DATA_DIR, stem + ".xlsx"))
    if res.get("error"):
        return res
    return {"ok": True, "path": res["path"], "fuel": len(fuel), "drive": len(drive), "skipped": skipped, "duplicates": dupes,
            "template": os.path.basename(tpl)}


def write_workbook(tpl: str, sheets: dict, target: str) -> dict:
    """Copy the workbook `tpl` to `target`, replacing the rows of each sheet named in `sheets`
    (sheet name -> list of {header: text}). Uses only the standard library: the template's fonts,
    column widths and cell styles stay exactly as they are; sheets not named are kept as is."""
    try:
        with zipfile.ZipFile(tpl) as z:
            names = z.namelist()
            blobs = {n: z.read(n) for n in names}
        parts = _sheet_parts(blobs)
    except (zipfile.BadZipFile, KeyError) as e:
        return {"error": "bad_template", "message": f"서식 파일을 열지 못했습니다: {os.path.basename(tpl)} ({e})"}
    missing = [s for s in sheets if s not in parts and s in (SHEET_FUEL, SHEET_DRIVE)]
    if missing:
        return {"error": "bad_template", "message": f"서식 파일에 {', '.join(missing)} 시트가 없습니다: {os.path.basename(tpl)}"}

    # shared strings: only those still used after the rebuild are kept, so old records do not linger in the file
    sst_xml = blobs.get("xl/sharedStrings.xml", b"").decode("utf-8")
    sst = re.findall(r"<si>.*?</si>|<si/>", sst_xml, re.S)
    used: dict = {}
    kept: list = []

    def remap(xml: str) -> str:
        def rep(m):
            i = int(m.group(2))
            if i not in used:
                used[i] = len(kept)
                kept.append(sst[i] if i < len(sst) else "<si><t></t></si>")
            return m.group(1) + str(used[i]) + m.group(3)
        return re.sub(r'(<c\b[^>]*\bt="s"[^>]*>\s*<v>)(\d+)(</v>)', rep, xml)

    def rebuild(sheet: str, values: list) -> None:
        part = parts.get(sheet)
        if not part or part not in blobs:
            return
        xml = blobs[part].decode("utf-8")
        m = re.search(r"<sheetData\b[^>]*?(?:/>|>(.*?)</sheetData>)", xml, re.S)
        if not m:
            return
        rows = re.findall(r"<row\b[^>]*?(?:/>|>.*?</row>)", m.group(1) or "", re.S)
        header = rows[0] if rows and _attr(rows[0][:rows[0].find(">") + 1], "r") == "1" else None
        heads, styles = {}, {}
        if header:
            for c in re.finditer(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", header, re.S):
                attrs, inner = c.group(1), c.group(2) or ""
                ref = re.match(r"([A-Z]+)", _attr(" " + attrs, "r") or "")
                if not ref:
                    continue
                kind = _attr(" " + attrs, "t")
                v = re.search(r"<v>(.*?)</v>", inner, re.S)
                if kind == "s" and v and v.group(1).isdigit() and int(v.group(1)) < len(sst):
                    text = _si_text(sst[int(v.group(1))])
                elif kind == "inlineStr":
                    text = _si_text(inner)
                else:
                    text = html.unescape(v.group(1)) if v else ""
                heads[ref.group(1)] = text.strip()
            header_xml = remap(header)
            for h in (EXTRA_HEADERS if sheet in (SHEET_FUEL, SHEET_DRIVE) else []):
                if h in heads.values() or not header_xml.endswith("</row>"):
                    continue
                col = _col_letter(max((_col_index(k) for k in heads), default=0) + 1)
                heads[col] = h
                header_xml = header_xml[:-len("</row>")] + \
                    f'<c r="{col}1" t="inlineStr"><is><t xml:space="preserve">{_xml_text(h)}</t></is></c></row>'
            data_rows = [r for r in rows[1:] if _attr(r[:r.find(">") + 1], "r") == "2"]
            if data_rows:  # take each column's cell style from the first data row
                for c in re.finditer(r"<c\b[^>]*>", data_rows[0]):
                    ref, s = _attr(c.group(0), "r"), _attr(c.group(0), "s")
                    col = re.match(r"([A-Z]+)", ref or "")
                    if col and s:
                        styles[col.group(1)] = s
        else:
            heads = {_col_letter(i): h.strip() for i, h in enumerate(HEADERS[sheet], 1)}
            header_xml = '<row r="1">' + "".join(
                f'<c r="{k}1" t="inlineStr"><is><t xml:space="preserve">{_xml_text(h)}</t></is></c>'
                for k, h in zip(heads, HEADERS[sheet])) + "</row>"
        letters = sorted(heads, key=_col_index)
        out = [header_xml]
        for n, row in enumerate(values, 2):
            cells = []
            for col in letters:
                v = row.get(heads[col], "")
                sa = f' s="{styles[col]}"' if col in styles else ""
                if v in ("", None):
                    cells.append(f'<c r="{col}{n}"{sa}/>')
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    cells.append(f'<c r="{col}{n}"{sa}><v>{v}</v></c>')
                else:
                    cells.append(f'<c r="{col}{n}"{sa} t="inlineStr"><is><t xml:space="preserve">{_xml_text(v)}</t></is></c>')
            out.append(f'<row r="{n}">' + "".join(cells) + "</row>")
        xml = xml[:m.start()] + "<sheetData>" + "".join(out) + "</sheetData>" + xml[m.end():]
        last = f"{letters[-1] if letters else 'A'}{len(values) + 1}"
        xml = re.sub(r'<dimension ref="[^"]*"\s*/>', f'<dimension ref="A1:{last}"/>', xml, count=1)
        blobs[part] = xml.encode("utf-8")

    for sheet, values in sheets.items():
        rebuild(sheet, values)
    rebuilt = {parts.get(s) for s in sheets}
    for name, part in parts.items():  # 내차정보 and any other sheet: kept, string numbers renumbered
        if part not in rebuilt and part in blobs:
            blobs[part] = remap(blobs[part].decode("utf-8")).encode("utf-8")
    if sst_xml:
        open_tag = re.search(r"<sst\b[^>]*>", sst_xml)
        tag = open_tag.group(0) if open_tag else '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        tag = re.sub(r'\s(count|uniqueCount)="\d+"', "", tag).replace("<sst", f'<sst count="{len(kept)}" uniqueCount="{len(kept)}"', 1)
        blobs["xl/sharedStrings.xml"] = (sst_xml[:open_tag.start()] if open_tag else "").encode("utf-8") + \
            (tag + "".join(kept) + "</sst>").encode("utf-8")
    if "xl/calcChain.xml" in blobs:  # no formulas are written; drop the stale calculation chain
        del blobs["xl/calcChain.xml"]
        for k in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
            if k in blobs:
                blobs[k] = re.sub(r"<(?:Override|Relationship)\b[^>]*calcChain[^>]*/>", "", blobs[k].decode("utf-8")).encode("utf-8")

    os.makedirs(os.path.dirname(target), exist_ok=True)
    tmp = target + ".tmp"
    order = ["[Content_Types].xml"] + [n for n in names if n != "[Content_Types].xml" and n in blobs]
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in order:
            zout.writestr(n, blobs[n])
    try:
        os.replace(tmp, target)
    except PermissionError:  # the file is open in Excel
        target = f"{os.path.splitext(target)[0]}_{time.strftime('%H%M%S')}.xlsx"
        os.replace(tmp, target)
    return {"ok": True, "path": target}


def safe_csv_name(name: str) -> str:
    base = os.path.basename(str(name or "")).strip()
    base = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", base)[:120] or "계기판기록.csv"
    return base if base.lower().endswith(".csv") else base + ".csv"


def open_in_explorer(path: str | None) -> None:
    target = os.path.abspath(path) if path else DATA_DIR
    inside = os.path.commonpath([target, DATA_DIR]) == DATA_DIR if os.path.splitdrive(target)[0] == os.path.splitdrive(DATA_DIR)[0] else False
    os.makedirs(DATA_DIR, exist_ok=True)
    if sys.platform != "win32":  # macOS / Linux: open the folder
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", DATA_DIR])
    elif inside and os.path.isfile(target):
        subprocess.Popen(["explorer", "/select,", target])
    else:
        os.startfile(DATA_DIR)  # type: ignore[attr-defined]


class Server(http.server.ThreadingHTTPServer):
    allow_reuse_address = False  # never share a port with another program on Windows
    daemon_threads = True


class Handler(http.server.BaseHTTPRequestHandler):
    server_version = "odometer-photo-log/" + VERSION

    def log_message(self, fmt, *args):  # keep the console quiet
        pass

    # helpers
    def _host_ok(self) -> bool:
        host = (self.headers.get("Host") or "").lower()
        return host in (f"127.0.0.1:{state['port']}", f"localhost:{state['port']}")

    def _send(self, code: int, body: bytes, ctype: str) -> None:
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, code: int, obj) -> None:
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def _authed(self) -> bool:
        if secrets.compare_digest(self.headers.get("X-OdoLog-Token", ""), TOKEN):
            return True
        # <img> tags cannot send headers, so preview images may carry the token in the address
        url = urlparse(self.path)
        if self.command == "GET" and url.path.startswith("/api/preview/"):
            return secrets.compare_digest((parse_qs(url.query).get("t") or [""])[0], TOKEN)
        return False

    def _body(self) -> bytes:
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_BODY:
            raise ValueError("too_large")
        return self.rfile.read(n) if n else b""

    def _page(self) -> None:
        try:
            html = build_page()
        except (OSError, ValueError):
            return self._send(500, "app/odo-log.html 파일을 찾지 못했습니다.".encode("utf-8"), "text/plain; charset=utf-8")
        html = html.replace("<head>", f'<head>\n<meta name="odolog-token" content="{TOKEN}">', 1)
        self._send(200, html.encode("utf-8"), "text/html; charset=utf-8")

    # routes
    def do_GET(self):
        state["last_seen"] = time.time()
        if not self._host_ok():
            return self._send(403, b"forbidden", "text/plain")
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            return self._page()
        if path == "/favicon.ico":
            return self._send(204, b"", "image/x-icon")
        if not path.startswith("/api/") or not self._authed():
            return self._json(403, {"error": "forbidden"})
        if path == "/api/ping":
            tpl, car = find_template(), find_carlog()
            return self._json(200, {"ok": True, "version": VERSION, "format": FORMAT_VERSION, "reader": reader_status(),
                                    "dataDir": DATA_DIR, "models": list(MODELS),
                                    "template": os.path.basename(tpl) if tpl else None,
                                    "templateMtime": os.path.getmtime(tpl) if tpl else None,
                                    "carlog": os.path.basename(car) if car else None,
                                    "carlogMtime": os.path.getmtime(car) if car else None})
        if path == "/api/carlog":
            return self._json(200, carlog_data())
        if path == "/api/entered":
            try:
                return self._json(200, read_entered())
            except EnteredUnreadable:
                return self._json(500, {"error": "bad_file", "message": "data/entered.json 파일을 읽지 못했습니다"})
        if path == "/api/records":
            if os.path.exists(RECORDS):
                with open(RECORDS, "rb") as f:
                    return self._send(200, f.read(), "application/json; charset=utf-8")
            return self._json(200, {"rows": []})
        if path.startswith("/api/preview/"):
            fp = preview_path(unquote(path[len("/api/preview/"):]))
            if not fp or not os.path.isfile(fp):
                return self._json(404, {"error": "not_found"})
            with open(fp, "rb") as f:
                body = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "image/jpeg")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "private, max-age=86400")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            self.wfile.write(body)
            return None
        return self._json(404, {"error": "not_found"})

    def do_POST(self):
        state["last_seen"] = time.time()
        if not self._host_ok():
            return self._send(403, b"forbidden", "text/plain")
        path = urlparse(self.path).path
        if not path.startswith("/api/") or not self._authed():
            return self._json(403, {"error": "forbidden"})
        try:
            body = self._body()
        except ValueError:
            return self._json(413, {"error": "too_large"})
        try:
            if path == "/api/heic":
                return self._send(200, heic_to_jpg(body), "image/jpeg")
            if path == "/api/preview":
                q = parse_qs(urlparse(self.path).query)
                name = save_preview((q.get("id") or [""])[0], (q.get("name") or [""])[0], body)
                return self._json(200, {"ok": True, "file": name})
            data = json.loads(body.decode("utf-8") or "{}") if body else {}
            if path == "/api/read":
                photos = [p for p in data.get("photos", []) if isinstance(p, dict)
                          and (isinstance(p.get("data"), str) or isinstance(p.get("preview"), str))]
                if not photos or len(photos) > MAX_PHOTOS:
                    return self._json(400, {"error": "bad_request", "message": f"photos: 1-{MAX_PHOTOS}"})
                model = data.get("model") if data.get("model") in MODELS else MODELS[0]
                return self._json(200, read_photos(photos, model))
            if path == "/api/cancel":
                return self._json(200, {"ok": True, "cancelled": cancel_all()})
            if path == "/api/records":
                if not isinstance(data, dict) or not isinstance(data.get("rows"), list):
                    return self._json(400, {"error": "bad_request"})
                try:
                    rev, backup = save_records(data)
                except FormatRefused as e:
                    return self._json(e.status, e.body)
                except SaveConflict as c:
                    return self._json(409, {"error": "conflict", "rev": c.rev})
                return self._json(200, {"ok": True, "path": RECORDS, "rev": rev, "backup": backup})
            if path == "/api/entered":
                if not isinstance(data, dict) or not isinstance(data.get("marks"), list):
                    return self._json(400, {"error": "bad_request"})
                try:
                    rev = save_entered(data)
                except SaveConflict as c:
                    return self._json(409, {"error": "conflict", "rev": c.rev})
                except EnteredUnreadable:
                    return self._json(500, {"error": "bad_file", "message": "data/entered.json 파일을 읽지 못해 저장하지 않았습니다"})
                return self._json(200, {"ok": True, "rev": rev})
            if path == "/api/csv":
                os.makedirs(DATA_DIR, exist_ok=True)
                target = os.path.join(DATA_DIR, safe_csv_name(data.get("name")))
                with open(target, "w", encoding="utf-8", newline="") as f:
                    f.write(str(data.get("text") or ""))
                return self._json(200, {"ok": True, "path": target})
            if path == "/api/xlsx":
                res = export_xlsx(data.get("rows"))
                return self._json(200 if res.get("ok") else 500, res)
            if path == "/api/open":
                open_in_explorer(data.get("path"))
                return self._json(200, {"ok": True})
            if path == "/api/quit":
                self._json(200, {"ok": True})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return None
        except Exception as e:  # report, keep serving
            return self._json(500, {"error": "failed", "message": str(e)[:300]})
        return self._json(404, {"error": "not_found"})


def watchdog(httpd: Server) -> None:
    while True:
        time.sleep(15)
        with lock:
            busy = state["inflight"] > 0
        if not busy and time.time() - state["last_seen"] > IDLE_EXIT_SECONDS:
            say("브라우저 창이 닫혀 있어서 계기판 사진 기록 서버를 끝냅니다.")
            httpd.shutdown()
            return


def make_server() -> Server:
    for port in PORTS:
        try:
            httpd = Server(("127.0.0.1", port), Handler)
        except OSError:
            continue
        state["port"] = port
        return httpd
    raise SystemExit(f"빈 포트를 찾지 못했습니다 ({PORTS[0]}-{PORTS[-1]}). ODOLOG_PORT로 다른 번호를 정할 수 있습니다.")


def main() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
    except Exception:
        pass
    if not os.path.exists(PAGE_SRC):
        say(f"'{PAGE_SRC}' 파일이 없습니다. 폴더 구성을 확인해 주세요.")
        sys.exit(1)
    os.makedirs(DATA_DIR, exist_ok=True)
    pruned = prune_previews()
    httpd = make_server()
    url = f"http://127.0.0.1:{state['port']}/"
    status = reader_status()
    say("계기판 사진 기록 실행 중")
    say(f"  주소: {url}")
    say(f"  기록 폴더: {DATA_DIR}")
    if pruned:
        say(f"  기록에서 지운 사진의 미리보기 {pruned}개를 정리했습니다.")
    if not status["sdk"]:
        say("  anthropic 패키지가 없어 숫자 자동 판독 없이 엽니다 (설치: python -m pip install -r requirements.txt).")
    elif not status["key"]:
        say("  API 키가 없어 숫자 자동 판독 없이 엽니다 (ANTHROPIC_API_KEY 또는 .env 파일).")
    else:
        say("  숫자 자동 판독: Claude API (내 API 키, 비용은 키 주인 부담)")
    say("이 창을 닫거나 브라우저 창을 닫고 3분이 지나면 끝납니다.")
    threading.Thread(target=watchdog, args=(httpd,), daemon=True).start()
    if "--no-browser" not in sys.argv:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        cancel_all()
        httpd.server_close()


if __name__ == "__main__":
    main()
