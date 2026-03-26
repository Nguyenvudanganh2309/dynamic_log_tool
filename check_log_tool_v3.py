"""
check_log_tool_v3.py
─────────────────────────────────────────────────────────────────────
Tool kiểm tra fail log Apple Watch factory (DFU / Burn-In)

Cách dùng:
  1. Chỉnh phần CONFIG bên dưới
  2. python check_log_tool_v3.py

Khi gặp EC/Station chưa có rule → ghi "Need to check more" vào Excel
Để thêm rule mới → tìm EC_ROUTING bên dưới và thêm vào
"""

import os
import re
import zipfile
from dataclasses import dataclass
from typing import Optional, List, Dict

import pandas as pd
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ═══════════════════════════════════════════════════════════════════
# CONFIG — chỉnh tại đây trước khi chạy
# ═══════════════════════════════════════════════════════════════════

BASE_DIR        = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_FOLDER = os.path.join(BASE_DIR, "download_folder")
OUTPUT_EXCEL    = os.path.join(BASE_DIR, "check_log_result.xlsx")

# Để None → dùng SINGLE_SN | Điền path Excel → đọc từ cột đầu tiên
INPUT_EXCEL = r'C:\Users\ram_nguyen\Desktop\Py\2.Raw\9. Check Fail Log\List_SN.xlsx'
SINGLE_SN   = "HMHHNR005CZ0000LQ7"

RAW_COOKIE = """accn01=LI0rFMyKxFL6LUwdkBJgQC7b7vcAA8RSedAj2A==; maintenance_mode=FALSE; dslang=US-EN; site=USA; timezonename=Asia/Bangkok; os_type=Win32; mopvalidation=true; acshd=AaRGsXqamjF6bZsDL2M1NDYxNTIyLWFjZjMtNGIwMC1iODJmLTE1MmM5ZWYxNGNlZgQh38Q51xLyqY38fo2dfmkxjw6exfPWaCil8WNgyxrbgxvXCtRnPt5fYjw1vOWIA6xch1oUT3GBZaaglKBn8sSuTe6T0HAOP1vZ2gS5FKIAcIKlJDPfnfNycJfUIlxKmHNRPCfOx3rZ+bXLb1z4to6cWbk010PsJ/U1Dyo0G96xGuiH6u/SvnbEjjMvUIKt9FX4cEmy9Hb5z/eDwPKGkJ+phua60ZAlBwf6qV/naV9tHgR4SScxKS8rDvFx6YuzVVcoyAR7PNN/hVlrhBar/tyljp+k9snfcs6EC6dRa6pYsWiSWJi+RzRumLR/W+jOM0dgr/MdZ3m05D6dw5S6cS8OIsn3olSpal0T2Kj7xpTi3gkiOqQG8AKM98HifpcoLqYCEndUJ/x006Y2qQlZYE9HvydimT6nUlAjjuMbzXKm4hDnzfKq7AMFH5RsXdePEIvWgYlSzG5d7GP+X5ZwPEViQf29MBPQyqJ30+A+uddMQ7nwWGDVm4hKsTFBFs+b+PhjCweIDPuCxT5zzQTH7QVMuaAl3nvyPp+ifTOgEoGZ19hyXKqDm+nBaaRiWpJUzeouABwsB9rqhc+zxtm0EYRQqSrVeZqlCCZVIVWhe9rg2d3Jq7oKYUXu5OE6CvLdTnbN2YOTwyp5ci5JmpmQTwcbzyZD0OvePEjhiyri5yj2cM1ME00sasadpL1wfr8BszAZUwkDVQSK9dLXgg6b/2fLawmIIXd3yr7PaiHiOL+5cgUI; mop_session_id=MOPTOKEN7ce153e137934246966efafe23221829643bee5b04727beb53e8f0c5162e0506; ADRUM=s=1774488965292&r=https%3A%2F%2Fmanufacturing.apple.com%2F%3F0; kndctr_E365511066B35C8A0A495C64_AdobeOrg_identity=CiY2MzkyMzUwMTc4MjMxNzMwNDU5Mjk1NjkwNzI3NTI2NTQ1Mzc0MVITCIOU1rbbMhABGAEqBEpQTjMwAPABoqijvtIz; kndctr_E365511066B35C8A0A495C64_AdobeOrg_cluster=jpn3"""


# ═══════════════════════════════════════════════════════════════════
# EC ROUTING TABLE — thêm rule mới tại đây khi gặp EC chưa có
# ═══════════════════════════════════════════════════════════════════
#
# keywords : list từ khóa cần match trong ErrorCode (case-insensitive)
# station  : "DFU" | "BURNIN" | "ANY"
# log      : "restore_host" | "smokey" | "uart_kis"
#
EC_ROUTING: List[Dict] = [
    # ── Restore / DFU ────────────────────────────────────────────────
    {"keywords": ["soc restore"],
     "station": "ANY",    "log": "restore_host"},

    # ── RF Baseband — BURNIN (smokey) ────────────────────────────────
    {"keywords": ["molotov", "gpio22", "gpio17",
                  "baseband_smtqt", "bbsim", "bbloadfw",
                  "parse_bbsim", "parse_bbloadfw"],
     "station": "BURNIN", "log": "smokey"},

    {"keywords": ["bblib"],
     "station": "BURNIN", "log": "smokey"},

    # ── RF Baseband — DFU/ANY (uart_kis) ─────────────────────────────
    {"keywords": ["bbsmtqt", "bbdfu", "sedumpaclog",
                  "stark", "disableeusb", "setdutcommpath"],
     "station": "ANY",    "log": "uart_kis"},

    # ── Power / ADC / PMU — BURNIN (smokey) ──────────────────────────
    {"keywords": ["state_systemactive", "currentcheck",
                  "parsenum", "ibat", "ibuck", "ildo",
                  "appmux_gpio", "pmu"],
     "station": "BURNIN", "log": "smokey"},

    # ── Power / ADC / PMU — DFU (uart_kis) ───────────────────────────
    {"keywords": ["state_systemactive", "currentcheck",
                  "parsenum", "ibat", "ibuck", "ildo",
                  "appmux_gpio", "pmu"],
     "station": "DFU",    "log": "uart_kis"},

    # ── SOC CrackDetect / GPIO (BURNIN, uart_kis) ────────────────────
    {"keywords": ["crackdetect", "socgpio"],
     "station": "BURNIN", "log": "uart_kis"},

    # ── Attribute (generic) ───────────────────────────────────────────
    {"keywords": ["attribute"],
     "station": "ANY",    "log": "uart_kis"},
]

# Fallback chain khi log chính không có trong zip
# smokey không có → thử restore_host → uart_kis
# restore_host không có → thử uart_kis
LOG_FALLBACK: Dict[str, List[str]] = {
    "smokey":        ["restore_host", "uart_kis"],
    "restore_host":  ["uart_kis"],
}


# ═══════════════════════════════════════════════════════════════════
# DATA CLASSES
# ═══════════════════════════════════════════════════════════════════

@dataclass
class DCSDResult:
    sn: str
    log_file: str
    status_code: str
    checkpoint: str
    elapsed_sec: str
    failure_depths: list
    root_code: str
    root_error: str
    raw_anchor: str

@dataclass
class MolotovResult:
    sn: str
    log_file: str
    platform: str
    build: str
    node_name: str
    test_type: str
    error_detail: str
    raw_anchor: str


# ═══════════════════════════════════════════════════════════════════
# PARSER — TẦNG 1
# ═══════════════════════════════════════════════════════════════════

def parse_dcsd_log(log_content: str, sn: str, log_file: str) -> Optional[DCSDResult]:
    """
    Tìm từ dưới lên anchor 'Restore completed, status:'.
    Extract: status_code, checkpoint fingerprint, elapsed time, failure depths.
    Returns None nếu không tìm thấy anchor (log là PASS hoặc không đúng format).
    """
    lines = log_content.splitlines()

    anchor_idx = None
    for i in range(len(lines) - 1, -1, -1):
        if "Restore completed, status:" in lines[i]:
            anchor_idx = i
            break

    if anchor_idx is None:
        return None

    anchor_line = lines[anchor_idx]
    m = re.search(r"Restore completed, status:\s*(-?\d+)", anchor_line)
    status_code = m.group(1) if m else "unknown"

    checkpoint     = "unknown"
    elapsed_sec    = "unknown"
    failure_depths = []

    for line in lines[anchor_idx: anchor_idx + 30]:
        if "Restore Checkpoint Fingerprint:" in line:
            m = re.search(r"Fingerprint:\s*(\S+)", line)
            if m:
                checkpoint = m.group(1)
        elif "Elapsed time" in line:
            m = re.search(r"Elapsed time.*?:\s*(\d+)", line)
            if m:
                elapsed_sec = m.group(1)
        elif re.search(r"Depth:\d+", line):
            m = re.search(r"Depth:(\d+)\s+Code:(-?\d+)\s+Error:(.+)", line)
            if m:
                failure_depths.append({
                    "depth": int(m.group(1)),
                    "code":  m.group(2),
                    "error": m.group(3).strip()
                })

    root_code  = "unknown"
    root_error = "unknown"
    if failure_depths:
        deepest   = max(failure_depths, key=lambda x: x["depth"])
        root_code  = deepest["code"]
        root_error = deepest["error"]

    return DCSDResult(
        sn=sn, log_file=log_file,
        status_code=status_code, checkpoint=checkpoint,
        elapsed_sec=elapsed_sec, failure_depths=failure_depths,
        root_code=root_code, root_error=root_error,
        raw_anchor=anchor_line.strip()
    )


def parse_molotov_log(log_content: str, sn: str, log_file: str) -> Optional[MolotovResult]:
    """
    Tìm từ dưới lên 'SmokeyResults:'.
    Extract: platform, build từ header, node_name / test_type / error_detail từ SmokeyResults line.
    Returns None nếu không có SmokeyResults (log là PASS).
    """
    lines = log_content.splitlines()

    platform = "unknown"
    build    = "unknown"
    for line in lines[:10]:
        m = re.match(r"^(N\d+\S*)\s+(\S+)\s+\(", line)
        if m:
            platform = m.group(1)
            build    = m.group(2)
            break

    smokey_line = None
    for line in reversed(lines):
        if "SmokeyResults:" in line:
            smokey_line = line.strip()
            break

    if smokey_line is None:
        return None

    m = re.search(
        r'SmokeyResults: failed action "(.+?)" at node \d+ iteration \S+: (\w+):(.+)',
        smokey_line
    )
    if not m:
        return MolotovResult(
            sn=sn, log_file=log_file, platform=platform, build=build,
            node_name="unknown", test_type="unknown",
            error_detail=smokey_line, raw_anchor=smokey_line
        )

    return MolotovResult(
        sn=sn, log_file=log_file, platform=platform, build=build,
        node_name=m.group(1), test_type=m.group(2),
        error_detail=m.group(3).strip(), raw_anchor=smokey_line
    )


# ═══════════════════════════════════════════════════════════════════
# PARSER — TẦNG 2 DETAIL
# ═══════════════════════════════════════════════════════════════════

def get_dcsd_detail(log_content: str, checkpoint: str) -> dict:
    """
    Tìm block checkpoint fail trong restore_host log:
      BEGIN : dòng 'Started checkpoint id: 0x{CP}' hoặc 'CHECKPOINT BEGIN:...{CP}'
      END   : dòng 'CHECKPOINT FAILURE:...{CP}'

    Từ block đó extract:
      - checkpoint_name    : tên step (await_update_se, fuse_baseband, ...)
      - inline_errors      : errors nhúng trực tiếp trong FAILURE line — [N]D(msg)
      - key_errors         : [ERR] / CFError lines trong block — deduplicated
      - restore_step_error : dòng restore-step-error nếu có
      - detail_confidence  : HIGH nếu tìm được block, LOW nếu fallback
    """
    cp     = checkpoint.replace(".FFFF", "").upper()   # "132F"
    cp_hex = f"0x{cp}"                                  # "0x132F"
    lines  = log_content.splitlines()

    begin_idx   = None
    failure_idx = None

    for i, line in enumerate(lines):
        upper = line.upper()
        if cp_hex.upper() in upper or cp.upper() in upper:
            if "CHECKPOINT BEGIN" in upper or "STARTED CHECKPOINT" in upper:
                begin_idx = i
            elif "CHECKPOINT FAILURE" in upper:
                failure_idx = i

    # Fallback: không tìm được block → scan [ERR] / CFError gần cuối log
    if begin_idx is None or failure_idx is None:
        key_errors = []
        for line in reversed(lines):
            if any(x in line for x in ["CFError", "[ERR]", "CHECKPOINT FAILURE", "restore-step-error"]):
                key_errors.append(line.strip())
            if len(key_errors) >= 10:
                break
        return {
            "checkpoint_name":    "unknown",
            "begin_line":         None,
            "failure_line":       None,
            "inline_errors":      [],
            "key_errors":         list(reversed(key_errors)),
            "restore_step_error": None,
            "detail_confidence":  "LOW",
        }

    # Extract checkpoint name từ begin line
    cp_name = "unknown"
    m = re.search(r"\[0x[0-9A-Fa-f]+\]\s+(\w+)", lines[begin_idx])
    if not m:
        m = re.search(r"checkpoint id: 0x\w+\s+\((\w+)\)", lines[begin_idx])
    if m:
        cp_name = m.group(1)

    failure_line  = lines[failure_idx].strip()

    # Inline errors: pattern [N]D(msg) hoặc [N]LD(msg) trong FAILURE line
    inline_errors = re.findall(r"\[\d+\]L?D\(([^)]+)\)", failure_line)

    # restore-step-error trong 10 dòng sau failure
    restore_step_error = None
    for line in lines[failure_idx: failure_idx + 10]:
        if "restore-step-error" in line:
            restore_step_error = line.strip()
            break

    # [ERR] / CFError lines trong block — deduplicated
    block      = lines[begin_idx: failure_idx + 1]
    key_errors = []
    seen       = set()
    for line in block:
        stripped = line.strip()
        if any(x in stripped for x in ["[ERR]", "CFError domain", "updater_log: [ERR]"]):
            key = re.sub(r"\[[\d.]+\]", "", stripped)[:100]
            if key not in seen:
                seen.add(key)
                key_errors.append(stripped)

    confidence = "HIGH" if (key_errors or inline_errors) else "LOW"

    return {
        "checkpoint_name":    cp_name,
        "begin_line":         lines[begin_idx].strip(),
        "failure_line":       failure_line,
        "inline_errors":      inline_errors,
        "key_errors":         key_errors[:15],
        "restore_step_error": restore_step_error,
        "detail_confidence":  confidence,
    }


def _parse_rffe_device_table(lines: list, header_idx: int) -> list:
    """
    Parse bảng device sau dòng header 'Devices Missing/Matched/...'
    Format: [BBLOG]: addr   pid    name    manufacturer   revid  optional
    Trả về list tên IC (name column), bỏ qua dòng '-' (unknown name).
    Dừng khi gặp dòng trống hoặc header khác.
    """
    devices = []
    # Bỏ qua dòng header (addr pid...) và dòng ---
    for line in lines[header_idx + 1:]:
        stripped = line.strip()
        if not stripped or stripped.startswith("[BBLOG]: -"):
            # Dòng trống hoặc bắt đầu section mới
            if not stripped:
                break
            continue
        if "[BBLOG]:" not in stripped:
            break
        # Parse: [BBLOG]: addr   pid    name   manufacturer   ...
        # Bỏ prefix [BBLOG]:
        content = re.sub(r"^\[BBLOG\]:\s*", "", stripped)
        parts   = content.split()
        # parts[0]=addr, parts[1]=pid, parts[2]=name hoặc '-'
        if len(parts) >= 3 and parts[2] != "-":
            devices.append(parts[2])
    return devices


def get_molotov_detail(log_content: str, test_type: str) -> dict:
    """
    Tìm block test fail trong Smokey log:
      BEGIN : '[BBMTE]: Using N loops for {test_type}'
      END   : '[BBMTE]: {test_type} finished with result false'

    Extract thông minh theo test_type:
      bbrffe  → parse bảng 'Devices Missing' → list tên IC bị missing
      bbrtrans → PCIE timeout + register dump
      other   → [ERR] lines

    Trả về:
      - missing_devices : list IC missing (chỉ có với bbrffe)
      - key_errors      : [ERR] + PCIE lines
      - dfu_result      : dòng dfu results nếu có
      - duration_sec    : thời gian test
    """
    lines     = log_content.splitlines()
    begin_idx = None
    end_idx   = None

    for i, line in enumerate(lines):
        if "[BBMTE]: Using" in line and f"for {test_type}" in line:
            begin_idx = i
        elif f"[BBMTE]: {test_type} finished with result false" in line:
            end_idx = i
            break

    # Fallback nếu không tìm được block boundary
    if begin_idx is None or end_idx is None:
        smokey_idx = None
        for i in range(len(lines) - 1, -1, -1):
            if "SmokeyResults:" in lines[i]:
                smokey_idx = i
                break
        key_errors = []
        if smokey_idx:
            for line in lines[max(0, smokey_idx - 200): smokey_idx]:
                if "[ERR]" in line:
                    key_errors.append(line.strip())
        return {
            "begin_line":     None,
            "end_line":       None,
            "missing_devices": [],
            "key_errors":     key_errors[-10:],
            "dfu_result":     None,
            "duration_sec":   None,
        }

    begin_line = lines[begin_idx].strip()
    end_line   = lines[end_idx].strip()

    m = re.search(r"finished with result \w+ , ([\d.]+)s", end_line)
    duration_sec = m.group(1) if m else None

    block = lines[begin_idx: end_idx + 1]

    # ── bbrffe: parse bảng Devices Missing ───────────────────────────
    # Chỉ parse section có header chứa "Devices Missing"
    # (Transceiver: Devices Missing, Baseband: Devices Missing...)
    # Bỏ qua: Devices Expected, Devices Scanned, Devices Matched, SuBus:...
    missing_devices = []
    if test_type == "bbrffe":
        for i, line in enumerate(block):
            if "[BBLOG]:" not in line:
                continue
            content = re.sub(r"^\[BBLOG\]:\s*", "", line.strip())
            if "Devices Missing" not in content:
                continue
            # Tìm dòng --- (bắt đầu data)
            table_start = None
            for j in range(i + 1, min(i + 5, len(block))):
                if "---" in block[j]:
                    table_start = j + 1
                    break
            if table_start is None:
                continue
            # Parse từng dòng — dừng ngay khi gặp dòng trống (kể cả [BBLOG]: rỗng)
            for device_line in block[table_start:]:
                s = device_line.strip()
                if not s:
                    break
                if "[BBLOG]:" not in s:
                    break
                # Bỏ prefix [BBLOG]: rồi check content thực sự có gì không
                content = re.sub(r"^\[BBLOG\]:\s*", "", s)
                if not content:
                    break   # dòng [BBLOG]: rỗng = hết bảng
                row = content.split()
                # row: addr  pid  name  manufacturer...
                if (len(row) >= 3
                        and re.match(r"\d+:\d+", row[0])
                        and row[2] != "-"
                        and row[2] not in missing_devices):
                    missing_devices.append(row[2])

    # ── [ERR] lines + PCIE registers (dùng cho bbrtrans và các loại khác) ──
    key_errors = []
    seen       = set()
    for line in block:
        stripped = line.strip()
        if "[ERR]" in stripped:
            key = re.sub(r"\d+", "N", stripped)[:120]
            if key not in seen:
                seen.add(key)
                key_errors.append(stripped)
        elif any(x in stripped for x in ["APCIE_CONFIG", "PCIELINT", "LINKSTS", "bb_perst"]):
            key_errors.append(stripped)

    # dfu_result line
    dfu_result = None
    for line in reversed(block):
        if "dfu results:" in line and test_type in line:
            dfu_result = line.strip()
            break

    return {
        "begin_line":      begin_line,
        "end_line":        end_line,
        "missing_devices": missing_devices,
        "key_errors":      key_errors[:20],
        "dfu_result":      dfu_result,
        "duration_sec":    duration_sec,
    }


def parse_uart_kis(content: str, ec_lower: str) -> dict:
    """
    Parse uart_kis.log theo loại EC:
      BBMTE   : bbsmtqt, bbdfu, sedumpaclog, crackdetect, socgpio, bbsim, bbloadfw
                → tìm [BBMTE]:...FAIL hoặc smtqt results:...fail
      Stark   : stark, disableeusb, setdutcommpath
                → tìm dòng ERROR: chứa Stark pattern
      Power   : ibat, ibuck, ildo, appmux_gpio, pmu, state_systemactive, currentcheck, parsenum
                → tìm BIST / ADC reading của channel tương ứng
      Generic : fallback tìm keyword chung từ dưới lên
    """
    lines = content.splitlines()

    # ── BBMTE / Baseband ────────────────────────────────────────────
    if any(k in ec_lower for k in ["bbsmtqt", "bbdfu", "sedumpaclog", "crackdetect",
                                    "socgpio", "baseband_smtqt", "bbsim", "bbloadfw"]):
        fail_lines = []
        for line in lines:
            s = line.strip()
            if "[BBMTE]:" in s and " FAIL" in s and "finished with result false" not in s:
                fail_lines.append(s)
            elif "smtqt results:" in s.lower() and " fail" in s.lower():
                fail_lines.append(s)
            elif ("ERROR: Not Ready:" in s and
                  any(p in s for p in ["Firmware has not been loaded",
                                       "Failed to send ping", "BasebandTest Failed"])):
                fail_lines.append(s)
            elif "ERROR: Not Found:" in s and "stark" in s.lower():
                fail_lines.append(s)

        if fail_lines:
            seen, deduped = set(), []
            for l in fail_lines:
                k = re.sub(r"\d+", "N", l)[:100]
                if k not in seen:
                    seen.add(k)
                    deduped.append(l)
            return {
                "result":     deduped[-1][:200],
                "detail":     " || ".join(deduped[-5:]),
                "confidence": "HIGH",
            }
        return {"result": "uart_kis: no BBMTE FAIL line found", "detail": "", "confidence": "LOW"}

    # ── Stark / DisableEUSB ─────────────────────────────────────────
    if any(k in ec_lower for k in ["stark", "disableeusb", "setdutcommpath"]):
        STARK_PATTERNS = [
            "Command operation Failed!!",
            "ParseOptions Failed!!",
            "Failed to find a particular variable for a match value",
            "Error Starting Stark",
            "No stark nodes found",
            "stark",
        ]
        stark_errs = []
        for line in lines:
            s = line.strip()
            if s.startswith("ERROR:") and any(p in s for p in STARK_PATTERNS):
                stark_errs.append(s)
        if stark_errs:
            return {
                "result":     stark_errs[-1][:200],
                "detail":     " || ".join(stark_errs[-5:]),
                "confidence": "MED",
            }
        return {"result": "uart_kis: no Stark error found", "detail": "", "confidence": "LOW"}

    # ── Power / ADC / PMU ───────────────────────────────────────────
    if any(k in ec_lower for k in ["state_systemactive", "currentcheck", "parsenum",
                                    "ibat", "ibuck", "ildo", "appmux_gpio", "pmu"]):
        m = re.search(r"(ibat|ibuck\d+|ildo\d+|appmux_gpio\d+|appmux_[\w]+|ldo\d+)", ec_lower)
        key_ch = m.group(1) if m else None

        bist_lines = []
        for line in lines:
            s = line.strip()
            if ("BIST " in s or "ADC Channel" in s or
                    (key_ch and key_ch in s.lower() and "mA" in s)):
                bist_lines.append(s)

        relevant = [l for l in bist_lines if key_ch and key_ch in l.lower()] if key_ch else []
        return {
            "result": (f"Power/ADC: {key_ch or 'unknown channel'} — "
                       + (relevant[-1][:150] if relevant else "(no reading found)")),
            "detail":     " || ".join((relevant or bist_lines)[-5:]),
            "confidence": "MED" if relevant else "LOW",
        }

    # ── Generic fallback ────────────────────────────────────────────
    keywords = ["wifi --on", "wifi --off", "bluetooth --on", "bluetooth --off",
                "smokeyresults", "baseband", "failed", "error"]
    for line in reversed(lines):
        if any(kw in line.lower() for kw in keywords):
            return {"result": line.strip()[:200], "detail": "", "confidence": "MED"}

    return {"result": "Need to check more", "detail": "", "confidence": "LOW"}


# ═══════════════════════════════════════════════════════════════════
# ZIP UTILITIES
# ═══════════════════════════════════════════════════════════════════

def find_log_paths(zip_path: str) -> dict:
    """
    Scan factory systemArchive zip, trả về path của từng log type.
    {
      "restore_host": "user/DCSD/restore_host_09-04-03_335.log",
      "smokey":       "user/LogCollector/Molotov/Smokey.log",
      "uart_kis":     "user/DutCommunication/uart_kis.log",
    }
    """
    found = {}
    with zipfile.ZipFile(zip_path) as z:
        for name in z.namelist():
            nl = name.lower()
            if "dcsd/restore_host" in nl and nl.endswith(".log"):
                found["restore_host"] = name
            elif "molotov/smokey.log" in nl:
                found["smokey"] = name
            elif "dutcommunication/uart_kis.log" in nl:
                found["uart_kis"] = name
    return found


def find_zip_by_sn(sn: str, folder: str) -> Optional[str]:
    """Tìm file zip trong folder có tên chứa SN (case-insensitive)."""
    sn_lower = sn.strip().lower()
    for f in os.listdir(folder):
        if f.lower().endswith(".zip") and sn_lower in f.lower():
            return os.path.join(folder, f)
    return None


def copy_and_rename_log(zip_path: str, log_path_in_zip: str,
                        sn: str, result_label: str) -> str:
    """Copy file log từ zip ra folder copy_log_file, đặt tên {SN}_{result}.log."""
    output_dir = os.path.join(BASE_DIR, "copy_log_file")
    os.makedirs(output_dir, exist_ok=True)
    safe_label = re.sub(r'[\\/:*?"<>|]', "_", result_label)[:80]
    out_path   = os.path.join(output_dir, f"{sn}_{safe_label}.log")
    with zipfile.ZipFile(zip_path) as z:
        with z.open(log_path_in_zip) as src, open(out_path, "wb") as dst:
            dst.write(src.read())
    return out_path


# ═══════════════════════════════════════════════════════════════════
# INSIGHT API
# ═══════════════════════════════════════════════════════════════════

HIGHLIGHT_URL      = "https://manufacturing.apple.com/unit/service/v2/unit/highlights"
DOWNLOAD_TOKEN_URL = "https://manufacturing.apple.com/unit/service/v1/download-token"

API_JSON_HEADERS = {
    "User-Agent":   "Mozilla/5.0",
    "Accept":       "application/json",
    "Content-Type": "application/json",
    "Origin":       "https://manufacturing.apple.com",
    "Referer":      "https://manufacturing.apple.com/",
}
DOWNLOAD_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept":     "application/octet-stream",
    "Referer":    "https://manufacturing.apple.com/",
}
NEEDED_COOKIES = {"acshd", "mop_session_id", "site", "dslang"}


def create_session(raw_cookie: str) -> requests.Session:
    """Parse cookie string từ browser → tạo requests.Session."""
    cookies = {}
    for item in raw_cookie.split(";"):
        item = item.strip()
        if "=" not in item:
            continue
        k, v = item.split("=", 1)
        if k.strip() in NEEDED_COOKIES:
            cookies[k.strip()] = v.strip()
    if not cookies:
        raise RuntimeError("❌ Cookie không hợp lệ hoặc thiếu key cần thiết")
    session = requests.Session()
    session.cookies.update(cookies)
    session.verify = False
    return session


def query_insight(session: requests.Session, sn: str) -> Dict:
    """
    Query Insight API cho 1 SN.
    Trả về dict: SN, Station, ErrorCode, Value, LowerLimit, UpperLimit, InsightError
    """
    payload = {
        "serialNumber": sn,
        "testSelectionValues": ["CELL-CAL"],
        "headerAttributes": []
    }
    try:
        r = session.post(HIGHLIGHT_URL, headers=API_JSON_HEADERS, json=payload, timeout=30)
        r.raise_for_status()
    except Exception as e:
        return {"SN": sn, "Station": "", "ErrorCode": "", "InsightError": str(e)}

    data           = r.json()
    first_failures = data.get("tests", {}).get("FIRST_FAILURES", [])

    if not first_failures:
        return {"SN": sn, "Station": "", "ErrorCode": "PASS", "InsightError": ""}

    last     = first_failures[-1]
    symptoms = last.get("symptomsList", [])
    station  = last.get("stationName") or ""

    if not symptoms:
        return {"SN": sn, "Station": station, "ErrorCode": "", "InsightError": "No symptomsList"}

    s          = symptoms[0]
    error_code = " ".join(filter(None, [
        s.get("test") or "", s.get("sub_test") or "", s.get("sub_sub_test") or ""
    ])).strip()

    return {
        "SN":           sn,
        "Station":      station,
        "ErrorCode":    error_code,
        "Value":        s.get("value", ""),
        "LowerLimit":   s.get("lower_limit", ""),
        "UpperLimit":   s.get("upper_limit", ""),
        "InsightError": "",
    }


def download_log_zip(session: requests.Session, sn: str) -> str:
    """
    Download zip log mới nhất từ manufacturing portal.
    Lưu vào DOWNLOAD_FOLDER, trả về filepath.
    """
    # Lấy qualifier từ highlight
    payload = {
        "serialNumber": sn,
        "testSelectionValues": ["CELL-CAL"],
        "headerAttributes": []
    }
    r = session.post(HIGHLIGHT_URL, headers=API_JSON_HEADERS, json=payload, timeout=30)
    r.raise_for_status()
    blob      = r.json().get("tests", {}).get("FIRST_FAILURES", [])[-1].get("blobData", [])
    qualifier = blob[0]["qualifier"]

    # Lấy download token
    r = session.post(
        DOWNLOAD_TOKEN_URL,
        headers=API_JSON_HEADERS,
        json=[{"serialNumber": sn, "qualifier": qualifier}],
        timeout=30
    )
    r.raise_for_status()
    info         = r.json()[0]
    download_url = info["url"]
    token        = info["token"]

    # Download file
    r = session.get(
        download_url,
        headers=DOWNLOAD_HEADERS,
        params={"token": token},
        stream=True,
        timeout=60
    )
    r.raise_for_status()

    os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)
    test_name = re.sub(r'[\\/:*?"<>|]', "_", qualifier.split("~")[1])
    filepath  = os.path.join(DOWNLOAD_FOLDER, f"{sn}_{test_name}.zip")

    with open(filepath, "wb") as f:
        for chunk in r.iter_content(8192):
            if chunk:
                f.write(chunk)

    return filepath


# ═══════════════════════════════════════════════════════════════════
# ROUTING
# ═══════════════════════════════════════════════════════════════════

def get_routing(ec: str, station: str) -> Optional[Dict]:
    """
    Match EC + Station với EC_ROUTING table.
    Trả về rule đầu tiên khớp, None nếu không có → "Need to check more".
    """
    ec_lower      = ec.lower()
    station_upper = (station or "").upper()

    for rule in EC_ROUTING:
        if not any(kw in ec_lower for kw in rule["keywords"]):
            continue
        if rule["station"] != "ANY" and rule["station"] not in station_upper:
            continue
        return rule

    return None


# ═══════════════════════════════════════════════════════════════════
# CORE: check 1 SN
# ═══════════════════════════════════════════════════════════════════

def check_one_sn(zip_path: str, insight: Dict) -> Dict:
    """
    Nhận zip_path + insight dict → tìm log → parse tầng 1 + tầng 2 → trả về result dict.

    Fallback chain khi log chính không có trong zip:
      smokey       → restore_host → uart_kis
      restore_host → uart_kis
    """
    sn         = insight["SN"]
    station    = insight.get("Station", "")
    error_code = insight.get("ErrorCode", "")
    base       = {k: v for k, v in insight.items() if k != "InsightError"}

    # PASS từ Insight → không cần check log
    if error_code == "PASS":
        return {**base, "LogResult": "PASS", "Detail": "", "Confidence": ""}

    # Tìm routing rule
    rule = get_routing(error_code, station)
    if rule is None:
        return {
            **base,
            "LogResult":  "Need to check more",
            "Detail":     f"No rule for EC='{error_code}' Station='{station}'",
            "Confidence": "NONE",
        }

    # Tìm log path trong zip — với fallback chain
    log_key  = rule["log"]
    paths    = find_log_paths(zip_path)
    log_path = paths.get(log_key)

    if log_path is None:
        for fb_key in LOG_FALLBACK.get(log_key, []):
            fb_path = paths.get(fb_key)
            if fb_path:
                log_path = fb_path
                log_key  = fb_key
                break

    if log_path is None:
        return {
            **base,
            "LogResult":  "Need to check more",
            "Detail":     f"Log file '{rule['log']}' not found in zip (no fallback available)",
            "Confidence": "NONE",
        }

    # Đọc log content
    with zipfile.ZipFile(zip_path) as z:
        content = z.read(log_path).decode("utf-8", errors="replace")

    # ── restore_host log ─────────────────────────────────────────
    if log_key == "restore_host":
        t1 = parse_dcsd_log(content, sn, log_path)

        # PASS hoặc status=0
        if t1 is None or t1.status_code == "0":
            if "burnin" in station.lower():
                return {
                    **base, "LogFile": log_path,
                    "LogResult": "DFU PASS — Molotov/Smokey log not available (test interrupted?)",
                    "Detail": "", "Confidence": "LOW",
                }
            return {**base, "LogFile": log_path, "LogResult": "PASS", "Detail": "", "Confidence": "HIGH"}

        t2 = get_dcsd_detail(content, t1.checkpoint)

        detail_parts = []
        if t2["inline_errors"]:
            detail_parts.append("Inline: " + " | ".join(t2["inline_errors"]))
        if t2["key_errors"]:
            detail_parts.append("Errors: " + " || ".join(t2["key_errors"][:5]))
        if t2["restore_step_error"]:
            detail_parts.append("StepErr: " + t2["restore_step_error"][:200])

        return {
            **base,
            "LogFile":        log_path,
            "LogResult":      f"[{t1.status_code}] {t1.root_error}",
            "Checkpoint":     t1.checkpoint,
            "CheckpointName": t2["checkpoint_name"],
            "ElapsedSec":     t1.elapsed_sec,
            "Detail":         "\n".join(detail_parts) if detail_parts else (t2["failure_line"] or ""),
            "Confidence":     t2["detail_confidence"],
        }

    # ── Smokey log ───────────────────────────────────────────────
    elif log_key == "smokey":
        t1 = parse_molotov_log(content, sn, log_path)
        if t1 is None:
            return {**base, "LogFile": log_path, "LogResult": "PASS", "Detail": "", "Confidence": "HIGH"}

        t2 = get_molotov_detail(content, t1.test_type)

        detail_parts = []

        # bbrffe: ưu tiên missing_devices, rõ ràng hơn raw [ERR]
        if t2["missing_devices"]:
            detail_parts.append("Missing IC: " + ", ".join(t2["missing_devices"]))
        elif t2["key_errors"]:
            detail_parts.append("Errors: " + " || ".join(t2["key_errors"][:5]))

        if t2["dfu_result"]:
            detail_parts.append("DFU: " + t2["dfu_result"])

        return {
            **base,
            "LogFile":      log_path,
            "Platform":     t1.platform,
            "LogResult":    f"[{t1.node_name}] {t1.test_type}: {t1.error_detail}",
            "TestDuration": t2["duration_sec"],
            "Detail":       "\n".join(detail_parts) if detail_parts else t1.error_detail,
            "Confidence":   "HIGH" if t2["begin_line"] else "LOW",
        }

    # ── uart_kis log ─────────────────────────────────────────────
    elif log_key == "uart_kis":
        parsed = parse_uart_kis(content, error_code.lower())
        return {
            **base,
            "LogFile":    log_path,
            "LogResult":  parsed["result"],
            "Detail":     parsed["detail"],
            "Confidence": parsed["confidence"],
        }

    return {**base, "LogResult": "Need to check more", "Detail": "Unhandled log type", "Confidence": "NONE"}


# ═══════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════

def main():
    # Đọc danh sách SN
    if INPUT_EXCEL and os.path.exists(INPUT_EXCEL):
        df      = pd.read_excel(INPUT_EXCEL, usecols=[0]).dropna()
        sn_list = df.iloc[:, 0].astype(str).tolist()
        print(f"📄 Đọc {len(sn_list)} SN từ Excel: {INPUT_EXCEL}")
    else:
        sn_list = [SINGLE_SN]
        print(f"🔎 SN đơn: {SINGLE_SN}")

    session = create_session(RAW_COOKIE)
    os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)
    results = []

    for sn in sn_list:
        print(f"\n─── [{sn}] ───")
        row = {"SN": sn}

        try:
            # 1. Query Insight
            insight = query_insight(session, sn)
            row.update(insight)
            print(f"  Station  : {insight.get('Station')}")
            print(f"  ErrorCode: {insight.get('ErrorCode')}")

            if insight.get("InsightError"):
                row["LogResult"]  = "Need to check more"
                row["Detail"]     = insight["InsightError"]
                row["Confidence"] = "NONE"
                results.append(row)
                continue

            # 2. Tìm zip đã có, nếu chưa thì download
            zip_path = find_zip_by_sn(sn, DOWNLOAD_FOLDER)
            if not zip_path:
                print(f"  ↓ Downloading log...")
                zip_path = download_log_zip(session, sn)
                print(f"  ✅ Downloaded: {os.path.basename(zip_path)}")
            else:
                print(f"  ✅ Zip found : {os.path.basename(zip_path)}")

            # 3. Check log
            result = check_one_sn(zip_path, insight)
            row.update(result)
            print(f"  LogResult : {str(row.get('LogResult', ''))[:80]}")
            print(f"  Confidence: {row.get('Confidence', '')}")

            # 4. Copy log fail ra folder riêng (bỏ qua nếu PASS)
            log_file = result.get("LogFile")
            if log_file and result.get("LogResult") not in ("PASS", ""):
                copied = copy_and_rename_log(
                    zip_path, log_file, sn, str(result.get("LogResult", "unknown"))
                )
                print(f"  📋 Log copied: {os.path.basename(copied)}")

        except Exception as e:
            row["LogResult"]  = f"ERROR: {e}"
            row["Confidence"] = "NONE"
            print(f"  ❌ {e}")

        results.append(row)

    # Ghi Excel
    df_out = pd.DataFrame(results)

    priority = ["SN", "Station", "ErrorCode", "LogResult",
                "Checkpoint", "CheckpointName", "ElapsedSec",
                "Platform", "TestDuration", "Detail", "Confidence",
                "Value", "LowerLimit", "UpperLimit", "LogFile"]
    cols  = [c for c in priority if c in df_out.columns]
    extra = [c for c in df_out.columns if c not in cols]
    df_out = df_out[cols + extra]

    df_out.to_excel(OUTPUT_EXCEL, index=False)
    print(f"\n✅ Xong → {OUTPUT_EXCEL}")


if __name__ == "__main__":
    main()
