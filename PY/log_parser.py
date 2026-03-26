import zipfile
import re
import os
from dataclasses import dataclass, field
from typing import Optional


# ─────────────────────────────────────────────
# Data classes
# ─────────────────────────────────────────────

@dataclass
class DCSDResult:
    sn: str
    log_file: str
    status_code: str
    checkpoint: str
    elapsed_sec: str
    failure_depths: list[dict]   # [{"depth": 0, "code": "-1", "error": "..."}]
    root_code: str               # deepest depth code
    root_error: str              # deepest depth error
    raw_anchor: str              # "Restore completed, status: X" line

@dataclass
class MolotovResult:
    sn: str
    log_file: str
    platform: str
    build: str
    node_name: str               # "Baseband" / "Stockholm"
    test_type: str               # "bbrtrans" / "bbrffe" / "spmiheb_test" ...
    error_detail: str
    raw_anchor: str              # full SmokeyResults line


# ─────────────────────────────────────────────
# DCSD Parser
# ─────────────────────────────────────────────

def parse_dcsd_log(log_content: str, sn: str, log_file: str) -> Optional[DCSDResult]:
    """
    Tìm từ dưới lên:
    1. Dòng 'Restore completed, status:' → anchor
    2. Dòng 'Restore Checkpoint Fingerprint:' → checkpoint
    3. Dòng 'Elapsed time' → elapsed
    4. Tất cả dòng 'Depth:N' sau anchor → failure description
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

    # Extract status code
    m = re.search(r"Restore completed, status:\s*(-?\d+)", anchor_line)
    status_code = m.group(1) if m else "unknown"

    # Extract checkpoint (usually next line after anchor)
    checkpoint = "unknown"
    elapsed_sec = "unknown"
    failure_depths = []

    for line in lines[anchor_idx:anchor_idx + 30]:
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
                    "code": m.group(2),
                    "error": m.group(3).strip()
                })

    # Root cause = deepest depth
    root_code = "unknown"
    root_error = "unknown"
    if failure_depths:
        deepest = max(failure_depths, key=lambda x: x["depth"])
        root_code = deepest["code"]
        root_error = deepest["error"]

    return DCSDResult(
        sn=sn,
        log_file=log_file,
        status_code=status_code,
        checkpoint=checkpoint,
        elapsed_sec=elapsed_sec,
        failure_depths=failure_depths,
        root_code=root_code,
        root_error=root_error,
        raw_anchor=anchor_line.strip()
    )


# ─────────────────────────────────────────────
# Molotov Parser
# ─────────────────────────────────────────────

def parse_molotov_log(log_content: str, sn: str, log_file: str) -> Optional[MolotovResult]:
    """
    Tìm từ dưới lên:
    1. Dòng 'SmokeyResults:' → anchor + extract all fields
    2. Header → platform, build
    """
    lines = log_content.splitlines()

    # Extract header info (first 10 lines)
    platform = "unknown"
    build = "unknown"
    for line in lines[:10]:
        # "N244S  Midas_Caicos14J-2590.0.25.26 (revision @+) ..."
        m = re.match(r"^(N\d+\S*)\s+(\S+)\s+\(", line)
        if m:
            platform = m.group(1)
            build = m.group(2)
            break

    # Find SmokeyResults from bottom
    smokey_line = None
    for line in reversed(lines):
        if "SmokeyResults:" in line:
            smokey_line = line.strip()
            break

    if smokey_line is None:
        return None

    # Parse: SmokeyResults: failed action "NODE" at node N iteration X/X: TEST_TYPE:ERROR_DETAIL
    m = re.search(
        r'SmokeyResults: failed action "(.+?)" at node \d+ iteration \S+: (\w+):(.+)',
        smokey_line
    )
    if not m:
        # Fallback: just return raw line
        return MolotovResult(
            sn=sn, log_file=log_file, platform=platform, build=build,
            node_name="unknown", test_type="unknown",
            error_detail=smokey_line, raw_anchor=smokey_line
        )

    return MolotovResult(
        sn=sn,
        log_file=log_file,
        platform=platform,
        build=build,
        node_name=m.group(1),        # "Baseband" / "Stockholm"
        test_type=m.group(2),        # "bbrtrans" / "bbrffe" / ...
        error_detail=m.group(3).strip(),
        raw_anchor=smokey_line
    )


# ─────────────────────────────────────────────
# Dispatcher — detect log type and parse
# ─────────────────────────────────────────────

def parse_log_from_zip(zip_path: str, log_path_in_zip: str, sn: str):
    """
    Đọc 1 log file từ zip và parse tự động theo type.
    Returns DCSDResult hoặc MolotovResult hoặc None.
    """
    with zipfile.ZipFile(zip_path) as z:
        content = z.read(log_path_in_zip).decode("utf-8", errors="replace")

    log_name = os.path.basename(log_path_in_zip).lower()

    # Detect type by filename or content
    if "smokey" in log_name or "molotov" in log_name:
        return parse_molotov_log(content, sn, log_path_in_zip)
    elif "dcsd" in log_name or "host_soc" in log_name or "host-soc" in log_name:
        return parse_dcsd_log(content, sn, log_path_in_zip)
    else:
        # Fallback: detect by content
        if "SmokeyResults:" in content:
            return parse_molotov_log(content, sn, log_path_in_zip)
        elif "Restore completed, status:" in content:
            return parse_dcsd_log(content, sn, log_path_in_zip)
    return None


# ─────────────────────────────────────────────
# Quick scan (Tầng 1) — batch mode
# ─────────────────────────────────────────────

def quick_scan_zip(zip_path: str) -> list[dict]:
    """
    Scan toàn bộ zip, parse tất cả log, trả về flat list kết quả tóm tắt.
    Dùng cho batch view.
    """
    results = []
    with zipfile.ZipFile(zip_path) as z:
        all_files = [f for f in z.namelist()
                     if f.endswith(".log")
                     and "__MACOSX" not in f
                     and "DS_Store" not in f]

    for log_path in all_files:
        # Extract SN from filename
        fname = os.path.basename(log_path)
        sn = fname.split("_")[0] if "_" in fname else fname

        result = parse_log_from_zip(zip_path, log_path, sn)
        if result is None:
            continue

        if isinstance(result, DCSDResult):
            results.append({
                "type": "DCSD",
                "sn": result.sn,
                "status": result.status_code,
                "checkpoint": result.checkpoint,
                "elapsed_sec": result.elapsed_sec,
                "root_code": result.root_code,
                "root_error": result.root_error,
                "log_file": result.log_file,
            })
        elif isinstance(result, MolotovResult):
            results.append({
                "type": "Molotov",
                "sn": result.sn,
                "platform": result.platform,
                "node": result.node_name,
                "test_type": result.test_type,
                "error_detail": result.error_detail,
                "log_file": result.log_file,
            })

    return results


# ─────────────────────────────────────────────
# Test
# ─────────────────────────────────────────────

# ─────────────────────────────────────────────
# Tầng 2 — DCSD detail extraction
# ─────────────────────────────────────────────

def get_dcsd_detail(log_content: str, checkpoint: str) -> dict:
    """
    Tìm block checkpoint fail:
      BEGIN:  'Started checkpoint id: 0x{CP}'  hoặc  'CHECKPOINT BEGIN: ...{CP}'
      END:    'CHECKPOINT FAILURE:...{CP}'      hoặc  'Checkpoint 0x{CP}...failed'

    Trả về:
      - checkpoint_name   : tên step (await_update_se, fuse_baseband, ...)
      - begin_line        : dòng bắt đầu checkpoint
      - failure_line      : dòng FAILURE (có error description inline)
      - inline_errors     : errors extract từ CHECKPOINT FAILURE line (D(...) pattern)
      - key_errors        : list dòng [ERR] / CFError / updater_log trong block
      - restore_step_error: nội dung restore-step-error nếu có
      - detail_confidence : "HIGH" nếu tìm được đúng block, "LOW" nếu fallback
    """
    cp = checkpoint.replace(".FFFF", "").upper()   # "132F"
    cp_hex = f"0x{cp}"                              # "0x132F"
    lines = log_content.splitlines()

    # Find last BEGIN and FAILURE for this checkpoint (có thể retry nhiều lần)
    begin_idx = None
    failure_idx = None

    for i, line in enumerate(lines):
        upper = line.upper()
        if cp_hex.upper() in upper or cp.upper() in upper:
            if "CHECKPOINT BEGIN" in upper or "STARTED CHECKPOINT" in upper:
                begin_idx = i
            elif "CHECKPOINT FAILURE" in upper:
                failure_idx = i

    if begin_idx is None or failure_idx is None:
        # Fallback: tìm CFError / [ERR] / CHECKPOINT FAILURE gần anchor cuối
        key_errors = []
        for line in reversed(lines):
            if any(x in line for x in ["CFError", "[ERR]", "CHECKPOINT FAILURE", "restore-step-error"]):
                key_errors.append(line.strip())
            if len(key_errors) >= 10:
                break
        return {
            "checkpoint_name": "unknown",
            "begin_line": None,
            "failure_line": None,
            "inline_errors": [],
            "key_errors": list(reversed(key_errors)),
            "restore_step_error": None,
            "detail_confidence": "LOW"
        }

    # Extract checkpoint name from begin line
    cp_name = "unknown"
    m = re.search(r"\[0x[0-9A-Fa-f]+\]\s+(\w+)", lines[begin_idx])
    if not m:
        m = re.search(r"checkpoint id: 0x\w+\s+\((\w+)\)", lines[begin_idx])
    if m:
        cp_name = m.group(1)

    failure_line = lines[failure_idx].strip()

    # Extract inline errors from CHECKPOINT FAILURE line
    # Pattern: [0]D(error msg)[1]D(error msg) or [0]LD(error msg)
    inline_errors = re.findall(r"\[\d+\]L?D\(([^)]+)\)", failure_line)

    # Extract restore-step-error nearby (within 10 lines after failure)
    restore_step_error = None
    for line in lines[failure_idx: failure_idx + 10]:
        if "restore-step-error" in line:
            restore_step_error = line.strip()
            break

    # Extract key [ERR] lines within the block — deduplicated
    block = lines[begin_idx: failure_idx + 1]
    key_errors = []
    seen = set()
    for line in block:
        stripped = line.strip()
        if any(x in stripped for x in ["[ERR]", "CFError domain", "updater_log: [ERR]"]):
            key = re.sub(r"\[[\d.]+\]", "", stripped)[:100]
            if key not in seen:
                seen.add(key)
                key_errors.append(stripped)

    # If no [ERR] lines found (e.g. fuse_baseband EC=-1),
    # promote inline_errors as the primary detail
    confidence = "HIGH"
    if not key_errors and not inline_errors:
        confidence = "LOW"

    return {
        "checkpoint_name": cp_name,
        "begin_line": lines[begin_idx].strip(),
        "failure_line": failure_line,
        "inline_errors": inline_errors,          # e.g. ["failed to fuse baseband"]
        "key_errors": key_errors[:15],
        "restore_step_error": restore_step_error,
        "detail_confidence": confidence
    }


# ─────────────────────────────────────────────
# Tầng 2 — Molotov detail extraction
# ─────────────────────────────────────────────

def get_molotov_detail(log_content: str, test_type: str) -> dict:
    """
    Tìm block test fail:
      BEGIN:  '[BBMTE]: Using N loops for {test_type}'
      END:    '[BBMTE]: {test_type} finished with result false'

    Trả về:
      - begin_line    : dòng Using N loops
      - end_line      : dòng finished with result false
      - key_errors    : [ERR] lines + PCIE register dumps trong block
      - dfu_result    : dòng 'dfu results: ...' nếu có
      - duration_sec  : thời gian test
    """
    lines = log_content.splitlines()

    begin_idx = None
    end_idx = None

    for i, line in enumerate(lines):
        if f"[BBMTE]: Using" in line and f"for {test_type}" in line:
            begin_idx = i
        elif f"[BBMTE]: {test_type} finished with result false" in line:
            end_idx = i
            break  # lấy lần fail đầu tiên

    if begin_idx is None or end_idx is None:
        # Fallback: tìm [ERR] lines gần SmokeyResults
        smokey_idx = None
        for i in range(len(lines) - 1, -1, -1):
            if "SmokeyResults:" in lines[i]:
                smokey_idx = i
                break
        key_errors = []
        if smokey_idx:
            start = max(0, smokey_idx - 200)
            for line in lines[start:smokey_idx]:
                if "[ERR]" in line:
                    key_errors.append(line.strip())
        return {
            "begin_line": None,
            "end_line": None,
            "key_errors": key_errors[-10:],
            "dfu_result": None,
            "duration_sec": None
        }

    begin_line = lines[begin_idx].strip()
    end_line = lines[end_idx].strip()

    # Duration
    duration_sec = None
    m = re.search(r"finished with result \w+ , ([\d.]+)s", end_line)
    if m:
        duration_sec = m.group(1)

    # Key errors in block — deduplicated
    block = lines[begin_idx: end_idx + 1]
    key_errors = []
    seen = set()
    for line in block:
        stripped = line.strip()
        if "[ERR]" in stripped:
            key = re.sub(r"\d+", "N", stripped)[:120]  # normalize numbers for dedup
            if key not in seen:
                seen.add(key)
                key_errors.append(stripped)
        # Also capture PCIE register lines (useful for bbrtrans)
        elif any(x in stripped for x in ["APCIE_CONFIG", "PCIELINT", "LINKSTS", "bb_perst"]):
            key_errors.append(stripped)

    # dfu_result line
    dfu_result = None
    for line in reversed(block):
        if "dfu results:" in line and test_type in line:
            dfu_result = line.strip()
            break

    return {
        "begin_line": begin_line,
        "end_line": end_line,
        "key_errors": key_errors[:20],
        "dfu_result": dfu_result,
        "duration_sec": duration_sec
    }


# ─────────────────────────────────────────────
# Tầng 2 public API
# ─────────────────────────────────────────────

def get_detail_from_zip(zip_path: str, log_path_in_zip: str, sn: str) -> dict:
    """
    Đọc log từ zip, parse tầng 1 + tầng 2.
    Returns unified dict với cả summary và detail.
    """
    with zipfile.ZipFile(zip_path) as z:
        content = z.read(log_path_in_zip).decode("utf-8", errors="replace")

    log_name = os.path.basename(log_path_in_zip).lower()

    if "smokey" in log_name or "molotov" in log_name:
        t1 = parse_molotov_log(content, sn, log_path_in_zip)
        if t1 is None:
            return {"error": "parse failed"}
        t2 = get_molotov_detail(content, t1.test_type)
        return {
            "type": "Molotov",
            "sn": t1.sn, "platform": t1.platform, "build": t1.build,
            "node": t1.node_name, "test_type": t1.test_type,
            "error_detail": t1.error_detail,
            "detail": t2
        }
    else:
        t1 = parse_dcsd_log(content, sn, log_path_in_zip)
        if t1 is None:
            return {"error": "parse failed"}
        t2 = get_dcsd_detail(content, t1.checkpoint)
        return {
            "type": "DCSD",
            "sn": t1.sn, "status_code": t1.status_code,
            "checkpoint": t1.checkpoint, "elapsed_sec": t1.elapsed_sec,
            "root_code": t1.root_code, "root_error": t1.root_error,
            "detail": t2
        }


if __name__ == "__main__":
    ZIP = "/mnt/user-data/uploads/KPI_for_Baseband_Training_of_Michael.zip"

    print("=" * 70)
    print("QUICK SCAN — DCSD samples")
    print("=" * 70)
    results = quick_scan_zip(ZIP)
    dcsd = [r for r in results if r["type"] == "DCSD"]
    molotov = [r for r in results if r["type"] == "Molotov"]

    for r in dcsd[:5]:
        print(f"SN: {r['sn']}")
        print(f"  Status: {r['status']} | Checkpoint: {r['checkpoint']} | Elapsed: {r['elapsed_sec']}s")
        print(f"  Root: [{r['root_code']}] {r['root_error']}")
        print()

    print("=" * 70)
    print("QUICK SCAN — Molotov samples")
    print("=" * 70)
    for r in molotov[:5]:
        print(f"SN: {r['sn']} | Platform: {r['platform']}")
        print(f"  Node: {r['node']} | Test: {r['test_type']}")
        print(f"  Error: {r['error_detail']}")
        print()

    print(f"Total: {len(dcsd)} DCSD, {len(molotov)} Molotov")

    print()
    print("=" * 70)
    print("TIER 2 DETAIL — DCSD EC=30 (SE Hardware Failure)")
    print("=" * 70)
    r = get_detail_from_zip(ZIP,
        "Log DCSD/code=30 msg=30 - [ERR] SEUpdaterExecCommand (30) SE Hardware Failure/HMHHNR001U70000MTM_DCSD_Host_SOC.log",
        "HMHHNR001U70000MTM")
    print(f"Status: {r['status_code']} | Checkpoint: {r['checkpoint']} | Root: {r['root_error']}")
    d = r["detail"]
    print(f"Checkpoint name  : {d['checkpoint_name']}")
    print(f"Begin            : {d['begin_line']}")
    print(f"Failure          : {d['failure_line']}")
    print(f"Restore-step-err : {d['restore_step_error']}")
    print(f"Key errors ({len(d['key_errors'])}):")
    for e in d["key_errors"][:8]:
        print(f"  {e[:120]}")

    print()
    print("=" * 70)
    print("TIER 2 DETAIL — DCSD EC=-1 (fuse baseband)")
    print("=" * 70)
    r = get_detail_from_zip(ZIP,
        "Log DCSD/code=-1 msg=-1 AMRestoreErrorDomain error -1 - failed to fuse baseband/HMHHM200FST0000MTM_DCSD_Host_SOC.log",
        "HMHHM200FST0000MTM")
    print(f"Status: {r['status_code']} | Checkpoint: {r['checkpoint']} | Root: {r['root_error']}")
    d = r["detail"]
    print(f"Checkpoint name  : {d['checkpoint_name']}")
    print(f"Failure          : {d['failure_line']}")
    print(f"Key errors ({len(d['key_errors'])}):")
    for e in d["key_errors"][:8]:
        print(f"  {e[:120]}")

    print()
    print("=" * 70)
    print("TIER 2 DETAIL — Molotov bbrtrans")
    print("=" * 70)
    r = get_detail_from_zip(ZIP,
        "Log Molotov/bbrtrans/HMHHNR00B970000LQ7_Molotov_Smokey_bbrtrans.log",
        "HMHHNR00B970000LQ7")
    print(f"Platform: {r['platform']} | Node: {r['node']} | Test: {r['test_type']}")
    d = r["detail"]
    print(f"Begin   : {d['begin_line']}")
    print(f"End     : {d['end_line']} ({d['duration_sec']}s)")
    print(f"DFU     : {d['dfu_result']}")
    print(f"Key errors ({len(d['key_errors'])}):")
    for e in d["key_errors"][:8]:
        print(f"  {e[:120]}")

    print()
    print("=" * 70)
    print("TIER 2 DETAIL — Molotov bbrffe")
    print("=" * 70)
    r = get_detail_from_zip(ZIP,
        "Log Molotov/bbrffe/LB_PAD_PA/HMHHN0003200000LQ7_Molotov_Smokey_bbrffe.log",
        "HMHHN0003200000LQ7")
    print(f"Platform: {r['platform']} | Node: {r['node']} | Test: {r['test_type']}")
    d = r["detail"]
    print(f"Begin   : {d['begin_line']}")
    print(f"End     : {d['end_line']} ({d['duration_sec']}s)")
    print(f"Key errors ({len(d['key_errors'])}):")
    for e in d["key_errors"][:8]:
        print(f"  {e[:120]}")


# ─────────────────────────────────────────────
# Utility — find log paths inside factory zip
# ─────────────────────────────────────────────

def find_log_paths(zip_path: str) -> dict:
    """
    Scan factory systemArchive zip để tìm đúng path của từng log.
    Returns dict:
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


def detect_station_type(zip_path: str) -> str:
    """
    Detect station từ tên file zip hoặc nội dung.
    Returns: "DFU" | "BURNIN" | "UNKNOWN"
    """
    name = os.path.basename(zip_path).upper()
    if "DFU" in name or "NAND-INIT" in name:
        return "DFU"
    elif "BURNIN" in name or "SMT-BURNIN" in name:
        return "BURNIN"
    # Fallback: check contents
    with zipfile.ZipFile(zip_path) as z:
        files = z.namelist()
    if any("Molotov/Smokey" in f for f in files):
        return "BURNIN"
    elif any("restore_host" in f.lower() for f in files):
        return "DFU"
    return "UNKNOWN"
