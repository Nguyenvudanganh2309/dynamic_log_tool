import os
import zipfile
from typing import Optional
import os
import re
import requests
import urllib3
import pandas as pd
from typing import List, Dict

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

############## Download log ##################
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

HIGHLIGHT_URL = "https://manufacturing.apple.com/unit/service/v2/unit/highlights"
DOWNLOAD_TOKEN_URL = "https://manufacturing.apple.com/unit/service/v1/download-token"

API_JSON_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "application/json",
    "Content-Type": "application/json",
    "Origin": "https://manufacturing.apple.com",
    "Referer": "https://manufacturing.apple.com/",
}

DOWNLOAD_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "application/octet-stream",
    "Referer": "https://manufacturing.apple.com/",
}

NEEDED_COOKIES = {"acshd", "mop_session_id", "site", "dslang"}

def parse_cookie_string(cookie_str: str, needed_keys: set) -> dict:
    """
    Chuyển cookie copy từ browser → dict cho requests
    """
    cookies = {}
    for item in cookie_str.split(";"):
        item = item.strip()
        if "=" not in item:
            continue
        k, v = item.split("=", 1)
        if k in needed_keys:
            cookies[k] = v

    if not cookies:
        raise RuntimeError("❌ Cookie không hợp lệ hoặc thiếu key cần thiết")

    return cookies

def create_session(cookie_str: str) -> requests.Session:
    session = requests.Session()
    cookies = parse_cookie_string(cookie_str, NEEDED_COOKIES)
    session.cookies.update(cookies)
    session.verify = False
    return session

def query_highlight(session: requests.Session, sn: str) -> dict:
    payload = {
        "serialNumber": sn,
        "testSelectionValues": ["CELL-CAL"],
        "headerAttributes": []
    }

    r = session.post(
        HIGHLIGHT_URL,
        headers=API_JSON_HEADERS,
        json=payload,
        timeout=30
    )
    r.raise_for_status()
    return r.json()

def extract_qualifier(highlight_json: dict) -> str:
    first_failures = highlight_json.get("tests", {}).get("FIRST_FAILURES", [])
    if not first_failures:
        raise RuntimeError("❌ Không có FIRST_FAILURES")

    blob_data = first_failures[-1].get("blobData", [])
    if not blob_data:
        raise RuntimeError("❌ Không có blobData")

    qualifier = blob_data[0].get("qualifier")
    if not qualifier:
        raise RuntimeError("❌ Không tìm thấy qualifier")

    return qualifier

def get_download_token(session: requests.Session, sn: str, qualifier: str) -> tuple:
    payload = [{
        "serialNumber": sn,
        "qualifier": qualifier
    }]

    r = session.post(
        DOWNLOAD_TOKEN_URL,
        headers=API_JSON_HEADERS,
        json=payload,
        timeout=30
    )
    r.raise_for_status()

    info = r.json()[0]
    return info["url"], info["token"]

def download_zip(
    session: requests.Session,
    download_url: str,
    token: str,
    sn: str,
    qualifier: str):

    r = session.get(
        download_url,
        headers=DOWNLOAD_HEADERS,
        params={"token": token},
        stream=True,
        timeout=60
    )
    r.raise_for_status()

    download_dir = os.path.join(BASE_DIR, "download_folder")
    os.makedirs(download_dir, exist_ok=True)

    test_name = qualifier.split("~")[1]
    test_name = re.sub(r'[\\/:*?"<>|]', "_", test_name)

    filepath = os.path.join(download_dir, f"{sn}_{test_name}.zip")

    with open(filepath, "wb") as f:
        for chunk in r.iter_content(8192):
            if chunk:
                f.write(chunk)

    return filepath

def read_sn_from_excel(file_path: str) -> List[str]:
    """
    Đọc SN từ cột đầu tiên của file Excel
    """
    df = pd.read_excel(file_path, usecols=[0])
    df = df.dropna()
    return df.iloc[:, 0].astype(str).tolist()

def write_result_to_excel(results: List[Dict], output_path: str):
    """
    Ghi kết quả ra Excel
    """
    df = pd.DataFrame(results)
    df.to_excel(output_path, index=False)


def process_sn(session: requests.Session, sn: str):
    highlight_data = query_highlight(session, sn)
    qualifier = extract_qualifier(highlight_data)
    download_url, token = get_download_token(session, sn, qualifier)
    filepath = download_zip(session, download_url, token, sn, qualifier)
    print(f"✅ {sn} → Download xong: {filepath}")

############## check data from Insight#######################

def query_insight_by_sn(session: requests.Session, sn: str) -> Dict:
    """
    Query Insight theo 1 Serial Number
    """
    payload = {
        "serialNumber": sn,
        "testSelectionValues": ["CELL-CAL"],
        "headerAttributes": []
    }

    try:
        r = session.post(
            HIGHLIGHT_URL,
            headers=API_JSON_HEADERS,
            json=payload,
            timeout=30
        )
        r.raise_for_status()
    except Exception as e:
        print("Lỗi kết nối tới Insight")

    data = r.json()

    first_failures = data.get("tests", {}).get("FIRST_FAILURES", [])

    # PASS
    if not first_failures:
        return {
            "SN": sn,
            "ErrorMessage": "No found fail data"
        }

    # FAIL
    symptoms_list = first_failures[-1].get("symptomsList", [])
    station_name = first_failures[-1].get("stationName", [])

    if not symptoms_list:
        return {
            "SN": sn,
            "ErrorMessage": "No symptomsList"
        }

    s = symptoms_list[0]

    error_code = (
        f"{s.get('test', '')}" " "
        f"{s.get('sub_test', '')}" " "
        f"{s.get('sub_sub_test', '')}"
    )

    return {
        "SN": sn,
        "Station": station_name,
        "ErrorCode": error_code,
        # "FailMessage": s.get("fail_message"),
        "Value": s.get("value"),
        "LowerLimit": s.get("lower_limit"),
        "UpperLimit": s.get("upper_limit"),
    }

# Check fail log
def find_zip_by_sn(sn: str, folder_path: str) -> Optional[str]:
    """
    Tìm file .zip trong folder_path có tên chứa SN
    """
    sn = sn.strip().lower()

    for file in os.listdir(folder_path):
        if file.lower().endswith(".zip") and sn in file.lower():
            return os.path.join(folder_path, file)

    return None

def get_log_path_by_ec(zip_path: str, ec: str) -> str:
    """
    Dựa vào EC để xác định log cần đọc trong zip
    Raise Exception nếu EC không hợp lệ
    """
    ec_lower = ec.lower()

    with zipfile.ZipFile(zip_path, "r") as z:
        names = z.namelist()

        # CASE 1: SOC Restore → tìm restore_host
        if "soc restore" in ec_lower:
            for name in names:
                if name.lower().endswith(".log") and "restore_host" in name.lower():
                    return name
            raise FileNotFoundError("Không tìm thấy restore_host log")

        # CASE 2: Attribute → uart_kis.log
        elif "attribute" in ec_lower:
            target = "user/dutcommunication/uart_kis.log"
            for name in names:
                if name.lower() == target.lower():
                    return name
            raise FileNotFoundError("Không tìm thấy uart_kis.log")

        # CASE 3: molotov / gpio22 / bblib → Smokey.log
        elif any(key in ec_lower for key in ["molotov", "gpio22"]):
            target = "user/Logcollector/Molotov/Smokey.log"
            for name in names:
                if name.lower() == target.lower():
                    return name
            raise FileNotFoundError("Không tìm thấy Smokey.log")

        # Case 4: bblib 
        elif "bblib" in ec_lower:
            target1 = "user/Logcollector/Molotov/Smokey.log"
            for name in names:
                if name.lower() == target1.lower():
                    return name

            target2 = "user/dutcommunication/uart_kis.log"
            for name in names:
                if name.lower() == target2.lower():
                    return name

            raise FileNotFoundError("Bblib không tìm thấy Smokey.log hoặc uart_kis.log")
        else:
            return "NA"
        
    raise ValueError(f"EC không được hỗ trợ: {ec}")

def read_log_from_zip(zip_path: str, log_path_in_zip: str) -> str:
    """
    Đọc nội dung file log từ zip (không giải nén)
    """
    with zipfile.ZipFile(zip_path, "r") as z:
        with z.open(log_path_in_zip) as f:
            return f.read().decode("utf-8", errors="ignore")

def get_search_keywords_by_ec(key_ec: str) -> list[str]:
    key_ec_lower = key_ec.lower()

    if "soc restore" in key_ec_lower:
        return [
            "update_stockholm",
            "update_generic_firmware",
            "fuse baseband",
        ]

    if "attribute" in key_ec_lower:
        return [
            "wifi --on",
            "wifi --off",
            "bluetooth --on",
            "bluetooth --off",
        ]

    if any(k in key_ec_lower for k in ["molotov", "gpio22", "bblib"]):
        return ["smokeyresults"]

    raise ValueError(f"EC không được hỗ trợ: {key_ec}")

def parse_log_result(log_content: str, key_ec: str) -> str | None:
    """
    Đọc log từ dưới lên, tìm dòng chứa keyword theo key_ec
    """
    keywords = get_search_keywords_by_ec(key_ec)
    keywords_lower = [k.lower() for k in keywords]

    lines = log_content.splitlines()

    for line in reversed(lines):
        line_lower = line.lower()
        for kw in keywords_lower:
            if kw in line_lower:
                return line.strip(), kw

    return "Need to check detail", key_ec

def adjust_filename(name: str) -> str:
    """
    Loại bỏ ký tự không hợp lệ trong filename (Windows)
    """
    return (
        name.replace("/", "_")
            .replace("\\", "_")
            .replace(" ", "_")
            .replace(".log", "")
    )

def copy_and_rename_log(
    zip_path: str,
    log_path_in_zip: str,
    sn: str,
    result: str,
    base_folder: str) -> str:
    """
    Copy file log từ zip ra folder copy_log_file và đổi tên theo kết quả
    """
    output_dir = os.path.join(base_folder, "copy_log_file")
    os.makedirs(output_dir, exist_ok=True)

    new_log_name = f"{sn}_{result}.log"
    output_path = os.path.join(output_dir, new_log_name)

    with zipfile.ZipFile(zip_path, "r") as z:
        with z.open(log_path_in_zip) as src, open(output_path, "wb") as dst:
            dst.write(src.read())

    return output_path


if __name__ == "__main__":

############## Download Log #####################
    RAW_COOKIE = """
accn01=LI0rFMyKxFL6LUwdkBJgQC7b7vcAA8RSedAj2A==; maintenance_mode=FALSE; dslang=US-EN; site=USA; timezonename=Asia/Bangkok; os_type=Win32; acshd=AZBJHxaf6HnazsmKAmM1NDYxNTIyLWFjZjMtNGIwMC1iODJmLTE1MmM5ZWYxNGNlZm2v7m7OEiERM4wb2kXblal8IVIocowqBNzby3X7T5zOc/sVqzWaZaTCGch4/GwMF+cmarte1bbUp9e04bhidQmHV+u+kCgKz3PmUiSdtI3XZc6O9b9YGh9KsqjXngjKFmk+66AGpSRB39zWZbXxrn3ctXbCee0XcAHKxyiJkVfhTFbuhD4EgHIqWR55CcKzgKd1atKFOY0PrR6jkH+P2yTiuJuZhaPqxiwMV2UxyRfi7JXTWnxFe1hBzElr0M8JqQXlHEGCjXiKf1zFxtAPlpe+AKaU2Rw7jaKr7Rqz7fxEqvN8JOYSS0nIrQRC1PmMROPoVwvWIy21NHUscVK507xEfFIH2KTSC+MqrOvAGdPF92px0aRjsnGbPw3TrXtbnuZVts9E8hKosBWGifFiDs29tvjEav5qQGLEXPmgATQ0IrEuODMVNDWstc3xoC02Xw0GsVARHspcRJcvl6Ig7mo/3B4xy1EthSfDzqwJzDXumXrSKAMz2xN/ianJr8MwL86vV8vg/kqtaXKVPvdUmxm/zLLfF03x9Mei+/yfsJCQ8gvxBMrKWHLwJ1mdDwBjaA0XFvd5r0LVqAgTCGNvWCgH49FFkfSVE14K950TaAtIxrOM1uYIm2a1dm81u1yxULIkPo8WDFLYV/GdO9U/Ks1ib/1D69t0Spl1/rWfO/WoWNoJv24GM39hGgpe927VaoQacSBaeZgrcOJn/c/L9FC+Z3NHseij8V2RtN9Lib6MQhhh; mop_session_id=MOPTOKEN686b9834200ccf1052526fd9f21301af5b0c9d8c1fb81fafb844149ff0eff442; kndctr_E365511066B35C8A0A495C64_AdobeOrg_identity=CiY2MzkyMzUwMTc4MjMxNzMwNDU5Mjk1NjkwNzI3NTI2NTQ1Mzc0MVITCIOU1rbbMhABGAEqBEpQTjMwAPAByLn-6tEz; ADRUM=s=1774314334192&r=https%3A%2F%2Fmanufacturing.apple.com%2Funit%2Fhistory%3F0; kndctr_E365511066B35C8A0A495C64_AdobeOrg_cluster=jpn3"""

    SINGLE_SN = "HMHHNR005CZ0000LQ7"
    INPUT_EXCEL = r"C:\Users\ram_nguyen\Desktop\Py\2.Raw\5. Insight query\Download and check log\List_SN.xlsx"      # để None nếu chỉ query SN đơn
    OUTPUT_EXCEL = r"C:\Users\ram_nguyen\Desktop\Py\2.Raw\5. Insight query\Download and check log\Insight_result.xlsx"
    folder_path = r"C:\Users\ram_nguyen\Desktop\Py\2.Raw\5. Insight query\Download and check log\download_folder"

    cookies = parse_cookie_string(RAW_COOKIE, NEEDED_COOKIES)
    session = create_session(RAW_COOKIE)
    if INPUT_EXCEL and os.path.exists(INPUT_EXCEL):
        sn_list = read_sn_from_excel(INPUT_EXCEL)
        print(f"📄 Đọc {len(sn_list)} SN từ Excel")
    else:
        sn_list = [SINGLE_SN]
        print(f"🔎 Query SN đơn: {SINGLE_SN}")

    query_results = []
    list_key_ec = ["SOC Restore", "Molotov", "gpio22", "bblib", "Attribute"]
    for serinal_number in sn_list:
        print(f"→ Dowload {serinal_number}")
        dowload_log = process_sn(session, serinal_number)
        query_result = query_insight_by_sn(session, serinal_number)
        error_code = query_result.get("ErrorCode")
        key_ec = "None"
        for ec in list_key_ec:
            low_ec = ec.lower()
            error_code = error_code.lower()
            if low_ec in error_code:
                key_ec = low_ec

        ############## Check log ###################
        # 1. Tìm zip
        zip_path = find_zip_by_sn(serinal_number, folder_path)
        if not zip_path:
            raise FileNotFoundError(f"Không tìm thấy zip cho SN {serinal_number}")

        print("✅ ZIP:", zip_path)
        sip_station = query_result.get("Station")
        log_path_in_zip = "NA"
        if sip_station in ["DFU-NAND-INIT", "SMT-BURNIN", "DFU"]:
            log_path_in_zip = get_log_path_by_ec(zip_path, key_ec)

        if log_path_in_zip == "NA":
            log_content = "Need to check"
        else:
            log_content = read_log_from_zip(zip_path, log_path_in_zip)
            # 4. Parse kết quả
            read_log_result, key_name = parse_log_result(log_content, key_ec)
            query_result["Special Message"] = read_log_result
            query_results.append(query_result)
            print("key_ec: ",key_ec)
            key_name = log_path_in_zip + " " + key_name
            key_name = adjust_filename(key_name)
            # 5. Copy & đổi tên
            copied_log = copy_and_rename_log(
                zip_path=zip_path,
                log_path_in_zip=log_path_in_zip,
                sn=serinal_number,
                result= key_name,
                base_folder=folder_path
            )
            continue

        query_results.append(query_result)

    write_result_to_excel(query_results, OUTPUT_EXCEL)
    print(f"✅ Hoàn tất → {OUTPUT_EXCEL}")