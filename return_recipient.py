"""Per-request recipient records, encrypted by the frontend using AES-256-GCM."""
import json
import os
import re
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED
from io import BytesIO
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

# The original macro template contains a validation button and VBA project.
# Patch only sheet1's data area without reserializing other XML, preserving namespaces.
TEMPLATE = Path(__file__).resolve().parent / "excel_templates" / "賣貨便_訂單匯入.xlsm"
VALID_NAME = re.compile(r"[^\d\x00-\x1f\x7f~!`@#$%^&*()/\\|,.<>?'\x22;:_+=[\]{}-]{2,50}\Z")

def decrypt_recipient(ciphertext, request_id):
    if not ciphertext:
        return None
    key = os.environ.get("RETURN_RECIPIENT_KEY", "").strip()
    if not re.fullmatch(r"[0-9a-fA-F]{64}", key):
        raise ValueError("後台尚未設定收件資料加密金鑰")
    version, nonce, payload = ciphertext.split(".")
    if version != "v1":
        raise ValueError("不支援的收件資料版本")
    raw = AESGCM(bytes.fromhex(key)).decrypt(
        bytes.fromhex(nonce), bytes.fromhex(payload), f"return-recipient:{request_id}".encode()
    )
    result = json.loads(raw)
    if not isinstance(result, dict):
        raise ValueError("收件資料格式不正確")
    return result

def valid_shop_recipient(data):
    return bool(data and VALID_NAME.fullmatch(str(data.get("name", ""))) and
                re.fullmatch(r"09\d{8}", str(data.get("phone", ""))) and
                re.fullmatch(r"\d{6}", str(data.get("store_code", ""))))

def make_return_order_xlsm(rows, template_path=TEMPLATE):
    """One return request per row. All filled cells are strings, not formulas."""
    if not 1 <= len(rows) <= 500:
        raise ValueError("每次可匯出 1～500 筆賣貨便訂單")
    from xml.sax.saxutils import escape
    xml_rows = []
    for i, row in enumerate(rows, 7):
        data = row["recipient"]
        if not valid_shop_recipient(data):
            raise ValueError(f"申請 #{row['request_id']} 收件資訊不完整")
        amount, shipping = row["amount"], row["shipping"]
        if not isinstance(amount, int) or not isinstance(shipping, int) or not (0 <= amount <= 20000 and 0 <= shipping <= 100 and 55 <= amount + shipping <= 20000):
            raise ValueError(f"申請 #{row['request_id']} 金額不符合匯入範本（代收合計 55～20,000 元）")
        # No LINE ID, ID number, or home address in the shop export.
        values = [data["name"], data["phone"], data["store_code"], "常溫",
                  row["product"], str(amount), str(shipping), "", f"運回申請 #{row['request_id']}", ""]
        cells = []
        for col, value in zip("ABCDEFGHIJ", values):
            if value != "":
                cells.append(f'<c r="{col}{i}" s="18" t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>')
        xml_rows.append(f'<row r="{i}" spans="1:11">{"".join(cells)}</row>')
    with ZipFile(template_path) as source:
        sheet = source.read("xl/worksheets/sheet1.xml").decode("utf-8")
        if '<dimension ref="A1:K6"/>' not in sheet or sheet.count("</sheetData>") != 1:
            raise ValueError("賣貨便範本結構已變更，請重新確認")
        sheet = sheet.replace('<dimension ref="A1:K6"/>', f'<dimension ref="A1:K{len(rows)+6}"/>')
        sheet = sheet.replace("</sheetData>", "".join(xml_rows)+"</sheetData>")
        ET.fromstring(sheet.encode("utf-8")) # Validate XML before packaging.
        output = BytesIO()
        with ZipFile(output, "w", ZIP_DEFLATED) as target:
            for entry in source.infolist():
                content = sheet.encode("utf-8") if entry.filename == "xl/worksheets/sheet1.xml" else source.read(entry.filename)
                target.writestr(entry, content)
    return output.getvalue()
