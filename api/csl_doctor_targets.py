"""Doctor-level Target flags from either target list and ID-linked names.

`CSL_REPORT_CSV_TO_JSON_DOCTER/doctor_targets.py` を移植したもの
（医師別用パイプラインが使う関数のみ）。
"""

from __future__ import annotations

import re
import unicodedata

CODE_FIELDS = ("Account_vod__r.CSLB_National_ID_1__c", "CSLB_National_ID_1__c", "Dr_DCF")
NAME_FIELDS = ("医師名", "Dr_name", "Dr_名", "Account_vod__r.Name", "Name")
IDENTITY_FIELDS = CODE_FIELDS + NAME_FIELDS + ("Target",)


def normalize_name(value):
    if value is None:
        return ""
    text = " ".join(unicodedata.normalize("NFKC", str(value)).split())
    return "" if text.lower() in ("nan", "null", "none", "<na>") else text


def normalize_doctor_code(value):
    text = normalize_name(value)
    if re.fullmatch(r"\d+(?:\.0+)?", text):
        return text.split(".")[0].lstrip("0") or "0"
    return text


def build_target_doctor_names(target_rows, identity_rows):
    target_codes = set()
    master_names = set()
    for row in target_rows:
        code = normalize_doctor_code(row.get("Dr_DCF"))
        name = normalize_name(row.get("Dr_name") or row.get("Dr_名") or row.get("医師名"))
        if code:
            target_codes.add(code)
        if name:
            master_names.add(name)

    target_names = set(master_names)
    for row in identity_rows:
        code = next((code for key in CODE_FIELDS if (code := normalize_doctor_code(row.get(key)))), "")
        if code:
            matched = code in target_codes
        else:
            # Historical exports may omit IDs but retain the target-master join.
            matched = (row.get("Target") == "Target"
                       and normalize_name(row.get("Dr_name")) in master_names)
        if matched:
            target_names.update(name for key in NAME_FIELDS if (name := normalize_name(row.get(key))))
    return target_names
