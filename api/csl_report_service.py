"""CSL マルチチャネルレポート CSV→JSON 変換サービス。

`CSL_REPORT_CSV_TO_JSON_2027_1H_v1/main.py` (通常用)
`CSL_REPORT_CSV_TO_JSON_DOCTER/main.py` (医師別用) を移植したもの。

入力: { "masterData/Foo.csv": bytes, ... } の dict
出力: { "result/foo.json": bytes, ... } の dict (および確認用 CSV)
"""

from __future__ import annotations

import datetime as dt
import os
import tempfile
import unicodedata
from itertools import chain
from pathlib import Path
from typing import Dict, Optional

import numpy as np
import pandas as pd

from csl_doctor_targets import IDENTITY_FIELDS, build_target_doctor_names, normalize_name

# ---- ファイル仕様 -------------------------------------------------------

STANDARD_REQUIRED_FILES = [
    "masterData/TargetList_ALL_NEW.csv",
    "masterData/User.csv",
    "createData/Multichannel_Consent_vod__c.csv",
    "createData/Account.csv",
    "createData/Call2_vod__c.csv",
    "createData/Sent_Email_vod__c.csv",
    "createData/Sent_Fragment_vod__c.csv",
    "createData/Call2_Key_Message_vod__c.csv",
]

DOCTOR_REQUIRED_FILES = [
    "masterData/TargetList_ALL_NEW.csv",
    "masterData/TargetList_ALL_OLD.csv",
    "masterData/User.csv",
    "createData/Sent_Email_vod__c.csv",
    "createData/Sent_Fragment_vod__c.csv",
    "createData/Call2_Key_Message_vod__c.csv",
    "createData/BigQuery.csv",
    "createData/Event_attendees_list_merged_3.csv",
    "createData/event_master.csv",
]

# 支給時にあれば使う旧 JSON (masterData/ 配下にマウントして使う。無くても動く)
DOCTOR_OPTIONAL_PAST_FILES = [
    "masterData/email.json",
    "masterData/callKeyMessage.json",
    "masterData/event.json",
]


def _strip_nfkc(df: pd.DataFrame) -> pd.DataFrame:
    df = df.map(lambda x: x.strip() if isinstance(x, str) else x)
    df = df.map(lambda x: unicodedata.normalize("NFKC", x) if isinstance(x, str) else x)
    return df


def _materialize_inputs(workdir: Path, files: Dict[str, bytes]) -> None:
    for rel, data in files.items():
        p = workdir / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(data)


def _collect_outputs(workdir: Path) -> Dict[str, bytes]:
    out: Dict[str, bytes] = {}
    for root, _dirs, fnames in os.walk(workdir / "result"):
        for fn in fnames:
            full = Path(root) / fn
            rel = full.relative_to(workdir).as_posix()
            out[rel] = full.read_bytes()
    # _BK の最新ディレクトリ (医師別のみ)
    bk_root = workdir / "_BK"
    if bk_root.exists():
        for root, _dirs, fnames in os.walk(bk_root):
            for fn in fnames:
                full = Path(root) / fn
                rel = full.relative_to(workdir).as_posix()
                out[rel] = full.read_bytes()
    return out


# ---- 通常用パイプライン (CSL_REPORT_CSV_TO_JSON_2027_1H_v1/main.py 移植) --------------


def _run_standard_pipeline(workdir: Path) -> None:
    cwd = os.getcwd()
    os.chdir(workdir)
    try:
        os.makedirs("result", exist_ok=True)
        os.makedirs("result/確認用", exist_ok=True)

        df = pd.read_csv("masterData/TargetList_ALL_NEW.csv")
        df = _strip_nfkc(df)
        df = df.rename(columns={"Dr_名": "Dr_name", "病院名": "HP_name"})
        df = df.drop(["One to One"], axis=1)

        dfGroup = df.groupby(["営業部", "エリア", "テリトリー名", "MR", "MR_ID", "製品"], dropna=False).size().reset_index()

        dfData = df.drop(
            [
                "Product_name_general", "製品", "営業部", "エリア", "Territory", "テリトリー名",
                "Dr_DCF", "Dr_name", "HP_DCF", "エリア", "HP_name", "市区町村コード",
                "都道府県", "市区町村", "セグメント", "Veeva_ID(Dr)", "Interactive",
            ],
            axis=1,
        )
        dfData = dfData.drop_duplicates(subset=["MR_ID"])

        df2 = pd.read_csv("masterData/User.csv")
        df2 = _strip_nfkc(df2)
        df2 = df2.drop(
            ["Username", "LastName", "FirstName", "Title", "LastModifiedDate", "User_Type_vod__c"], axis=1
        )
        df2 = pd.merge(dfData, df2, left_on=["MR"], right_on=["Name"], how="inner")
        df2 = df2.rename(columns={"Id": "VeevaId"})
        df2 = df2.drop(["MR", "Name", "分類"], axis=1)
        df2 = df2.drop_duplicates(subset=["MR_ID", "VeevaId"])
        dfContact = pd.merge(df2, df, on="MR_ID", how="inner")
        dfContact = dfContact.drop_duplicates()
        dfContact = dfContact.drop(["Interactive", "都道府県", "市区町村", "Territory"], axis=1)
        dfOptInContact = df.drop(["Interactive", "都道府県", "市区町村", "Territory"], axis=1)

        # ---- Multichannel Consent / Opt-in ----
        dfMC = pd.read_csv("createData/Multichannel_Consent_vod__c.csv")
        dfMC = dfMC.map(lambda x: x.strip() if isinstance(x, str) else x)
        dfMC = dfMC.fillna({"Opt_Type_vod__c": "NULL"})
        dfMC["Account_vod__r.CSLB_National_ID_1__c"] = dfMC["Account_vod__r.CSLB_National_ID_1__c"].astype(str)
        dfMC["Capture_Datetime_vod__c"] = pd.to_datetime(dfMC["Capture_Datetime_vod__c"], errors="coerce")
        dfMC["Opt_Expiration_Date_vod__c"] = pd.to_datetime(dfMC["Opt_Expiration_Date_vod__c"], errors="coerce")

        # 医師×製品の最新ステータスを採用する
        dfMC = dfMC.sort_values(
            ["Account_vod__r.CSLB_National_ID_1__c", "Product_vod__r.Name", "Capture_Datetime_vod__c"],
            na_position="first",
        )
        dfMC = dfMC.drop_duplicates(
            subset=["Account_vod__r.CSLB_National_ID_1__c", "Product_vod__r.Name"], keep="last"
        )
        dfMC = dfMC[dfMC["Opt_Type_vod__c"] == "Opt_In_vod"]
        base_date = pd.Timestamp.today().normalize()
        dfMC = dfMC[
            dfMC["Opt_Expiration_Date_vod__c"].isna() | (dfMC["Opt_Expiration_Date_vod__c"] >= base_date)
        ]

        dfMC = dfMC.drop_duplicates(subset=["Product_vod__r.Name", "Account_vod__r.Name", "CreatedById"])
        dfOptInContact["Dr_DCF"] = dfOptInContact["Dr_DCF"].astype(str)
        dfMC = pd.merge(
            dfMC, dfOptInContact,
            left_on=["Account_vod__r.CSLB_National_ID_1__c", "Product_vod__r.Name"],
            right_on=["Dr_DCF", "製品"], how="inner",
        )

        dfAccount = pd.read_csv("createData/Account.csv")
        dfAccount = _strip_nfkc(dfAccount)
        dfMC["Dr_DCF"] = dfMC["Dr_DCF"].astype(str)
        dfMC = dfMC.drop_duplicates(
            subset=["製品", "営業部", "エリア", "テリトリー名", "MR", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name"]
        )
        dfAccount["CSLB_National_ID_1__c"] = dfAccount["CSLB_National_ID_1__c"].astype(str)

        dfMC_detail = pd.merge(dfMC, dfAccount, left_on=["Dr_DCF"], right_on=["CSLB_National_ID_1__c"], how="left")
        dfMC_detail = dfMC_detail[[
            "CreatedById", "Account_vod__r.Name", "Account_vod__r.CSLB_National_ID_1__c",
            "Product_vod__r.Name", "営業部", "エリア", "テリトリー名", "MR",
            "Dr_name", "HP_name", "PersonEmail",
        ]]
        dfMC_detail["許諾"] = True
        dfMC_detail = pd.merge(
            dfMC_detail, dfOptInContact,
            left_on=["Account_vod__r.CSLB_National_ID_1__c", "Product_vod__r.Name"],
            right_on=["Dr_DCF", "製品"], how="right",
        )
        dfMC_detail = pd.merge(dfMC_detail, dfAccount, left_on=["Dr_DCF"], right_on=["CSLB_National_ID_1__c"], how="left")
        dfMC_detail = dfMC_detail[[
            "製品", "営業部_y", "エリア_y", "テリトリー名_y", "MR_ID", "MR_y",
            "Dr_DCF", "Dr_name_y", "HP_DCF", "HP_name_y", "PersonEmail_y", "許諾",
        ]]
        dfMC_detail = dfMC_detail.fillna({"許諾": False})
        dfMC_detail = dfMC_detail.rename(columns={
            "営業部_y": "営業部", "エリア_y": "エリア", "テリトリー名_y": "テリトリー名",
            "MR_y": "MR", "Dr_name_y": "Dr_name", "HP_name_y": "HP_name", "PersonEmail_y": "PersonEmail",
        })
        dfMC_detail["製品"] = dfMC_detail["製品"].str.replace("(JP)", "", regex=False).str.strip()
        dfMC_detail.to_csv("result/確認用/optinDetail.csv")
        dfMC_detail.to_json("result/optinDetail.json", orient="records", force_ascii=False)

        dfMC = dfMC.groupby(["MR_ID", "Product_vod__r.Name"], dropna=False).size().reset_index()
        dfMC = dfMC.rename(columns={"Product_vod__r.Name": "製品"})
        dfMC = pd.merge(dfGroup, dfMC, left_on=["MR_ID", "製品"], right_on=["MR_ID", "製品"], how="left")
        dfMC = dfMC.rename(columns={"0_x": "ターゲット数", "0_y": "オプトイン数"})
        dfMC = dfMC.fillna({"オプトイン数": 0})
        dfMC["製品"] = dfMC["製品"].str.replace("(JP)", "", regex=False).str.strip()
        dfMC.to_csv("result/確認用/optin.csv")
        dfMC.to_json("result/optin.json", orient="records", force_ascii=False)

        # ---- Call2 ----
        dfCall = pd.read_csv("createData/Call2_vod__c.csv")
        dfCall = _strip_nfkc(dfCall)
        dfParentCall = dfCall[
            (dfCall["Is_Parent_Call_vod__c"] == 1) & (dfCall["Attendee_Type_vod__c"] == "Person_Account_vod")
        ]
        dfChildCall = dfCall[
            (dfCall["Is_Parent_Call_vod__c"] == 0) & (dfCall["Attendee_Type_vod__c"] == "Person_Account_vod")
        ]
        dfChildCall = dfChildCall.dropna(subset=["Account_vod__r.CSLB_National_ID_1__c"])
        dfChildCallGroup = dfCall[
            (dfCall["Is_Parent_Call_vod__c"] == 0) & (dfCall["Attendee_Type_vod__c"] == "Group_Account_vod")
        ]
        dfChildCallGroup = dfChildCallGroup.dropna(subset=["Account_vod__r.CSLB_National_ID_1__c"])
        dfChildCallGroup = dfChildCallGroup.drop(
            [
                "Attendee_Type_vod__c", "Id", "Is_Parent_Call_vod__c", "OwnerId",
                "Call_Type_vod__c", "Call_Channel_vod__c", "CSLB_Channel_Type__c",
                "Detailed_Products_vod__c", "Call_Date_vod__c", "Call_Datetime_vod__c",
                "LastActivityDate", "Duration_vod__c",
            ],
            axis=1,
        )
        dfChildCallGroup = dfChildCallGroup.rename(columns={
            "Account_vod__c": "Account_vod__c(HCO)",
            "Account_vod__r.CSLB_National_ID_1__c": "Account_vod__r.CSLB_National_ID_1__c(HCO)",
            "Account_vod__r.Name": "Account_vod__r.Name(HCO)",
        })

        dfChildContact = pd.merge(dfChildCall, dfChildCallGroup, on="Parent_Call_vod__c", how="inner")
        dfChildCallGroupParentCall = pd.merge(
            dfParentCall, dfChildCallGroup, left_on="Id", right_on="Parent_Call_vod__c", how="inner"
        )
        dfChildCallGroupParentCall = dfChildCallGroupParentCall.drop(
            ["Is_Parent_Call_vod__c", "Parent_Call_vod__c_x", "Parent_Call_vod__c_y", "Attendee_Type_vod__c", "Call_Type_vod__c"],
            axis=1,
        )
        dfChildContact = dfChildContact.drop(
            ["Is_Parent_Call_vod__c", "Parent_Call_vod__c", "Attendee_Type_vod__c", "Call_Type_vod__c"], axis=1
        )

        dfCallContact = pd.concat([dfChildCallGroupParentCall, dfChildContact])
        dfContact3 = pd.merge(
            dfCallContact, dfContact,
            left_on=["OwnerId", "Account_vod__r.CSLB_National_ID_1__c"],
            right_on=["VeevaId", "Dr_DCF"], how="inner",
        )
        dfContact3_1 = pd.merge(
            dfCallContact, dfContact,
            left_on=["OwnerId", "Account_vod__r.CSLB_National_ID_1__c"],
            right_on=["VeevaId", "Dr_DCF"], how="outer", indicator=True,
        ).query('_merge == "left_only"')
        dfContact3_1["Target"] = "NonTarget"

        dfContactClean = dfContact.drop(
            ["Product_name_general", "製品", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name", "セグメント"], axis=1
        )
        dfContactClean = dfContactClean.drop_duplicates(
            subset=["VeevaId", "営業部", "エリア", "テリトリー名", "MR_ID", "MR"]
        )
        dfContact3_1 = dfContact3_1.drop(["営業部", "エリア", "テリトリー名", "MR_ID", "MR"], axis=1)
        dfContact7 = pd.merge(dfContact3_1, dfContactClean, left_on=["OwnerId"], right_on=["VeevaId"], how="inner")
        dfContact7 = dfContact7.drop(["VeevaId_x", "VeevaId_y"], axis=1)

        dfCallContact2 = pd.concat([dfContact3, dfContact7])
        dfCallContact2 = dfCallContact2.drop_duplicates(subset=[
            "営業部", "エリア", "テリトリー名", "MR_ID", "MR", "Id", "OwnerId",
            "Account_vod__c", "Account_vod__c(HCO)",
            "Account_vod__r.CSLB_National_ID_1__c", "Account_vod__r.CSLB_National_ID_1__c(HCO)",
            "Account_vod__r.Name", "Account_vod__r.Name(HCO)",
            "Call_Channel_vod__c", "CSLB_Channel_Type__c", "Detailed_Products_vod__c",
            "Call_Date_vod__c", "Call_Datetime_vod__c", "LastActivityDate", "Duration_vod__c",
            "Dr_DCF", "Dr_name", "HP_DCF", "HP_name",
        ])
        dfCallContact2 = dfCallContact2.drop(["_merge", "セグメント", "製品"], axis=1)
        dfCallContact2 = dfCallContact2.fillna({"Target": "Target", "Detailed_Products_vod__c": "NULL"})
        for repl in [
            "(JP)(Specialty)", "(JP)(Albumin Solutions)", "(JP)(Hemophilia)",
            "(JP)(Others)", "(JP)(Immunoglobulins)", "(JP)",
        ]:
            dfCallContact2["Detailed_Products_vod__c"] = dfCallContact2["Detailed_Products_vod__c"].str.replace(
                repl, "", regex=False
            )
        dfCallContact2["Detailed_Products_vod__c"] = dfCallContact2["Detailed_Products_vod__c"].str.strip()

        productLen = dfCallContact2["Detailed_Products_vod__c"].str.split(pat="  ", expand=True).shape[1]
        for i in range(productLen):
            i2 = str(i + 1)
            dfCallContact2["prodcut" + i2] = (
                dfCallContact2["Detailed_Products_vod__c"].str.split(pat="  ", expand=True)[i]
            )
            dfCallContact2["prodcut" + i2] = dfCallContact2["prodcut" + i2].str.strip()

        dfCallContact2 = dfCallContact2.drop([
            "市区町村コード_x", "分類_x", "Veeva_ID(Dr)_x",
            "市区町村コード_y", "分類_y", "Veeva_ID(Dr)_y",
            "Id", "OwnerId", "Account_vod__c", "Account_vod__r.CSLB_National_ID_1__c", "Duration_vod__c",
            "Account_vod__c(HCO)", "Account_vod__r.CSLB_National_ID_1__c(HCO)", "Account_vod__r.Name(HCO)",
            "MR_ID", "VeevaId", "Dr_DCF", "HP_DCF", "市区町村コード", "Veeva_ID(Dr)",
        ], axis=1)
        dfCallContact2 = dfCallContact2.fillna({"Dr_name": dfCallContact2["Account_vod__r.Name"]})
        dfCallContact2.to_csv("result/確認用/call.csv")
        dfCallContact2.to_json("result/call.json", orient="records", force_ascii=False)

        # ---- Email ----
        dfClearn9 = df.drop(["Product_name_general", "製品", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name", "セグメント"], axis=1)
        dfClearn9 = dfClearn9.drop_duplicates(subset=["エリア", "テリトリー名", "MR_ID", "MR"])
        dfClearn9 = dfClearn9.drop(["Territory", "都道府県", "市区町村", "Interactive"], axis=1)

        dfContact9 = pd.merge(dfClearn9, df2, on="MR_ID", how="inner")
        dfContact9 = dfContact9.drop_duplicates()

        dfsentEmail = pd.read_csv("createData/Sent_Email_vod__c.csv", encoding="utf-8-sig")
        dfsentEmail = _strip_nfkc(dfsentEmail)
        dfsentEmail = dfsentEmail.rename(columns={
            "Account_vod__r.CSLB_National_ID_1__c": "CSLB_National_ID_1__c",
            "Account_vod__r.Name": "Name",
        })

        dfsentFragment = pd.read_csv("createData/Sent_Fragment_vod__c.csv", encoding="utf-8-sig")
        dfsentFragment = _strip_nfkc(dfsentFragment)
        dfsentFragment = dfsentFragment.rename(columns={
            "Sent_Email_vod__r.Id": "Id", "Sent_Email_vod__r.OwnerId": "OwnerId",
            "Sent_Email_vod__r.Account_vod__c": "Account_vod__c", "Sent_Email_vod__r.CreatedDate": "CreatedDate",
            "Sent_Email_vod__r.Email_Sent_Date_vod__c": "Email_Sent_Date_vod__c",
            "Sent_Email_vod__r.Approved_Email_Template_vod__c": "Approved_Email_Template_vod__c",
            "Sent_Email_vod__r.Approved_Email_Template_vod__r.Name": "Approved_Email_Template_vod__r.Name",
            "Sent_Email_vod__r.Clicked_vod__c": "Clicked_vod__c",
            "Sent_Email_vod__r.Click_Count_vod__c": "Click_Count_vod__c",
            "Sent_Email_vod__r.Last_Click_Date_vod__c": "Last_Click_Date_vod__c",
            "Sent_Email_vod__r.Opened_vod__c": "Opened_vod__c",
            "Sent_Email_vod__r.Open_Count_vod__c": "Open_Count_vod__c",
            "Sent_Email_vod__r.Last_Open_Date_vod__c": "Last_Open_Date_vod__c",
            "Sent_Fragment_vod__c": "Email_Fragments_vod__c",
            "Sent_Fragment_vod__r.Name": "Email_Fragments_vod__r.Name",
            "Sent_Email_vod__r.Account_vod__r.CSLB_National_ID_1__c": "CSLB_National_ID_1__c",
            "Sent_Email_vod__r.Account_vod__r.Name": "Name",
        })
        dfsentFragment = dfsentFragment.astype({"CSLB_National_ID_1__c": str})
        dfsentFragment2 = dfsentFragment[["Email_Fragments_vod__c", "Id", "Email_Fragments_vod__r.Name"]]
        dfsentFragment2 = (
            dfsentFragment2.groupby(["Id"])["Email_Fragments_vod__r.Name"].apply(list)
            .apply(lambda x: sorted(x)).apply("***".join)
        )
        dfsentMailContact = pd.merge(dfsentEmail, dfsentFragment2, left_on=["Id"], right_on=["Id"], how="left")
        dfsentMailContact["CSLB_National_ID_1__c"] = dfsentMailContact["CSLB_National_ID_1__c"].astype(str)

        dfContact3_2 = pd.merge(
            dfContact, dfsentMailContact,
            left_on=["VeevaId", "Dr_DCF"], right_on=["OwnerId", "CSLB_National_ID_1__c"], how="inner",
        )
        dfContact3_2 = dfContact3_2.drop(["Owner.Name", "VeevaId"], axis=1)

        dfContact3_1_2 = pd.merge(
            dfsentMailContact, dfContact,
            left_on=["OwnerId", "CSLB_National_ID_1__c"], right_on=["VeevaId", "Dr_DCF"],
            how="outer", indicator=True,
        ).query('_merge == "left_only"')
        dfContact3_1_2 = dfContact3_1_2.drop([
            "Owner.Name", "VeevaId", "Product_name_general", "製品", "営業部", "エリア", "テリトリー名",
            "MR_ID", "MR", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name", "セグメント", "_merge",
        ], axis=1)
        dfContact3_1_2["Target"] = "NonTarget"

        dfContact7_2 = pd.merge(dfContact3_1_2, dfContact9, left_on=["OwnerId"], right_on=["VeevaId"], how="inner")
        dfContact7_2 = dfContact7_2.drop(["VeevaId"], axis=1)
        dfContact7_2 = dfContact7_2[~dfContact7_2["Name"].str.contains("テスト", na=False)]

        dfsentMailContactUnion = pd.concat([dfContact3_2, dfContact7_2])
        dfsentMailContactUnion = dfsentMailContactUnion.drop(["Product_name_general", "製品", "セグメント"], axis=1)
        dfsentMailContactUnion["Email_Sent_Date_vod__c2"] = pd.to_datetime(dfsentMailContactUnion["Email_Sent_Date_vod__c"])
        dfsentMailContactUnion["Email_Sent_Date_vod__c2"] = dfsentMailContactUnion["Email_Sent_Date_vod__c2"].dt.strftime("%Y/%m/%d")
        dfsentMailContactUnion["Approved_Email_Template_vod__r.Name"] = (
            dfsentMailContactUnion["Approved_Email_Template_vod__r.Name"]
            .str.replace("005_フリーテキスト（ヘッダー無し）", "005_フリーテキスト(ヘッダー無し)", regex=False)
        )

        df_lag = dfsentMailContactUnion.duplicated([
            "Id", "OwnerId", "Account_vod__c", "CSLB_National_ID_1__c", "Name", "CreatedDate",
            "Email_Sent_Date_vod__c", "Approved_Email_Template_vod__c", "Approved_Email_Template_vod__r.Name",
            "Email_Fragments_vod__c", "Clicked_vod__c", "Click_Count_vod__c", "Last_Click_Date_vod__c",
            "Opened_vod__c", "Open_Count_vod__c", "Last_Open_Date_vod__c", "Email_Fragments_vod__r.Name",
            "営業部", "エリア", "テリトリー名", "MR_ID", "MR", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name",
        ], keep="last")
        dfsentMailContactUnion = dfsentMailContactUnion[~df_lag]
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({
            "Last_Click_Date_vod__c": "NULL", "Last_Open_Date_vod__c": "NULL",
            "Email_Fragments_vod__r.Name": "NULL",
        })
        dfsentMailContactUnionG = (
            dfsentMailContactUnion.groupby([
                "Dr_name", "Email_Sent_Date_vod__c2", "Approved_Email_Template_vod__r.Name",
                "Email_Fragments_vod__r.Name", "Last_Click_Date_vod__c", "Last_Open_Date_vod__c",
            ])
            .agg({"Click_Count_vod__c": np.sum, "Open_Count_vod__c": np.sum})
            .reset_index()
        )
        dfsentMailContactUnion = pd.merge(
            dfsentMailContactUnion, dfsentMailContactUnionG,
            on=[
                "Dr_name", "Email_Sent_Date_vod__c2", "Approved_Email_Template_vod__r.Name",
                "Email_Fragments_vod__r.Name", "Last_Click_Date_vod__c", "Last_Open_Date_vod__c",
            ], how="left",
        )
        dfsentMailContactUnion["Last_Click_Date_vod__c"] = dfsentMailContactUnion["Last_Click_Date_vod__c"].replace("NULL", np.nan)
        dfsentMailContactUnion["Last_Open_Date_vod__c"] = dfsentMailContactUnion["Last_Open_Date_vod__c"].replace("NULL", np.nan)
        dfsentMailContactUnion["Click_Count_vod__c"] = dfsentMailContactUnion["Click_Count_vod__c_y"]
        dfsentMailContactUnion["Open_Count_vod__c"] = dfsentMailContactUnion["Open_Count_vod__c_y"]
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({
            "Click_Count_vod__c": dfsentMailContactUnion["Click_Count_vod__c_x"],
            "Open_Count_vod__c": dfsentMailContactUnion["Open_Count_vod__c_x"],
        })

        dfsentMailContactUnion = dfsentMailContactUnion.fillna({"Email_Sent_Date_vod__c2": "NULL"})
        dfsentMailContactUnion = dfsentMailContactUnion.drop(
            ["Click_Count_vod__c_x", "Click_Count_vod__c_y", "Open_Count_vod__c_x", "Open_Count_vod__c_y"], axis=1
        )
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({"Target": "Target"})
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({"Dr_name": dfsentMailContactUnion["Name"]})
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({
            "HP_name": "NULL", "Dr_name": "NULL", "分類": "NULL",
        })
        dfsentMailContactUnion["Product_vod__r.Name"] = (
            dfsentMailContactUnion["Product_vod__r.Name"].str.replace("(JP)", "", regex=False).str.strip()
        )

        dfsentMailContactUnionG2 = dfsentMailContactUnion.groupby([
            "営業部", "エリア", "テリトリー名", "MR", "HP_name", "Dr_name", "Email_Sent_Date_vod__c2",
            "Target", "分類", "Email_Fragments_vod__r.Name", "Product_vod__r.Name",
        ])
        counted = dfsentMailContactUnionG2["Id"].count().reset_index()
        counted = counted.rename(columns={"Product_vod__r.Name": "prodcut1"})
        dfsentMailContactUnion = dfsentMailContactUnion.rename(columns={"Product_vod__r.Name": "prodcut1"})
        dfsentMailContactUnion["Detailed_Products_vod__c"] = dfsentMailContactUnion["prodcut1"]

        dfsentMailContactUnion = dfsentMailContactUnion.drop([
            "Email_Sent_Date_vod__c2", "Product_vod__c",
            "市区町村コード_x", "分類_x", "Veeva_ID(Dr)_x",
            "市区町村コード_y", "分類_y", "Veeva_ID(Dr)_y",
            "MR_ID", "Dr_DCF", "HP_DCF", "市区町村コード", "Veeva_ID(Dr)",
            "OwnerId", "Account_vod__c", "CSLB_National_ID_1__c", "CreatedDate",
            "Approved_Email_Template_vod__c", "Email_Fragments_vod__c",
        ], axis=1)

        keys = ["営業部", "エリア", "テリトリー名", "MR"]
        diff = (
            dfContact[keys].drop_duplicates()
            .merge(dfsentMailContactUnion[keys].drop_duplicates(), on=keys, how="left", indicator=True)
            .query('_merge == "left_only"').drop(columns="_merge")
        )
        for col in dfsentMailContactUnion.columns:
            if col not in diff.columns:
                diff[col] = pd.NA
        diff = diff[dfsentMailContactUnion.columns]
        diff = diff.fillna({"Target": "NULL", "HP_name": "NULL", "Dr_name": "NULL", "分類": "NULL"})
        dfsentMailContactUnion = pd.concat([dfsentMailContactUnion, diff], ignore_index=True)

        dfsentMailContactUnion.to_csv("result/確認用/email.csv")
        counted.to_csv("result/確認用/emailDetail.csv")
        dfsentMailContactUnion.to_json("result/email.json", orient="records", force_ascii=False)
        counted.to_json("result/emailDetail.json", orient="records", force_ascii=False)

        # ---- CallKeyMessage ----
        dfCallKeyMessage = pd.read_csv("createData/Call2_Key_Message_vod__c.csv")
        dfCallKeyMessage = _strip_nfkc(dfCallKeyMessage)
        dfCallKeyMessageCleaning1 = dfCallKeyMessage.drop_duplicates(
            subset=["Account_vod__c", "Call2_vod__c", "Clm_Presentation_vod__c"]
        )
        dfCallKeyMessageContact = pd.merge(
            dfCallKeyMessageCleaning1, df2, left_on=["Call2_vod__r.OwnerId"], right_on=["VeevaId"], how="inner"
        )

        dfData2 = df.drop([
            "Product_name_general", "製品", "Territory", "市区町村コード", "都道府県", "市区町村", "セグメント", "Interactive",
        ], axis=1)
        dfData2["Target"] = "Target"
        dfData2 = dfData2.drop_duplicates(subset=["MR_ID", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name"], keep="first")
        dfData2 = dfData2.rename(columns={"エリア": "エリア名"})

        dfCallKeyMessageContact["Account_vod__r.CSLB_National_ID_1__c"] = (
            dfCallKeyMessageContact["Account_vod__r.CSLB_National_ID_1__c"].astype(str)
        )
        dfCallKeyMessageContact3 = pd.merge(
            dfCallKeyMessageContact, dfData2,
            left_on=["MR_ID", "Account_vod__r.CSLB_National_ID_1__c"],
            right_on=["MR_ID", "Dr_DCF"], how="inner",
        )
        dfCallKeyMessageContact5 = pd.merge(
            dfCallKeyMessageContact, dfData2,
            left_on=["MR_ID", "Account_vod__r.CSLB_National_ID_1__c"],
            right_on=["MR_ID", "Dr_DCF"], how="outer", indicator=True,
        ).query('_merge == "left_only"')
        dfCallKeyMessageContact5 = dfCallKeyMessageContact5.drop(
            ["営業部", "エリア名", "テリトリー名", "_merge", "MR"], axis=1
        )
        dfCallKeyMessageContact5["Target"] = "NonTarget"

        dfDataCleaning7 = dfData2.drop(
            ["Target", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name", "Veeva_ID(Dr)"], axis=1
        )
        dfDataCleaning7 = dfDataCleaning7.drop_duplicates(subset=["MR_ID"])
        dfCallKeyMessageContact7 = pd.merge(
            dfCallKeyMessageContact5, dfDataCleaning7, left_on=["MR_ID"], right_on=["MR_ID"], how="inner"
        )
        dfCallKeyMessagetUnion = pd.concat([dfCallKeyMessageContact3, dfCallKeyMessageContact7])
        dfCallKeyMessagetUnion = dfCallKeyMessagetUnion.fillna({
            "営業部": "NULL", "テリトリー名": "NULL", "エリア名": "NULL", "Target": "NULL",
            "MR": "NULL", "Call2_vod__r.CSLB_Channel_Type__c": "NULL", "分類": "NULL",
            "Clm_Presentation_Name_vod__c": "NULL",
        })
        dfCallKeyMessagetUnion = dfCallKeyMessagetUnion.drop([
            "Id", "CreatedDate", "Account_vod__c", "Account_vod__r.CSLB_National_ID_1__c", "Call2_vod__c",
            "Call2_vod__r.OwnerId", "Call2_vod__r.CSLB_Explanatory_Meeting__c", "Product_vod__c",
            "Product_vod__r.Parent_Product_vod__r.Name", "Key_Message_vod__c", "Clm_Presentation_vod__c",
            "MR_ID", "Is_Parent_Call_vod__c", "VeevaId",
        ], axis=1)
        dfCallKeyMessagetUnion["Product_vod__r.Name"] = (
            dfCallKeyMessagetUnion["Product_vod__r.Name"].str.replace("(JP)", "", regex=False).str.strip()
        )
        dfCallKeyMessagetUnion.to_json("result/callKeyMessage.json", orient="records", force_ascii=False)
        # 確認用 CSV は移植元スクリプトの挙動に合わせ、Target 付与前のフレームを出力する
        dfCallKeyMessageContact.to_csv("result/確認用/callKeyMessage.csv")
    finally:
        os.chdir(cwd)


# ---- 医師別用パイプライン (CSL_REPORT_CSV_TO_JSON_DOCTER/main.py 移植) ----------------


def _run_doctor_pipeline(workdir: Path, period_start: str, period_end: Optional[str] = None) -> None:
    """period_start / period_end: "YYYY-MM-DD" 形式。period_end は「今日」として使われる日付。"""
    cwd = os.getcwd()
    os.chdir(workdir)
    try:
        os.makedirs("result", exist_ok=True)
        os.makedirs("result/確認用", exist_ok=True)

        year = (period_start or str(dt.date.today().year))[:4]
        year_start = f"{year}-01-01"
        mid_cutover = f"{year}-07-01"

        df = pd.read_csv("masterData/TargetList_ALL_NEW.csv")
        df = _strip_nfkc(df)
        df = df.rename(columns={"Dr_名": "Dr_name", "病院名": "HP_name"})
        df = df.drop(["One to One"], axis=1)

        dfOld = pd.read_csv("masterData/TargetList_ALL_OLD.csv")
        dfOld = _strip_nfkc(dfOld)
        dfOld = dfOld.rename(columns={"Dr_名": "Dr_name", "病院名": "HP_name"})
        dfOld = dfOld.drop(["One to One"], axis=1)

        dfData = df.drop([
            "Product_name_general", "製品", "営業部", "エリア", "Territory", "テリトリー名",
            "Dr_DCF", "Dr_name", "HP_DCF", "エリア", "HP_name", "市区町村コード", "都道府県",
            "市区町村", "セグメント", "Veeva_ID(Dr)", "Interactive",
        ], axis=1)
        dfData = dfData.drop_duplicates(subset=["MR_ID"])

        df2 = pd.read_csv("masterData/User.csv")
        df2 = _strip_nfkc(df2)
        df2 = df2.drop(
            ["Username", "LastName", "FirstName", "Title", "LastModifiedDate", "User_Type_vod__c"], axis=1
        )
        df2 = pd.merge(dfData, df2, left_on=["MR"], right_on=["Name"], how="inner")
        df2 = df2.rename(columns={"Id": "VeevaId"})
        df2 = df2.drop(["MR", "Name", "分類"], axis=1)
        df2 = df2.drop_duplicates(subset=["MR_ID", "VeevaId"])
        dfContact = pd.merge(df2, df, on="MR_ID", how="inner")
        dfContact = dfContact.drop_duplicates()
        dfContact = dfContact.drop(["Interactive", "都道府県", "市区町村", "Territory"], axis=1)
        dfContactOld = pd.merge(df2, dfOld, on="MR_ID", how="inner")
        dfContactOld = dfContactOld.drop_duplicates()
        dfContactOld = dfContactOld.drop(["Interactive", "都道府県", "市区町村", "Territory"], axis=1)

        dfClearn9 = df.drop(["Product_name_general", "製品", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name", "セグメント"], axis=1)
        dfClearn9 = dfClearn9.drop_duplicates(subset=["エリア", "テリトリー名", "MR_ID", "MR"])
        dfClearn9 = dfClearn9.drop(["Territory", "都道府県", "市区町村", "Interactive"], axis=1)

        dfContact9 = pd.merge(dfClearn9, df2, on="MR_ID", how="inner")
        dfContact9 = dfContact9.drop_duplicates()

        dfsentEmail = pd.read_csv("createData/Sent_Email_vod__c.csv", encoding="utf-8-sig")
        dfsentEmail = _strip_nfkc(dfsentEmail)
        dfsentEmail = dfsentEmail.rename(columns={
            "Account_vod__r.CSLB_National_ID_1__c": "CSLB_National_ID_1__c", "Account_vod__r.Name": "Name",
        })

        dfsentFragment = pd.read_csv("createData/Sent_Fragment_vod__c.csv", encoding="utf-8-sig")
        dfsentFragment = _strip_nfkc(dfsentFragment)
        dfsentFragment = dfsentFragment.rename(columns={
            "Sent_Email_vod__r.Id": "Id", "Sent_Email_vod__r.OwnerId": "OwnerId",
            "Sent_Email_vod__r.Account_vod__c": "Account_vod__c", "Sent_Email_vod__r.CreatedDate": "CreatedDate",
            "Sent_Email_vod__r.Email_Sent_Date_vod__c": "Email_Sent_Date_vod__c",
            "Sent_Email_vod__r.Approved_Email_Template_vod__c": "Approved_Email_Template_vod__c",
            "Sent_Email_vod__r.Approved_Email_Template_vod__r.Name": "Approved_Email_Template_vod__r.Name",
            "Sent_Email_vod__r.Clicked_vod__c": "Clicked_vod__c",
            "Sent_Email_vod__r.Click_Count_vod__c": "Click_Count_vod__c",
            "Sent_Email_vod__r.Last_Click_Date_vod__c": "Last_Click_Date_vod__c",
            "Sent_Email_vod__r.Opened_vod__c": "Opened_vod__c",
            "Sent_Email_vod__r.Open_Count_vod__c": "Open_Count_vod__c",
            "Sent_Email_vod__r.Last_Open_Date_vod__c": "Last_Open_Date_vod__c",
            "Sent_Fragment_vod__c": "Email_Fragments_vod__c",
            "Sent_Fragment_vod__r.Name": "Email_Fragments_vod__r.Name",
            "Sent_Email_vod__r.Account_vod__r.CSLB_National_ID_1__c": "CSLB_National_ID_1__c",
            "Sent_Email_vod__r.Account_vod__r.Name": "Name",
        })
        dfsentFragment = dfsentFragment.astype({"CSLB_National_ID_1__c": str})
        dfsentFragment2 = dfsentFragment[["Email_Fragments_vod__c", "Id", "Email_Fragments_vod__r.Name"]]
        dfsentFragment2 = (
            dfsentFragment2.groupby(["Id"])["Email_Fragments_vod__r.Name"].apply(list)
            .apply(lambda x: sorted(x)).apply("***".join)
        )
        dfsentMailContact = pd.merge(dfsentEmail, dfsentFragment2, left_on=["Id"], right_on=["Id"], how="left")
        dfsentMailContact["CSLB_National_ID_1__c"] = dfsentMailContact["CSLB_National_ID_1__c"].astype(str)

        dfContact3_2 = pd.merge(
            dfContact, dfsentMailContact,
            left_on=["VeevaId", "Dr_DCF"], right_on=["OwnerId", "CSLB_National_ID_1__c"], how="inner",
        )
        dfContact3_2 = dfContact3_2.drop(["Owner.Name", "VeevaId"], axis=1)

        dfContact3_1_2 = pd.merge(
            dfsentMailContact, dfContact,
            left_on=["OwnerId", "CSLB_National_ID_1__c"], right_on=["VeevaId", "Dr_DCF"],
            how="outer", indicator=True,
        ).query('_merge == "left_only"')
        dfContact3_1_2 = dfContact3_1_2.drop([
            "Owner.Name", "VeevaId", "Product_name_general", "製品", "営業部", "エリア", "テリトリー名",
            "MR_ID", "MR", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name", "セグメント", "_merge",
        ], axis=1)
        dfContact3_1_2["Target"] = "NonTarget"

        dfContact7_2 = pd.merge(dfContact3_1_2, dfContact9, left_on=["OwnerId"], right_on=["VeevaId"], how="inner")
        dfContact7_2 = dfContact7_2.drop(["VeevaId"], axis=1)
        dfContact7_2 = dfContact7_2[~dfContact7_2["Name"].str.contains("テスト", na=False)]

        dfsentMailContactUnion = pd.concat([dfContact3_2, dfContact7_2])
        dfsentMailContactUnion = dfsentMailContactUnion.drop(["Product_name_general", "製品", "セグメント"], axis=1)
        dfsentMailContactUnion["Email_Sent_Date_vod__c2"] = pd.to_datetime(dfsentMailContactUnion["Email_Sent_Date_vod__c"])
        dfsentMailContactUnion["Email_Sent_Date_vod__c2"] = dfsentMailContactUnion["Email_Sent_Date_vod__c2"].dt.strftime("%Y/%m/%d")
        dfsentMailContactUnion["Approved_Email_Template_vod__r.Name"] = (
            dfsentMailContactUnion["Approved_Email_Template_vod__r.Name"]
            .str.replace("005_フリーテキスト（ヘッダー無し）", "005_フリーテキスト(ヘッダー無し)", regex=False)
        )

        df_lag = dfsentMailContactUnion.duplicated([
            "Id", "OwnerId", "Account_vod__c", "CSLB_National_ID_1__c", "Name", "CreatedDate",
            "Email_Sent_Date_vod__c", "Approved_Email_Template_vod__c", "Approved_Email_Template_vod__r.Name",
            "Email_Fragments_vod__c", "Clicked_vod__c", "Click_Count_vod__c", "Last_Click_Date_vod__c",
            "Opened_vod__c", "Open_Count_vod__c", "Last_Open_Date_vod__c", "Email_Fragments_vod__r.Name",
            "営業部", "エリア", "テリトリー名", "MR_ID", "MR", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name",
        ], keep="last")
        dfsentMailContactUnion = dfsentMailContactUnion[~df_lag]
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({
            "Last_Click_Date_vod__c": "NULL", "Last_Open_Date_vod__c": "NULL",
            "Email_Fragments_vod__r.Name": "NULL",
        })
        dfsentMailContactUnionG = (
            dfsentMailContactUnion.groupby([
                "Dr_name", "Email_Sent_Date_vod__c2", "Approved_Email_Template_vod__r.Name",
                "Email_Fragments_vod__r.Name", "Last_Click_Date_vod__c", "Last_Open_Date_vod__c",
            ])
            .agg({"Click_Count_vod__c": np.sum, "Open_Count_vod__c": np.sum})
            .reset_index()
        )
        dfsentMailContactUnion = pd.merge(
            dfsentMailContactUnion, dfsentMailContactUnionG,
            on=[
                "Dr_name", "Email_Sent_Date_vod__c2", "Approved_Email_Template_vod__r.Name",
                "Email_Fragments_vod__r.Name", "Last_Click_Date_vod__c", "Last_Open_Date_vod__c",
            ], how="left",
        )
        dfsentMailContactUnion["Last_Click_Date_vod__c"] = dfsentMailContactUnion["Last_Click_Date_vod__c"].replace("NULL", np.nan)
        dfsentMailContactUnion["Last_Open_Date_vod__c"] = dfsentMailContactUnion["Last_Open_Date_vod__c"].replace("NULL", np.nan)
        dfsentMailContactUnion["Click_Count_vod__c"] = dfsentMailContactUnion["Click_Count_vod__c_y"]
        dfsentMailContactUnion["Open_Count_vod__c"] = dfsentMailContactUnion["Open_Count_vod__c_y"]
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({
            "Click_Count_vod__c": dfsentMailContactUnion["Click_Count_vod__c_x"],
            "Open_Count_vod__c": dfsentMailContactUnion["Open_Count_vod__c_x"],
        })
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({"Email_Sent_Date_vod__c2": "NULL"})
        dfsentMailContactUnion = dfsentMailContactUnion.drop(
            ["Click_Count_vod__c_x", "Click_Count_vod__c_y", "Open_Count_vod__c_x", "Open_Count_vod__c_y"], axis=1
        )
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({"Target": "Target"})
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({"Dr_name": dfsentMailContactUnion["Name"]})
        dfsentMailContactUnion = dfsentMailContactUnion.fillna({"HP_name": "NULL", "Dr_name": "NULL", "分類": "NULL"})
        dfsentMailContactUnion["Product_vod__r.Name"] = (
            dfsentMailContactUnion["Product_vod__r.Name"].str.replace("(JP)", "", regex=False).str.strip()
        )

        dfsentMailContactUnionG2 = dfsentMailContactUnion.groupby([
            "営業部", "エリア", "テリトリー名", "MR", "HP_name", "Dr_name", "Email_Sent_Date_vod__c2",
            "Target", "分類", "Email_Fragments_vod__r.Name", "Product_vod__r.Name",
        ])
        counted = dfsentMailContactUnionG2["Id"].count().reset_index()
        counted = counted.rename(columns={"Product_vod__r.Name": "prodcut1"})
        dfsentMailContactUnion = dfsentMailContactUnion.rename(columns={"Product_vod__r.Name": "prodcut1"})
        dfsentMailContactUnion["Detailed_Products_vod__c"] = dfsentMailContactUnion["prodcut1"]
        dfsentMailContactUnion = dfsentMailContactUnion.drop([
            "Email_Sent_Date_vod__c2", "Product_vod__c",
            "市区町村コード_x", "分類_x", "Veeva_ID(Dr)_x",
            "市区町村コード_y", "分類_y", "Veeva_ID(Dr)_y",
            "MR_ID", "Dr_DCF", "HP_DCF", "市区町村コード", "Veeva_ID(Dr)",
            "OwnerId", "Account_vod__c", "CSLB_National_ID_1__c", "CreatedDate",
            "Approved_Email_Template_vod__c", "Email_Fragments_vod__c",
        ], axis=1)

        # 旧データ紐付け（1H 以外は必要）
        past_email = Path("masterData/email.json")
        if past_email.exists():
            dftestb2 = pd.read_json("masterData/email.json")
            dfsentMailContactUnion = pd.concat([dfsentMailContactUnion, dftestb2])

        # ---- CallKeyMessage ----
        dfCallKeyMessage = pd.read_csv("createData/Call2_Key_Message_vod__c.csv")
        dfCallKeyMessage = _strip_nfkc(dfCallKeyMessage)
        dfCallKeyMessageCleaning1 = dfCallKeyMessage.drop_duplicates(
            subset=["Account_vod__c", "Call2_vod__c", "Clm_Presentation_vod__c"]
        )
        dfCallKeyMessageContact = pd.merge(
            dfCallKeyMessageCleaning1, df2, left_on=["Call2_vod__r.OwnerId"], right_on=["VeevaId"], how="inner"
        )

        dfData2 = df.drop([
            "Product_name_general", "製品", "Territory", "市区町村コード", "都道府県", "市区町村", "セグメント", "Interactive",
        ], axis=1)
        dfData2["Target"] = "Target"
        dfData2 = dfData2.drop_duplicates(subset=["MR_ID", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name"], keep="first")
        dfData2 = dfData2.rename(columns={"エリア": "エリア名"})

        dfCallKeyMessageContact["Account_vod__r.CSLB_National_ID_1__c"] = (
            dfCallKeyMessageContact["Account_vod__r.CSLB_National_ID_1__c"].astype(str)
        )
        dfCallKeyMessageContact3 = pd.merge(
            dfCallKeyMessageContact, dfData2,
            left_on=["MR_ID", "Account_vod__r.CSLB_National_ID_1__c"], right_on=["MR_ID", "Dr_DCF"], how="inner",
        )
        dfCallKeyMessageContact5 = pd.merge(
            dfCallKeyMessageContact, dfData2,
            left_on=["MR_ID", "Account_vod__r.CSLB_National_ID_1__c"], right_on=["MR_ID", "Dr_DCF"],
            how="outer", indicator=True,
        ).query('_merge == "left_only"')
        dfCallKeyMessageContact5 = dfCallKeyMessageContact5.drop(
            ["営業部", "エリア名", "テリトリー名", "_merge", "MR"], axis=1
        )
        dfCallKeyMessageContact5["Target"] = "NonTarget"

        dfDataCleaning7 = dfData2.drop(["Target", "Dr_DCF", "Dr_name", "HP_DCF", "HP_name", "Veeva_ID(Dr)"], axis=1)
        dfDataCleaning7 = dfDataCleaning7.drop_duplicates(subset=["MR_ID"])
        dfCallKeyMessageContact7 = pd.merge(
            dfCallKeyMessageContact5, dfDataCleaning7, left_on=["MR_ID"], right_on=["MR_ID"], how="inner"
        )
        dfCallKeyMessagetUnion = pd.concat([dfCallKeyMessageContact3, dfCallKeyMessageContact7])
        dfCallKeyMessagetUnion = dfCallKeyMessagetUnion.fillna({
            "営業部": "NULL", "テリトリー名": "NULL", "エリア名": "NULL", "Target": "NULL",
            "MR": "NULL", "Call2_vod__r.CSLB_Channel_Type__c": "NULL", "分類": "NULL",
        })
        dfCallKeyMessagetUnion = dfCallKeyMessagetUnion.drop([
            "Id", "CreatedDate", "Account_vod__c", "Account_vod__r.CSLB_National_ID_1__c", "Call2_vod__c",
            "Call2_vod__r.OwnerId", "Call2_vod__r.CSLB_Explanatory_Meeting__c", "Product_vod__c",
            "Product_vod__r.Parent_Product_vod__r.Name", "Key_Message_vod__c", "Clm_Presentation_vod__c",
            "MR_ID", "Is_Parent_Call_vod__c", "VeevaId",
        ], axis=1)
        dfCallKeyMessagetUnion["Product_vod__r.Name"] = (
            dfCallKeyMessagetUnion["Product_vod__r.Name"].str.replace("(JP)", "", regex=False).str.strip()
        )

        past_call = Path("masterData/callKeyMessage.json")
        if past_call.exists():
            dftestb3 = pd.read_json("masterData/callKeyMessage.json")
            dfCallKeyMessagetUnion = pd.concat([dfCallKeyMessagetUnion, dftestb3])

        dfCallKeyMessagetUnion.to_json("result/callKeyMessage.json", orient="records", force_ascii=False)
        dfCallKeyMessagetUnion.to_csv("result/確認用/callKeyMessage.csv")

        # ---- 医師別用 ----
        dfdocterCall = (
            dfCallKeyMessagetUnion.sort_values("Call_Date_vod__c").groupby(["Account_vod__r.Name"]).tail(1).reset_index()
        )
        dfdocterCall = dfdocterCall[["Account_vod__r.Name", "Call_Date_vod__c"]]
        dfdocterCall = dfdocterCall.rename(columns={"Account_vod__r.Name": "Dr_name"})

        dfdocterCsentMail = dfsentMailContactUnion.dropna(subset=["Last_Open_Date_vod__c"])
        dfdocterCsentMail.to_json("result/email.json", orient="records", force_ascii=False)
        dfdocterCsentMail.to_csv("result/確認用/email.csv")

        dfdocterCsentMail = (
            dfdocterCsentMail.sort_values("Last_Open_Date_vod__c").groupby(["Dr_name"]).tail(1).reset_index()
        )
        dfdocterCsentMail = dfdocterCsentMail[["Dr_name", "Last_Open_Date_vod__c"]]
        dfdocterContact = pd.merge(dfdocterCall, dfdocterCsentMail, on=["Dr_name"], how="outer").reset_index()

        # ---- BigQuery ----
        dfdocterBigQuery = pd.read_csv("createData/BigQuery.csv", encoding="utf-8-sig")
        dfdocterBigQuery = _strip_nfkc(dfdocterBigQuery)
        dfdocterBigQueryOutPut = dfdocterBigQuery[[
            "m_mdb_501_doctor_name", "common_timestamp", "t_members_affiliation_name",
            "matomo_log_visit_referer_name", "matomo_log_link_visit_action_idaction_name",
        ]].copy()
        dfdocterBigQueryOutPut = dfdocterBigQueryOutPut.rename(columns={"m_mdb_501_doctor_name": "Dr_name"})
        dfContactQuery = dfContact.drop_duplicates(subset=["Dr_name"]).assign(Target="Target")
        dfContactQueryOld = dfContactOld.drop_duplicates(subset=["Dr_name"]).assign(Target="Target")

        # 対象期間でフィルタリング (period_start が属する年の1/1以降)
        dfdocterBigQueryOutPut["_common_timestamp"] = pd.to_datetime(
            dfdocterBigQueryOutPut["common_timestamp"], errors="coerce"
        )
        dfdocterBigQueryOutPut2 = dfdocterBigQueryOutPut.query(f'_common_timestamp >= "{year_start}"')

        # 旧 TargetList → 新 TargetList への切替日 (mid_cutover) の前後で紐付け元を変える
        dfdocterBigQueryOutPutOld = dfdocterBigQueryOutPut2.query(f'_common_timestamp < "{mid_cutover}"').drop(columns=["_common_timestamp"])
        dfdocterBigQueryOutPutNew = dfdocterBigQueryOutPut2.query(f'_common_timestamp >= "{mid_cutover}"').drop(columns=["_common_timestamp"])
        dfdocterBigQueryOutPutOld = pd.merge(dfdocterBigQueryOutPutOld, dfContactQueryOld, on=["Dr_name"], how="left").reset_index()
        dfdocterBigQueryOutPutNew = pd.merge(dfdocterBigQueryOutPutNew, dfContactQuery, on=["Dr_name"], how="left").reset_index()
        dfdocterBigQueryOutPut = pd.concat([dfdocterBigQueryOutPutOld, dfdocterBigQueryOutPutNew], ignore_index=True)

        dfdocterBigQueryOutPut = dfdocterBigQueryOutPut.fillna({"HP_name": dfdocterBigQueryOutPut["t_members_affiliation_name"]})
        dfdocterBigQueryOutPut["Target"] = dfdocterBigQueryOutPut["Target"].fillna("NonTarget")
        dfdocterBigQueryOutPut = dfdocterBigQueryOutPut[[
            "Dr_name", "common_timestamp", "HP_name", "matomo_log_visit_referer_name",
            "matomo_log_link_visit_action_idaction_name", "分類", "営業部", "エリア", "テリトリー名", "MR", "Target",
        ]]
        dfdocterBigQueryOutPut.to_csv("result/確認用/ownedMedia.csv")
        dfdocterBigQueryOutPut.to_json("result/ownedMedia.json", orient="records", force_ascii=False)

        dfdocterBigQueryOutPut = (
            dfdocterBigQueryOutPut.sort_values("common_timestamp").groupby(["Dr_name"]).tail(1).reset_index()
        )
        dfdocterBigQueryOutPut = dfdocterBigQueryOutPut[["Dr_name", "common_timestamp"]]
        dfdocterContact = pd.merge(dfdocterContact, dfdocterBigQueryOutPut, on=["Dr_name"], how="outer").reset_index()

        # ---- Event ----
        dfEvent = pd.read_csv("createData/Event_attendees_list_merged_3.csv", encoding="utf-8-sig")
        dfEvent = _strip_nfkc(dfEvent)
        dfEvent["_日時"] = pd.to_datetime(dfEvent["日時"], errors="coerce")
        dfEvent = dfEvent.query(f'_日時 >= "{year_start}"')
        dfEventQuery = dfContact.drop_duplicates(subset=["Dr_DCF"])
        dfEventQueryOld = dfContactOld.drop_duplicates(subset=["Dr_DCF", "MR"])

        if dfEvent["Dr_DCF"].dtype == "float64":
            dfEvent["Dr_DCF"] = dfEvent["Dr_DCF"].astype("Int64")

        dfEventQuery2 = dfEventQuery.copy()
        dfEventQuery2["Dr_DCF"] = dfEventQuery2["Dr_DCF"].astype(str)
        dfEventQuery2 = dfEventQuery2[["Dr_name", "Dr_DCF", "分類", "営業部", "エリア", "テリトリー名"]].assign(Target="Target")
        dfEventOrgByMr = dfContact[["MR", "営業部", "エリア", "テリトリー名"]].drop_duplicates(subset=["MR"])
        dfEventOrgByMr = dfEventOrgByMr.rename(columns={"営業部": "営業部_MR", "エリア": "エリア_MR", "テリトリー名": "テリトリー名_MR"})

        dfEventQueryOld2 = dfEventQueryOld.copy()
        dfEventQueryOld2["Dr_DCF"] = dfEventQueryOld2["Dr_DCF"].astype(str)
        dfEventQueryOld2 = dfEventQueryOld2[["Dr_name", "Dr_DCF", "MR", "分類", "営業部", "エリア", "テリトリー名"]].assign(Target="Target")
        dfEventOrgOldByMr = dfContactOld[["MR", "営業部", "エリア", "テリトリー名"]].drop_duplicates(subset=["MR"])
        dfEventOrgOldByMr = dfEventOrgOldByMr.rename(columns={"営業部": "営業部_MR", "エリア": "エリア_MR", "テリトリー名": "テリトリー名_MR"})

        dfEvent2 = dfEvent.copy()
        dfEvent2["Dr_DCF"] = dfEvent2["Dr_DCF"].astype(str)

        dfEvent3 = dfEvent2.query(f'_日時 < "{mid_cutover}"').drop(columns=["_日時"])
        dfEvent4 = dfEvent2.query(f'_日時 >= "{mid_cutover}"').drop(columns=["_日時"])
        dfEventOutPut1 = pd.merge(dfEvent3, dfEventQueryOld2, on=["Dr_name", "Dr_DCF", "MR"], how="left").reset_index()
        dfEventOutPut1 = pd.merge(dfEventOutPut1, dfEventOrgOldByMr, on=["MR"], how="left")
        for col in ["営業部", "エリア", "テリトリー名"]:
            dfEventOutPut1[col] = dfEventOutPut1[col].replace("", np.nan).fillna(dfEventOutPut1[f"{col}_MR"])
        dfEventOutPut1 = dfEventOutPut1.drop(columns=["営業部_MR", "エリア_MR", "テリトリー名_MR"])

        dfEventOutPut = pd.merge(dfEvent4, dfEventQuery2, on=["Dr_name", "Dr_DCF"], how="left").reset_index()
        dfEventOutPut = pd.merge(dfEventOutPut, dfEventOrgByMr, on=["MR"], how="left")
        for col in ["営業部", "エリア", "テリトリー名"]:
            dfEventOutPut[col] = dfEventOutPut[col].replace("", np.nan).fillna(dfEventOutPut[f"{col}_MR"])
        dfEventOutPut = dfEventOutPut.drop(columns=["営業部_MR", "エリア_MR", "テリトリー名_MR"])
        dfEventOutPut = pd.concat([dfEventOutPut1, dfEventOutPut], ignore_index=True)

        dfEventMaster = pd.read_csv("createData/event_master.csv", encoding="utf-8-sig")
        dfEventMaster = _strip_nfkc(dfEventMaster)
        dfEventOutPut = pd.merge(
            dfEventOutPut, dfEventMaster, left_on=["Event_name"], right_on=["イベント(JP): Event Name"], how="left"
        ).reset_index()

        dfEventOutPut["Target"] = dfEventOutPut["Target"].fillna("NonTarget")
        dfEventOutPut = dfEventOutPut[[
            "Dr_name", "MR", "HP_name", "分類", "イベントID", "日時", "営業部", "エリア", "テリトリー名",
            "Product_name_by_TA", "Target",
        ]]
        dfEventOutPut = dfEventOutPut.rename(columns={"イベントID": "講演会名", "Product_name_by_TA": "製品"})
        dfEventOutPut["製品"] = dfEventOutPut["製品"].str.replace("(JP)", "", regex=False).str.strip()

        past_event = Path("masterData/event.json")
        if past_event.exists():
            dfEventOutPut1 = pd.read_json("masterData/event.json")
            dfEventOutPut = pd.concat([dfEventOutPut1, dfEventOutPut])

        dfEventOutPut.to_csv("result/確認用/event.csv")
        dfEventOutPut.to_json("result/event.json", orient="records", force_ascii=False)

        dfEvent = dfEventOutPut.sort_values("日時").groupby(["Dr_name"]).tail(1).reset_index()
        dfEvent = dfEvent[["Dr_name", "日時"]]
        dfdocterContact = pd.merge(dfdocterContact, dfEvent, on=["Dr_name"], how="outer")

        # CRM 表記ゆれを医師コードで紐付けて Target/NonTarget を判定する
        identity_frames = [dfCallKeyMessage, dfsentMailContact, dfEvent2, dfCallKeyMessagetUnion, dfsentMailContactUnion]
        target_names = build_target_doctor_names(
            chain(df[["Dr_DCF", "Dr_name"]].to_dict("records"), dfOld[["Dr_DCF", "Dr_name"]].to_dict("records")),
            chain.from_iterable(
                frame[[key for key in IDENTITY_FIELDS if key in frame.columns]].to_dict("records")
                for frame in identity_frames
            ),
        )
        dfdocterContact["Target"] = dfdocterContact["Dr_name"].map(
            lambda name: "Target" if normalize_name(name) in target_names else "NonTarget"
        )

        dfdocterContact = dfdocterContact[["Dr_name", "Call_Date_vod__c", "Last_Open_Date_vod__c", "common_timestamp", "日時", "Target"]]
        dfdocterContact = dfdocterContact.rename(columns={
            "Dr_name": "医師名", "Call_Date_vod__c": "メディア使用実績", "Last_Open_Date_vod__c": "One to One",
            "common_timestamp": "オウンドメディア", "日時": "講演会参加",
        })

        # ---- _BK 比較 ----「今日」は period_end があればそれを使う
        if period_end:
            try:
                _pe = dt.date.fromisoformat(period_end)
            except Exception:
                _pe = dt.date.today()
        else:
            _pe = dt.date.today()
        today = _pe.strftime("%Y/%m/%d")
        d_today = _pe.strftime("%Y%m%d")

        make_dir_path = "_BK"
        if os.path.isdir(make_dir_path) and os.listdir(make_dir_path):
            files = os.listdir(make_dir_path)
            oldFile = sorted(files, reverse=True)[0]
            if oldFile == d_today and len(files) > 1:
                oldFile = sorted(files, reverse=True)[1]
            # 唯一のバックアップが当日と同じ場合は自己比較になるため比較をスキップする
            if oldFile == d_today:
                dfdocterContact["更新状況"] = today
                dfdocterContact["更新状況_FLAG"] = "False"
            else:
                childfiles = os.listdir(f"{make_dir_path}/{oldFile}")
                oldFile = f"{make_dir_path}/{oldFile}/{childfiles[0]}"
                dfdocterBigQueryBK = pd.read_csv(oldFile, encoding="utf-8-sig")

                dfdocterBigQueryBK2 = dfdocterBigQueryBK[["医師名", "更新状況", "更新状況_FLAG"]]
                dfdocterContact = pd.merge(dfdocterContact, dfdocterBigQueryBK2, on=["医師名"], how="left").reset_index()
                dfdocterContact["更新状況_FLAG"] = "False"
                # 差分検出のため、比較対象 4 列を両側とも同じ文字列型に揃える
                _cmp_cols = ["メディア使用実績", "One to One", "オウンドメディア", "講演会参加"]
                _dfContactCmp = dfdocterContact.copy()
                _dfBKCmp = dfdocterBigQueryBK.copy()
                for _c in _cmp_cols:
                    _dfContactCmp[_c] = _dfContactCmp[_c].astype(str).replace({"NaT": "nan", "None": "nan"})
                    _dfBKCmp[_c] = _dfBKCmp[_c].astype(str).replace({"NaT": "nan", "None": "nan"})
                dfdocterBigQueryDiff = pd.merge(
                    _dfContactCmp, _dfBKCmp,
                    on=["医師名", "メディア使用実績", "One to One", "オウンドメディア", "講演会参加"],
                    how="outer", indicator=True,
                ).query('_merge == "left_only"')
                if len(dfdocterBigQueryDiff) > 0:
                    dfdocterBigQueryDiff["更新状況"] = today
                    dfdocterBigQueryDiff["更新状況_FLAG"] = "True"
                    dfdocterBigQueryDiff = dfdocterBigQueryDiff[["医師名", "更新状況", "更新状況_FLAG"]]
                    dfdocterContact = pd.merge(dfdocterContact, dfdocterBigQueryDiff, on=["医師名"], how="left").reset_index()
                    dfdocterContact["更新状況"] = dfdocterContact["更新状況_y"]
                    dfdocterContact["更新状況_FLAG"] = dfdocterContact["更新状況_FLAG_y"]
                    dfdocterContact = dfdocterContact.fillna({
                        "更新状況": dfdocterContact["更新状況_x"], "更新状況_FLAG": dfdocterContact["更新状況_FLAG_x"],
                    })
        else:
            os.makedirs(make_dir_path, exist_ok=True)
            dfdocterContact["更新状況"] = today
            dfdocterContact["更新状況_FLAG"] = "False"

        dfdocterContact = dfdocterContact[[
            "医師名", "メディア使用実績", "One to One", "オウンドメディア", "講演会参加", "Target", "更新状況", "更新状況_FLAG",
        ]]
        dfdocterContact.to_csv("result/確認用/docterData.csv")
        dfdocterContact.to_json("result/docterData.json", orient="records", force_ascii=False)

        os.makedirs(f"_BK/{d_today}", exist_ok=True)
        dfdocterContact.to_csv(f"_BK/{d_today}/docterData.csv")
    finally:
        os.chdir(cwd)


# ---- public API -----------------------------------------------------------


def convert_standard(files: Dict[str, bytes]) -> Dict[str, bytes]:
    missing = [p for p in STANDARD_REQUIRED_FILES if p not in files]
    if missing:
        raise ValueError(f"必要な CSV が不足しています: {missing}")
    with tempfile.TemporaryDirectory() as tmp:
        workdir = Path(tmp)
        _materialize_inputs(workdir, files)
        _run_standard_pipeline(workdir)
        return _collect_outputs(workdir)


def convert_doctor(
    files: Dict[str, bytes],
    period_start: str,
    period_end: Optional[str] = None,
    past_data: Optional[Dict[str, bytes]] = None,
    bk_files: Optional[Dict[str, bytes]] = None,
) -> Dict[str, bytes]:
    """医師別用変換。

    period_start: 'YYYY-MM-DD' (BigQuery / Event の対象期間開始。年初からの集計に使う)
    period_end: 'YYYY-MM-DD' (更新状況 / _BK ディレクトリ名に使用。未指定時は実行日)
    past_data: 旧 JSON (masterData/ 配下にマウント)
    bk_files: 旧 docterData.csv ( _BK/YYYYMMDD/docterData.csv 形式)
    """
    missing = [p for p in DOCTOR_REQUIRED_FILES if p not in files]
    if missing:
        raise ValueError(f"必要な CSV が不足しています: {missing}")
    with tempfile.TemporaryDirectory() as tmp:
        workdir = Path(tmp)
        _materialize_inputs(workdir, files)
        if past_data:
            _materialize_inputs(workdir, past_data)
        if bk_files:
            _materialize_inputs(workdir, bk_files)
        _run_doctor_pipeline(workdir, period_start, period_end)
        return _collect_outputs(workdir)


# ---- Veeva Vault / BigQuery 抽出クエリ (ツール画面のコピー欄用) --------------


def _soql_start_datetime(date_str: str) -> str:
    return f"{date_str}T00:00:00.000+09:00"


def _soql_end_datetime(date_str: str) -> str:
    return f"{date_str}T23:59:59.999+09:00"


def _bq_year_start(date_str: str) -> str:
    year = (date_str or str(dt.date.today().year))[:4]
    return f"{year}-01-01 00:00:00"


def _bq_end(date_str: str) -> str:
    return f"{date_str} 23:59:59"


def default_period_end() -> str:
    """抽出終了日のデフォルト値 (昨日)。当日はデータがまだ揃っていない前提。"""
    return (dt.date.today() - dt.timedelta(days=1)).isoformat()


def default_period_start(period_end: str, variant: str) -> str:
    """開始日のデフォルト値。

    医師別用: 終了日の年の 1/1。
    通常用: 終了日が 7/1 以降なら同年の 7/1、それ以前なら同年の 1/1。
    """
    year = (period_end or default_period_end())[:4]
    if variant == "doctor":
        return f"{year}-01-01"
    month = int((period_end or default_period_end())[5:7])
    return f"{year}-07-01" if month >= 7 else f"{year}-01-01"


def build_standard_queries(period_start: Optional[str] = None, period_end: Optional[str] = None) -> list:
    """通常用 (マルチチャネルレポート.txt) の抽出クエリ一覧。"""
    end = period_end or default_period_end()
    start = period_start or default_period_start(end, "standard")
    start_dt = _soql_start_datetime(start)
    end_dt = _soql_end_datetime(end)
    return [
        {
            "id": "sent_email",
            "label": "Sent_Email_vod__c 用",
            "sql": f"""select
id,
OwnerId,
Owner.Name,
Account_vod__c,
Account_vod__r.CSLB_National_ID_1__c,
Account_vod__r.Name,
CreatedDate,
Email_Sent_Date_vod__c,
Approved_Email_Template_vod__c,
Approved_Email_Template_vod__r.Name,
Email_Fragments_vod__c,
Clicked_vod__c,
Click_Count_vod__c,
Last_Click_Date_vod__c,
Opened_vod__c,
Open_Count_vod__c,
Last_Open_Date_vod__c,
Product_vod__c,
Product_vod__r.Name
from Sent_Email_vod__c
Where
IsDeleted = false
    AND Account_vod__r.Country_Code_vod__c = 'JP'
    AND Email_Sent_Date_vod__c  >= {start_dt}
    AND Email_Sent_Date_vod__c <= {end_dt}
    AND Account_vod__r.IsPersonAccount = true""",
        },
        {
            "id": "sent_fragment",
            "label": "Sent_Fragment_vod__c 用",
            "sql": f"""select
Sent_Email_vod__r.Id,
Sent_Email_vod__r.OwnerId,
Sent_Email_vod__r.Account_vod__c,
Sent_Email_vod__r.Account_vod__r.CSLB_National_ID_1__c,
Sent_Email_vod__r.Account_vod__r.Name,
Sent_Email_vod__r.CreatedDate,
Sent_Email_vod__r.Email_Sent_Date_vod__c,
Sent_Email_vod__r.Approved_Email_Template_vod__c,
Sent_Email_vod__r.Approved_Email_Template_vod__r.Name,
Sent_Email_vod__r.Clicked_vod__c,
Sent_Email_vod__r.Click_Count_vod__c,
Sent_Email_vod__r.Last_Click_Date_vod__c,
Sent_Email_vod__r.Opened_vod__c,
Sent_Email_vod__r.Open_Count_vod__c,
Sent_Email_vod__r.Last_Open_Date_vod__c,
Sent_Fragment_vod__c,
Sent_Fragment_vod__r.Name,
Sent_Fragment_vod__r.Product_vod__r.Name
from Sent_Fragment_vod__c
Where
IsDeleted = false
AND Account_vod__r.Country_Code_vod__c = 'JP'
AND Sent_Email_vod__r.Email_Sent_Date_vod__c  >= {start_dt}
AND Sent_Email_vod__r.Email_Sent_Date_vod__c <= {end_dt}
AND Account_vod__r.IsPersonAccount = true""",
        },
        {
            "id": "call2_key_message",
            "label": "Call2_Key_Message_vod__c 用",
            "sql": f"""SELECT
    Id,
    CreatedDate,
    Call_Date_vod__c,
    Account_vod__c,
    Account_vod__r.CSLB_National_ID_1__c,
    Account_vod__r.Name,
    Call2_vod__c,
    Call2_vod__r.OwnerId,
    Call2_vod__r.Owner.Name,
    Call2_vod__r.CSLB_Explanatory_Meeting__c,
    Product_vod__c,
    Product_vod__r.Parent_Product_vod__r.Name,
    Product_vod__r.Name,
    Key_Message_vod__c,
    Key_Message_vod__r.Name,
    Clm_Presentation_vod__c,
    Clm_Presentation_Name_vod__c,
    Call2_vod__r.CSLB_Channel_Type__c,
    Is_Parent_Call_vod__c
FROM
    Call2_Key_Message_vod__c
WHERE
    IsDeleted = false
    AND Account_vod__r.Country_Code_vod__c = 'JP'
    AND Call_Date_vod__c >= {start}
    AND Call_Date_vod__c <={end}
    AND Account_vod__r.IsPersonAccount = true""",
        },
        {
            "id": "call2",
            "label": "Call2_vod__c 用",
            "sql": f"""SELECT
id,
Is_Parent_Call_vod__c,
Parent_Call_vod__c,
OwnerId,
Account_vod__c,
Account_vod__r.CSLB_National_ID_1__c,
Account_vod__r.Name,
Attendee_Type_vod__c,
Call_Type_vod__c,
Call_Channel_vod__c,
CSLB_Channel_Type__c,
Detailed_Products_vod__c,
Call_Date_vod__c,
Call_Datetime_vod__c,
LastActivityDate,
Duration_vod__c
FROM Call2_vod__c
WHERE
IsDeleted = false
AND Account_vod__r.Country_Code_vod__c = 'JP'
AND Call_Date_vod__c >= {start}
AND Call_Date_vod__c <= {end}""",
        },
        {
            "id": "multichannel_consent",
            "label": "Multichannel_Consent_vod__c 用",
            "sql": f"""SELECT
Id,
Capture_Datetime_vod__c,
Account_vod__r.CSLB_National_ID_1__c,
Account_vod__r.Name,
CreatedById,
Product_vod__r.Name,
Opt_Type_vod__c,
Opt_Expiration_Date_vod__c
FROM Multichannel_Consent_vod__c
WHERE Capture_Datetime_vod__c <= {end_dt}
AND Account_vod__r.Country_Code_vod__c = 'JP'""",
        },
        {
            "id": "account",
            "label": "Account 用",
            "sql": """SELECT
CSLB_National_ID_1__c,
PersonEmail
FROM Account
WHERE
Country_Code_vod__c = 'JP'""",
        },
    ]


def build_doctor_queries(period_start: Optional[str] = None, period_end: Optional[str] = None) -> list:
    """医師別用 (マルチチャネルレポート医師別.txt) の抽出クエリ一覧。"""
    end = period_end or default_period_end()
    start = period_start or default_period_start(end, "doctor")
    start_dt = _soql_start_datetime(start)
    end_dt = _soql_end_datetime(end)
    return [
        {
            "id": "sent_email",
            "label": "Sent_Email_vod__c 用",
            "sql": f"""select
id,
OwnerId,
Owner.Name,
Account_vod__c,
Account_vod__r.CSLB_National_ID_1__c,
Account_vod__r.Name,
CreatedDate,
Email_Sent_Date_vod__c,
Approved_Email_Template_vod__c,
Approved_Email_Template_vod__r.Name,
Email_Fragments_vod__c,
Clicked_vod__c,
Click_Count_vod__c,
Last_Click_Date_vod__c,
Opened_vod__c,
Open_Count_vod__c,
Last_Open_Date_vod__c,
Product_vod__c,
Product_vod__r.Name
from Sent_Email_vod__c
Where
IsDeleted = false
    AND Account_vod__r.Country_Code_vod__c = 'JP'
    AND Email_Sent_Date_vod__c  >= {start_dt}
    AND Email_Sent_Date_vod__c <= {end_dt}
    AND Last_Open_Date_vod__c <= {end_dt}
    AND Account_vod__r.IsPersonAccount = true""",
        },
        {
            "id": "sent_fragment",
            "label": "Sent_Fragment_vod__c 用",
            "sql": f"""select
Sent_Email_vod__r.Id,
Sent_Email_vod__r.OwnerId,
Sent_Email_vod__r.Account_vod__c,
Sent_Email_vod__r.Account_vod__r.CSLB_National_ID_1__c,
Sent_Email_vod__r.Account_vod__r.Name,
Sent_Email_vod__r.CreatedDate,
Sent_Email_vod__r.Email_Sent_Date_vod__c,
Sent_Email_vod__r.Approved_Email_Template_vod__c,
Sent_Email_vod__r.Approved_Email_Template_vod__r.Name,
Sent_Email_vod__r.Clicked_vod__c,
Sent_Email_vod__r.Click_Count_vod__c,
Sent_Email_vod__r.Last_Click_Date_vod__c,
Sent_Email_vod__r.Opened_vod__c,
Sent_Email_vod__r.Open_Count_vod__c,
Sent_Email_vod__r.Last_Open_Date_vod__c,
Sent_Fragment_vod__c,
Sent_Fragment_vod__r.Name,
Sent_Fragment_vod__r.Product_vod__r.Name
from Sent_Fragment_vod__c
Where
IsDeleted = false
AND Account_vod__r.Country_Code_vod__c = 'JP'
AND Sent_Email_vod__r.Email_Sent_Date_vod__c  >= {start_dt}
AND Sent_Email_vod__r.Email_Sent_Date_vod__c <= {end_dt}
AND Sent_Email_vod__r.Last_Open_Date_vod__c <= {end_dt}
AND Account_vod__r.IsPersonAccount = true""",
        },
        {
            "id": "call2_key_message",
            "label": "Call2_Key_Message_vod__c 用",
            "sql": f"""SELECT
    Id,
    CreatedDate,
    Call_Date_vod__c,
    Account_vod__c,
    Account_vod__r.CSLB_National_ID_1__c,
    Account_vod__r.Name,
    Call2_vod__c,
    Call2_vod__r.OwnerId,
    Call2_vod__r.Owner.Name,
    Call2_vod__r.CSLB_Explanatory_Meeting__c,
    Product_vod__c,
    Product_vod__r.Parent_Product_vod__r.Name,
    Product_vod__r.Name,
    Key_Message_vod__c,
    Key_Message_vod__r.Name,
    Clm_Presentation_vod__c,
    Clm_Presentation_Name_vod__c,
    Call2_vod__r.CSLB_Channel_Type__c,
    Is_Parent_Call_vod__c
FROM
    Call2_Key_Message_vod__c
WHERE
    IsDeleted = false
    AND Account_vod__r.Country_Code_vod__c = 'JP'
    AND Call_Date_vod__c >= {start}
    AND Call_Date_vod__c <={end}
    AND Account_vod__r.IsPersonAccount = true""",
        },
        {
            "id": "bigquery",
            "label": "BigQuery 用",
            # 新テーブル (GA) から抽出し、列名は旧テーブル (AWS) にそろえる。
            # 変換処理 (_run_doctor_pipeline) とレポート側は旧列名を前提にしているため。
            "sql": f"""SELECT
  CONCAT(TRIM(user_last_name), ' ', TRIM(user_first_name)) AS m_mdb_501_doctor_name,
  event_date_time                                          AS common_timestamp,
  facility_name                                            AS t_members_affiliation_name,
  REGEXP_EXTRACT(page_location, r'[?&]utm_source=([^&#]+)') AS matomo_log_visit_referer_name,
  page_title                                               AS matomo_log_link_visit_action_idaction_name
FROM `csl-pro-430523.dm.dm_cslpro_google_analytics_events_with_userinformation`
WHERE event_date_time >= '{_bq_year_start(start)}'
  AND event_date_time <= '{_bq_end(end)}'
  AND event_name = 'page_view'
  AND IFNULL(uid, '') != ''
  AND IFNULL(user_last_name, '') != ''
  AND testuser = 'false'
  AND user_jobtype != 'その他'
  AND (facility_name NOT LIKE '%CSL%' OR facility_name IS NULL);""",
        },
    ]

