from io import BytesIO
import logging
import os
from pathlib import Path
import re

from flask import Flask, render_template, request, send_file, flash, redirect, url_for
import pandas as pd
from pandas import Timestamp
from pandas.errors import EmptyDataError, ParserError


app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "change-me-for-production")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

ALLOWED_UPLOAD_TYPES = (".xlsx", ".xls", ".csv")
DATETIME_OUTPUT_FORMAT = "%d-%m-%Y %H.%M"


def _is_supported_upload(filename: str) -> bool:
    return filename.lower().endswith(ALLOWED_UPLOAD_TYPES)


def _read_uploaded_table(uploaded_file) -> pd.DataFrame:
    filename = (uploaded_file.filename or "").lower()
    if filename.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    if filename.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file)
    raise ValueError("Only .xlsx, .xls, and .csv files are supported.")


def _normalize_serial(value) -> str:
    if pd.isna(value):
        return ""

    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]

    digits_only = re.sub(r"\D", "", text)
    if digits_only:
        return digits_only.lstrip("0") or "0"
    return text.replace(" ", "").upper()


def _normalize_owner(value) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip().upper()


def _validate_columns(df: pd.DataFrame, required_columns: list[str], label: str) -> None:
    missing = [col for col in required_columns if col not in df.columns]
    if missing:
        raise ValueError(
            f"{label} is missing required column(s): {', '.join(missing)}"
        )


def _serial_display(value) -> str:
    serial_key = _normalize_serial(value)
    if serial_key == "":
        return ""
    if serial_key.isdigit():
        return serial_key.zfill(11)
    return serial_key


def _generate_lot_no(now_ts: Timestamp) -> str:
    return f"Lot-{now_ts:%d%m%y}"


def _normalize_state_value(value: str) -> str:
    if value is None:
        return ""
    text = str(value).strip().upper()
    text = re.sub(r"\s+", "_", text)
    return text


def _normalize_location_code(value: str) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip().upper())


def _format_current_datetime(now_ts: Timestamp) -> str:
    return now_ts.strftime(DATETIME_OUTPUT_FORMAT)


LOCATION_CODE_RULE_ROWS = [
    ("GGNFC3", "OKBIN", "GGNFC3", "PUTPICK"),
    ("GUR_SAN_WH_NL_01NL", "OKBIN", "OK-ZONE", "PUTPICK"),
    ("BAN_VEN_WH_NL_01NL", "OKBIN", "OKZONE", "PUTPICK"),
    ("BLRFC10", "OKBIN", "OKZONE", "PUTPICK"),
    ("BOMFC25", "OKBIN", "OKZONE", "PUTPICK"),
    ("HYDFC8", "OKBIN", "HYDFC8", "PUTPICK"),
    ("ULUB_BTS", "OKBIN", "ULUB_BTS", "PUTPICK"),
    ("HYDERABAD_MEDCHAL_01", "OKBIN", "OKZONE", "PUTPICK"),
    ("WALNUT_MOHALI", "OK", "OKZONE", "PUTPICK"),
    ("BHI_VAS_WH_NL_01NL", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL01", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL02", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL03", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL04", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL05", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL06", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL07", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL08", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL09", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL10", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL11", "OKBIN", "ZONEOK", "PUTPICK"),
    ("XFDEL12", "OKBIN", "ZONEOK", "PUTPICK"),
    ("BP _DEL_ OFFICE", "OKBIN", "OKZONE", "PUTPICK"),
    ("XFKANPUR", "OKBIN", "ZONEOK", "PUTPICK"),
    ("MSC01", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXCUTTACK", "OKBIN", "ZONEOK", "PUTPICK"),
    ("SFXKOTA", "OKBIN", "ZONEOK", "PUTPICK"),
    ("BP_OFFICE_AHMEDABAD", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_BENGALURU", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_BHOPAL", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_CHANDIGARH", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_CHENNAI", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_COIMBATORE", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_HUBBALLI", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_HYDERABAD", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_JAIPUR", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_KARIMNAGAR", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_KOLKATA", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_LUCKNOW", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_MUMBAI", "OKBIN", "OK ZONE", "PUTPICK"),
    ("BP_OFFICE_MYSORE", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_NAGPUR", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_NOIDA", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_ODISHA", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_PATNA", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_PUNE", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_VARANASI", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_VIJAYAWADA", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_VIZAG", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_OFFICE_WARANGAL", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXKANPUR", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXNIZAMABAD", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXNALGONDA", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXMORADABAD", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXALIGARH", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXALLAHABAD", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXAZAMGARH", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXCOLONEJGANJ", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXSAMBHAL", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXGHAZIABAD", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXSAHARANPUR", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXGULBARGA", "OKBIN", "OKZONE", "PUTPICK"),
    ("BP_HO_GGN", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXAMALAPURAM", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXFARIDABAD", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXGURGAON", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXPANIPAT", "OKBIN", "OKZONE", "PUTPICK"),
    ("SFXVADODARA", "OKBIN", "OKZONE", "PUTPICK"),
    ("MOSAMBEE_WH", "OKBIN", "OKZONE", "PUTPICK"),
    ("AKA_WH", "OKBIN", "OKZONE", "PUTPICK"),
    ("INGENICO_WH", "OKBIN", "OKZONE", "PUTPICK"),
]

LOCATION_CODE_RULES = {
    _normalize_location_code(loc): {
        "Code": code,
        "ZoneCode": zone,
        "BinTypeCode": bin_type,
    }
    for loc, code, zone, bin_type in LOCATION_CODE_RULE_ROWS
}


def _get_location_rule(location_code: str) -> dict[str, str]:
    key = _normalize_location_code(location_code)
    return LOCATION_CODE_RULES.get(
        key,
        {
            "Code": "OKBIN",
            "ZoneCode": "OKZONE",
            "BinTypeCode": "PUTPICK",
        },
    )


# Fixed state machine mapping: when NewState equals raw status, use this action.
STATE_MACHINE_ACTION_BY_NEW_STATE = {
    "AVAILABLE": "PutawayOk",
    "DAMAGED": "PutawayReject",
    "ASSIGNED": "PickRegister",
    "IN_TRANSIT": "StateChangeAPI",
    "DEPLOYED": "StateChangeAPI",
    "RTO_IN_TRANSIT": "StateChangeAPI",
    "LOST": "StateChangeAPI",
    "PICKUP_FAILED": "StateChangeAPI",
    "RTO_DELIVERED": "StateChangeAPI",
    "RVP_IN_TRANSIT": "StateChangeAPI",
    "RETURNED": "StateChangeAPI",
    "RETURNED_AT_WH": "StateChangeAPI",
    "SCRAPPED": "StateChangeAPI",
    "RETURNED_IN_TRANSIT": "PickRegister",
}


def _derive_action_from_state_machine(status_value: str, fallback_action: str) -> str:
    state_key = _normalize_state_value(status_value)
    if state_key in STATE_MACHINE_ACTION_BY_NEW_STATE:
        return STATE_MACHINE_ACTION_BY_NEW_STATE[state_key]

    if fallback_action and str(fallback_action).strip() != "":
        return str(fallback_action).strip()
    return "StateChangeAPI"


def _build_delete_devices_sheet(raw_df: pd.DataFrame, status_df: pd.DataFrame) -> pd.DataFrame:
    raw_lookup = raw_df.copy()
    raw_lookup["serial_key"] = raw_lookup["Serial ID"].map(_normalize_serial)
    raw_lookup["serial_display"] = raw_lookup["Serial ID"].map(_serial_display)
    raw_lookup["sku_raw"] = raw_lookup["SKU Code"].fillna("").astype(str).str.strip()
    raw_lookup["raw_status_key"] = raw_lookup["Status"].map(_normalize_state_value)
    raw_lookup["owner_raw"] = raw_lookup["Current Owner"].fillna("").astype(str).str.strip()
    raw_lookup["product_raw"] = raw_lookup["Product"].fillna("").astype(str).str.strip()
    raw_lookup["date_raw"] = raw_lookup["Date"] if "Date" in raw_lookup.columns else pd.NA
    raw_lookup["type_raw"] = raw_lookup["Type"].fillna("").astype(str).str.strip()
    raw_lookup["refurb_raw"] = raw_lookup["Refurb"].fillna("").astype(str).str.strip()
    raw_lookup["warehouse_raw"] = (
        raw_lookup["Warehouse (from shipped)"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    raw_lookup["owner_key"] = raw_lookup["Current Owner"].map(_normalize_owner)
    raw_lookup = raw_lookup[
        [
            "serial_key",
            "serial_display",
            "sku_raw",
            "raw_status_key",
            "owner_key",
            "owner_raw",
            "product_raw",
            "date_raw",
            "type_raw",
            "refurb_raw",
            "warehouse_raw",
        ]
    ]
    raw_lookup = raw_lookup[raw_lookup["serial_key"] != ""].drop_duplicates(
        subset=["serial_key", "sku_raw"]
    )

    status_work = status_df.copy()
    status_work["serial_key"] = status_work["SerialID"].map(_normalize_serial)
    status_work["status_value"] = status_work["Status"].fillna("").astype(str).str.strip()
    status_work["status_upper"] = status_work["status_value"].str.upper()
    status_work["status_key"] = status_work["status_value"].map(_normalize_state_value)
    status_work["location_key"] = status_work["LocationCode"].map(_normalize_owner)
    if "ActionOn" in status_work.columns:
        status_work["action_on_value"] = pd.to_datetime(status_work["ActionOn"], errors="coerce")
    else:
        status_work["action_on_value"] = pd.NaT
    status_work = status_work.sort_values(by="action_on_value", ascending=False, na_position="last")
    status_work = status_work.drop_duplicates(subset=["serial_key"], keep="first")

    merged = raw_lookup.merge(
        status_work[["serial_key", "status_value", "status_upper", "status_key", "location_key"]],
        on="serial_key",
        how="left",
    )

    # Exclude devices only when current system status is NULL/blank.
    # All other statuses must be included in DELETE DEVICES.
    filtered = merged[
        ~merged["status_upper"].fillna("").isin(["", "NULL", "NAN"])
    ]

    # If current status+location already matches raw status+current owner, skip deletion.
    filtered = filtered[
        ~(
            (filtered["status_key"] == filtered["raw_status_key"])
            & (filtered["location_key"] == filtered["owner_key"])
        )
    ]

    final_df = filtered[
        [
            "sku_raw",
            "serial_display",
            "owner_raw",
            "product_raw",
            "date_raw",
            "type_raw",
            "refurb_raw",
            "warehouse_raw",
        ]
    ].rename(
        columns={
            "sku_raw": "SKU Code",
            "serial_display": "Serial ID",
            "owner_raw": "Current Owner",
            "product_raw": "Product",
            "date_raw": "Date",
            "type_raw": "Type",
            "refurb_raw": "Refurb",
            "warehouse_raw": "Warehouse (from shipped)",
        }
    )
    final_df = final_df[(final_df["SKU Code"] != "") & (final_df["Serial ID"] != "")]
    final_df = final_df.drop_duplicates(subset=["SKU Code", "Serial ID"], ignore_index=True)
    return final_df


def _build_multi_sheet_base(raw_df: pd.DataFrame, status_df: pd.DataFrame) -> pd.DataFrame:
    raw_base = raw_df.copy()
    raw_base["serial_key"] = raw_base["Serial ID"].map(_normalize_serial)
    raw_base["serial_display"] = raw_base["Serial ID"].map(_serial_display)
    raw_base["owner_key"] = raw_base["Current Owner"].map(_normalize_owner)
    raw_base["owner_raw"] = raw_base["Current Owner"].fillna("").astype(str).str.strip()
    raw_base["sku_raw"] = raw_base["SKU Code"].fillna("").astype(str).str.strip()
    raw_base["raw_status_value"] = raw_base["Status"].fillna("").astype(str).str.strip()
    raw_base["raw_status_key"] = raw_base["raw_status_value"].map(_normalize_state_value)
    raw_base["type_value"] = raw_base["Type"].fillna("Purchased").astype(str).str.strip()
    raw_base["refurb_value"] = raw_base["Refurb"].fillna("No").astype(str).str.strip()
    raw_base["product_value"] = raw_base["Product"].fillna("SMARTSPEAKER").astype(str).str.strip()
    raw_base["warehouse_value"] = (
        raw_base["Warehouse (from shipped)"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    status_lookup = status_df.copy()
    status_lookup["serial_key"] = status_lookup["SerialID"].map(_normalize_serial)
    status_lookup["status_value"] = status_lookup["Status"].fillna("").astype(str).str.strip()
    status_lookup["status_upper"] = status_lookup["status_value"].str.upper()
    status_lookup["status_key"] = status_lookup["status_value"].map(_normalize_state_value)
    status_lookup["action_value"] = status_lookup["Action"].fillna("").astype(str).str.strip()
    status_lookup["action_upper"] = status_lookup["action_value"].str.upper()
    status_lookup["item_no_value"] = status_lookup["ItemNo"].fillna("").astype(str).str.strip()
    status_lookup["responsible_value"] = (
        status_lookup["ResponsiblePerson"].fillna("").astype(str).str.strip()
    )
    status_lookup["location_value"] = (
        status_lookup["LocationCode"].fillna("").astype(str).str.strip()
    )
    status_lookup["location_key"] = status_lookup["location_value"].map(_normalize_owner)

    if "ActionOn" in status_lookup.columns:
        status_lookup["action_on_value"] = pd.to_datetime(
            status_lookup["ActionOn"], errors="coerce"
        )
    else:
        status_lookup["action_on_value"] = pd.NaT

    status_lookup = status_lookup.sort_values(
        by="action_on_value", ascending=False, na_position="last"
    )
    status_lookup = status_lookup.drop_duplicates(subset=["serial_key"], keep="first")
    status_lookup = status_lookup[
        [
            "serial_key",
            "status_value",
            "status_upper",
            "status_key",
            "action_value",
            "action_upper",
            "item_no_value",
            "responsible_value",
            "location_value",
            "location_key",
            "action_on_value",
        ]
    ]

    merged = raw_base.merge(status_lookup, on="serial_key", how="left")

    # Exclude devices from whole process when system status+location
    # already equals raw status+current owner.
    merged = merged[
        ~(
            (merged["status_key"] == merged["raw_status_key"])
            & (merged["location_key"] == merged["owner_key"])
        )
    ]

    filtered = merged[
        ~(
            merged["status_upper"].eq("SCRAPPED")
            | (
                merged["status_upper"].eq("AVAILABLE")
                & merged["owner_key"].eq("MSC01")
            )
        )
    ].copy()

    filtered["item_no_out"] = filtered["sku_raw"]
    filtered.loc[filtered["item_no_out"] == "", "item_no_out"] = filtered["item_no_value"]

    # Status for device sheets must come from the client raw file.
    filtered["status_out"] = filtered["raw_status_value"].fillna("").astype(str).str.strip()

    # Generic action (used by device box status) prefers current-system action.
    filtered["action_out"] = filtered["action_value"]
    filtered.loc[filtered["action_out"].fillna("") == "", "action_out"] = "StateChangeAPI"

    # Device status + device tracking action comes from the fixed state-machine mapping.
    filtered["action_sm_out"] = filtered.apply(
        lambda row: _derive_action_from_state_machine(row["status_out"], row["action_value"]),
        axis=1,
    )

    filtered["responsible_out"] = filtered["owner_raw"]
    filtered.loc[filtered["responsible_out"] == "", "responsible_out"] = filtered[
        "responsible_value"
    ]

    filtered["location_out"] = filtered["warehouse_value"]
    filtered.loc[filtered["location_out"] == "", "location_out"] = filtered[
        "location_value"
    ]

    return filtered


def _build_asn_multi_uom_sheet(base_df: pd.DataFrame, now_ts: Timestamp) -> pd.DataFrame:
    asn_base_df = base_df[
        base_df["status_out"].map(_normalize_state_value) != "DEPLOYED"
    ].copy()

    posting_date = now_ts.normalize()
    document_no = f"Opening-{posting_date:%d-%m-%Y}"
    lot_no = _generate_lot_no(now_ts)
    current_datetime_text = _format_current_datetime(now_ts)

    rows = {
        "ID": [pd.NA] * len(asn_base_df),
        "DocumentNo": [document_no] * len(asn_base_df),
        "InvoiceNo": [pd.NA] * len(asn_base_df),
        "ItemNo": asn_base_df["item_no_out"],
        "GrossWeight": [0] * len(asn_base_df),
        "NetWeight": [0] * len(asn_base_df),
        "BoxIDSerial": asn_base_df["serial_display"],
        "LotNo": [lot_no] * len(asn_base_df),
        "ItemSerialNo": asn_base_df["serial_display"],
        "GRNNo": [document_no] * len(asn_base_df),
        "GRNDate": [posting_date] * len(asn_base_df),
        "LastPrintNo": [0] * len(asn_base_df),
        "IMEI1": [pd.NA] * len(asn_base_df),
        "IMEI2": [pd.NA] * len(asn_base_df),
        "IMEI3": [pd.NA] * len(asn_base_df),
        "IMEI4": [pd.NA] * len(asn_base_df),
        "CreatedBy": [1] * len(asn_base_df),
        "CreatedOn": [current_datetime_text] * len(asn_base_df),
        "ModifiedBy": [1] * len(asn_base_df),
        "ModifiedOn": [now_ts] * len(asn_base_df),
        "IsDeleted": [False] * len(asn_base_df),
        "BOXUOM": ["PCS"] * len(asn_base_df),
        "DocumentType": ["ASN"] * len(asn_base_df),
        "InventoryType": [pd.NA] * len(asn_base_df),
        "InwardingDate": [posting_date] * len(asn_base_df),
        "ManufacturingDate": [posting_date] * len(asn_base_df),
        "LocationCode": asn_base_df["location_out"],
        "BackendAdmin": [pd.NA] * len(asn_base_df),
        "BackendUpdateTime": [pd.NA] * len(asn_base_df),
        "BackendRef": [pd.NA] * len(asn_base_df),
        "SerialQty": [1] * len(asn_base_df),
        "ItemType": asn_base_df["type_value"],
    }
    return pd.DataFrame(rows)


def _build_device_tracking_sheet(base_df: pd.DataFrame, now_ts: Timestamp) -> pd.DataFrame:
    current_datetime_text = _format_current_datetime(now_ts)

    rows = {
        "ID": [pd.NA] * len(base_df),
        "BoxID": base_df["serial_display"],
        "ItemNo": base_df["item_no_out"],
        "DeviceSerial": base_df["serial_display"],
        "ItemCategoryCode": base_df["product_value"],
        "Status": base_df["status_out"],
        "Action": base_df["action_sm_out"],
        "ActionOn": [current_datetime_text] * len(base_df),
        "FromResponsible": base_df["location_out"],
        "ResponsiblePerson": base_df["responsible_out"],
        "ResponsiblePersonName": base_df["responsible_out"],
        "CreatedByName": ["Admin"] * len(base_df),
        "ModifyByName": [pd.NA] * len(base_df),
        "CreatedBy": [1] * len(base_df),
        "CreatedOn": [current_datetime_text] * len(base_df),
        "ModifyBy": [1] * len(base_df),
        "ModifyOn": [pd.NA] * len(base_df),
        "IsDeleted": [pd.NA] * len(base_df),
        "APIStatus": [pd.NA] * len(base_df),
        "APIResponseCode": [pd.NA] * len(base_df),
        "APIMessage": [pd.NA] * len(base_df),
        "IsProcessed": [pd.NA] * len(base_df),
        "TryAttempt": [pd.NA] * len(base_df),
        "ServiceUpdateTime": [pd.NA] * len(base_df),
        "BackendAdmin": [pd.NA] * len(base_df),
        "BackendUpdateTime": [pd.NA] * len(base_df),
        "BackendRef": [pd.NA] * len(base_df),
        "LocationCode": base_df["location_out"],
        "SourceNo": [pd.NA] * len(base_df),
        "ItemType": base_df["type_value"],
    }
    return pd.DataFrame(rows)


def _build_device_box_status_sheet(base_df: pd.DataFrame, now_ts: Timestamp) -> pd.DataFrame:
    current_datetime_text = _format_current_datetime(now_ts)

    rows = {
        "ID": [pd.NA] * len(base_df),
        "BoxID": base_df["serial_display"],
        "ItemNo": base_df["item_no_out"],
        "Status": base_df["status_out"],
        "Action": base_df["action_out"],
        "ActionOn": [current_datetime_text] * len(base_df),
        "ResponsiblePerson": base_df["responsible_out"],
        "ResponsiblePersonName": base_df["responsible_out"],
        "ItemCategoryCode": base_df["product_value"],
        "BrandCode": base_df["product_value"],
        "CreatedByName": ["Admin"] * len(base_df),
        "ModifyByName": [pd.NA] * len(base_df),
        "CreatedBy": [1] * len(base_df),
        "CreatedOn": [current_datetime_text] * len(base_df),
        "ModifyBy": [1] * len(base_df),
        "ModifyOn": [pd.NA] * len(base_df),
        "IsDeleted": [pd.NA] * len(base_df),
        "BackendAdmin": [pd.NA] * len(base_df),
        "BackendUpdateTime": [pd.NA] * len(base_df),
        "BackendRef": [pd.NA] * len(base_df),
        "Refurbishment": base_df["refurb_value"],
        "LocationCode": base_df["location_out"],
        "SourceNo": [pd.NA] * len(base_df),
    }
    return pd.DataFrame(rows)


def _build_device_status_sheet(base_df: pd.DataFrame, now_ts: Timestamp) -> pd.DataFrame:
    current_datetime_text = _format_current_datetime(now_ts)

    rows = {
        "ID": [pd.NA] * len(base_df),
        "BoxID": base_df["serial_display"],
        "ItemNo": base_df["item_no_out"],
        "DeviceSerial": base_df["serial_display"],
        "Status": base_df["status_out"],
        "Action": base_df["action_sm_out"],
        "ActionOn": [current_datetime_text] * len(base_df),
        "ResponsiblePerson": base_df["responsible_out"],
        "ResponsiblePersonName": base_df["responsible_out"],
        "ItemCategoryCode": base_df["product_value"],
        "BrandCode": base_df["product_value"],
        "CreatedByName": ["Admin"] * len(base_df),
        "ModifyByName": [pd.NA] * len(base_df),
        "CreatedBy": [1] * len(base_df),
        "CreatedOn": [current_datetime_text] * len(base_df),
        "ModifyBy": [1] * len(base_df),
        "ModifyOn": [pd.NA] * len(base_df),
        "IsDeleted": [pd.NA] * len(base_df),
        "IsBlock": [pd.NA] * len(base_df),
        "BackendAdmin": [pd.NA] * len(base_df),
        "BackendUpdateTime": [pd.NA] * len(base_df),
        "BackendRef": [pd.NA] * len(base_df),
        "DeliveryDate": [pd.NA] * len(base_df),
        "DeliveryDays": [0] * len(base_df),
        "Refurbishment": base_df["refurb_value"],
        "AgeDate": [pd.NA] * len(base_df),
        "ReturnDate": [pd.NA] * len(base_df),
        "FromResponsiblePerson": [pd.NA] * len(base_df),
        "AssigneeName": [pd.NA] * len(base_df),
        "RCCode": [pd.NA] * len(base_df),
        "RefurbishmentDate": [pd.NA] * len(base_df),
        "ASNInvoiceNo": [pd.NA] * len(base_df),
        "GRNInvoiceNo": [pd.NA] * len(base_df),
        "ASNInvoiceDate": [pd.NA] * len(base_df),
        "GRNInvoiceDate": [pd.NA] * len(base_df),
        "RVPAgentNumber": [pd.NA] * len(base_df),
        "RVPAgentName": [pd.NA] * len(base_df),
        "LocationCode": base_df["location_out"],
        "SourceNo": [pd.NA] * len(base_df),
        "ItemType": base_df["type_value"],
    }
    return pd.DataFrame(rows)


def _build_wh_entry_sheet(base_df: pd.DataFrame, now_ts: Timestamp) -> pd.DataFrame:
    wh_base_df = base_df[
        base_df["status_out"].map(_normalize_state_value) != "DEPLOYED"
    ].copy()

    posting_date = now_ts
    document_no = f"Opening-{posting_date:%d-%m-%Y}"
    lot_no = _generate_lot_no(now_ts)
    current_datetime_text = _format_current_datetime(now_ts)
    location_rules = wh_base_df["location_out"].map(_get_location_rule)
    bin_codes = location_rules.map(lambda rule: rule["Code"])
    zone_codes = location_rules.map(lambda rule: rule["ZoneCode"])
    bin_type_codes = location_rules.map(lambda rule: rule["BinTypeCode"])

    rows = {
        "EntryNo": [pd.NA] * len(wh_base_df),
        "ItemNo": wh_base_df["item_no_out"],
        "EntryType": ["Purchase"] * len(wh_base_df),
        "PostingDate": [posting_date] * len(wh_base_df),
        "TimeStamp": [pd.NA] * len(wh_base_df),
        "LocationCode": wh_base_df["location_out"],
        "ZoneCode": zone_codes,
        "BinCode": bin_codes,
        "QTY": [1] * len(wh_base_df),
        "DocumentNo": [document_no] * len(wh_base_df),
        "DocumentLineNo": [1] * len(wh_base_df),
        "UnitofMeasureCode": ["PCS"] * len(wh_base_df),
        "SerialNo": wh_base_df["serial_display"],
        "LotNo": [lot_no] * len(wh_base_df),
        "ReasonCode": [pd.NA] * len(wh_base_df),
        "User": [1.0] * len(wh_base_df),
        "CreatedOn": [current_datetime_text] * len(wh_base_df),
        "CreatedBy": [pd.NA] * len(wh_base_df),
        "Isdeleted": [0] * len(wh_base_df),
        "BinTypeCode": bin_type_codes,
        "VendorBoxID": [pd.NA] * len(wh_base_df),
        "StoreID": [pd.NA] * len(wh_base_df),
        "VendorLotNo": [pd.NA] * len(wh_base_df),
        "TransactionUOM": ["PCS"] * len(wh_base_df),
        "TransactionQty": [1] * len(wh_base_df),
        "VendorCode": [pd.NA] * len(wh_base_df),
        "IMEI": [pd.NA] * len(wh_base_df),
        "LotExpiry": [Timestamp("1900-01-02")] * len(wh_base_df),
        "MRP": [0] * len(wh_base_df),
        "VendorBatchNo": [pd.NA] * len(wh_base_df),
        "MFGDate": [Timestamp("1900-01-02")] * len(wh_base_df),
        "ContainerNo": [pd.NA] * len(wh_base_df),
        "PONo": [pd.NA] * len(wh_base_df),
        "CountryOfOrigin": [pd.NA] * len(wh_base_df),
        "Category": [pd.NA] * len(wh_base_df),
        "BillOfLading": [pd.NA] * len(wh_base_df),
        "BillOfEntry": [pd.NA] * len(wh_base_df),
        "BackendAdmin": [pd.NA] * len(wh_base_df),
        "BackendUpdateTime": [pd.NA] * len(wh_base_df),
        "BackendRef": [pd.NA] * len(wh_base_df),
    }
    return pd.DataFrame(rows)


def generate_backfilling_file(raw_stream, status_stream) -> BytesIO:
    try:
        raw_df = _read_uploaded_table(raw_stream)
        status_df = _read_uploaded_table(status_stream)
    except (ValueError, EmptyDataError, ParserError) as exc:
        raise ValueError(f"Could not read uploaded file: {exc}") from exc

    _validate_columns(
        raw_df,
        required_columns=["SKU Code", "Serial ID", "Current Owner"],
        label="bACKFILLING RAW FILE",
    )
    _validate_columns(
        status_df,
        required_columns=["SerialID", "ItemNo", "Status"],
        label="Backfilling - CurrentDevice status",
    )
    now_ts = Timestamp.now().floor("s")
    delete_devices_df = _build_delete_devices_sheet(raw_df, status_df)
    base_df = _build_multi_sheet_base(raw_df, status_df)

    asn_multi_uom_df = _build_asn_multi_uom_sheet(base_df, now_ts)
    device_tracking_df = _build_device_tracking_sheet(base_df, now_ts)
    device_box_status_df = _build_device_box_status_sheet(base_df, now_ts)
    device_status_df = _build_device_status_sheet(base_df, now_ts)
    wh_entry_df = _build_wh_entry_sheet(base_df, now_ts)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        delete_devices_df.to_excel(writer, index=False, sheet_name="DELETE DEVICES")
        asn_multi_uom_df.to_excel(writer, index=False, sheet_name="ASN MULTI UOM")
        device_tracking_df.to_excel(writer, index=False, sheet_name="Device tracking")
        device_box_status_df.to_excel(writer, index=False, sheet_name="Device box status")
        device_status_df.to_excel(writer, index=False, sheet_name="Device status")
        wh_entry_df.to_excel(writer, index=False, sheet_name="WH entry")
    output.seek(0)
    return output


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/process", methods=["POST"])
def process_files():
    raw_file = request.files.get("raw_file")
    status_file = request.files.get("status_file")

    if not raw_file or raw_file.filename == "":
        flash("Please upload the 'BACKFILLING RAW FILE'.")
        return redirect(url_for("index"))

    if not status_file or status_file.filename == "":
        flash("Please upload the 'Backfilling - CurrentDevice status' file.")
        return redirect(url_for("index"))

    if not _is_supported_upload(raw_file.filename):
        flash("Unsupported type for bACKFILLING RAW FILE. Use .xlsx, .xls, or .csv.")
        return redirect(url_for("index"))

    if not _is_supported_upload(status_file.filename):
        flash(
            "Unsupported type for Backfilling - CurrentDevice status. Use .xlsx, .xls, or .csv."
        )
        return redirect(url_for("index"))

    try:
        output_stream = generate_backfilling_file(raw_file, status_file)
    except ValueError as exc:
        flash(str(exc))
        return redirect(url_for("index"))
    except Exception:
        logger.exception("Unhandled error while generating backfilling file")
        flash("Unexpected error while generating backfilling file. Please verify input files.")
        return redirect(url_for("index"))

    filename = "Final file for backfilling.xlsx"
    return send_file(
        output_stream,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
    )


def main():
    fallback_port = 5000
    if Path(".env").exists():
        try:
            fallback_port = int(Path(".env").read_text().strip())
        except ValueError:
            logger.warning("Ignoring invalid .env port value. Falling back to PORT/5000.")

    port = int(os.getenv("PORT", str(fallback_port)))
    debug = os.getenv("FLASK_DEBUG", "0") == "1"
    app.run(host="0.0.0.0", port=port, debug=debug)


if __name__ == "__main__":
    main()

