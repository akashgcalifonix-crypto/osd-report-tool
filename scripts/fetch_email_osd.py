import email
import hashlib
import imaplib
import io
import json
import os
import re
from datetime import datetime, timedelta, timezone
from email.header import decode_header
from email.utils import parsedate_to_datetime
import openpyxl

FEED_PATH = os.path.join("data", "osd_feed.json")
IST = timezone(timedelta(hours=5, minutes=30))


def decode_mime_str(value):
    if not value:
        return ""
    parts = decode_header(value)
    out = []
    for part, enc in parts:
        if isinstance(part, bytes):
            out.append(part.decode(enc or "utf-8", errors="replace"))
        else:
            out.append(str(part))
    return "".join(out)


def to_num(val):
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "").replace("%", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_month_label(text):
    # Matches "Month -Dec-2026" or "December-2026"
    m = re.search(r"([A-Za-z]{3,9})[-_\s]+(20\d{2})", str(text or ""))
    if not m:
        return ""
    mon = m.group(1)[:3].capitalize()
    yr = m.group(2)[-2:]
    return f"{mon}~{yr}"


def classify_model(model, group=""):
    s = f"{model} {group}".lower()
    if any(k in s for k in ["charging case", "c-case", "case only"]):
        return "Charging Case"
    if any(k in s for k in ["rockerz", "headphone"]):
        return "Headphone"
    if any(k in s for k in ["wave", "storm", "lunar", "cosmos", "smart watch", "watch"]):
        return "Smart Watch"
    if any(k in s for k in ["dashcam", "hive"]):
        return "DashCam"
    if any(k in s for k in ["pb ", "pb-", "power bank", "powerbank"]):
        return "Power Bank"
    if any(k in s for k in ["ad-", "ad ", "nirvana", "hmd", "amazon", "airdopes", "atom", "primo", "immortal"]):
        return "Earbuds"
    return "Earbuds"


def parse_workbook_bytes(xlsx_bytes, filename, mail_date_ist, subject):
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    snap_date = mail_date_ist.strftime("%Y-%m-%d")
    month_label = parse_month_label(subject) or parse_month_label(filename)
    charging_case_proc_val = 0.0
    all_rows = []
    summary_data = {}

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        # Dedicated Charging Case sheet support (if sender includes one)
        if "charging" in sheet_name.lower() or "case" in sheet_name.lower():
            for r in rows:
                joined = " ".join(str(c or "") for c in r).lower()
                if "summary" in joined or "total" in joined:
                    nums = [to_num(c) for c in r if isinstance(c, (int, float)) or (isinstance(c, str) and re.match(r"^[\d,.]+$", c.strip()))]
                    if nums:
                        charging_case_proc_val = max(charging_case_proc_val, nums[0])
            continue

        header_idx = None
        for idx, r in enumerate(rows[:20]):
            cells_lower = [str(c or "").strip().lower() for c in r]
            if not month_label:
                for c in r:
                    if isinstance(c, str) and "month" in c.lower():
                        month_label = parse_month_label(c)
            if "summary" in cells_lower:
                # Capture summary row
                summary_data = {
                    "processValue": to_num(r[1] if len(r) > 1 else 0),
                    "rmdValue": to_num(r[2] if len(r) > 2 else 0),
                    "totalRejValue": to_num(r[3] if len(r) > 3 else 0),
                    "processRejQty": to_num(r[4] if len(r) > 4 else 0),
                    "rmdRejQty": to_num(r[5] if len(r) > 5 else 0),
                    "totalRejQty": to_num(r[6] if len(r) > 6 else 0),
                    "prodQty": to_num(r[7] if len(r) > 7 else 0),
                    "prodValue": to_num(r[8] if len(r) > 8 else 0),
                }
            if "model" in cells_lower and any("process value" in c for c in cells_lower):
                header_idx = idx
                break

        if header_idx is None:
            continue

        headers = [str(c or "").strip() for c in rows[header_idx]]
        col_map = {h.lower(): i for i, h in enumerate(headers) if h}

        def get_col(row, *candidates):
            for cand in candidates:
                for k, i in col_map.items():
                    if cand in k and i < len(row):
                        return row[i]
            return None

        for r_idx, r in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
            model = str(get_col(r, "model") or "").strip()
            if not model or model.lower() in ("total", "summary", "grand total"):
                continue

            proc_val = to_num(get_col(r, "process value"))
            rmd_val = to_num(get_col(r, "rmd value"))
            ttl_rej_val = to_num(get_col(r, "ttl rej value", "total rej value"))
            proc_qty = to_num(get_col(r, "process rej qty"))
            rmd_qty = to_num(get_col(r, "rmd rej qty"))
            ttl_rej_qty = to_num(get_col(r, "total rej qty"))
            prod_qty = to_num(get_col(r, "ttl prod qty", "prod qty"))
            prod_val = to_num(get_col(r, "ttl prod value", "prod value"))
            unit_price = to_num(get_col(r, "unit price"))
            proc_note = str(get_col(r, "process") or "").strip()
            rmd_note = str(get_col(r, "rmd") or "").strip()
            remark = str(get_col(r, "remark") or "").strip()
            odm = str(get_col(r, "odm") or "").strip()
            group = str(get_col(r, "group") or "").strip()

            cat = classify_model(model, group)
            if cat == "Charging Case":
                charging_case_proc_val += proc_val

            all_rows.append({
                "id": f"{snap_date}|{sheet_name}|{r_idx}|{model}",
                "date": snap_date,
                "sheet": sheet_name,
                "rowIdx": r_idx,
                "model": model,
                "category": cat,
                "processValue": round(proc_val, 2),
                "rmdValue": round(rmd_val, 2),
                "totalRejValue": round(ttl_rej_val or (proc_val + rmd_val), 2),
                "processRejQty": proc_qty,
                "rmdRejQty": rmd_qty,
                "totalRejQty": ttl_rej_qty or (proc_qty + rmd_qty),
                "prodQty": prod_qty,
                "prodValue": round(prod_val, 2),
                "unitPrice": round(unit_price, 2),
                "processReason": proc_note,
                "rmdCause": rmd_note,
                "remark": remark,
                "odm": odm,
                "group": group,
                "status": "Active",
            })

    if not all_rows:
        return None

    if not month_label:
        month_label = mail_date_ist.strftime("%b~%y")

    file_hash = hashlib.sha256(xlsx_bytes).hexdigest()[:16]
    return {
        "snapshotKey": snap_date,
        "date": snap_date,
        "monthLabel": month_label,
        "subject": subject,
        "filename": filename,
        "fileHash": file_hash,
        "fetchedAt": datetime.now(IST).isoformat(),
        "chargingCaseProcessValue": round(charging_case_proc_val, 2),
        "summary": summary_data,
        "rows": all_rows,
    }


def load_feed():
    if os.path.exists(FEED_PATH):
        with open(FEED_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"verified_until": "", "last_fetched": "", "snapshots": {}}


def save_feed(feed):
    os.makedirs(os.path.dirname(FEED_PATH), exist_ok=True)
    with open(FEED_PATH, "w", encoding="utf-8") as f:
        json.dump(feed, f, indent=2, ensure_ascii=False)


def main():
    gmail_user = os.environ["GMAIL_USER"]
    gmail_pass = os.environ["GMAIL_APP_PASSWORD"]
    sender_filter = os.environ.get("MAIL_SENDER_FILTER", "Os_d.califonix@dixoninfo.com").lower()
    subject_filter = os.environ.get("MAIL_SUBJECT_FILTER", "Process/RMD value of Model Wise").lower()

    feed = load_feed()
    verified_until = feed.get("verified_until", "") or ""
    snapshots = feed.setdefault("snapshots", {})

    mail = imaplib.IMAP4_SSL("imap.gmail.com")
    mail.login(gmail_user, gmail_pass)
    mail.select("INBOX")

    # Search recent 45 days to stay fast
    since_date = (datetime.now(IST) - timedelta(days=45)).strftime("%d-%b-%Y")
    status, data = mail.search(None, f'(SINCE "{since_date}")')
    if status != "OK":
        mail.logout()
        return

    msg_ids = data[0].split()
    updated = 0

    for mid in msg_ids:
        res, msg_data = mail.fetch(mid, "(RFC822)")
        if res != "OK" or not msg_data or not msg_data[0]:
            continue
        msg = email.message_from_bytes(msg_data[0][1])

        sender = decode_mime_str(msg.get("From", "")).lower()
        subject = decode_mime_str(msg.get("Subject", ""))
        if sender_filter and sender_filter not in sender:
            continue
        if subject_filter and subject_filter not in subject.lower():
            continue

        try:
            dt = parsedate_to_datetime(msg.get("Date"))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            mail_date_ist = dt.astimezone(IST)
        except Exception:
            mail_date_ist = datetime.now(IST)

        snap_date = mail_date_ist.strftime("%Y-%m-%d")
        if verified_until and snap_date <= verified_until:
            continue

        for part in msg.walk():
            if part.get_content_maintype() == "multipart":
                continue
            filename = decode_mime_str(part.get_filename() or "")
            if not filename.lower().endswith(".xlsx"):
                continue
            payload = part.get_payload(decode=True)
            if not payload:
                continue

            parsed = parse_workbook_bytes(payload, filename, mail_date_ist, subject)
            if not parsed:
                continue

            existing = snapshots.get(snap_date)
            if existing and existing.get("fileHash") == parsed["fileHash"]:
                continue

            snapshots[snap_date] = parsed
            updated += 1
            print(f"Updated snapshot {snap_date} from {filename} ({len(parsed['rows'])} models)")

    feed["last_fetched"] = datetime.now(IST).isoformat()
    save_feed(feed)
    mail.logout()
    print(f"Done. Snapshots updated: {updated}")


if __name__ == "__main__":
    main()
