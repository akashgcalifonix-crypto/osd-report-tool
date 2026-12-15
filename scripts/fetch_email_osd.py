import email
import hashlib
import imaplib
import io
import json
import os
import re
from datetime import date, datetime, timedelta, timezone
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


def to_str(val):
    return "" if val is None else str(val).strip()


def normalize_date(val, fallback_date=""):
    if val is None or val == "":
        return fallback_date
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)) and 20000 < val < 80000:
        dt = datetime(1899, 12, 30) + timedelta(days=float(val))
        return dt.strftime("%Y-%m-%d")
    s = str(val).strip().split(" ")[0]
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%b-%Y", "%d-%b-%y", "%m/%d/%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return fallback_date


def parse_month_label(text):
    m = re.search(r"([A-Za-z]{3,9})[-_\s]+(20\d{2})", str(text or ""))
    if not m:
        return ""
    return f"{m.group(1)[:3].capitalize()}~{m.group(2)[-2:]}"


def infer_product(floor_val, model, group=""):
    f = to_str(floor_val).lower()
    if any(k in f for k in ["earbud", "tws"]):
        return "Earbuds"
    if "headphone" in f:
        return "Headphone"
    if "watch" in f:
        return "Smart Watch"
    if "dashcam" in f:
        return "DashCam"
    if "power" in f:
        return "Power Bank"
    s = f"{model} {group}".lower()
    if any(k in s for k in ["rockerz", "headphone"]):
        return "Headphone"
    if any(k in s for k in ["wave", "storm", "lunar", "cosmos", "watch"]):
        return "Smart Watch"
    if any(k in s for k in ["dashcam", "hive"]):
        return "DashCam"
    if any(k in s for k in ["pb ", "pb-", "power bank", "powerbank"]):
        return "Power Bank"
    return "Earbuds"


def infer_cate(type_val, mat_desc):
    t = to_str(type_val)
    if t:
        return t
    d = to_str(mat_desc).lower()
    if any(k in d for k in ["charging case", "c/case", "c-case", "case", "lid", "hinge"]):
        return "Charging Case"
    if any(k in d for k in ["pcba", "pcb", "board", "motherboard", "ic ", "chip"]):
        return "PCBA"
    if any(k in d for k in ["battery", "cell", "mah"]):
        return "Battery"
    if any(k in d for k in ["speaker", "driver", "receiver"]):
        return "Speaker"
    if any(k in d for k in ["mic", "microphone"]):
        return "Mic"
    if any(k in d for k in ["housing", "front", "back", "cover", "shell", "body", "bud"]):
        return "Housing/Body"
    if any(k in d for k in ["wire", "cable", "fpc", "antenna"]):
        return "Wire/FPC"
    if any(k in d for k in ["eartip", "box", "tray", "manual", "sticker", "usb"]):
        return "Packaging/Acc"
    return "Other"


def find_header_row(rows, required_words):
    for idx, r in enumerate(rows[:25]):
        cells = [to_str(c).lower().replace("\n", " ") for c in r]
        if all(any(req in c for c in cells) for req in required_words):
            return idx, [to_str(c).replace("\n", " ") for c in r]
    return None, []


def col_index(headers_lower, *candidates):
    for cand in candidates:
        for i, h in enumerate(headers_lower):
            if cand in h:
                return i
    return -1


def parse_workbook_bytes(xlsx_bytes, filename, mail_date_ist, subject):
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    snap_date = mail_date_ist.strftime("%Y-%m-%d")
    month_label = parse_month_label(subject) or parse_month_label(filename)

    model_summary = []
    part_wise = []
    date_wise = []

    print(f"Sheets in {filename}: {wb.sheetnames}")

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        s_low = sheet_name.lower().replace(" ", "")

        # 1) DATE WISE SHEET
        h_idx, headers = find_header_row(rows, ["date", "model", "process"])
        is_date_sheet = ("datewise" in s_low) or (
            h_idx is not None and any("process inr" in h.lower() for h in headers)
        )
        if is_date_sheet and h_idx is not None:
            hl = [h.lower() for h in headers]
            i_date = col_index(hl, "date")
            i_model = col_index(hl, "model")
            i_proc_inr = col_index(hl, "process inr", "process value")
            i_proc_qty = col_index(hl, "process rej qty")
            i_prod = col_index(hl, "prod")
            i_unit = col_index(hl, "unit price", "unit cost")
            i_ttl_val = col_index(hl, "ttl value", "total value")

            for r in rows[h_idx + 1 :]:
                model = to_str(r[i_model]) if 0 <= i_model < len(r) else ""
                if not model or model.lower() in ("total", "summary", "grand total"):
                    continue
                d_str = normalize_date(r[i_date] if 0 <= i_date < len(r) else "", snap_date)
                proc_inr = to_num(r[i_proc_inr] if 0 <= i_proc_inr < len(r) else 0)
                proc_qty = to_num(r[i_proc_qty] if 0 <= i_proc_qty < len(r) else 0)
                prod_qty = to_num(r[i_prod] if 0 <= i_prod < len(r) else 0)
                unit_price = to_num(r[i_unit] if 0 <= i_unit < len(r) else 0)
                ttl_val = to_num(r[i_ttl_val] if 0 <= i_ttl_val < len(r) else 0)
                if ttl_val == 0 and prod_qty > 0 and unit_price > 0:
                    ttl_val = prod_qty * unit_price

                date_wise.append({
                    "id": f"{d_str}|{model}",
                    "date": d_str,
                    "model": model,
                    "processInr": round(proc_inr, 2),
                    "processRejQty": proc_qty,
                    "prod": prod_qty,
                    "unitPrice": round(unit_price, 2),
                    "ttlProdValue": round(ttl_val, 2),
                })
            continue

        # 2) PART WISE OS&D SHEET (Process Only)
        h_idx, headers = find_header_row(rows, ["material", "reject"])
        is_part_sheet = ("part" in s_low and "os" in s_low) or (h_idx is not None)
        if is_part_sheet and h_idx is not None:
            hl = [h.lower() for h in headers]
            i_doc_date = col_index(hl, "doc date", "date")
            i_sloc = col_index(hl, "storage")
            i_plant = col_index(hl, "plant")
            i_shift = col_index(hl, "shift")
            i_line = col_index(hl, "line")
            i_floor = col_index(hl, "floor")
            i_mat = col_index(hl, "material")
            i_mat_desc = col_index(hl, "material description", "description")
            i_model = col_index(hl, "model")
            i_type = col_index(hl, "type")
            i_rej_type = col_index(hl, "rej type", "rejection type")
            i_price = col_index(hl, "price")
            i_rej_qty = col_index(hl, "reject qty", "rej qty")
            i_rej_val = col_index(hl, "reject value", "rej value")
            i_remark = col_index(hl, "remark")
            i_mov = col_index(hl, "movement")
            i_group = col_index(hl, "group")

            for r_idx, r in enumerate(rows[h_idx + 1 :], start=h_idx + 2):
                model = to_str(r[i_model]) if 0 <= i_model < len(r) else ""
                mat = to_str(r[i_mat]) if 0 <= i_mat < len(r) else ""
                if not model and not mat:
                    continue
                if model.lower() in ("total", "summary", "grand total"):
                    continue

                rej_type = to_str(r[i_rej_type]) if 0 <= i_rej_type < len(r) else ""
                if rej_type and rej_type.lower() != "process":
                    continue

                d_str = normalize_date(r[i_doc_date] if 0 <= i_doc_date < len(r) else "", snap_date)
                mat_desc = to_str(r[i_mat_desc]) if 0 <= i_mat_desc < len(r) else ""
                group = to_str(r[i_group]) if 0 <= i_group < len(r) else ""
                raw_floor = to_str(r[i_floor]) if 0 <= i_floor < len(r) else ""
                raw_type = to_str(r[i_type]) if 0 <= i_type < len(r) else ""
                price = to_num(r[i_price] if 0 <= i_price < len(r) else 0)
                rej_qty = to_num(r[i_rej_qty] if 0 <= i_rej_qty < len(r) else 0)
                rej_val = to_num(r[i_rej_val] if 0 <= i_rej_val < len(r) else 0)
                if rej_val == 0 and price > 0 and rej_qty > 0:
                    rej_val = price * rej_qty

                part_wise.append({
                    "id": f"{d_str}|{r_idx}|{mat}|{model}|{rej_qty}",
                    "docDate": d_str,
                    "storageLocation": to_str(r[i_sloc]) if 0 <= i_sloc < len(r) else "",
                    "plant": to_str(r[i_plant]) if 0 <= i_plant < len(r) else "",
                    "shift": to_str(r[i_shift]) if 0 <= i_shift < len(r) else "",
                    "lineNo": to_str(r[i_line]) if 0 <= i_line < len(r) else "",
                    "floor": raw_floor,
                    "product": infer_product(raw_floor, model, group),
                    "material": mat,
                    "materialDescription": mat_desc,
                    "model": model or "(Model blank)",
                    "cate": infer_cate(raw_type, mat_desc),
                    "rejType": rej_type or "Process",
                    "price": round(price, 2),
                    "rejectQty": rej_qty,
                    "rejectValue": round(rej_val, 2),
                    "remark": to_str(r[i_remark]) if 0 <= i_remark < len(r) else "(blank)",
                    "movementType": to_str(r[i_mov]) if 0 <= i_mov < len(r) else "",
                    "groupName": group,
                    "status": "Active",
                })
            continue

        # 3) MODEL WISE SUMRY SHEET
        h_idx, headers = find_header_row(rows, ["model", "unit price"])
        if h_idx is None:
            h_idx, headers = find_header_row(rows, ["model", "prod"])
        if h_idx is not None:
            for r in rows[:h_idx]:
                for c in r:
                    if isinstance(c, str) and "month" in c.lower() and not month_label:
                        month_label = parse_month_label(c)
            hl = [h.lower() for h in headers]
            i_model = col_index(hl, "model")
            i_proc_val = col_index(hl, "process value")
            i_prod_qty = col_index(hl, "ttl prod qty", "prod qty")
            i_prod_val = col_index(hl, "ttl prod value", "prod value")
            i_unit = col_index(hl, "unit price", "unit cost")
            i_odm = col_index(hl, "odm")
            i_group = col_index(hl, "group")

            for r in rows[h_idx + 1 :]:
                model = to_str(r[i_model]) if 0 <= i_model < len(r) else ""
                if not model or model.lower() in ("total", "summary", "grand total"):
                    continue
                model_summary.append({
                    "model": model,
                    "groupName": to_str(r[i_group]) if 0 <= i_group < len(r) else "",
                    "odmName": to_str(r[i_odm]) if 0 <= i_odm < len(r) else "",
                    "unitPrice": round(to_num(r[i_unit] if 0 <= i_unit < len(r) else 0), 2),
                    "prodQty": to_num(r[i_prod_qty] if 0 <= i_prod_qty < len(r) else 0),
                    "prodValue": round(to_num(r[i_prod_val] if 0 <= i_prod_val < len(r) else 0), 2),
                    "processValue": round(to_num(r[i_proc_val] if 0 <= i_proc_val < len(r) else 0), 2),
                })

    if not model_summary and not part_wise and not date_wise:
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
        "modelSummary": model_summary,
        "partWise": part_wise,
        "dateWise": date_wise,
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

    since_date = (datetime.now(IST) - timedelta(days=45)).strftime("%d-%b-%Y")
    status, data = mail.search(None, f'(SINCE "{since_date}")')
    if status != "OK":
        mail.logout()
        return

    msg_ids = data[0].split()
    updated = 0
    matched = 0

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

        matched += 1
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
            print(f"Saved {snap_date}: ModelSumry={len(parsed['modelSummary'])}, PartWise={len(parsed['partWise'])}, DateWise={len(parsed['dateWise'])}")

    feed["last_fetched"] = datetime.now(IST).isoformat()
    save_feed(feed)
    mail.logout()
    print(f"Done. Matched: {matched}, Updated: {updated}")


if __name__ == "__main__":
    main()
