import email
import hashlib
import imaplib
import io
import json
import os
import re
import socket
from datetime import date, datetime, timedelta, timezone
from email.header import decode_header
from email.utils import parsedate_to_datetime
import openpyxl

socket.setdefaulttimeout(30)

FEED_PATH = os.path.join("data", "osd_feed.json")
IST = timezone(timedelta(hours=5, minutes=30))
PARSER_VERSION = "v4"


def log(msg):
    print(msg, flush=True)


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
    return "" if val is None else re.sub(r"\s+", " ", str(val).replace("\xa0", " ")).strip()


def normalize_date(val, fallback_date="", ref_year=None):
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
    m = re.match(r"^(\d{1,2})[-/]([A-Za-z]{3})$", s)
    if m:
        yr = ref_year or datetime.now(IST).year
        try:
            return datetime.strptime(f"{m.group(1)}-{m.group(2)}-{yr}", "%d-%b-%Y").strftime("%Y-%m-%d")
        except ValueError:
            pass
    return fallback_date


def parse_month_label(text):
    m = re.search(r"([A-Za-z]{3,9})[-_\s]+(20\d{2})", str(text or ""))
    if not m:
        return ""
    return f"{m.group(1)[:3].capitalize()}~{m.group(2)[-2:]}"


def col_index(headers_lower, *candidates):
    for cand in candidates:
        for i, h in enumerate(headers_lower):
            if h == cand:
                return i
    for cand in candidates:
        for i, h in enumerate(headers_lower):
            if cand in h:
                return i
    return -1


def stream_header_and_rows(ws, required_words):
    """Stream rows without loading 1M empty formatted Excel rows."""
    row_iter = ws.iter_rows(values_only=True)
    header_cells = None
    pre_rows = []

    for idx, r in enumerate(row_iter):
        cells = [to_str(c).lower() for c in r]
        pre_rows.append(r)
        if all(any(req in c for c in cells) for req in required_words):
            header_cells = cells
            break
        if idx >= 25:
            break

    return header_cells, pre_rows, row_iter


def is_empty_row(r):
    return not any(c is not None and str(c).strip() != "" for c in r)


def parse_workbook_bytes(xlsx_bytes, filename, mail_date_ist, subject):
    log(f"Opening workbook {filename} ({len(xlsx_bytes) // 1024} KB)...")
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    snap_date = mail_date_ist.strftime("%Y-%m-%d")
    ref_year = mail_date_ist.year
    month_label = parse_month_label(subject) or parse_month_label(filename)

    model_summary = []
    part_wise = []
    date_wise = []

    log(f"Sheets in {filename}: {wb.sheetnames}")

    for sheet_name in wb.sheetnames:
        s_low = re.sub(r"[^a-z0-9]", "", sheet_name.lower())

        # Skip all non-target sheets immediately without streaming their cells
        is_dw = s_low.startswith("datewise")
        is_pw = "partwiseos" in s_low
        is_ms = "modelwisesum" in s_low or ("model" in s_low and "sum" in s_low)
        if not (is_dw or is_pw or is_ms):
            continue

        ws = wb[sheet_name]

        # 1) "Date wise"
        if is_dw:
            hl, _, row_iter = stream_header_and_rows(ws, ["date", "model", "process"])
            if not hl:
                continue
            i_date = col_index(hl, "date")
            i_model = col_index(hl, "model")
            i_proc_inr = col_index(hl, "process inr", "process value")
            i_proc_qty = col_index(hl, "process rej qty")
            i_prod = col_index(hl, "prod")
            i_unit = col_index(hl, "unit price", "unit cost")
            i_ttl_val = col_index(hl, "ttl value (e*f)", "ttl value", "total value")

            empty_streak = 0
            for r in row_iter:
                if is_empty_row(r):
                    empty_streak += 1
                    if empty_streak >= 50:
                        break
                    continue
                empty_streak = 0

                model = to_str(r[i_model]) if 0 <= i_model < len(r) else ""
                if not model or model.lower() in ("total", "summary", "grand total"):
                    continue
                d_str = normalize_date(r[i_date] if 0 <= i_date < len(r) else "", snap_date, ref_year)
                proc_inr = to_num(r[i_proc_inr] if 0 <= i_proc_inr < len(r) else 0)
                proc_qty = to_num(r[i_proc_qty] if 0 <= i_proc_qty < len(r) else 0)
                prod_qty = to_num(r[i_prod] if 0 <= i_prod < len(r) else 0)
                unit_price = to_num(r[i_unit] if 0 <= i_unit < len(r) else 0)
                ttl_val = to_num(r[i_ttl_val] if 0 <= i_ttl_val < len(r) else 0)
                if ttl_val == 0 and prod_qty != 0 and unit_price > 0:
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
            log(f"  -> Parsed Date wise: {len(date_wise)} rows")
            continue

        # 2) "Part Wise OS&d."
        if is_pw:
            hl, _, row_iter = stream_header_and_rows(ws, ["material", "model", "rej type"])
            if not hl:
                continue
            i_doc_date = col_index(hl, "doc date", "date")
            i_plant = col_index(hl, "plant")
            i_shift = col_index(hl, "shift")
            i_line = col_index(hl, "line no", "line")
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
            i_mov = col_index(hl, "movement type", "movement")
            i_group = col_index(hl, "group name", "group")

            empty_streak = 0
            for r_idx, r in enumerate(row_iter, start=2):
                if is_empty_row(r):
                    empty_streak += 1
                    if empty_streak >= 50:
                        break
                    continue
                empty_streak = 0

                model = to_str(r[i_model]) if 0 <= i_model < len(r) else ""
                mat = to_str(r[i_mat]) if 0 <= i_mat < len(r) else ""
                if not model and not mat:
                    continue
                if model.lower() in ("total", "summary", "grand total"):
                    continue

                rej_type = to_str(r[i_rej_type]) if 0 <= i_rej_type < len(r) else ""
                if rej_type.lower() != "process":
                    continue

                d_str = normalize_date(r[i_doc_date] if 0 <= i_doc_date < len(r) else "", snap_date, ref_year)
                price = to_num(r[i_price] if 0 <= i_price < len(r) else 0)
                rej_qty = to_num(r[i_rej_qty] if 0 <= i_rej_qty < len(r) else 0)
                rej_val = to_num(r[i_rej_val] if 0 <= i_rej_val < len(r) else 0)
                if rej_val == 0 and price > 0 and rej_qty != 0:
                    rej_val = price * rej_qty

                raw_floor = to_str(r[i_floor]) if 0 <= i_floor < len(r) else ""
                raw_type = to_str(r[i_type]) if 0 <= i_type < len(r) else ""
                mov = to_str(r[i_mov]) if 0 <= i_mov < len(r) else ""

                part_wise.append({
                    "id": f"{d_str}|{r_idx}|{mat}|{model}|{rej_qty}|{mov}",
                    "docDate": d_str,
                    "plant": to_str(r[i_plant]) if 0 <= i_plant < len(r) else "",
                    "shift": to_str(r[i_shift]) if 0 <= i_shift < len(r) else "",
                    "lineNo": to_str(r[i_line]) if 0 <= i_line < len(r) else "",
                    "product": raw_floor or "(No product)",
                    "material": mat,
                    "materialDescription": to_str(r[i_mat_desc]) if 0 <= i_mat_desc < len(r) else "",
                    "model": model or "(Model blank)",
                    "cate": raw_type or "(Blank)",
                    "rejType": "Process",
                    "price": round(price, 2),
                    "rejectQty": rej_qty,
                    "rejectValue": round(rej_val, 2),
                    "remark": to_str(r[i_remark]) if 0 <= i_remark < len(r) else "(blank)",
                    "movementType": mov,
                    "groupName": to_str(r[i_group]) if 0 <= i_group < len(r) else "",
                    "status": "Active",
                })
            log(f"  -> Parsed Part Wise OS&d. (Process only): {len(part_wise)} rows")
            continue

        # 3) "Model wise Sumry"
        if is_ms:
            hl, pre_rows, row_iter = stream_header_and_rows(ws, ["model", "unit price"])
            if not hl:
                continue
            for r in pre_rows:
                for c in r:
                    if isinstance(c, str) and "month" in c.lower() and not month_label:
                        month_label = parse_month_label(c)
            i_model = col_index(hl, "model")
            i_proc_val = col_index(hl, "process value inr", "process value")
            i_prod_qty = col_index(hl, "ttl prod qty", "prod qty")
            i_prod_val = col_index(hl, "ttl prod value inr", "ttl prod value", "prod value")
            i_unit = col_index(hl, "unit price", "unit cost")
            i_odm = col_index(hl, "odm name", "odm")
            i_group = col_index(hl, "group name", "group")

            empty_streak = 0
            for r in row_iter:
                if is_empty_row(r):
                    empty_streak += 1
                    if empty_streak >= 30:
                        break
                    continue
                empty_streak = 0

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
            log(f"  -> Parsed Model wise Sumry: {len(model_summary)} rows")

    wb.close()

    if not model_summary and not part_wise and not date_wise:
        return None

    family_map = {m["model"].lower(): m["groupName"] for m in model_summary if m.get("groupName")}
    for p in part_wise:
        if not p["groupName"]:
            p["groupName"] = family_map.get(p["model"].lower(), p["model"])
    for d in date_wise:
        d["groupName"] = family_map.get(d["model"].lower(), d["model"])

    if not month_label:
        month_label = mail_date_ist.strftime("%b~%y")

    file_hash = hashlib.sha256(xlsx_bytes).hexdigest()[:16]
    return {
        "parserVersion": PARSER_VERSION,
        "snapshotKey": month_label,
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
        json.dump(feed, f, separators=(",", ":"), ensure_ascii=False)


def scan_folder(mail, folder_name, since_date, sender_filter, subject_filter, verified_until, snapshots):
    log(f"Scanning {folder_name} since {since_date}...")
    status, _ = mail.select(folder_name, readonly=True)
    if status != "OK":
        return 0, 0
    status, data = mail.search(None, f'(SINCE "{since_date}")')
    if status != "OK" or not data or not data[0]:
        return 0, 0

    msg_ids = data[0].split()[-150:]
    log(f"  -> Fetching headers for {len(msg_ids)} recent messages...")
    res_hdr, hdr_list = mail.fetch(b",".join(msg_ids), "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])")
    if res_hdr != "OK":
        return 0, 0

    candidates = []
    for item in hdr_list:
        if isinstance(item, tuple) and len(item) == 2:
            m_seq = re.match(r"(\d+)\s", item[0].decode("ascii", errors="ignore"))
            if m_seq:
                candidates.append((m_seq.group(1).encode("ascii"), email.message_from_bytes(item[1])))

    matched = 0
    updated = 0
    seen_months = set()

    for seq_id, hdr_msg in reversed(candidates):
        sender = decode_mime_str(hdr_msg.get("From", "")).lower()
        subject = decode_mime_str(hdr_msg.get("Subject", ""))
        subj_norm = re.sub(r"\s+", " ", subject).strip().lower()

        if sender_filter and sender_filter not in sender:
            continue
        if subject_filter and subject_filter not in subj_norm:
            prefix = subject_filter.split("-")[0].strip()
            if not (prefix and prefix in subj_norm):
                continue

        matched += 1
        try:
            dt = parsedate_to_datetime(hdr_msg.get("Date"))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            mail_date_ist = dt.astimezone(IST)
        except Exception:
            mail_date_ist = datetime.now(IST)

        snap_date = mail_date_ist.strftime("%Y-%m-%d")
        m_guess = parse_month_label(subject) or mail_date_ist.strftime("%b~%y")
        log(f"Matched [{folder_name}] {snap_date} | {subject}")

        if m_guess in seen_months:
            continue
        if verified_until and snap_date <= verified_until:
            log(f"  -> Skipped (<= verified_until {verified_until})")
            continue

        log(f"  -> Downloading email body...")
        res, msg_data = mail.fetch(seq_id, "(RFC822)")
        if res != "OK" or not msg_data or not msg_data[0]:
            continue
        msg = email.message_from_bytes(msg_data[0][1])

        for part in msg.walk():
            if part.get_content_maintype() == "multipart":
                continue
            filename = decode_mime_str(part.get_filename() or "")
            if not (filename.lower().endswith(".xlsx") or filename.lower().endswith(".xlsm")):
                continue
            payload = part.get_payload(decode=True)
            if not payload:
                continue

            parsed = parse_workbook_bytes(payload, filename, mail_date_ist, subject)
            if not parsed:
                continue

            m_key = parsed["monthLabel"]
            seen_months.add(m_key)
            existing = snapshots.get(m_key)
            if existing and existing.get("fileHash") == parsed["fileHash"] and existing.get("parserVersion") == PARSER_VERSION:
                log(f"  -> Already up-to-date for {m_key}")
                continue

            snapshots[m_key] = parsed
            updated += 1

    return matched, updated


def main():
    gmail_user = os.environ["GMAIL_USER"]
    gmail_pass = os.environ["GMAIL_APP_PASSWORD"]
    sender_filter = os.environ.get("MAIL_SENDER_FILTER", "Os_d.califonix@dixoninfo.com").strip().lower()
    subject_filter = os.environ.get("MAIL_SUBJECT_FILTER", "Process/RMD value of Model Wise").strip().lower()

    feed = load_feed()
    verified_until = feed.get("verified_until", "") or ""
    old_snaps = feed.get("snapshots", {})
    snapshots = {k: v for k, v in old_snaps.items() if "~" in k and v.get("parserVersion") == PARSER_VERSION}

    log(f"Connecting to imap.gmail.com as {gmail_user}...")
    mail = imaplib.IMAP4_SSL("imap.gmail.com")
    mail.login(gmail_user, gmail_pass)
    log("Logged in to Gmail IMAP.")

    since_date = (datetime.now(IST) - timedelta(days=15)).strftime("%d-%b-%Y")
    matched, updated = scan_folder(mail, "INBOX", since_date, sender_filter, subject_filter, verified_until, snapshots)
    if matched == 0:
        matched, updated = scan_folder(mail, '"[Gmail]/All Mail"', since_date, sender_filter, subject_filter, verified_until, snapshots)

    if snapshots:
        feed["snapshots"] = snapshots
    feed["last_fetched"] = datetime.now(IST).isoformat()
    save_feed(feed)
    mail.logout()
    log(f"Done. Matched: {matched}, Updated: {updated}, Months: {list(feed.get('snapshots', {}).keys())}")


if __name__ == "__main__":
    main()
