import urllib.request, urllib.parse, urllib.error, re, http.cookiejar, io, json, os
import zipfile, threading, uuid
import xml.etree.ElementTree as ET
import html as htmlmod
from urllib.parse import urljoin
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from flask import Flask, request, render_template_string, Response, jsonify
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font

headers = {"User-Agent": "Mozilla/5.0"}
last_rows = []
jobs = {}
FIELDS = ["Courier", "AWB", "From", "To", "DateTime", "Days", "Consignee", "Status", "StatusDate", "Contact", "StatusDetail", "Link"]
HISTORY_FILE = "history.json"

def load_history():
    try:
        with open(HISTORY_FILE) as f:
            return json.load(f)
    except Exception:
        return []

def save_history(h):
    try:
        with open(HISTORY_FILE, "w") as f:
            json.dump(h[-20:], f)
    except Exception:
        pass

def blank(courier, awb, status):
    return {"Courier": courier, "AWB": awb, "From": "", "To": "", "DateTime": "", "Days": "", "Consignee": "", "Status": status, "StatusDate": "", "Contact": "", "StatusDetail": "", "Link": ""}

def add_days(r):
    text = r.get("DateTime", "")
    dt = None
    for fmt in ["%d/%m/%y", "%d/%m/%Y", "%d-%m-%y", "%d-%m-%Y", "%Y-%m-%d", "%b %d, %Y", "%d %b %Y", "%d-%b-%y", "%d-%b-%Y"]:
        m = re.search(r"\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|\d{4}-\d{2}-\d{2}|[A-Z][a-z]{2} \d{1,2}, \d{4}|\d{1,2} [A-Z][a-z]{2} \d{4}|\d{1,2}-[A-Z][a-z]{2}-\d{2,4}", text)
        if m:
            try:
                dt = datetime.strptime(m.group(0), fmt)
                break
            except Exception:
                continue
    if dt:
        r["Days"] = (datetime.now() - dt).days
    return r

def clean_status(r):
    s = r["Status"].lower()
    if "rto" in s or "return" in s: r["Status"] = "Return"
    elif "out for delivery" in s: r["Status"] = "Out For Delivery"
    elif "delivered" in s: r["Status"] = "Delivered"
    elif not r["Status"].strip(): r["Status"] = "In Transit"
    return add_days(r)

def parse_detail(courier, awb, detail):
    info = blank(courier, awb, "")
    rows = []
    for row in re.findall(r"<tr[^>]*>(.*?)</tr>", detail, re.I|re.S):
        cells = [re.sub(r"\s+", " ", htmlmod.unescape(re.sub(r"<[^>]+>", " ", c))).strip() for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row, re.I|re.S)]
        cells = [c for c in cells if c]
        if cells:
            rows.append(cells)
    for cells in rows:
        if len(cells) < 2:
            continue
        key, val = cells[0].lower(), cells[1]
        if val.lower() in ["delivery branch", "receiver", "status", "to center", "date/time", "consignee"]:
            continue
        if key.startswith("from"): info["From"] = val
        elif key.startswith("to"): info["To"] = val
        elif key.startswith("date"): info["DateTime"] = val
        elif key.startswith("consignee"): info["Consignee"] = val
        elif key.startswith("status") or key.startswith("current"): info["Status"] = val
    for cells in rows:
        if len(cells) == 1 and any(k in cells[0].lower() for k in ["scan", "delivered", "out for delivery", "return"]):
            info["Status"] = cells[0]
            info["StatusDetail"] = cells[0]
            break
    for cells in rows:
        if len(cells) >= 4 and cells[0].upper() in ["OUT-SCAN", "IN-SCAN"]:
            info["StatusDate"] = cells[1] + " " + cells[2]
            route = cells[3]
            if cells[0].upper() == "OUT-SCAN" and '">' in route:
                dest = route.split('">')[1].split(" From:")[0].split(" To:")[0].strip()
                if dest and len(dest) < 40 and dest not in [x.strip() for x in info["StatusDetail"].split("|")]:
                    info["StatusDetail"] = (info["StatusDetail"] + " | " + dest) if info["StatusDetail"] else dest
            nums = re.findall(r"\d{10}", route)
            if nums:
                info["Contact"] = ", ".join(sorted(set(nums)))
    for i, cells in enumerate(rows):
        if len(cells) >= 4 and cells[0].lower().startswith("date") and "delivery" in cells[1].lower():
            if i + 1 < len(rows) and len(rows[i+1]) >= 4:
                d = rows[i+1]
                info["StatusDate"] = d[0]
                info["To"] = d[1].split(">")[-1].strip()
                info["Consignee"] = d[2]
                info["Status"] = d[3]
                info["StatusDetail"] = d[3] + " | " + d[1]
            break
    if not info["Status"]:
        for cells in rows:
            if len(cells) >= 4 and cells[0].upper() in ["OUT", "IN"]:
                info["Status"] = "In Transit" if cells[0].upper() == "OUT" else "Received"
                info["StatusDate"] = cells[1] + " " + cells[3]
                info["StatusDetail"] = cells[2]
                parts = [p.strip() for p in cells[2].split(">") if p.strip()]
                if len(parts) >= 2:
                    info["To"] = parts[0].split("Ph:")[0][-30:].strip()
                    info["From"] = parts[-1].strip()
                break
    full = info["StatusDetail"] or info["Status"]
    if not info["StatusDetail"]:
        info["StatusDetail"] = full
    if not info["Contact"]:
        nums = re.findall(r"\d{10,11}", full)
        info["Contact"] = ", ".join(sorted(set(nums)))
    if not info["StatusDate"]:
        dm = re.search(r"(\d{2}[-/]\d{2}[-/]\d{2,4})", full)
        if dm:
            info["StatusDate"] = dm.group(1)
    low = info["Status"].lower()
    if "rto" in low or "return" in low: info["Status"] = "Return"
    elif "out for delivery" in low: info["Status"] = "Out For Delivery"
    elif "delivered" in low: info["Status"] = "Delivered"
    elif "received at" in low: info["Status"] = "Received"
    elif "out to" in low or "out-scan" in low or "in transit" in low or "dispatched" in low: info["Status"] = "In Transit"
    elif "in-scan" in low: info["Status"] = "Received"
    elif info["Status"] and len(info["Status"]) > 40:
        info["Status"] = re.split(r"dated|on dated", info["Status"], flags=re.I)[0].strip()[:40]
    return info

def fetch(base, fields, link_pattern):
    cj = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    page = opener.open(urllib.request.Request(base, headers=headers), timeout=30).read().decode("utf-8", "ignore")
    def hidden(name):
        m = re.search(rf'name="{name}"[^>]*value="([^"]*)"', page)
        return m.group(1) if m else ""
    data = {"__VIEWSTATE": hidden("__VIEWSTATE"), "__VIEWSTATEGENERATOR": hidden("__VIEWSTATEGENERATOR"), "__EVENTVALIDATION": hidden("__EVENTVALIDATION")}
    data.update(fields)
    resp = opener.open(urllib.request.Request(base, data=urllib.parse.urlencode(data).encode(), headers=headers), timeout=30)
    result = resp.read().decode("utf-8", "ignore")
    m = re.search(link_pattern, result, re.I)
    if not m:
        return None
    detail_url = urljoin(resp.geturl(), htmlmod.unescape(m.group(1)))
    return opener.open(urllib.request.Request(detail_url, headers=headers), timeout=30).read().decode("utf-8", "ignore")

def track_tirupati(awb):
    detail = fetch("https://www.shreetirupaticourier.net/TopHeader.aspx", {"trackingno": awb, "btnTrack": "Go", "networksearch": ""}, r'href=["\'](Frm_DocTrackWeb\.aspx[^"\']+)')
    return parse_detail("TIRUPATI", awb, detail) if detail else blank("TIRUPATI", awb, "Not Found")

def track_mahavir(awb):
    detail = fetch("https://www.shreemahavircourier.com/Index.aspx", {"hfCenterName": "", "txtAWBNo": awb, "cmdTrack": "Tracking", "networksearch": ""}, r'href=["\'](Frm_DocTrack\.aspx[^"\']+)')
    return parse_detail("MAHAVIR", awb, detail) if detail else blank("MAHAVIR", awb, "Not Found")

def track_mark(awb):
    url = f"https://crm.markerp.in/Frm_DocTrackWeb.aspx?docno={awb}"
    req = urllib.request.Request(url, headers=headers)
    detail = urllib.request.urlopen(req, timeout=30).read().decode("utf-8", "ignore")
    if awb not in detail:
        return blank("MARK", awb, "Not Found")
    return parse_detail("MARK", awb, detail)

def find_all(obj, out):
    if isinstance(obj, dict):
        out.append(obj)
        for v in obj.values():
            find_all(v, out)
    elif isinstance(obj, list):
        for x in obj:
            find_all(x, out)

def pick(d, keys):
    for k in keys:
        for key, val in d.items():
            if key.lower() == k and val not in [None, "", [], {}]:
                return val
    return ""

def fmt_time(val):
    if isinstance(val, (int, float)) and val > 1000000000:
        ts = val / 1000 if val > 10000000000 else val
        return datetime.fromtimestamp(ts).strftime("%d/%m/%y %I:%M %p")
    if isinstance(val, str) and "T" in val:
        try:
            dt = datetime.fromisoformat(val.replace("Z", "+00:00")).astimezone()
            return dt.strftime("%d/%m/%y %I:%M %p")
        except Exception:
            pass
    return str(val) if val else ""

def track_maruti(awb):
    url = f"https://apis-hubops.innofulfill.com/tracking/v2/{awb}"
    req = urllib.request.Request(url, headers={**headers, "Referer": "https://shreemaruti.com/track-shipment/", "Origin": "https://shreemaruti.com"})
    text = urllib.request.urlopen(req, timeout=30).read().decode("utf-8", "ignore")
    try:
        data = json.loads(text)
    except Exception:
        return blank("SHREE MARUTI", awb, "Error: " + text[:100])
    if not data or data == []:
        return blank("SHREE MARUTI", awb, "Not Found")
    dicts = []
    find_all(data, dicts)
    info = blank("SHREE MARUTI", awb, "")
    for d in dicts:
        if not info["From"]:
            info["From"] = str(pick(d, ["origin", "fromcity", "from_city", "sourcecity", "pickupcity", "originname"]) or "")
        if not info["To"]:
            info["To"] = str(pick(d, ["destination", "tocity", "to_city", "destinationcity", "deliverycity", "destinationname"]) or "")
        if not info["Consignee"]:
            info["Consignee"] = str(pick(d, ["consignee", "consigneename", "receivername", "customername", "recipientname"]) or "")
        if not info["DateTime"]:
            info["DateTime"] = fmt_time(pick(d, ["bookingdate", "bookedat", "createdat", "shipmentdate", "pickupdate"]))
    scans = []
    for d in dicts:
        cat = pick(d, ["category", "status", "eventtype", "scanstatus", "activity"])
        when = pick(d, ["scantime", "timestamp", "eventtime", "scandate", "datetime", "date", "time", "createdat"])
        loc = pick(d, ["location", "city", "branch", "facility", "hub", "locationname", "branchname"])
        desc = pick(d, ["description", "remark", "remarks", "message", "eventdescription", "statusdescription", "activitydescription"])
        if cat and (when or loc or desc):
            scans.append((when, str(cat), str(loc or ""), str(desc or "")))
    if scans:
        def sort_key(s):
            return s[0] if isinstance(s[0], (int, float)) else str(s[0])
        scans_sorted = sorted(scans, key=sort_key)
        last = scans_sorted[-1]
        status_map = {"DELIVERED": "Delivered", "OUT_FOR_DELIVERY": "Out For Delivery", "IN_TRANSIT": "In Transit", "RETURN": "Return", "RTO": "Return", "RECEIVED": "Received", "PICKED_UP": "Received", "BOOKED": "Received"}
        raw = last[1].upper().replace(" ", "_").replace("-", "_")
        info["Status"] = status_map.get(raw, last[1].replace("_", " ").title())
        info["StatusDate"] = fmt_time(last[0])
        parts = [last[3] or last[1].replace("_", " ").title()]
        if last[2]:
            parts.append(last[2])
        route = []
        for s in scans_sorted:
            if s[2] and len(s[2]) < 40 and s[2] not in route:
                route.append(s[2])
        if route:
            parts.append(" > ".join(route))
            info["From"] = route[0]
            info["To"] = route[-1]
        info["StatusDetail"] = " | ".join(parts)
    if not info["Status"]:
        info["Status"] = "In Transit"
        info["StatusDetail"] = text[:300]
    return info

def track_anjani(awb):
    url = f"https://api-customer.shreeanjani.co.in/public/awb/{awb}"
    req = urllib.request.Request(url, headers={**headers, "Referer": "https://shreeanjani.co.in/", "Origin": "https://shreeanjani.co.in"})
    text = urllib.request.urlopen(req, timeout=30).read().decode("utf-8", "ignore")
    data = json.loads(text)
    d = data.get("data") or {}
    b = d.get("booking") or {}
    if not b:
        return blank("ANJANI", awb, "Not Found")
    info = blank("ANJANI", awb, "")
    info["From"] = b.get("from_center_name", "")
    info["To"] = b.get("to_center_name", "")
    info["DateTime"] = fmt_time(b.get("booking_date", ""))
    status = (b.get("status_name") or "").upper()
    status_map = {"DELIVERED": "Delivered", "OUT FOR DELIVERY": "Out For Delivery", "IN TRANSIT": "In Transit", "RETURN": "Return", "RTO": "Return"}
    if "RTO" in status or "RETURN" in status: info["Status"] = "Return"
    elif "OUT FOR DELIVERY" in status: info["Status"] = "Out For Delivery"
    elif "DELIVERED" in status: info["Status"] = "Delivered"
    else: info["Status"] = status_map.get(status, status.title())
    scans = d.get("booking_tracking") or []
    if scans:
        last = scans[0]
        info["StatusDate"] = fmt_time(last.get("created_at", ""))
        route = []
        for s in reversed(scans):
            name = s.get("scanned_center_name", "")
            if name and name not in route:
                route.append(name)
        detail = f"{last.get('status_name','')} at {last.get('scanned_center_name','')}"
        if route:
            detail += " | " + " > ".join(route)
        info["StatusDetail"] = detail
    center = d.get("last_center_details") or {}
    nums = [center.get("mobile", ""), center.get("owner_mobile", "")]
    info["Contact"] = ", ".join(sorted(set(n for n in nums if n)))
    return info

def track_st(awb):
    cj = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    opener.open(urllib.request.Request("https://stcourier.com/track/shipment", headers=headers), timeout=60).read()
    data = urllib.parse.urlencode({"awb_no": awb}).encode()
    opener.open(urllib.request.Request("https://stcourier.com/track/doCheck", data=data, headers={**headers, "Referer": "https://stcourier.com/track/shipment", "X-Requested-With": "XMLHttpRequest"}), timeout=60).read()
    page = opener.open(urllib.request.Request("https://stcourier.com/track/shipment", headers=headers), timeout=60).read().decode("utf-8", "ignore")
    if awb not in page:
        return blank("ST COURIER", awb, "Not Found")
    info = blank("ST COURIER", awb, "")
    for row in re.findall(r"<tr[^>]*>(.*?)</tr>", page, re.I|re.S):
        cells = [re.sub(r"\s+", " ", htmlmod.unescape(re.sub(r"<[^>]+>", " ", c))).strip() for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row, re.I|re.S)]
        if len(cells) < 2:
            continue
        key, val = cells[0].lower(), cells[1]
        if "current status" in key: info["Status"] = val
        elif "orgin" in key or "origin" in key: info["From"] = val
        elif "destination" in key: info["To"] = val
        elif "book date" in key: info["DateTime"] = val
        elif "delivery date" in key: info["StatusDate"] = val
    events = re.findall(r'font-weight:400;">([^<]+)<br>([^<]*)(?:<br>)?</div>', page)
    events = [(a.strip(), htmlmod.unescape(b).replace("\xa0", " ").strip()) for a, b in events]
    pairs = []
    i = 0
    while i < len(events) - 1:
        if re.match(r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d{1,2}, \d{4}", events[i][0]):
            pairs.append((events[i], events[i+1]))
            i += 2
        else:
            i += 1
    if pairs:
        (d1, t1), (status, loc) = pairs[0]
        if not info["StatusDate"]:
            info["StatusDate"] = f"{d1} {t1}"
        route = []
        for (d, t), (s, l) in reversed(pairs):
            for part in l.split("-to-"):
                part = part.strip()
                if part and part not in route:
                    route.append(part)
        info["StatusDetail"] = f"{status} | {loc.split('-to-')[-1].strip()}"
        if route:
            info["StatusDetail"] += " | " + " > ".join(route)
            info["To"] = route[-1]
    low = info["Status"].lower()
    if "rto" in low or "return" in low: info["Status"] = "Return"
    elif "out for delivery" in low: info["Status"] = "Out For Delivery"
    elif "delivered" in low: info["Status"] = "Delivered"
    elif info["Status"]: info["Status"] = "In Transit"
    return info

def track_trackon(awb):
    data = urllib.parse.urlencode({"awbSingleTrackingId": awb}).encode()
    req = urllib.request.Request("https://www.trackon.in/courier-tracking", data=data, headers={**headers, "Referer": "https://www.trackon.in/courier-tracking"})
    page = urllib.request.urlopen(req, timeout=60).read().decode("utf-8", "ignore")
    rows = []
    for row in re.findall(r"<tr[^>]*>(.*?)</tr>", page, re.I|re.S):
        cells = [re.sub(r"\s+", " ", htmlmod.unescape(re.sub(r"<[^>]+>", " ", c))).strip() for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row, re.I|re.S)]
        if len(cells) >= 4 and cells[0].lower() != "date":
            rows.append(cells)
    if not rows:
        return blank("TRACKON", awb, "Not Found")
    info = blank("TRACKON", awb, "")
    last, first = rows[0], rows[-1]
    info["DateTime"] = first[0]
    info["From"] = first[2]
    info["StatusDate"] = last[0]
    event = last[3]
    route = []
    for r in reversed(rows):
        if r[2] and r[2] not in route:
            route.append(r[2])
    m = re.search(r"(?:DISPATCHED TO|IN TRANSIT TO)\s+(.+)", event, re.I)
    info["To"] = m.group(1).title() if m else last[2]
    info["StatusDetail"] = event.title() + " | " + " > ".join(route)
    low = event.lower()
    if "rto" in low or "return" in low: info["Status"] = "Return"
    elif "out for delivery" in low: info["Status"] = "Out For Delivery"
    elif "delivered" in low: info["Status"] = "Delivered"
    elif "booked" in low: info["Status"] = "Received"
    else: info["Status"] = "In Transit"
    return info

LINKS = {
    "DTDC": "https://www.dtdc.com/track-your-shipment/",
    "DELHIVERY": "https://www.delhivery.com/track/package/{}",
    "BLUEDART": "https://www.bluedart.com/tracking/{}",
    "BLUE": "https://www.bluedart.com/tracking/{}",
    "XPRESSBEES": "https://www.xpressbees.com/shipment/tracking?awbNo={}",
    "SHADOWFAX": "https://tracker.shadowfax.in/#/track/{}",
    "ECOM": "https://ecomexpress.in/tracking/?awb_field={}",
    "EKART": "https://www.ekartlogistics.com/ekartlogistics-web/shipmenttrack/{}",
    "PROFESSIONAL": "https://www.tpcindia.com/",
    "TPC": "https://www.tpcindia.com/",
}

def track_one(item):
    courier, awb = item
    c = courier.upper().strip()
    try:
        if "MAHAVIR" in c:
            return track_mahavir(awb)
        if "TIRUPATI" in c:
            return track_tirupati(awb)
        if c == "ST" or "ST COURIER" in c:
            return track_st(awb)
        if "TRACKON" in c:
            return track_trackon(awb)
        if "ANJANI" in c:
            return track_anjani(awb)
        if "MARUTI" in c:
            return track_maruti(awb)
        if "MARK" in c:
            return track_mark(awb)
        for key, url in LINKS.items():
            if key in c:
                r = blank(c, awb, "Open Link")
                r["Link"] = url.format(awb)
                r["StatusDetail"] = "Click karun status bagh"
                return r
        return blank(courier, awb, "Unknown Courier")
    except Exception as e:
        if "10060" in str(e) or "timed out" in str(e).lower():
            return blank(courier, awb, "Error: Timeout")
        return blank(courier, awb, "Error: " + str(e)[:60])

def read_ods(file):
    ns = {"table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0"}
    with zipfile.ZipFile(file) as z:
        root = ET.fromstring(z.read("content.xml"))
    rows = []
    for tr in root.iter(f"{{{ns['table']}}}table-row"):
        cells = []
        for tc in tr.findall("table:table-cell", ns):
            repeat = int(tc.get(f"{{{ns['table']}}}number-columns-repeated", 1))
            text = "".join(tc.itertext()).strip()
            cells.extend([text] * min(repeat, 5))
        rows.append(cells)
    return rows

def run_job(job_id, items):
    global last_rows
    job = jobs[job_id]
    def work(item):
        name = f"{item[0]} {item[1]}"
        job["working"].append(name)
        r = clean_status(track_one(item))
        job["working"].remove(name)
        job["done"].append({"Courier": r["Courier"], "AWB": r["AWB"], "Status": r["Status"]})
        return r
    with ThreadPoolExecutor(max_workers=3) as ex:
        rows = list(ex.map(work, items))
    for attempt in [1, 2]:
        for i, r in enumerate(rows):
            if r["Status"].startswith("Error"):
                job["working"].append(f"Retry {attempt} {r['Courier']} {r['AWB']}")
                rows[i] = clean_status(track_one((r["Courier"], r["AWB"])))
                job["working"].clear()
                for d in job["done"]:
                    if d["AWB"] == rows[i]["AWB"]:
                        d["Status"] = rows[i]["Status"]
    job["rows"] = rows
    last_rows = rows
    job["finished"] = True
    h = load_history()
    h.append({"id": job_id, "time": datetime.now().strftime("%d/%m %I:%M %p"), "total": len(rows), "rows": rows})
    save_history(h)

def summaries(rows):
    summary, courier_summary = {}, {}
    for r in rows:
        summary[r["Status"]] = summary.get(r["Status"], 0) + 1
        courier_summary[r["Courier"]] = courier_summary.get(r["Courier"], 0) + 1
    wa = "AWB Tracking Summary\nTotal: " + str(len(rows)) + "\n" + "\n".join(f"{k}: {v}" for k, v in summary.items()) + "\n\nCourier wise:\n" + "\n".join(f"{k}: {v}" for k, v in courier_summary.items())
    return summary, courier_summary, wa

PAGE = """
<!doctype html>
<html><head><title>AWB Tracking</title>
<style>
body{font-family:Arial;margin:30px;background:#f5f5f5;color:#111}
.box{background:white;padding:20px;border-radius:10px;max-width:1300px;margin:auto}
textarea{width:100%;height:110px;font-size:15px;padding:10px}
button{background:#f47f22;color:white;border:0;padding:12px 30px;font-size:16px;border-radius:6px;cursor:pointer}
.smallbtn{padding:8px 16px;font-size:14px;margin:3px}
table{width:100%;border-collapse:collapse;margin-top:20px;font-size:13px}
th{background:#f47f22;color:white;padding:10px;text-align:left}
td{border:1px solid #ddd;padding:8px;vertical-align:top}
tr:nth-child(even){background:#fafafa}
.green{background:#c8e6c9;font-weight:bold;color:#111}
.red{background:#ffcdd2;font-weight:bold;color:#111}
.yellow{background:#fff9c4;font-weight:bold;color:#111}
.blue{background:#bbdefb;font-weight:bold;color:#111}
.grey{background:#eeeeee;font-weight:bold;color:#111}
.old{background:#ff5252;color:white;font-weight:bold}
.scrollbtns{position:fixed;right:20px;bottom:20px;display:flex;flex-direction:column;gap:10px;z-index:999}
.scrollbtns button{width:50px;height:50px;border-radius:50%;font-size:22px;padding:0;box-shadow:0 2px 8px rgba(0,0,0,.3)}
#progress{margin-top:20px;font-size:15px;line-height:1.7;background:#232338;color:#fff;padding:25px;border-radius:16px;font-family:'Courier New',monospace}
.loadingtxt{font-size:34px;font-weight:bold;letter-spacing:4px;text-align:center;background:linear-gradient(90deg,#00e5ff,#ff00c8);-webkit-background-clip:text;background-clip:text;color:transparent}
.dots::after{content:'';animation:dots 1.2s steps(4) infinite}
@keyframes dots{0%{content:''}25%{content:'.'}50%{content:'..'}75%{content:'...'}}
.bar{height:26px;border:3px solid transparent;border-radius:6px;margin:15px 0;padding:3px;background:linear-gradient(#232338,#232338) padding-box,linear-gradient(90deg,#00e5ff,#ff00c8) border-box}
.bar div{height:100%;width:0%;transition:width .5s;background:repeating-conic-gradient(#00e5ff 0% 25%,#ff00c8 0% 50%) 0 0/14px 14px}
.marquee{overflow:hidden;white-space:nowrap;background:#232338;color:#00e5ff;padding:10px 0;border-radius:8px;font-weight:bold}
.marquee span{display:inline-block;padding-left:100%;animation:move 25s linear infinite}
@keyframes move{0%{transform:translateX(0)}100%{transform:translateX(-100%)}}
body.dark{background:#16162a;color:#eee}
body.dark .box{background:#232338;color:#eee}
body.dark textarea,body.dark input{background:#16162a;color:#eee;border:1px solid #555}
body.dark td{border-color:#444}
body.dark tr:nth-child(even){background:#2b2b45}
body.dark a{color:#00e5ff}
#search{width:300px;padding:10px;font-size:15px;margin:10px 0}
</style></head><body><div class="box">
<h2>Bulk AWB Tracking - 16 Couriers</h2>
<div class="marquee"><span>🚚 Mahavir &nbsp;•&nbsp; Tirupati &nbsp;•&nbsp; Mark &nbsp;•&nbsp; Shree Maruti &nbsp;•&nbsp; Anjani &nbsp;•&nbsp; ST Courier &nbsp;•&nbsp; Trackon &nbsp;•&nbsp; DTDC &nbsp;•&nbsp; Delhivery &nbsp;•&nbsp; Blue Dart &nbsp;•&nbsp; XpressBees &nbsp;•&nbsp; Shadowfax &nbsp;•&nbsp; Ecom Express &nbsp;•&nbsp; Ekart &nbsp;•&nbsp; Professional &nbsp;•&nbsp;</span></div>
<br>
<a href="/"><button type="button" class="smallbtn" style="background:#333">🏠 Home</button></a>
<button type="button" class="smallbtn" style="background:#232338" onclick="toggleDark()">🌙 Dark Mode</button>
{% if history %}
<p><b>History:</b> {% for h in history %}<a href="/?history={{h.id}}">{{h.time}} ({{h.total}})</a> &nbsp;|&nbsp; {% endfor %}</p>
{% endif %}
<form method="post" enctype="multipart/form-data">
<p><b>Option 1:</b> Excel / ODS upload kar (Column A = Courier, Column B = AWB):</p>
<input type="file" name="file" accept=".xlsx,.xlsm,.ods"><br><br>
<p><b>Option 2:</b> Box madhe tak, pratyek line var ek:</p>
<textarea name="awbs" placeholder="MAHAVIR 203620180357&#10;TIRUPATI 169900113559&#10;MARK 225929476&#10;SHREE MARUTI 26006200910335&#10;ANJANI 1989841071&#10;ST COURIER 64475879263&#10;TRACKON 100478753650">{{ awbs }}</textarea><br><br>
<button type="submit">Track Kar</button>
{% if rows %} <a href="/download"><button type="button">Excel Download</button></a>
<button type="button" style="background:#25d366" onclick="copyWA()">📲 WhatsApp Summary Copy</button>{% endif %}
</form>
{% if job_id and not rows %}
<div id="progress"><div class="loadingtxt">LOADING<span class="dots"></span></div><div class="bar"><div id="barfill"></div></div><div id="ptext"></div></div>
<script>
async function poll(){
  const r = await fetch("/progress/{{ job_id }}");
  const d = await r.json();
  let html = "<b>" + d.done.length + " / " + d.total + " zale</b><br>";
  d.working.forEach(w => html += "⏳ " + w + " - working...<br>");
  d.done.slice().reverse().forEach(x => html += "✅ " + x.Courier + " " + x.AWB + " - " + x.Status + "<br>");
  document.getElementById("ptext").innerHTML = html;
  document.getElementById("barfill").style.width = (d.total ? d.done.length*100/d.total : 0) + "%";
  if(d.finished){
    try{ const ctx=new AudioContext(); const o=ctx.createOscillator(); o.frequency.value=880; o.connect(ctx.destination); o.start(); setTimeout(()=>o.stop(),400); }catch(e){}
    setTimeout(()=>location.href="/?job={{ job_id }}", 700);
  } else { setTimeout(poll, 1000); }
}
poll();
</script>
{% endif %}
{% if rows %}
<p style="font-size:16px"><b>Total: {{rows|length}}</b> &nbsp;|&nbsp; {% for k,v in summary.items() %}<b>{{k}}: {{v}}</b> &nbsp;|&nbsp; {% endfor %}</p>
<p><b>Courier wise:</b> {% for k,v in courier_summary.items() %}{{k}}: {{v}} &nbsp;|&nbsp; {% endfor %}</p>
<div>
<button type="button" class="smallbtn" onclick="filterStatus('All')">All</button>
{% for k in summary %}<button type="button" class="smallbtn" onclick="filterStatus('{{k}}')">{{k}}</button>{% endfor %}
</div>
<input id="search" placeholder="🔍 AWB / nav / city shodh..." onkeyup="applyFilter()">
<table id="result"><tr><th>Courier</th><th>AWB</th><th>From</th><th>To</th><th>Date</th><th>Days</th><th>Consignee</th><th>Status</th><th>Status Date</th><th>Contact</th><th>Detail</th></tr>
{% for r in rows %}
<tr class="datarow" data-status="{{r.Status}}" data-search="{{(r.Courier+' '+r.AWB+' '+r.From+' '+r.To+' '+r.Consignee+' '+r.Status)|lower}}"><td>{{r.Courier}}</td><td>{{r.AWB}}</td><td>{{r.From}}</td><td>{{r.To}}</td><td>{{r.DateTime}}</td><td class="{{ 'old' if r.Days is number and r.Days>7 and r.Status!='Delivered' else '' }}">{{r.Days}}</td><td>{{r.Consignee}}</td><td class="{{ 'green' if r.Status=='Delivered' else 'red' if r.Status=='Return' else 'yellow' if r.Status=='Out For Delivery' else 'blue' if r.Status in ['Received','In Transit'] else 'grey' }}">{{r.Status}}</td><td>{{r.StatusDate}}</td><td>{{r.Contact}}</td><td>{% if r.Link %}<a href="{{r.Link}}" target="_blank">{{r.StatusDetail}}</a>{% else %}{{r.StatusDetail}}{% endif %}</td></tr>
{% endfor %}</table>
{% endif %}
</div>
<div class="scrollbtns">
<button type="button" title="Top" onclick="window.scrollTo({top:0,behavior:'smooth'})">↑</button>
<button type="button" title="Bottom" onclick="window.scrollTo({top:document.body.scrollHeight,behavior:'smooth'})">↓</button>
</div>
<script>
let currentStatus = 'All';
function filterStatus(s){ currentStatus = s; applyFilter(); }
function applyFilter(){
  const q = document.getElementById('search') ? document.getElementById('search').value.toLowerCase() : '';
  document.querySelectorAll('.datarow').forEach(row=>{
    const okStatus = currentStatus=='All' || row.dataset.status==currentStatus;
    const okSearch = !q || row.dataset.search.includes(q);
    row.style.display = (okStatus && okSearch) ? '' : 'none';
  });
}
function copyWA(){
  navigator.clipboard.writeText({{ wa_text|tojson }});
  alert('WhatsApp summary copy zala!');
}
function toggleDark(){
  document.body.classList.toggle('dark');
  localStorage.setItem('dark', document.body.classList.contains('dark'));
}
if(localStorage.getItem('dark')=='true'){ document.body.classList.add('dark'); }
</script>
</body></html>
"""

app = Flask(__name__)

@app.route("/", methods=["GET", "POST"])
def home():
    global last_rows
    rows, awbs_text, summary, courier_summary, wa_text, job_id = [], "", {}, {}, "", ""
    history = list(reversed(load_history()[-5:]))
    if request.method == "GET" and (request.args.get("job") or request.args.get("history")):
        if request.args.get("job"):
            job_id = request.args.get("job")
            job = jobs.get(job_id)
            if job and job["finished"]:
                rows = job["rows"]
        else:
            hid = request.args.get("history")
            for h in load_history():
                if h["id"] == hid:
                    rows = h["rows"]
        if rows:
            last_rows = rows
            summary, courier_summary, wa_text = summaries(rows)
        return render_template_string(PAGE, rows=rows, awbs="", summary=summary, courier_summary=courier_summary, wa_text=wa_text, job_id=job_id, history=history)
    if request.method == "POST":
        items = []
        f = request.files.get("file")
        if f and f.filename:
            if f.filename.lower().endswith(".ods"):
                all_rows = read_ods(f)
            else:
                wb = load_workbook(f, data_only=True)
                all_rows = list(wb.active.iter_rows(values_only=True))
            for row in all_rows:
                if not row or row[0] is None:
                    continue
                first = str(row[0]).strip()
                second = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
                if second:
                    courier, awb = first, second
                else:
                    parts = first.replace("\t", " ").replace(",", " ").split()
                    if len(parts) >= 2:
                        courier, awb = " ".join(parts[:-1]), parts[-1]
                    elif len(parts) == 1:
                        courier, awb = "TIRUPATI", parts[0]
                    else:
                        continue
                if awb.endswith(".0"):
                    awb = awb[:-2]
                if not courier or not awb:
                    continue
                if "courier" in courier.lower() or "awb" in awb.lower():
                    continue
                items.append((courier, awb))
        else:
            awbs_text = request.form.get("awbs", "")
            items = []
            for line in awbs_text.splitlines():
                parts = line.replace("\t", " ").replace(",", " ").split()
                if len(parts) >= 2:
                    items.append((" ".join(parts[:-1]), parts[-1]))
                elif len(parts) == 1:
                    items.append(("TIRUPATI", parts[0]))
        seen = set()
        unique = []
        for courier, awb in items:
            key = (courier.upper().strip(), awb.strip())
            if key not in seen:
                seen.add(key)
                unique.append((courier, awb))
        items = unique[:100]
        job_id = uuid.uuid4().hex[:8]
        jobs[job_id] = {"total": len(items), "working": [], "done": [], "rows": [], "finished": False}
        threading.Thread(target=run_job, args=(job_id, items), daemon=True).start()
    return render_template_string(PAGE, rows=rows, awbs=awbs_text, summary=summary, courier_summary=courier_summary, wa_text=wa_text, job_id=job_id, history=history)

@app.route("/progress/<job_id>")
def progress(job_id):
    job = jobs.get(job_id, {"total": 0, "working": [], "done": [], "finished": True})
    return jsonify({"total": job["total"], "working": job["working"], "done": job["done"], "finished": job["finished"]})

@app.route("/download")
def download():
    wb = Workbook()
    ws = wb.active
    ws.append(FIELDS)
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="F47F22")
        cell.font = Font(color="FFFFFF", bold=True)
    colors = {"Delivered": "C8E6C9", "Return": "FFCDD2", "Out For Delivery": "FFF9C4", "Received": "BBDEFB", "In Transit": "BBDEFB"}
    for r in last_rows:
        ws.append([r.get(f, "") for f in FIELDS])
        fill = colors.get(r["Status"], "EEEEEE")
        ws.cell(row=ws.max_row, column=8).fill = PatternFill("solid", fgColor=fill)
        if isinstance(r.get("Days"), int) and r["Days"] > 7 and r["Status"] != "Delivered":
            ws.cell(row=ws.max_row, column=6).fill = PatternFill("solid", fgColor="FF5252")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 18
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return Response(out.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": "attachment; filename=result.xlsx"})

if __name__ == "__main__":
    app.run(debug=True)