import os, re, sys, json, time, ctypes, smtplib, msvcrt, subprocess
import tkinter as tk
from tkinter import messagebox, ttk
from itertools import groupby
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
import requests
from branches import BRANCHES

LOGIN = "http://10.20.0.5/rhis"
REPORT = "http://10.18.0.24:8090/rhis/birtreports"
HOME = Path(os.environ["LOCALAPPDATA"]) / "RHISDownloader"
HOME.mkdir(exist_ok=True)
LOG, STOP, LOCK, SAVED = HOME/"log.txt", HOME/"stop", HOME/"lock", HOME/"saved.json"
CONF, REMOTE = HOME/"rclone.conf", "gdrive:RHIS_Reports"
RCLONE = str(Path(getattr(sys, "_MEIPASS", ".")) / "rclone.exe")
NOWIN = 0x08000000
REPORT_LAB = "http://10.20.0.5/rhis/birtreports"
DRUG, SPONSOR = "Drug Issue and Return Detail", "Detailed Sponsor Wise Invoice"
PATIENT, LAB = "Patient Wise Consumption", "Lab Register"
REPORTS = (DRUG, SPONSOR, PATIENT, LAB)
MAIL_MODES = ("Month-wise", "Year-wise", "सिर्फ़ आख़िर में", "बंद")


def log(text):
    with LOG.open("a", encoding="utf-8") as f:
        f.write(f"{datetime.now():%d-%m %H:%M:%S}  {text}\n")


def rclone(*args):
    return subprocess.run([RCLONE, "--config", str(CONF), *args], capture_output=True,
                          text=True, encoding="utf-8", creationflags=NOWIN)


def size_on_drive(path):
    r = rclone("lsjson", path)
    items = json.loads(r.stdout or "[]") if r.returncode == 0 else []
    return items[0]["Size"] if items else 0


def mail(job, subject, body):
    try:
        m = EmailMessage()
        m["From"] = m["To"] = job["gmail"]
        m["Subject"] = subject
        m.set_content(body)
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=60) as s:
            s.login(job["gmail"], job["gpass"].replace(" ", ""))
            s.send_message(m)
    except Exception as e:
        log(f"Email नहीं गया: {e}")


def check_login(job):
    s = requests.Session()
    s.get(f"{LOGIN}/Login.jsf", timeout=60)
    r = s.post(f"{LOGIN}/j_spring_security_check", timeout=60,
               data={"j_username": job["user"], "j_password": job["pw"], "Login": "Login"})
    if not r.ok or 'name="j_password"' in r.text:
        raise RuntimeError("RHIS login fail: ID/password जाँचें")
    return s


def params(report, branch, name, a, b):
    f, t = f"{a:%d/%m/%Y}", f"{b:%d/%m/%Y}"
    if report == DRUG:
        return {"ReportFileName": "DrugIssueandReturnDetailReport.rptdesign",
                "ReportName": "Drug Issue and Return Detail Report",
                "ReportPath": "reports/his/DrugIssueandReturnDetail.jsf",
                "_reportFormat": "xls", "FromDate": f, "ToDate": t,
                "ItemId": "", "itemname": "", "branchId": branch, "Mrno": ""}
    if report == SPONSOR:
        return {"ReportFileName": "detailedsponsorwiseinvoice.rptdesign",
                "ReportName": "Detailed Sponsor Wise Invoice Report",
                "ReportPath": "reports/his/detailedsponsorWiseinvoicereport.xhtml",
                "_reportFormat": "xls", "FromDate": f, "ToDate": t,
                "sponsorId": "", "branchId": branch, "branchName": name}
    if report == PATIENT:
        empty = ("admissionFromDate admissionToDate dischargeFromDate dischargeToDate deptId "
                 "deptName storeId store mrno itemId itemName itemTypeId itemTypeName "
                 "itemCategoryId batchNo visitNo consDocId consDocName itemCategory consignment")
        return {"ReportFileName": "PatientWiseConsumption.rptdesign",
                "ReportName": "Patient Wise Consumption",
                "ReportPath": "reports/inventory/patientwiseconsumption.jsf",
                "_reportFormat": "xls", "fromDate": f, "toDate": t,
                "branchId": branch, "branchName": name, **dict.fromkeys(empty.split(), "")}
    return {"ReportFileName": "LabRegister.rptdesign", "ReportName": "Lab Register",
            "ReportPath": "reports/his/labregister.jsf", "_reportFormat": "xls",
            "fromDate": f, "toDate": t, "siteid": branch, "sitename": name,
            "laboratoryId": "", "laboratory": "", "statusId": "", "status": ""}


def fetch(session, report, name, a, b):
    query = params(report, BRANCHES[name], name, a, b)
    if report == LAB:
        r = session.get(REPORT_LAB, params=query, timeout=1800)
    else:
        r = requests.get(REPORT, params=query, timeout=1800)
    d = r.content
    head = d[:2000].lstrip().lower()
    is_page = head.startswith((b"<!doctype html", b"<html")) or (
        head.startswith(b"<?xml") and b"office:spreadsheet" not in head)
    if not r.ok or len(d) < 100 or is_page:
        text = d.decode("utf-8", "ignore")
        text = re.sub(r"(?is)<(style|script).*?</\1>|<[^>]+>", " ", text)
        text = " ".join(text.split())[:700]
        raise RuntimeError(f"Excel की जगह गलत जवाब (status {r.status_code}, "
                           f"{len(d)} bytes): {text}")
    return d


def months(start, end):
    while start <= end:
        nxt = (start.replace(day=1) + timedelta(days=32)).replace(day=1)
        yield start, min(nxt - timedelta(days=1), end)
        start = nxt


def worker():
    lock = LOCK.open("w")
    try:
        msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        return log("एक काम पहले से चल रहा है")
    job = json.loads(os.environ.pop("RHIS_JOB"))
    ctypes.windll.kernel32.SetThreadExecutionState(0x80000001)  # पीसी sleep न हो
    STOP.unlink(missing_ok=True)
    mode = job["mode"]

    def day(text):
        return datetime.strptime(text, "%d/%m/%Y").date()

    tasks = sorted((a, b, name, REPORTS.index(rep))
                   for name, (f, t) in job["units"].items()
                   for a, b in months(day(f), day(t))
                   for rep in job["reports"])

    def period(task):
        if mode == "Month-wise":
            return f"{task[0]:%m-%Y}"
        return str(task[0].year) if mode == "Year-wise" else "पूरा काम"

    ok, bad, done = 0, 0, 0
    try:
        session = check_login(job)
        log(f"Login हो गया, काम शुरू: कुल {len(tasks)} files")
        for key, group in groupby(tasks, period):
            lines, fresh = [], False
            for a, b, name, i in group:
                if STOP.exists():
                    break
                report = REPORTS[i]
                done += 1
                unit = re.sub(r"[^\w]+", "_", name).strip("_")
                stem = f"{unit}_{a:%d-%m-%Y}_to_{b:%d-%m-%Y}"
                # Drug Issue का Drive रास्ता पहले जैसा, ताकि पुरानी files दोबारा न उतरें
                folder = f"{REMOTE}/{unit}" if report == DRUG else f"{REMOTE}/{report}/{unit}"
                tag = f"{report} | {stem}"
                for attempt in (1, 2, 3):
                    local = None
                    try:
                        base = f"{folder}/{stem}"
                        if size_on_drive(base + ".xls") or size_on_drive(base + ".xlsx"):
                            log(f"[{done}/{len(tasks)}] पहले से Drive पर: {tag}")
                            lines.append(f"पहले से: {tag}")
                            ok += 1
                            break
                        log(f"[{done}/{len(tasks)}] Download हो रही है: {tag}")
                        data = fetch(session, report, name, a, b)
                        ext = ".xlsx" if data[:2] == b"PK" else ".xls"
                        local = HOME / (stem + ext)
                        local.write_bytes(data)
                        r = rclone("copyto", str(local), base + ext)
                        if r.returncode or size_on_drive(base + ext) != len(data):
                            raise RuntimeError("Upload पक्का नहीं हुआ " + r.stderr[-300:])
                        ok += 1
                        fresh = True
                        log(f"✅ Drive पर पहुँच गई: {tag}{ext}")
                        lines.append(f"✅ {tag}{ext} ({len(data)//1024} KB)")
                        break
                    except Exception as e:
                        log(f"कोशिश {attempt} fail: {e}")
                        if attempt == 3:
                            bad += 1
                            fresh = True
                            lines.append(f"❌ {tag}: {str(e)[:200]}")
                        else:
                            time.sleep(30)
                            if report == LAB:  # session expire हुआ हो तो
                                try:
                                    session = check_login(job)
                                except Exception as err:
                                    log(str(err))
                    finally:
                        if local:
                            local.unlink(missing_ok=True)
            if mode != "बंद" and fresh:
                fails = sum(x.startswith("❌") for x in lines)
                mail(job, f"RHIS {key}: {len(lines) - fails} सफल, {fails} fail", "\n".join(lines))
            if STOP.exists():
                return log("आपने काम रोक दिया")
        log(f"काम पूरा: {ok} सफल, {bad} fail")
    except Exception as e:
        log(f"❌ रुक गया: {e}")
        if mode != "बंद":
            mail(job, "❌ RHIS रुक गया", str(e)[:500])


def ui():
    root = tk.Tk()
    root.title("RHIS Downloader")
    saved = json.loads(SAVED.read_text(encoding="utf-8")) if SAVED.exists() else {}
    fields = [("user", "RHIS ID"), ("pw", "RHIS Password"), ("from", "From (DD/MM/YYYY)"),
              ("to", "To (DD/MM/YYYY)"), ("gmail", "Gmail"), ("gpass", "Gmail App Password")]
    box = {}
    for i, (key, label) in enumerate(fields):
        tk.Label(root, text=label).grid(row=i, column=0, sticky="w", padx=6)
        box[key] = tk.Entry(root, width=45, show="*" if key in ("pw", "gpass") else "")
        box[key].insert(0, saved.get(key, ""))
        box[key].grid(row=i, column=1, padx=6, pady=2)
    tabs = ttk.Notebook(root)
    tabs.grid(row=6, column=0, columnspan=2, sticky="ew", padx=6, pady=4)
    picked = {}
    for rep in REPORTS:
        page = tk.Frame(tabs)
        tabs.add(page, text=rep)
        v = picked[rep] = tk.BooleanVar(value=rep == DRUG)

        def mark(p=page, r=rep, v=v):
            tabs.tab(p, text=("✅ " if v.get() else "") + r)
        tk.Checkbutton(page, text=f"{rep} report निकालें", variable=v,
                       command=mark).pack(anchor="w", padx=8, pady=4)
        mark()

    opts = tk.Frame(root)
    opts.grid(row=11, column=0, columnspan=2, sticky="w", padx=6)
    every, unitwise = tk.BooleanVar(), tk.BooleanVar()
    tk.Checkbutton(opts, text="सभी units", variable=every,
                   command=lambda: [u[0].set(every.get()) for u in units.values()]).pack(side="left")
    tk.Checkbutton(opts, text="Unit-wise अलग date (बंद = ऊपर वाली date सब पर)",
                   variable=unitwise).pack(side="left", padx=10)
    tk.Label(opts, text="Email").pack(side="left")
    mode = ttk.Combobox(opts, values=MAIL_MODES, state="readonly", width=14)
    mode.set(saved.get("mode", "Year-wise"))
    mode.pack(side="left", padx=4)

    area = tk.Frame(root)
    area.grid(row=12, column=0, columnspan=2, padx=6, pady=4)
    canvas = tk.Canvas(area, height=150, width=640, highlightthickness=0)
    bar_y = tk.Scrollbar(area, command=canvas.yview)
    canvas.configure(yscrollcommand=bar_y.set)
    canvas.pack(side="left")
    bar_y.pack(side="left", fill="y")
    rows = tk.Frame(canvas)
    canvas.create_window(0, 0, window=rows, anchor="nw")
    rows.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Enter>", lambda e: canvas.bind_all(
        "<MouseWheel>", lambda ev: canvas.yview_scroll(-ev.delta // 120, "units")))
    canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))
    for col, head in enumerate(("Unit", "From", "To")):
        tk.Label(rows, text=head).grid(row=0, column=col, sticky="w")
    units = {}
    for i, name in enumerate(BRANCHES, 1):
        sel = tk.BooleanVar()
        tk.Checkbutton(rows, text=name, variable=sel).grid(row=i, column=0, sticky="w")
        f, t = tk.Entry(rows, width=12), tk.Entry(rows, width=12)
        f.grid(row=i, column=1, padx=2)
        t.grid(row=i, column=2, padx=2)
        units[name] = (sel, f, t)

    tk.Label(root, text="Google Client ID").grid(row=9, column=0, sticky="w", padx=6)
    tk.Label(root, text="Google Client Secret").grid(row=10, column=0, sticky="w", padx=6)
    cid, secret = tk.Entry(root, width=45), tk.Entry(root, width=45, show="*")
    cid.grid(row=9, column=1, pady=2)
    secret.grid(row=10, column=1, pady=2)
    auth = {"proc": None}
    out = HOME / "auth.txt"

    def watch(shown=False):
        text = out.read_text(encoding="utf-8", errors="ignore")
        link = re.search(r"http://127\.0\.0\.1:53682/auth\S+", text)
        if link and not shown:
            log("Browser न खुले तो यह link Chrome में डालें: " + link[0])
            shown = True
        if auth["proc"].poll() is None:
            return root.after(1000, watch, shown)
        saved_conf = CONF.read_text(encoding="utf-8") if CONF.exists() else ""
        if auth["proc"].returncode == 0 and "token" in saved_conf:
            log("✅ Google Drive जुड़ गया")
        else:
            log("❌ Drive नहीं जुड़ा: " + text[-600:])

    def drive():
        if auth["proc"] and auth["proc"].poll() is None:
            return log("Login पहले से चालू है, browser देखें")
        if not cid.get().strip() or not secret.get().strip():
            return messagebox.showerror("गलती", "नीचे Google Client ID और Secret भरें")
        log("Google login शुरू हो रहा है, एक ही बार दबाएँ")
        with out.open("w") as f:
            auth["proc"] = subprocess.Popen(
                [RCLONE, "--config", str(CONF), "config", "create", "gdrive", "drive",
                 "client_id=" + cid.get().strip(), "client_secret=" + secret.get().strip(),
                 "scope=drive.file"],
                stdin=subprocess.DEVNULL, stdout=f, stderr=f, creationflags=NOWIN)
        watch()

    def start():
        job = {k: e.get().strip() for k, e in box.items()}
        common = (job.pop("from"), job.pop("to"))
        mailing = mode.get() != "बंद"
        if not job["user"] or not job["pw"] or (mailing and not (job["gmail"] and job["gpass"])):
            return messagebox.showerror("गलती", "RHIS ID/password और Gmail के खाने भरें")
        job["mode"] = mode.get()
        job["reports"] = [r for r, v in picked.items() if v.get()]
        job["units"] = {}
        for name, (sel, f, t) in units.items():
            if not sel.get():
                continue
            span = (f.get().strip(), t.get().strip()) if unitwise.get() else common
            try:
                a, b = (datetime.strptime(x, "%d/%m/%Y") for x in span)
                if a > b:
                    raise ValueError
            except ValueError:
                return messagebox.showerror("गलती", f"तारीख सही भरें (DD/MM/YYYY):\n{name}")
            job["units"][name] = span
        if not job["reports"] or not job["units"]:
            return messagebox.showerror("गलती", "कम से कम एक report और एक unit चुनें")
        if "token" not in (CONF.read_text(encoding="utf-8") if CONF.exists() else ""):
            return messagebox.showerror("गलती", "पहले Google Drive जोड़ें")
        SAVED.write_text(json.dumps({k: job[k] for k in ("user", "gmail", "mode")},
                                    ensure_ascii=False), encoding="utf-8")
        env = dict(os.environ, RHIS_JOB=json.dumps(job), PYINSTALLER_RESET_ENVIRONMENT="1")
        # अलग process: window बंद करने पर भी चलता रहेगा
        subprocess.Popen([sys.executable, "--worker"], env=env, creationflags=0x00000208)

    bar = tk.Frame(root)
    bar.grid(row=13, column=0, columnspan=2, pady=6)
    for text, cmd in (("Google Drive जोड़ें", drive), ("शुरू करें", start), ("रोकें", STOP.touch)):
        tk.Button(bar, text=text, command=cmd, padx=10).pack(side="left", padx=4)
    view = tk.Text(root, height=6, width=80)
    view.grid(row=14, column=0, columnspan=2, padx=6, pady=6)

    def refresh():
        if LOG.exists():
            view.delete("1.0", "end")
            view.insert("end", "\n".join(LOG.read_text(encoding="utf-8").splitlines()[-100:]))
            view.see("end")
        root.after(3000, refresh)
    refresh()
    root.mainloop()

worker() if "--worker" in sys.argv else ui()
