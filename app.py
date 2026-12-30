import os, re, sys, json, time, ctypes, smtplib, msvcrt, subprocess
import tkinter as tk
from tkinter import messagebox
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


def fetch(branch, a, b):
    r = requests.get(REPORT, timeout=1800, params={
        "ReportFileName": "DrugIssueandReturnDetailReport.rptdesign",
        "ReportName": "Drug Issue and Return Detail Report",
        "ReportPath": "reports/his/DrugIssueandReturnDetail.jsf",
        "_reportFormat": "xls", "FromDate": f"{a:%d/%m/%Y}", "ToDate": f"{b:%d/%m/%Y}",
        "ItemId": "", "itemname": "", "branchId": branch, "Mrno": ""})
    d = r.content
    if not r.ok or len(d) < 100 or d[:300].lstrip().lower().startswith((b"<!doctype html", b"<html")):
        raise RuntimeError(f"Excel की जगह गलत जवाब (status {r.status_code})")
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
    start = datetime.strptime(job["from"], "%d/%m/%Y").date()
    end = datetime.strptime(job["to"], "%d/%m/%Y").date()
    ok, bad = 0, []
    try:
        check_login(job)
        log("Login हो गया, काम शुरू")
        for name in job["branches"]:
            unit = re.sub(r"[^\w]+", "_", name).strip("_")
            for a, b in months(start, end):
                if STOP.exists():
                    return log("आपने काम रोक दिया")
                stem = f"{unit}_{a:%d-%m-%Y}_to_{b:%d-%m-%Y}"
                for attempt in (1, 2, 3):
                    local = None
                    try:
                        base = f"{REMOTE}/{unit}/{stem}"
                        if size_on_drive(base + ".xls") or size_on_drive(base + ".xlsx"):
                            log(f"पहले से Drive पर: {stem}")
                            ok += 1
                            break
                        log(f"Download हो रही है: {stem}")
                        data = fetch(BRANCHES[name], a, b)
                        ext = ".xlsx" if data[:2] == b"PK" else ".xls"
                        local = HOME / (stem + ext)
                        local.write_bytes(data)
                        r = rclone("copyto", str(local), base + ext)
                        if r.returncode or size_on_drive(base + ext) != len(data):
                            raise RuntimeError("Upload पक्का नहीं हुआ " + r.stderr[-300:])
                        ok += 1
                        log(f"✅ Drive पर पहुँच गई: {stem}{ext}")
                        mail(job, f"✅ Upload: {stem}", f"{stem}{ext}\n{len(data)//1024} KB")
                        break
                    except Exception as e:
                        log(f"कोशिश {attempt} fail: {e}")
                        if attempt == 3:
                            bad.append(stem)
                            mail(job, f"❌ Fail: {stem}", str(e)[:500])
                        else:
                            time.sleep(30)
                    finally:
                        if local:
                            local.unlink(missing_ok=True)
        log(f"काम पूरा: {ok} सफल, {len(bad)} fail")
        mail(job, f"RHIS पूरा: {ok} सफल, {len(bad)} fail", "\n".join(bad) or "सब ठीक")
    except Exception as e:
        log(f"❌ रुक गया: {e}")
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
    tk.Label(root, text="Branch (एक या ज़्यादा चुनें)").grid(row=6, column=0, sticky="nw", padx=6)
    lst = tk.Listbox(root, selectmode="multiple", height=10, width=45, exportselection=False)
    lst.insert("end", *BRANCHES)
    lst.grid(row=6, column=1, padx=6)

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
        job["branches"] = [lst.get(i) for i in lst.curselection()]
        try:
            a, b = (datetime.strptime(job[k], "%d/%m/%Y") for k in ("from", "to"))
            assert a <= b and all(job.values())
        except Exception:
            return messagebox.showerror("गलती", "सारे खाने, branch और सही तारीख भरें")
        if "token" not in (CONF.read_text(encoding="utf-8") if CONF.exists() else ""):
            return messagebox.showerror("गलती", "पहले Google Drive जोड़ें")
        SAVED.write_text(json.dumps({k: job[k] for k in ("user", "gmail")}), encoding="utf-8")
        env = dict(os.environ, RHIS_JOB=json.dumps(job), PYINSTALLER_RESET_ENVIRONMENT="1")
        # अलग process: window बंद करने पर भी चलता रहेगा
        subprocess.Popen([sys.executable, "--worker"], env=env, creationflags=0x00000208)

    bar = tk.Frame(root)
    bar.grid(row=7, column=0, columnspan=2, pady=6)
    for text, cmd in (("Google Drive जोड़ें", drive), ("शुरू करें", start), ("रोकें", STOP.touch)):
        tk.Button(bar, text=text, command=cmd, padx=10).pack(side="left", padx=4)
    view = tk.Text(root, height=12, width=80)
    view.grid(row=8, column=0, columnspan=2, padx=6, pady=6)

    def refresh():
        if LOG.exists():
            view.delete("1.0", "end")
            view.insert("end", "\n".join(LOG.read_text(encoding="utf-8").splitlines()[-100:]))
            view.see("end")
        root.after(3000, refresh)
    refresh()
    root.mainloop()


worker() if "--worker" in sys.argv else ui()
