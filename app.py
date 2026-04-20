
from flask import Flask, render_template, request, redirect, url_for, send_file, session, flash
import os
import pandas as pd
from datetime import datetime

app = Flask(__name__)
app.secret_key = "change-this-secret-key"

UPLOAD_FOLDER = "uploads"
SYSTEMS = [
    "SAP","AD","Email","VPN","CRM","HR","ERP","NAS","BO","MES",
    "OA","Portal","BI","Payroll","EIP","DMS","WMS","POS","Helpdesk","Others"
]

USERS = {
    "admin": {"password": "Admin@123456", "role": "admin"},
    "editor": {"password": "Editor@123456", "role": "editor"},
    "viewer": {"password": "Viewer@123456", "role": "viewer"},
}

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

def ensure_system_dirs():
    for s in SYSTEMS:
        os.makedirs(os.path.join(UPLOAD_FOLDER, s), exist_ok=True)

ensure_system_dirs()

def get_role():
    return session.get("role")

def logged_in():
    return "username" in session

def can_edit():
    return get_role() in ("admin", "editor")

def can_admin():
    return get_role() == "admin"

def latest_two_files(system_name):
    path = os.path.join(UPLOAD_FOLDER, system_name)
    files = [f for f in os.listdir(path) if f.lower().endswith(".xlsx")]
    files = sorted(files)
    return files[-1] if len(files) >= 1 else None, files[-2] if len(files) >= 2 else None

def read_excel_safe(filepath):
    try:
        return pd.read_excel(filepath)
    except Exception:
        return pd.DataFrame()

def risk_summary(df_new, df_old):
    if df_new.empty:
        return {"admin_count": 0, "prev_admin_count": 0, "admin_spike": False, "new_accounts": 0, "removed_accounts": 0, "risk_level": "Low", "messages": []}

    def norm_cols(df):
        mapping = {}
        for c in df.columns:
            lc = str(c).strip().lower()
            if lc in ["中文姓名","姓名","name","user","員工姓名"]:
                mapping[c] = "name"
            elif lc in ["帳號","account","login","user id","userid"]:
                mapping[c] = "account"
            elif lc in ["權限","角色","role","permission","權限角色"]:
                mapping[c] = "role"
            elif lc in ["狀態","status"]:
                mapping[c] = "status"
        if mapping:
            df = df.rename(columns=mapping)
        return df

    df_new = norm_cols(df_new.copy())
    df_old = norm_cols(df_old.copy()) if not df_old.empty else pd.DataFrame()

    admin_count = 0
    prev_admin_count = 0
    messages = []

    if "role" in df_new.columns:
        admin_count = df_new["role"].astype(str).str.contains("admin", case=False, na=False).sum()

    if not df_old.empty and "role" in df_old.columns:
        prev_admin_count = df_old["role"].astype(str).str.contains("admin", case=False, na=False).sum()

    admin_spike = admin_count > prev_admin_count and (admin_count - prev_admin_count) >= 3
    if admin_spike:
        messages.append(f"Admin 權限由 {prev_admin_count} 增加到 {admin_count}")

    new_accounts = 0
    removed_accounts = 0
    if "account" in df_new.columns:
        new_set = set(df_new["account"].astype(str))
        old_set = set(df_old["account"].astype(str)) if (not df_old.empty and "account" in df_old.columns) else set()
        new_accounts = len(new_set - old_set)
        removed_accounts = len(old_set - new_set)

    if new_accounts >= 10:
        messages.append(f"新增帳號數偏高：{new_accounts}")
    if removed_accounts >= 10:
        messages.append(f"移除帳號數偏高：{removed_accounts}")

    risk_level = "Low"
    score = 0
    if admin_spike:
        score += 3
    if new_accounts >= 10:
        score += 2
    if removed_accounts >= 10:
        score += 2

    if score >= 4:
        risk_level = "High"
    elif score >= 2:
        risk_level = "Medium"

    return {
        "admin_count": int(admin_count),
        "prev_admin_count": int(prev_admin_count),
        "admin_spike": admin_spike,
        "new_accounts": int(new_accounts),
        "removed_accounts": int(removed_accounts),
        "risk_level": risk_level,
        "messages": messages
    }

def compare_dataframes(df_new, df_old):
    if df_new.empty:
        return pd.DataFrame()

    if df_old.empty:
        out = df_new.copy()
        out["_change_type"] = "NEW_BASELINE"
        return out

    all_cols = sorted(set(df_new.columns).union(set(df_old.columns)))
    df_new = df_new.reindex(columns=all_cols)
    df_old = df_old.reindex(columns=all_cols)
    merged = pd.concat([df_new.assign(_src="new"), df_old.assign(_src="old")], ignore_index=True)
    dup_mask = merged.duplicated(subset=all_cols, keep=False)
    diff = merged.loc[~dup_mask].copy()
    diff["_change_type"] = diff["_src"].map({"new": "ADDED_OR_CHANGED", "old": "REMOVED_OR_OLD"})
    return diff.drop(columns=["_src"], errors="ignore")

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = USERS.get(username)
        if user and user["password"] == password:
            session["username"] = username
            session["role"] = user["role"]
            return redirect(url_for("dashboard"))
        flash("登入失敗，請確認帳號密碼。")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
def root():
    if logged_in():
        return redirect(url_for("dashboard"))
    return redirect(url_for("login"))

@app.route("/dashboard")
def dashboard():
    if not logged_in():
        return redirect(url_for("login"))

    system_rows = []
    total_files = 0
    high_risk_count = 0
    total_admins = 0

    for s in SYSTEMS:
        path = os.path.join(UPLOAD_FOLDER, s)
        files = [f for f in os.listdir(path) if f.lower().endswith(".xlsx")]
        files = sorted(files)
        total_files += len(files)
        latest, previous = latest_two_files(s)
        latest_df = read_excel_safe(os.path.join(path, latest)) if latest else pd.DataFrame()
        prev_df = read_excel_safe(os.path.join(path, previous)) if previous else pd.DataFrame()
        risk = risk_summary(latest_df, prev_df)
        if risk["risk_level"] == "High":
            high_risk_count += 1
        total_admins += risk["admin_count"]
        row_count = len(latest_df) if not latest_df.empty else 0
        system_rows.append({
            "name": s,
            "latest_file": latest or "-",
            "files_count": len(files),
            "row_count": row_count,
            "risk": risk
        })

    dashboard_stats = {
        "systems": len(SYSTEMS),
        "versions": total_files,
        "high_risk_systems": high_risk_count,
        "admin_accounts": total_admins
    }

    return render_template("dashboard.html", systems=system_rows, stats=dashboard_stats, username=session.get("username"), role=session.get("role"))

@app.route("/system/<name>", methods=["GET", "POST"])
def system(name):
    if not logged_in():
        return redirect(url_for("login"))
    if name not in SYSTEMS:
        return "System not found", 404

    path = os.path.join(UPLOAD_FOLDER, name)
    os.makedirs(path, exist_ok=True)

    if request.method == "POST":
        if not can_edit():
            flash("你沒有上傳權限。")
            return redirect(url_for("system", name=name))
        file = request.files.get("file")
        if file and file.filename:
            fname = datetime.now().strftime("%Y%m%d_%H%M%S") + ".xlsx"
            file.save(os.path.join(path, fname))
            flash("上傳成功。")
            return redirect(url_for("system", name=name))

    files = [f for f in os.listdir(path) if f.lower().endswith(".xlsx")]
    files = sorted(files)
    latest, previous = latest_two_files(name)

    latest_df = read_excel_safe(os.path.join(path, latest)) if latest else pd.DataFrame()
    prev_df = read_excel_safe(os.path.join(path, previous)) if previous else pd.DataFrame()

    table_html = latest_df.head(200).to_html(classes="table table-striped table-sm", index=False) if not latest_df.empty else None
    diff_df = compare_dataframes(latest_df, prev_df)
    diff_html = diff_df.head(200).to_html(classes="table table-bordered table-sm", index=False) if not diff_df.empty else None
    risk = risk_summary(latest_df, prev_df)

    return render_template(
        "system.html",
        name=name,
        files=files[::-1],
        table_html=table_html,
        diff_html=diff_html,
        risk=risk,
        latest_file=latest,
        previous_file=previous,
        can_edit=can_edit(),
        role=session.get("role")
    )

@app.route("/download/<system>/<filename>")
def download(system, filename):
    if not logged_in():
        return redirect(url_for("login"))
    path = os.path.join(UPLOAD_FOLDER, system, filename)
    return send_file(path, as_attachment=True)

@app.route("/search")
def search():
    if not logged_in():
        return redirect(url_for("login"))

    keyword = request.args.get("q", "").strip()
    results = []
    if keyword:
        for s in SYSTEMS:
            latest, _ = latest_two_files(s)
            if not latest:
                continue
            df = read_excel_safe(os.path.join(UPLOAD_FOLDER, s, latest))
            if df.empty:
                continue
            mask = df.astype(str).apply(lambda col: col.str.contains(keyword, case=False, na=False))
            filtered = df[mask.any(axis=1)].copy()
            if not filtered.empty:
                filtered["_system"] = s
                results.append(filtered)

    final_df = pd.concat(results, ignore_index=True) if results else pd.DataFrame()
    result_html = final_df.head(300).to_html(classes="table table-striped table-sm", index=False) if not final_df.empty else None

    return render_template("search.html", keyword=keyword, result_html=result_html)

@app.route("/risk-center")
def risk_center():
    if not logged_in():
        return redirect(url_for("login"))

    rows = []
    for s in SYSTEMS:
        latest, previous = latest_two_files(s)
        latest_df = read_excel_safe(os.path.join(UPLOAD_FOLDER, s, latest)) if latest else pd.DataFrame()
        prev_df = read_excel_safe(os.path.join(UPLOAD_FOLDER, s, previous)) if previous else pd.DataFrame()
        risk = risk_summary(latest_df, prev_df)
        rows.append({"system": s, **risk})
    return render_template("risk_center.html", rows=rows)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=10000)
