from flask import (Flask, render_template, request, redirect, url_for, session, flash,
                   send_from_directory, abort)
import pandas as pd
from datetime import datetime, timedelta
import os
import shutil
import uuid
import hmac
import secrets
import time
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from werkzeug.security import generate_password_hash, check_password_hash

# ===================== アプリ情報 =====================
APP_NAME = "Device Management Platform"
APP_VERSION = "0.0.3"
__version__ = APP_VERSION

# ===================== フォルダ位置の自動判定 =====================
# app.py が設置されているフォルダを基準にする（固定パスを使わない）
# これにより、app.py をどこに置いても、同じフォルダ直下の templates / Data_Storage を使用する
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# テンプレートフォルダ：標準の「templates」を優先し、無ければ「template」も許容する
TEMPLATE_FOLDER = os.path.join(BASE_DIR, "templates")
if not os.path.isdir(TEMPLATE_FOLDER) and os.path.isdir(os.path.join(BASE_DIR, "template")):
    TEMPLATE_FOLDER = os.path.join(BASE_DIR, "template")

DATA_STORAGE_PATH = os.path.join(BASE_DIR, "Data_Storage")

MASTER_USER_PATH = os.path.join(DATA_STORAGE_PATH, "User_Master.xlsx")
MASTER_FILE_PATH = os.path.join(DATA_STORAGE_PATH, "Equipment_Master.xlsx")
LOG_FILE_PATH = os.path.join(DATA_STORAGE_PATH, "Equipment_Status_Log.xlsx")
UPLOAD_FOLDER = os.path.join(DATA_STORAGE_PATH, "attachments")
UPLOAD_TEMP_FOLDER = os.path.join(DATA_STORAGE_PATH, "temp_attach")

# ===================== セキュリティ設定 =====================
# 【P0】Secret Key：環境変数を優先。未設定時は Data_Storage に自動生成して保存（既定キーの共有を廃止）
DEFAULT_ADMIN_PASSWORD = "88888888"
SECRET_KEY_FILE = os.path.join(DATA_STORAGE_PATH, ".flask_secret_key")

# ディレクトリ作成（存在しない場合は自動生成。secret key ファイル生成より先に実施）
os.makedirs(DATA_STORAGE_PATH, exist_ok=True)
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(UPLOAD_TEMP_FOLDER, exist_ok=True)

SECRET_KEY = os.environ.get("DMP_SECRET_KEY", "").strip()
if not SECRET_KEY:
    if os.environ.get("DMP_SECRET_KEY_REQUIRED", "0").strip().lower() in ("1", "true", "yes", "on"):
        raise RuntimeError("DMP_SECRET_KEY が未設定です（DMP_SECRET_KEY_REQUIRED=1）。環境変数を設定してください。")
    if os.path.exists(SECRET_KEY_FILE):
        try:
            with open(SECRET_KEY_FILE, "r", encoding="utf-8") as f:
                SECRET_KEY = f.read().strip()
        except Exception:
            SECRET_KEY = ""
    if not SECRET_KEY:
        SECRET_KEY = secrets.token_urlsafe(48)
        try:
            with open(SECRET_KEY_FILE, "w", encoding="utf-8") as f:
                f.write(SECRET_KEY)
            os.chmod(SECRET_KEY_FILE, 0o600)
            print(f"信息：随机 secret key を生成し保存しました -> {SECRET_KEY_FILE}")
        except Exception as e:
            print(f"警告：secret key ファイルの保存に失敗しました（{e}）。環境変数 DMP_SECRET_KEY を設定してください。")
    print("注意：環境変数 DMP_SECRET_KEY 未設定のため、保存済みの自動生成キーで起動します。")

# ===================== Flaskアプリ初期化 =====================
# app = Flask(...) と secret_key の設定は、このファイル内で「ここ1か所だけ」にしてください。
app = Flask(__name__, template_folder=TEMPLATE_FOLDER)
app.secret_key = SECRET_KEY
app.config["SECRET_KEY"] = SECRET_KEY
app.permanent_session_lifetime = timedelta(hours=1)

# 【P0/P1】Cookie・アップロード上限・CSRF の設定
HTTPS_ENABLED = os.environ.get("DMP_HTTPS", "0").strip().lower() in ("1", "true", "yes", "on")
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,          # JS から Cookie を読ませない
    SESSION_COOKIE_SECURE=HTTPS_ENABLED,   # HTTPS 運用時は True（環境変数 DMP_HTTPS=1）
    SESSION_COOKIE_SAMESITE="Lax",         # クロスサイト送信を抑制
    MAX_CONTENT_LENGTH=int(os.environ.get("DMP_MAX_UPLOAD_MB", "20")) * 1024 * 1024,
)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['UPLOAD_TEMP_FOLDER'] = UPLOAD_TEMP_FOLDER

# 【P0】アップロード許可拡張子（サーバー側で必ず検証する）
ALLOWED_UPLOAD_EXT = {".pdf", ".jpg", ".jpeg", ".png", ".docx", ".xlsx"}

# 【P1】ログイン試行制限（ブルートフォース対策）
LOGIN_MAX_ATTEMPTS = int(os.environ.get("DMP_LOGIN_MAX_ATTEMPTS", "5"))
LOGIN_LOCK_SECONDS = int(os.environ.get("DMP_LOGIN_LOCK_SECONDS", "600"))
_login_failures = {}   # key: "ユーザー名|IP" -> [失敗時刻(monotonic)]

# ===================== セキュリティ共通関数（CSRF / ログイン制限 / 入力検証） =====================
def get_csrf_token():
    """セッションに紐づく CSRF トークンを返す（無ければ生成）。"""
    token = session.get("_csrf_token")
    if not token:
        token = secrets.token_urlsafe(32)
        session["_csrf_token"] = token
    return token

def verify_csrf_token():
    token = session.get("_csrf_token", "")
    sent = (request.form.get("csrf_token") or request.headers.get("X-CSRF-Token") or "").strip()
    return bool(token) and bool(sent) and hmac.compare_digest(token, sent)

def sanitize_filename(name):
    """アップロードされたファイル名を安全な形に正規化する（日本語・中国語名は保持）。"""
    name = (name or "").replace("\\", "/")
    name = name.split("/")[-1]                                   # パス要素を除去
    name = "".join(ch for ch in name if ch.isprintable() and ch not in '<>:"|?*\x00')
    name = name.strip().strip(".")
    if not name:
        return ""
    base, ext = os.path.splitext(name)
    base = base[:100].strip()
    if not base:
        return ""
    return base + ext.lower()

def is_safe_name(name, max_len=200):
    """URL パラメータ等から受け取った名前が安全か（ディレクトリ移動・制御文字を含まないか）。"""
    if not name or len(name) > max_len:
        return False
    if name in (".", "..") or name.startswith("."):
        return False
    if any(c in name for c in ("/", "\\", "\x00")):
        return False
    return all(ch.isprintable() for ch in name)

def _login_key(username):
    return f"{username}|{request.remote_addr or ''}"

def is_login_locked(username):
    now = time.monotonic()
    key = _login_key(username)
    recent = [t for t in _login_failures.get(key, []) if now - t < LOGIN_LOCK_SECONDS]
    _login_failures[key] = recent
    return len(recent) >= LOGIN_MAX_ATTEMPTS

def register_login_failure(username):
    _login_failures.setdefault(_login_key(username), []).append(time.monotonic())

def clear_login_failures(username):
    _login_failures.pop(_login_key(username), None)

# 【P1】初期パスワードのままのユーザーは変更画面へ誘導する（仮パスワードのまま使わせない）
FORCE_PWD_CHANGE_ENDPOINTS = {"change_pwd", "logout", "static", "login"}

@app.before_request
def _security_guard():
    # ① CSRF：状態変更を伴う POST はすべてトークン必須
    if request.method == "POST" and not verify_csrf_token():
        flash("非法请求（CSRF 校验失败），请重新操作。")
        return redirect(url_for("login") if not is_authenticated() else url_for("index"))
    # ② 初期パスワードのままなら変更画面へ
    if (is_authenticated() and session.get("must_change_pwd")
            and request.method == "GET"
            and request.endpoint not in FORCE_PWD_CHANGE_ENDPOINTS):
        flash("请先修改初始密码后再使用系统。")
        return redirect(url_for("change_pwd"))

@app.context_processor
def _inject_csrf_token():
    return {"csrf_token": get_csrf_token()}

@app.after_request
def _security_headers(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    # 【V3追加】クリックジャッキング対策
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    # 【V3追加】HTML 画面の CSP（インライン CSS/JS を使用しているため 'unsafe-inline' を許可）
    if response.mimetype == "text/html":
        response.headers.setdefault(
            "Content-Security-Policy",
            "default-src 'self'; img-src 'self' data:; "
            "script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; "
            "frame-ancestors 'self'")
    return response

@app.errorhandler(413)
def _handle_too_large(e):
    limit_mb = app.config.get("MAX_CONTENT_LENGTH", 0) // (1024 * 1024)
    flash(f"文件过大，附件合计不得超过 {limit_mb} MB。")
    return redirect(url_for("index"))

# ===================== Excelフォーマット設定 =====================
EXCEL_FONT = Font(name="Microsoft YaHei", size=10)
CENTER_ALIGNMENT = Alignment(horizontal='center', vertical='center')
STATUS_OPTIONS = ["维护中", "故障中", "修理中", "改造中", "发生异常", "其他"]

# LOG列の順序（指定通り）
LOG_COLUMNS = [
    "设备编号", "设备状态", "状态开始时间", "开始时状况", "开始时操作人", "开始时附件",
    "状态结束时间", "结束时状况", "结束时操作人", "结束时附件",
    "审批人", "审批时间"
]

USER_COLUMNS = ["用户名", "密码哈希", "角色"]
ROLE_MAP = {
    "sys_admin": "系统管理员",
    "eq_admin": "设备管理员",
    "eq_staff": "设备担当者",
    "eq_user": "设备使用者"
}
EQ_USER_ALLOW_STATUS = ["故障中", "发生异常"]

# ===================== ファイル初期化共通関数 =====================
def init_excel_file(file_path, sheet_name, columns):
    if not os.path.exists(file_path):
        wb = Workbook()
        wb.remove(wb.active)
        ws = wb.create_sheet(title=sheet_name)
        for col_idx, col_name in enumerate(columns, 1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = EXCEL_FONT
            cell.alignment = CENTER_ALIGNMENT
        wb.save(file_path)
        wb.close()
    else:
        wb = load_workbook(file_path)
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            existing_headers = [ws.cell(row=1, column=col).value for col in range(1, ws.max_column+1)]
            for col_name in columns:
                if col_name not in existing_headers:
                    new_col = ws.max_column + 1
                    cell = ws.cell(row=1, column=new_col, value=col_name)
                    cell.font = EXCEL_FONT
                    cell.alignment = CENTER_ALIGNMENT
        wb.save(file_path)
        wb.close()

# ===================== ユーザーマスター初期化 =====================
def init_user_master():
    init_excel_file(MASTER_USER_PATH, "User_List", USER_COLUMNS)
    df = pd.read_excel(MASTER_USER_PATH, sheet_name="User_List", dtype=str, keep_default_na=False)
    if not df[df["用户名"] == "admin"].any().any():
        hashed_pw = generate_password_hash(DEFAULT_ADMIN_PASSWORD)
        new_row = pd.DataFrame({"用户名": ["admin"], "密码哈希": [hashed_pw], "角色": ["sys_admin"]})
        df = pd.concat([df, new_row], ignore_index=True)
        with pd.ExcelWriter(MASTER_USER_PATH, engine='openpyxl', mode='w') as writer:
            df.to_excel(writer, sheet_name="User_List", index=False)

# ===================== ログファイル初期化 =====================
def init_log_file():
    init_excel_file(LOG_FILE_PATH, "Status_Log", LOG_COLUMNS)

# ===================== ユーザー管理コア関数 =====================
def get_all_users():
    init_user_master()
    try:
        df = pd.read_excel(MASTER_USER_PATH, sheet_name="User_List", dtype=str, keep_default_na=False)
        df = df.dropna(subset=["用户名"])
        df["角色"] = df["角色"].fillna("")
        return df.to_dict('records')
    except Exception as e:
        return []

def get_user_info(username):
    users = get_all_users()
    for user in users:
        if user["用户名"] == username:
            return user["密码哈希"], user.get("角色", "")
    return None, ""

def add_user(username, password, role):
    if get_user_info(username)[0]:
        return False, "用户名已存在"
    if role not in ROLE_MAP.keys():
        return False, "无效的角色类型"
    try:
        df = pd.read_excel(MASTER_USER_PATH, sheet_name="User_List", dtype=str, keep_default_na=False)
        new_row = pd.DataFrame({
            "用户名": [username],
            "密码哈希": [generate_password_hash(password)],
            "角色": [role]
        })
        df = pd.concat([df, new_row], ignore_index=True)
        save_excel_preserve_format(df, MASTER_USER_PATH, "User_List")
        return True, f"用户添加成功"
    except Exception as e:
        return False, f"添加失败"

def delete_user(username):
    if username == "admin":
        return False, "admin用户不可删除"
    if not get_user_info(username)[0]:
        return False, "用户不存在"
    try:
        df = pd.read_excel(MASTER_USER_PATH, sheet_name="User_List", dtype=str, keep_default_na=False)
        df = df[df["用户名"] != username]
        save_excel_preserve_format(df, MASTER_USER_PATH, "User_List")
        return True, "用户删除成功"
    except Exception as e:
        return False, f"删除失败"

def change_password(username, old_password, new_password):
    hashed_pw, _ = get_user_info(username)
    if not hashed_pw or not check_password_hash(hashed_pw, old_password):
        return False, "原密码错误"
    try:
        df = pd.read_excel(MASTER_USER_PATH, sheet_name="User_List", dtype=str, keep_default_na=False)
        df.loc[df["用户名"] == username, "密码哈希"] = generate_password_hash(new_password)
        save_excel_preserve_format(df, MASTER_USER_PATH, "User_List")
        return True, "密码修改成功"
    except Exception as e:
        return False, f"修改失败"

# ===================== ログイン状態・ロール権限検証関数 =====================
def is_authenticated():
    return "username" in session and "role" in session

def get_current_role():
    return session.get("role", "") if is_authenticated() else ""

def is_sys_admin():
    return is_authenticated() and get_current_role() == "sys_admin"

def is_eq_admin():
    return is_authenticated() and get_current_role() == "eq_admin"

def is_eq_staff():
    return is_authenticated() and get_current_role() == "eq_staff"

def is_eq_user():
    return is_authenticated() and get_current_role() == "eq_user"

def has_approve_permission():
    return is_sys_admin() or is_eq_admin()

def has_log_edit_permission():
    return is_sys_admin() or is_eq_admin()

def can_start_status(status):
    role = get_current_role()
    if is_sys_admin() or is_eq_admin() or is_eq_staff():
        return True
    elif is_eq_user() and status in EQ_USER_ALLOW_STATUS:
        return True
    else:
        return False

def can_close_status():
    role = get_current_role()
    return is_sys_admin() or is_eq_admin() or is_eq_staff() or is_eq_user()

# ===================== ✅ 修正：Excel格式完全保存（字体/罫線/列宽 永久保留） =====================
def save_excel_preserve_format(df, file_path, sheet_name="Status_Log"):
    if sheet_name == "Status_Log":
        df = df.reindex(columns=LOG_COLUMNS, fill_value="")
    elif sheet_name == "User_List":
        df = df.reindex(columns=USER_COLUMNS, fill_value="")
    
    if "设备编号" in df.columns:
        df["设备编号"] = df["设备编号"].astype(str).str.strip().str.replace("Q", "").str.upper()

    wb = load_workbook(file_path)
    ws = wb[sheet_name]
    
    col_widths = {}
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        col_widths[col_letter] = ws.column_dimensions[col_letter].width

    # データ行のみ書き込み（ヘッダーに触れない）
    for row_idx, row_data in enumerate(df.values, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            # 【V3追加】数式インジェクション対策：文字列を数式として保存させない
            # （表示内容は変えず、セルの型だけを文字列に固定する）
            if isinstance(value, str) and value.startswith("="):
                cell.data_type = "s"

    # 列幅復元
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    # セルフォーマット + 【追加】自動改行 + 行高自動調整
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            # 罫線
            cell.border = Border(left=Side(style='thin'),right=Side(style='thin'),top=Side(style='thin'),bottom=Side(style='thin'))
            cell.font = EXCEL_FONT
            # ✅ 追加：セル内自動改行
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        # ✅ 追加：行の高さを自動調整
        ws.row_dimensions[cell.row].auto_size = True

    wb.save(file_path)
    wb.close()

# ===================== 設備管理コア関数 =====================
# 修正：開始時状況・添付ファイルを追加で返す
def check_unfinished(equipment_id):
    init_log_file()
    target_id = str(equipment_id).strip().replace("Q", "").upper()
    try:
        df = pd.read_excel(LOG_FILE_PATH, sheet_name="Status_Log", dtype={"设备编号": str}, keep_default_na=False)
    except Exception as e:
        return False, "", "", ""
    if df.empty:
        return False, "", "", ""
    
    df["设备编号"] = df["设备编号"].astype(str).str.strip().str.replace("Q", "").str.upper()
    df["状态结束时间"] = df["状态结束时间"].astype(str).str.strip()

    # 未終了のレコードを検索
    mask = (df["设备编号"] == target_id) & (df["状态结束时间"] == "")
    if len(df[mask]) == 0:
        return False, "", "", ""
    
    # 開始時情報を取得
    unfinished_status = df.loc[mask, "设备状态"].values[0]
    start_detail = df.loc[mask, "开始时状况"].values[0]
    start_attach = df.loc[mask, "开始时附件"].values[0]
    
    return True, unfinished_status, start_detail, start_attach

# 【新增】获取所有未完了设备列表（重複排除）
def get_all_unfinished_equipment():
    init_log_file()
    unfinished_list = []
    eq_ids, eq_id_to_name = get_valid_equipment_ids()
    
    try:
        df = pd.read_excel(LOG_FILE_PATH, sheet_name="Status_Log", dtype={"设备编号": str}, keep_default_na=False)
        df = df.fillna("")
        df["设备编号"] = df["设备编号"].astype(str).str.strip().str.replace("Q", "").str.upper()
        df["状态结束时间"] = df["状态结束时间"].astype(str).str.strip()
        
        # 筛选未完了记录 + 重複排除（同一设备只保留1条）
        mask = df["状态结束时间"] == ""
        unfinished_df = df[mask].drop_duplicates(subset=["设备编号"], keep="last")
        
        for _, row in unfinished_df.iterrows():
            eq_id = row["设备编号"]
            unfinished_list.append({
                "equipment_id": eq_id,
                "equipment_name": eq_id_to_name.get(eq_id, "未知设备"),
                "status": row["设备状态"],
                "start_time": row["状态开始时间"],
                "start_operator": row["开始时操作人"]
            })
    except FileNotFoundError:
        # ログファイルが存在しない場合の対応
        print("设备状态日志文件不存在，暂无未完了设备")
    except Exception as e:
        print(f"获取未完了设备列表失败：{str(e)}")
    
    return unfinished_list

def get_valid_equipment_ids():
    valid_ids = []
    eq_id_to_name = {}
    try:
        df_master = pd.read_excel(MASTER_FILE_PATH, sheet_name="Master_List", dtype={"设备编号": str}, keep_default_na=False)
        df_master = df_master.dropna(subset=["设备编号", "设备名称"])
        df_master["设备编号_str"] = df_master["设备编号"].astype(str).str.strip().str.replace("Q", "").str.upper()
        valid_ids = df_master["设备编号_str"].tolist()
        eq_id_to_name = dict(zip(df_master["设备编号_str"], df_master["设备名称"]))
    except Exception as e:
        pass
    return valid_ids, eq_id_to_name

def save_temp_attach(files):
    """【P0】アップロードを安全に保存する：ファイル名の正規化＋拡張子のサーバー側検証＋保存先の限定"""
    temp_dir = str(uuid.uuid4())
    temp_dir_path = os.path.join(app.config['UPLOAD_TEMP_FOLDER'], temp_dir)
    os.makedirs(temp_dir_path, exist_ok=True)
    success_files = []
    rejected_files = []
    for file in files:
        if not file or file.filename == "":
            continue
        safe_name = sanitize_filename(file.filename)          # パス要素・危険文字を除去
        ext = os.path.splitext(safe_name)[1].lower()
        if not safe_name or ext not in ALLOWED_UPLOAD_EXT:
            rejected_files.append(file.filename)               # 拡張子はサーバー側で判定
            continue
        file_path = os.path.join(temp_dir_path, safe_name)
        # 念のため：保存先が一時フォルダ内に収まっていることを確認
        if os.path.dirname(os.path.abspath(file_path)) != os.path.abspath(temp_dir_path):
            rejected_files.append(file.filename)
            continue
        file.save(file_path)
        success_files.append(safe_name)
    return temp_dir, success_files, rejected_files

def move_temp_attach(temp_dir, equipment_id):
    temp_dir_path = os.path.join(app.config['UPLOAD_TEMP_FOLDER'], temp_dir)
    target_dir = os.path.join(app.config['UPLOAD_FOLDER'], str(equipment_id))
    # 【V3追加】保存先が attachments 配下に収まっていることを確認（任意フォルダ書込の防止）
    upload_root = os.path.abspath(app.config['UPLOAD_FOLDER'])
    if os.path.dirname(os.path.abspath(target_dir)) != upload_root:
        raise ValueError("invalid equipment id")
    os.makedirs(target_dir, exist_ok=True)
    success_files = []
    if os.path.exists(temp_dir_path):
        for file_name in os.listdir(temp_dir_path):
            if not is_safe_name(file_name):                     # 念のため再検証
                continue
            temp_file = os.path.join(temp_dir_path, file_name)
            target_file = os.path.join(target_dir, file_name)
            if not os.path.exists(target_file):
                shutil.move(temp_file, target_file)
                success_files.append(file_name)
        shutil.rmtree(temp_dir_path)
    return success_files

def delete_temp_attach(temp_dir):
    temp_dir_path = os.path.join(app.config['UPLOAD_TEMP_FOLDER'], temp_dir)
    if os.path.exists(temp_dir_path):
        shutil.rmtree(temp_dir_path)

# ===================== 手動承認用コア関数 =====================
def get_all_logs():
    init_log_file()
    try:
        df = pd.read_excel(LOG_FILE_PATH, sheet_name="Status_Log", dtype={"设备编号": str}, keep_default_na=False)
        df = df.fillna("")
        return df.to_dict('records')
    except Exception as e:
        return []

def approve_log(row_index):
    if not has_approve_permission():
        return False, "权限不足"
    try:
        df = pd.read_excel(LOG_FILE_PATH, sheet_name="Status_Log", dtype={"设备编号": str}, keep_default_na=False)
        row_idx = int(row_index)
        if row_idx < 0 or row_idx >= len(df):
            return False, "记录不存在"
        if df.loc[row_idx, "审批人"] != "":
            return False, "已审批"
        if df.loc[row_idx, "状态结束时间"] == "":
            return False, "状态未结束"
        
        df.loc[row_idx, "审批人"] = session["username"]
        df.loc[row_idx, "审批时间"] = datetime.now().strftime("%Y/%m/%d %H:%M")
        save_excel_preserve_format(df, LOG_FILE_PATH)
        return True, "审批成功"
    except Exception as e:
        return False, f"审批失败"

# ===================== ルーティング：ログイン/ログアウト =====================
@app.route("/login", methods=["GET", "POST"])
def login():
    init_user_master()
    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""

        # 【P1】ログイン試行制限（一定回数失敗でロック）
        if username and is_login_locked(username):
            flash(f"登录失败次数过多，请 {LOGIN_LOCK_SECONDS // 60} 分钟后重试。")
            return render_template("login.html")

        hashed_pw, role = get_user_info(username) if username else (None, "")
        if hashed_pw and check_password_hash(hashed_pw, password):
            clear_login_failures(username)
            session.clear()                      # セッション固定攻撃対策（ログイン時に作り直す）
            session["username"] = username
            session["role"] = role
            # 【P1】初期パスワードのままか判定（ハッシュ照合のみ、平文は保持しない）
            session["must_change_pwd"] = check_password_hash(hashed_pw, DEFAULT_ADMIN_PASSWORD)
            get_csrf_token()                     # 新しい CSRF トークンを発行
            if is_sys_admin():
                return redirect(url_for("user_manage"))
            return redirect(url_for("index"))

        register_login_failure(username)
        flash("用户名或密码错误")
    # 【P1】ユーザー名の一覧は表示しない（ユーザー列挙の防止）
    return render_template("login.html")

@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    for temp_dir in os.listdir(app.config['UPLOAD_TEMP_FOLDER']):
        shutil.rmtree(os.path.join(app.config['UPLOAD_TEMP_FOLDER'], temp_dir), ignore_errors=True)
    return redirect(url_for("login"))

# ===================== ルーティング：ユーザー管理 =====================
@app.route("/user_manage")
def user_manage():
    if not is_authenticated():
        return redirect(url_for("login"))
    users = get_all_users() if is_sys_admin() else []
    return render_template(
        "user_manage.html", 
        users=users, 
        current_user=session["username"], 
        current_role=get_current_role(),
        is_sys_admin=is_sys_admin(),
        ROLE_MAP=ROLE_MAP
    )

# ===================== ルーティング：パスワード変更（独立画面） =====================
@app.route("/change_pwd", methods=["GET", "POST"])
def change_pwd():
    # ログイン確認
    if not is_authenticated():
        return redirect(url_for("login"))
    # GET：画面表示
    if request.method == "GET":
        return render_template("change_pwd.html", 
                             current_user=session["username"],
                             current_role=get_current_role(),
                             ROLE_MAP=ROLE_MAP)
    # POST：パスワード変更処理
    old_pwd = request.form.get("old_password").strip()
    new_pwd = request.form.get("new_password").strip()
    confirm_pwd = request.form.get("confirm_password").strip()
    # 入力チェック
    if not old_pwd or not new_pwd or new_pwd != confirm_pwd:
        flash("密码输入错误，请确认新密码两次输入一致")
        return redirect(url_for("change_pwd"))
    # 【P1】簡易パスワードポリシー（長さ・初期パスワード流用の禁止）
    if len(new_pwd) < 8 or new_pwd == DEFAULT_ADMIN_PASSWORD:
        flash("新密码至少 8 位，且不得使用初始密码。")
        return redirect(url_for("change_pwd"))
    # パスワード変更実行
    success, msg = change_password(session["username"], old_pwd, new_pwd)
    if success:
        session["must_change_pwd"] = False          # 初期パスワード状態を解除
    flash(msg)
    return redirect(url_for("change_pwd"))

@app.route("/add_user", methods=["POST"])
def add_user_route():
    if not is_sys_admin():
        flash("权限不足")
        return redirect(url_for("user_manage"))
    username = request.form.get("username").strip()
    password = request.form.get("password").strip()
    role = request.form.get("role").strip()
    if not username or not password or not role:
        flash("所有项不能为空")
        return redirect(url_for("user_manage"))
    # 【P1】簡易パスワードポリシー
    if len(password) < 8 or password == DEFAULT_ADMIN_PASSWORD:
        flash("密码至少 8 位，且不得使用初始密码。")
        return redirect(url_for("user_manage"))
    success, msg = add_user(username, password, role)
    flash(msg)
    return redirect(url_for("user_manage"))

# 【P1】ユーザー削除は POST のみ（GET リンクによる誤操作・CSRF を防止）
@app.route("/delete_user/<username>", methods=["POST"])
def delete_user_route(username):
    if not is_sys_admin():
        flash("权限不足")
        return redirect(url_for("user_manage"))
    if username == session.get("username"):
        flash("无法删除当前用户")
        return redirect(url_for("user_manage"))
    success, msg = delete_user(username)
    flash(msg)
    return redirect(url_for("user_manage"))

@app.route("/change_password", methods=["POST"])
def change_password_route():
    if not is_authenticated():
        return redirect(url_for("login"))
    current_user = session["username"]
    old_pw = request.form.get("old_password").strip()
    new_pw = request.form.get("new_password").strip()
    confirm_pw = request.form.get("confirm_password").strip()
    if not old_pw or not new_pw or new_pw != confirm_pw:
        flash("密码输入错误")
        return redirect(url_for("user_manage"))
    if len(new_pw) < 8 or new_pw == DEFAULT_ADMIN_PASSWORD:
        flash("新密码至少 8 位，且不得使用初始密码。")
        return redirect(url_for("user_manage"))
    success, msg = change_password(current_user, old_pw, new_pw)
    if success:
        session["must_change_pwd"] = False
    flash(msg)
    return redirect(url_for("user_manage"))

# ===================== ルーティング：設備管理 =====================
@app.route('/')
def index():
    if not is_authenticated():
        return redirect(url_for("login"))
    
    equipment_ids, eq_id_to_name = get_valid_equipment_ids()
    eq_unfinished_map = {}
    eq_unfinished_status = {}
    # 追加：開始時状況・添付ファイルを格納
    eq_start_detail = {}
    eq_start_attach = {}
    
    for eq_id in equipment_ids:
        # 変更：4つの値を受け取る
        has_unfin, status, start_detail, start_attach = check_unfinished(eq_id)
        eq_unfinished_map[eq_id] = has_unfin
        eq_unfinished_status[eq_id] = status
        eq_start_detail[eq_id] = start_detail
        eq_start_attach[eq_id] = start_attach

    form_data = session.get("form_data", {})
    file_names = form_data.pop("success_files", [])
    session["form_data"] = form_data
    session["file_names"] = file_names

    # 【v0.0.3】設備ごとの付帯情報を JS 用の辞書として渡す
    #（datalist の option は value のみにし、ブラウザ標準の部分一致絞り込みを確実に効かせる）
    eq_meta = {
        eq: {
            "name": eq_id_to_name.get(eq, ""),
            "unfin": bool(eq_unfinished_map.get(eq)),
            "status": eq_unfinished_status.get(eq, ""),
            "detail": eq_start_detail.get(eq, ""),
            "attach": eq_start_attach.get(eq, ""),
        }
        for eq in equipment_ids
    }

    return render_template(
        "index.html",
        equipment_ids=equipment_ids,
        eq_id_to_name=eq_id_to_name,
        eq_meta=eq_meta,
        status_options=STATUS_OPTIONS,
        eq_unfinished_map=eq_unfinished_map,
        eq_unfinished_status=eq_unfinished_status,
        # 追加：テンプレートに渡す
        eq_start_detail=eq_start_detail,
        eq_start_attach=eq_start_attach,
        current_user=session["username"],
        current_role=get_current_role(),
        form_data=form_data,
        file_names=file_names,
        is_eq_user=is_eq_user(),
        EQ_USER_ALLOW_STATUS=EQ_USER_ALLOW_STATUS,
        can_close_status=can_close_status(),
        has_approve_permission=has_approve_permission(),
        ROLE_MAP=ROLE_MAP
    )

# 【新增】未完了设备列表页面
@app.route('/unfinished_list')
def unfinished_list():
    if not is_authenticated():
        return redirect(url_for("login"))
    
    # 全登録者がリストを閲覧可能（維持）
    unfinished_equipment = get_all_unfinished_equipment()
    
    return render_template(
        "unfinished_list.html",
        unfinished_equipment=unfinished_equipment,
        current_user=session["username"],
        current_role=get_current_role(),
        ROLE_MAP=ROLE_MAP,
        has_approve_permission=has_approve_permission(),
        is_sys_admin=is_sys_admin(),
        # ===== 修正箇所：既存の権限関数を直接渡す（シンプルで確実） =====
        can_close_status=can_close_status()
    )

@app.route("/confirm", methods=["POST"])
def confirm():
    if not is_authenticated():
        return redirect(url_for("login"))
    
    # 【v0.0.3】部分入力による手入力を許可したため、正規化は「大文字化→Q除去」の順で行う
    equipment_id = str(request.form.get("equipment_id", "")).strip().upper().replace("Q", "")
    status = request.form.get("status", "").strip()
    form_mode = request.form.get("form_mode", "new").strip()
    start_detail = request.form.get("start_detail", "").strip()  # 画面から入力された開始時状況
    end_detail = request.form.get("end_detail", "").strip()
    current_user = session["username"]

    # ===== 追加：設備使用者の操作制限ロジック START =====
    if is_eq_user():
        # 未完了状態の確認（戻り値：有無, 未完了状態名, 開始状況, 開始添付）
        has_unfin, unfin_status, start_detail_log, start_attach_log = check_unfinished(equipment_id)
        if has_unfin:
            # ケース1：未完了状態が「发生异常」の場合
            if unfin_status == "发生异常":
                status = "故障中"  # 状態を「故障中」に固定
                start_detail = start_detail_log  # 状況入力欄に開始時状況を代入
            # ケース2：未完了状態が「发生异常以外」の場合
            else:
                flash("该设备存在非异常的未完成状态，无法输入，请确认！")
                return redirect(url_for("index"))  # 初期画面にリダイレクト
    # ===== 追加：設備使用者の操作制限ロジック END =====

    if form_mode == "new" and not can_start_status(status):
        flash(f"权限不足，仅可选择故障中/异常发生")
        return redirect(url_for("index"))
    if form_mode == "close" and not can_close_status():
        flash("权限不足，无法结束状态")
        return redirect(url_for("index"))

    # 【V3追加】設備番号は設備マスタに存在するもののみ受け付ける（任意パス書込の防止）
    valid_ids, eq_id_to_name = get_valid_equipment_ids()
    if equipment_id not in valid_ids:
        flash("设备编号不存在，请确认后重新输入。")
        return redirect(url_for("index"))
    equipment_name = eq_id_to_name.get(equipment_id, "")

    # 【V3追加】状態は許可値のみ受け付ける（終了時のみ「変更なし」=空を許可）
    allowed_status = STATUS_OPTIONS + ([""] if form_mode == "close" else [])
    if status not in allowed_status:
        flash("设备状态无效，请重新选择。")
        return redirect(url_for("index"))
    
    # 【v0.0.3】未完成状態がある設備への「開始状態登録」はサーバー側でも禁止する
    #（画面のボタン無効化だけでは、Enter 送信や直接 POST で回避できるため）
    # ロールによる例外は設けない。状態変更は「结束 / 变更状态」（= form_mode=close）から行う
    unfin_exists, unfin_status_now, _, _ = check_unfinished(equipment_id)
    if form_mode == "new" and unfin_exists:
        flash("该设备已有未完成的状态，无法进行开始状态登记。请使用「结束 / 变更状态」。")
        return redirect(url_for("index"))
    # 【v0.0.3】未完成状態が無い設備への「終了 / 変更」はサーバー側でも禁止する
    #（画面のボタン無効化だけでは、Enter 送信や直接 POST で回避できるため）
    if form_mode == "close" and not unfin_exists:
        flash("该设备没有未完成的状态，无法进行结束 / 变更状态。请使用「开始状态登记」。")
        return redirect(url_for("index"))

    # ✅ 修正：開始モードのときは、画面からの入力値を優先する
    if form_mode == "new":
        has_unfinished = False
        old_status = ""
        # start_detail は画面からの値を使う（上書きしない）
    else:
        has_unfinished, old_status, start_detail_from_log, start_attach_from_log = check_unfinished(equipment_id)

    attachments = request.files.getlist('attachments')
    temp_dir, success_files, rejected_files = save_temp_attach(attachments)
    if rejected_files:
        flash("以下文件因类型不允许或文件名不安全被拒绝：" + "、".join(rejected_files)
              + "（允许类型：PDF / JPG / PNG / DOCX / XLSX）")

    form_data = {
        "equipment_id": equipment_id,
        "equipment_name": equipment_name,
        "status": status,
        "form_mode": form_mode,
        "start_detail": start_detail,   # ✅ 正しく画面の値を保存
        "end_detail": end_detail,
        "old_status": old_status,
        "has_unfinished": has_unfinished,
        "temp_dir": temp_dir,
        "success_files": success_files,
        "current_user": current_user
    }
    session["form_data"] = form_data

    return render_template("confirm.html", form_data=form_data, ROLE_MAP=ROLE_MAP)

@app.route("/save_confirm", methods=["POST"])
def save_confirm():
    if not is_authenticated():
        return redirect(url_for("login"))
    
    form_data = session.get("form_data", {})
    if not form_data:
        flash("数据错误，请重新输入")
        return redirect(url_for("index"))

    equipment_id = form_data["equipment_id"]
    status = form_data["status"]
    form_mode = form_data["form_mode"]
    start_detail = form_data["start_detail"]
    end_detail = form_data["end_detail"]
    old_status = form_data["old_status"]
    temp_dir = form_data["temp_dir"]
    current_user = form_data["current_user"]
    success_files = move_temp_attach(temp_dir, equipment_id)
    attach_str = "\n".join(success_files)  # 改行で添付ファイル記録
    current_time = datetime.now().strftime("%Y/%m/%d %H:%M")

    approve_person = ""
    approve_time = ""

    init_log_file()
    try:
        if form_mode == "new" and not form_data["has_unfinished"]:
            new_row = {
                "设备编号": equipment_id,
                "设备状态": status,
                "状态开始时间": current_time,
                "开始时状况": start_detail,
                "开始时操作人": current_user,
                "开始时附件": attach_str,
                "状态结束时间": "",
                "结束时状况": "",
                "结束时操作人": "",
                "结束时附件": "",
                "审批人": approve_person,
                "审批时间": approve_time
            }
            df_existing = pd.read_excel(LOG_FILE_PATH, sheet_name="Status_Log", dtype={"设备编号": str}, keep_default_na=False)
            df_combined = pd.concat([df_existing, pd.DataFrame([new_row])], ignore_index=True)
            save_excel_preserve_format(df_combined, LOG_FILE_PATH)

        elif form_mode == "close" and form_data["has_unfinished"]:
            df = pd.read_excel(LOG_FILE_PATH, sheet_name="Status_Log", dtype={"设备编号": str}, keep_default_na=False)
            df["设备编号"] = df["设备编号"].astype(str).str.strip().str.replace("Q", "").str.upper()
            df["状态结束时间"] = df["状态结束时间"].astype(str).str.strip()
            mask = (df["设备编号"] == equipment_id) & (df["状态结束时间"] == "")
            if not df[mask].empty:
                idx = df[mask].index[0]
                # ✅ 修正1：故障中終了時の添付ファイルを記録（必須）
                df.loc[idx, "状态结束时间"] = current_time
                df.loc[idx, "结束时操作人"] = current_user
                df.loc[idx, "结束时附件"] = attach_str  # 終了時添付を追加
                df.loc[idx, "审批人"] = approve_person
                df.loc[idx, "审批时间"] = approve_time

                # 状態を変更して記録する場合（故障中→修正中）
                if status != old_status and status != "":
                    # 【v0.0.3】「変更前→変更後」の下に、変更時の状況（结束时状况の入力内容）を記録する
                    # 変更状態だけでは変更時の状況が確認できないため、1行目=状態遷移／2行目=変更時の状況 とする
                    change_detail = f"{old_status}→{status}"
                    end_detail_clean = (end_detail or "").replace("\r\n", "\n").replace("\r", "\n").strip()
                    if end_detail_clean:
                        change_detail = change_detail + "\n" + end_detail_clean
                    df.loc[idx, "结束时状况"] = change_detail
                    # ✅ 修正2：修正中開始時の添付ファイルを記録
                    new_row = {
                        "设备编号": equipment_id,
                        "设备状态": status,
                        "状态开始时间": current_time,
                        "开始时状况": change_detail,
                        "开始时操作人": current_user,
                        "开始时附件": attach_str,  # 新規開始時添付を追加
                        "状态结束时间": "",
                        "结束时状况": "",
                        "结束时操作人": "",
                        "结束时附件": "",
                        "审批人": approve_person,
                        "审批时间": approve_time
                    }
                    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
                else:
                    df.loc[idx, "结束时状况"] = end_detail
                    df.loc[idx, "结束时附件"] = attach_str  # 状態変更なしの場合も添付記録

            save_excel_preserve_format(df, LOG_FILE_PATH)

        session.pop("form_data", None)
        return render_template("success.html", current_user=current_user, current_role=get_current_role(), ROLE_MAP=ROLE_MAP)
    except Exception as e:
        delete_temp_attach(temp_dir)
        flash(f"保存失败：{str(e)}")
        return redirect(url_for("index"))

@app.route("/cancel_confirm", methods=["POST"])
def cancel_confirm():
    if not is_authenticated():
        return redirect(url_for("login"))
    
    form_data = session.get("form_data", {})
    if form_data and "temp_dir" in form_data:
        delete_temp_attach(form_data["temp_dir"])
    return redirect(url_for("index"))

# ===================== ルーティング：手動承認機能 =====================
@app.route("/approve_list")
def approve_list():
    if not is_authenticated():
        return redirect(url_for("login"))
    if not has_approve_permission():
        flash("权限不足")
        return redirect(url_for("index"))
    
    logs = get_all_logs()
    _, eq_id_to_name = get_valid_equipment_ids()
    return render_template(
        "approve_list.html",
        logs=logs,
        eq_id_to_name=eq_id_to_name,
        current_user=session["username"],
        current_role=get_current_role(),
        ROLE_MAP=ROLE_MAP
    )

# 【P1】承認は POST のみ（URL クリックで承認が実行される状態を廃止）
@app.route("/approve/<int:row_index>", methods=["POST"])
def approve_route(row_index):
    if not is_authenticated() or not has_approve_permission():
        flash("权限不足")
        return redirect(url_for("index"))
    
    success, msg = approve_log(row_index)
    flash(msg)
    return redirect(url_for("approve_list"))

# ===================== ルーティング：添付ファイルダウンロード =====================
@app.route('/attachments/<eq_id>/<filename>')
def get_attachment(eq_id, filename):
    # 【P0】ログイン必須
    if not is_authenticated():
        flash("请先登录后再查看附件。")
        return redirect(url_for("login"))
    # 【P0】設備番号・ファイル名の妥当性検証（パス移動・制御文字を拒否）
    if not is_safe_name(eq_id, 50) or not is_safe_name(filename):
        abort(404)
    target_file = os.path.join(app.config['UPLOAD_FOLDER'], eq_id, filename)
    if not os.path.isfile(target_file):
        abort(404)
    # 【P0】ブラウザ内表示（inline）を禁止し、常にダウンロードとして返す
    resp = send_from_directory(app.config['UPLOAD_FOLDER'], f"{eq_id}/{filename}",
                               as_attachment=True, download_name=filename)
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Content-Security-Policy"] = "default-src 'none'; sandbox"
    return resp

# ===================== ルーティング：承認詳細確認画面（追加） =====================
@app.route('/approve_detail/<int:row_index>')
def approve_detail(row_index):
    if not is_authenticated() or not has_approve_permission():
        flash("权限不足")
        return redirect(url_for("index"))
    
    # 全ログを取得し、指定行のデータを抽出
    logs = get_all_logs()
    if row_index < 0 or row_index >= len(logs):
        flash("记录不存在")
        return redirect(url_for("approve_list"))
    
    log_data = logs[row_index]
    _, eq_id_to_name = get_valid_equipment_ids()

    return render_template(
        "approve_detail.html",
        log_data=log_data,
        eq_name=eq_id_to_name.get(log_data["设备编号"], "未知设备"),
        row_index=row_index,
        current_user=session["username"],
        current_role=get_current_role(),
        ROLE_MAP=ROLE_MAP
    )

# ===================== 設定の安全確認（多重初期化・設定漏れ対策） =====================
# 万一 app が複数回生成された場合でも、secret_key / セッション設定が失われないようにする
if not app.secret_key:
    app.secret_key = SECRET_KEY
    app.config["SECRET_KEY"] = SECRET_KEY
if app.config.get("PERMANENT_SESSION_LIFETIME") is None:
    app.permanent_session_lifetime = timedelta(hours=1)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['UPLOAD_TEMP_FOLDER'] = UPLOAD_TEMP_FOLDER

# ===================== アプリ起動 =====================
if __name__ == "__main__":
    # 【P0】既定はローカルバインド＋デバッグ無効（外部公開時は必ず環境変数で調整）
    HOST = os.environ.get("DMP_HOST", "127.0.0.1")
    PORT = int(os.environ.get("DMP_PORT", "5000"))
    DEBUG = os.environ.get("DMP_DEBUG", "0").strip().lower() in ("1", "true", "yes", "on")

    # 【P1】HTTPS を直接終端する場合（証明書を指定）
    SSL_CERT = os.environ.get("DMP_SSL_CERT", "").strip()
    SSL_KEY = os.environ.get("DMP_SSL_KEY", "").strip()
    SSL_CONTEXT = (SSL_CERT, SSL_KEY) if SSL_CERT and SSL_KEY else None
    if SSL_CONTEXT:
        app.config["SESSION_COOKIE_SECURE"] = True   # HTTPS 時は Secure Cookie を強制

    # 起動時に使用フォルダを表示（設置場所の確認用）
    print(f"{APP_NAME} v{APP_VERSION}")
    print(f"アプリ設置フォルダ (BASE_DIR)      : {BASE_DIR}")
    print(f"テンプレートフォルダ (templates)   : {TEMPLATE_FOLDER}")
    print(f"データ保存フォルダ (Data_Storage)  : {DATA_STORAGE_PATH}")
    print(f"待受: {HOST}:{PORT} / debug={DEBUG} / HTTPS={'有効' if SSL_CONTEXT else '無効'}")
    if HOST == "0.0.0.0":
        print("警告：すべてのネットワークインターフェースで待受しています。外部公開時は HTTPS とアクセス制限を併用してください。")
    if DEBUG:
        print("警告：デバッグモードが有効です。本番・外部公開時は DMP_DEBUG=0 にしてください。")
    if not os.path.isdir(TEMPLATE_FOLDER):
        print("警告：templates フォルダが見つかりません。app.py と同じ階層に templates フォルダを配置してください。")
    if not os.path.exists(MASTER_FILE_PATH):
        print("警告：Data_Storage/Equipment_Master.xlsx が見つかりません。sample フォルダからコピーして配置してください。")

    init_user_master()
    init_log_file()
    app.run(host=HOST, port=PORT, debug=DEBUG, ssl_context=SSL_CONTEXT)
