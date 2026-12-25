#!/usr/bin/env python3
"""
Manuscript Humanizer — Web (Flask on Render)
No Streamlit. Full feature parity with desktop + login + subscriptions.
"""
from __future__ import annotations

import hashlib
import hmac
import io
import json
import os
import secrets
import sys
import tempfile
import traceback
import types
from datetime import datetime, timedelta
from functools import wraps
from pathlib import Path

from flask import (
    Flask,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)

# ---------------------------------------------------------------------------
# Paths & headless stubs (desktop GUI not needed on Render)
# ---------------------------------------------------------------------------
APP_DIR = Path(__file__).resolve().parent
# Also consider process cwd and common Render layout
_PATH_CANDIDATES = [
    APP_DIR,
    Path.cwd(),
    Path(os.environ.get("RENDER_SRC_ROOT", "") or ""),
    APP_DIR.parent,
]
for _p in _PATH_CANDIDATES:
    try:
        if _p and _p.is_dir():
            s = str(_p.resolve())
            if s not in sys.path:
                sys.path.insert(0, s)
    except Exception:
        pass

_env = APP_DIR / ".env"
if _env.is_file():
    for line in _env.read_text(encoding="utf-8", errors="ignore").splitlines():
        if "=" in line and not line.strip().startswith("#"):
            k, _, v = line.partition("=")
            os.environ.setdefault(k.strip(), v.strip())


def _install_gui_stubs():
    if "customtkinter" not in sys.modules:
        try:
            import customtkinter  # noqa: F401
        except Exception:
            ctk = types.ModuleType("customtkinter")

            class _Dummy:
                def __init__(self, *a, **k):
                    pass

                def __call__(self, *a, **k):
                    return self

                def __getattr__(self, name):
                    return _Dummy()

            for name in (
                "CTk", "CTkFrame", "CTkLabel", "CTkButton", "CTkEntry", "CTkTextbox",
                "CTkOptionMenu", "CTkCheckBox", "CTkRadioButton", "CTkScrollableFrame",
                "CTkTabview", "CTkSlider", "CTkProgressBar", "CTkSwitch",
            ):
                setattr(ctk, name, _Dummy)
            ctk.CTkFont = lambda *a, **k: None
            ctk.StringVar = lambda *a, **k: types.SimpleNamespace(get=lambda: "", set=lambda *a, **k: None)
            ctk.BooleanVar = lambda *a, **k: types.SimpleNamespace(get=lambda: False, set=lambda *a, **k: None)
            ctk.IntVar = lambda *a, **k: types.SimpleNamespace(get=lambda: 0, set=lambda *a, **k: None)
            ctk.set_appearance_mode = lambda *a, **k: None
            ctk.set_default_color_theme = lambda *a, **k: None
            sys.modules["customtkinter"] = ctk
    if "tkinter" not in sys.modules:
        try:
            import tkinter  # noqa: F401
        except Exception:
            tk = types.ModuleType("tkinter")
            tk.filedialog = types.SimpleNamespace(
                askopenfilename=lambda *a, **k: "",
                asksaveasfilename=lambda *a, **k: "",
                askopenfilenames=lambda *a, **k: (),
            )
            tk.messagebox = types.SimpleNamespace(
                showinfo=lambda *a, **k: None,
                showerror=lambda *a, **k: None,
                showwarning=lambda *a, **k: None,
                askyesno=lambda *a, **k: False,
            )
            sys.modules["tkinter"] = tk
            sys.modules["tkinter.filedialog"] = tk.filedialog
            sys.modules["tkinter.messagebox"] = tk.messagebox


_install_gui_stubs()


def _load_manuscript_humanizer():
    """
    Import manuscript_humanizer robustly on Render.
    1) Normal import from sys.path
    2) Load by absolute file path next to app.py (or cwd)
    """
    import importlib
    import importlib.util

    errors = []

    # 1) Standard import
    try:
        return importlib.import_module("manuscript_humanizer"), None
    except Exception as e:
        errors.append(f"import_module: {e}")

    # 2) Explicit file locations
    file_candidates = [
        APP_DIR / "manuscript_humanizer.py",
        Path.cwd() / "manuscript_humanizer.py",
        APP_DIR.parent / "manuscript_humanizer.py",
    ]
    # Search one level down (monorepo / subfolder deploys)
    try:
        for p in APP_DIR.rglob("manuscript_humanizer.py"):
            file_candidates.append(p)
            if len(file_candidates) > 12:
                break
    except Exception:
        pass

    seen = set()
    for fpath in file_candidates:
        try:
            fpath = fpath.resolve()
        except Exception:
            continue
        if not fpath.is_file() or str(fpath) in seen:
            continue
        seen.add(str(fpath))
        parent = str(fpath.parent)
        if parent not in sys.path:
            sys.path.insert(0, parent)
        try:
            spec = importlib.util.spec_from_file_location("manuscript_humanizer", str(fpath))
            if spec is None or spec.loader is None:
                errors.append(f"no spec for {fpath}")
                continue
            mod = importlib.util.module_from_spec(spec)
            sys.modules["manuscript_humanizer"] = mod
            spec.loader.exec_module(mod)
            return mod, None
        except Exception as e:
            errors.append(f"{fpath}: {e}")

    searched = [str(APP_DIR), str(Path.cwd()), *[str(x) for x in seen]]
    msg = (
        "No module named 'manuscript_humanizer'. "
        "Ensure manuscript_humanizer.py is in the same folder as app.py in the Git repo. "
        f"APP_DIR={APP_DIR}; cwd={Path.cwd()}; tried={searched[:8]}; errors={errors[:4]}"
    )
    return None, msg


mh, MH_IMPORT_ERROR = _load_manuscript_humanizer()
if mh is not None:
    MH_IMPORT_ERROR = None

try:
    from openai import OpenAI
except ImportError:
    OpenAI = None

# ---------------------------------------------------------------------------
# Flask app
# ---------------------------------------------------------------------------
app = Flask(
    __name__,
    template_folder=str(APP_DIR / "templates"),
    static_folder=str(APP_DIR / "static"),
)
app.secret_key = os.environ.get("MH_AUTH_SECRET", "mh-web-auth-change-me-2026")
app.config["MAX_CONTENT_LENGTH"] = 80 * 1024 * 1024  # 80 MB uploads
# Session cookies work behind Render's proxy
app.config["SESSION_COOKIE_SECURE"] = os.environ.get("MH_FORCE_SECURE_COOKIE", "").strip() in ("1", "true", "yes")
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["PREFERRED_URL_SCHEME"] = "https"

# Prefer writable locations on Render (ephemeral disk under /tmp if project dir is read-only)
def _resolve_users_file() -> Path:
    env = os.environ.get("MH_USERS_FILE", "").strip()
    candidates = []
    if env:
        candidates.append(Path(env))
    candidates.append(APP_DIR / "web_users.json")
    candidates.append(Path("/tmp/mh_web_users.json"))
    for p in candidates:
        try:
            p.parent.mkdir(parents=True, exist_ok=True)
            # probe write
            if p.exists():
                return p
            p.write_text("{}", encoding="utf-8")
            if p.read_text(encoding="utf-8") == "{}":
                p.write_text("", encoding="utf-8")  # empty; seed later
                return p
        except Exception:
            continue
    return Path("/tmp/mh_web_users.json")

USERS_FILE = _resolve_users_file()
TRIAL_DAYS_WEB = int(os.environ.get("MH_TRIAL_DAYS", "7"))
# Daily credits (1 Run = 1 credit). Alter via env or defaults below.
DAILY_CREDITS_TRIAL = int(os.environ.get("MH_DAILY_CREDITS_TRIAL", "5"))
DAILY_CREDITS_LICENSED = int(os.environ.get("MH_DAILY_CREDITS_LICENSED", "5"))  # pro / institutional
DAILY_CREDITS_ADMIN = int(os.environ.get("MH_DAILY_CREDITS_ADMIN", "1000"))
APP_VERSION = getattr(mh, "APP_VERSION", "4.08.0") if mh else "4.08.0"

MODES = [
    ("Enhance Manuscript", "Manuscript"),
    ("Peer-review Response", "Response"),
    ("Plagiarism Check", "Plagiarism"),
    ("Ref Style / Journal", "RefStyle"),
    ("Deep Paraphrase", "Paraphrase"),
    ("Research Proposal", "Proposal"),
    ("Essay Writer", "Essay"),
    ("ThesisWrite (PhD)", "ThesisWrite"),
    ("Review Paper", "ReviewPaper"),
    ("Find Related Papers", "FindPapers"),
    ("Critical Review", "Review"),
    ("Revise from Review", "ReviseFromReview"),
    ("Submission Checklist", "SubmitCheck"),
]


# ---------------------------------------------------------------------------
# Auth / subscription helpers
# ---------------------------------------------------------------------------
def _hash_password(password: str, salt: str = None) -> str:
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000)
    return f"{salt}${digest.hex()}"


def _verify_password(password: str, stored: str) -> bool:
    try:
        salt, dig = stored.split("$", 1)
        check = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000).hex()
        return hmac.compare_digest(check, dig)
    except Exception:
        return False


def _load_users() -> dict:
    seed = {
        "admin": {
            "password": _hash_password("admin123"),
            "name": "Administrator",
            "email": "admin@local",
            "created": datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
            "role": "admin",
            "plan": "admin",
        }
    }
    try:
        if not USERS_FILE.is_file() or USERS_FILE.stat().st_size < 2:
            USERS_FILE.parent.mkdir(parents=True, exist_ok=True)
            USERS_FILE.write_text(json.dumps(seed, indent=2), encoding="utf-8")
            return dict(seed)
        data = json.loads(USERS_FILE.read_text(encoding="utf-8") or "{}")
        if not isinstance(data, dict) or not data:
            return dict(seed)
        return data
    except Exception as e:
        print(f"[users] load failed ({USERS_FILE}): {e}", flush=True)
        return dict(seed)


def _save_users(users: dict):
    try:
        USERS_FILE.parent.mkdir(parents=True, exist_ok=True)
        USERS_FILE.write_text(json.dumps(users, indent=2), encoding="utf-8")
    except Exception as e:
        print(f"[users] save failed ({USERS_FILE}): {e}", flush=True)


def _parse_iso(s: str):
    if not s:
        return None
    try:
        s2 = s.replace("Z", "")
        dt = datetime.fromisoformat(s2)
        if getattr(dt, "tzinfo", None) is not None:
            dt = dt.replace(tzinfo=None)
        return dt
    except Exception:
        return None


def _user_entitlement(rec: dict) -> dict:
    if not rec:
        return {"status": "expired", "plan": "none", "message": "No account", "days_left": 0, "can_run": False}
    if (rec.get("role") or "").lower() == "admin":
        return {"status": "admin", "plan": "admin", "message": "Admin — full access", "days_left": None, "can_run": True}
    plan = (rec.get("plan") or "trial").lower()
    now = datetime.utcnow()
    exp = _parse_iso(rec.get("subscription_expires") or "")
    if plan in ("pro", "institutional") and exp:
        if exp > now:
            days_left = max(0, (exp - now).days)
            return {
                "status": "active",
                "plan": plan,
                "message": f"{plan.title()} active — {days_left} day(s) left (ends {exp.strftime('%Y-%m-%d')})",
                "days_left": days_left,
                "can_run": True,
            }
        return {
            "status": "expired",
            "plan": plan,
            "message": f"Subscription ended {exp.strftime('%Y-%m-%d')}. Renew under Billing.",
            "days_left": 0,
            "can_run": False,
        }
    created = _parse_iso(rec.get("created") or "") or now
    trial_end = _parse_iso(rec.get("trial_ends") or "") or (created + timedelta(days=TRIAL_DAYS_WEB))
    if now <= trial_end:
        days_left = max(0, (trial_end - now).days)
        return {
            "status": "trial",
            "plan": "trial",
            "message": f"Trial active — {days_left} day(s) left (ends {trial_end.strftime('%Y-%m-%d')})",
            "days_left": days_left,
            "can_run": True,
        }
    return {
        "status": "expired",
        "plan": "trial",
        "message": f"Trial ended {trial_end.strftime('%Y-%m-%d')}. Choose Pro under Billing.",
        "days_left": 0,
        "can_run": False,
    }



def _credit_limit_for_rec(rec: dict, ent: dict = None) -> int:
    ent = ent or _user_entitlement(rec or {})
    status = ent.get("status")
    if status == "admin":
        return DAILY_CREDITS_ADMIN
    if status == "active":  # paid pro/institutional
        return DAILY_CREDITS_LICENSED
    if status == "trial":
        return DAILY_CREDITS_TRIAL
    return 0


def _get_daily_usage_user(rec: dict) -> dict:
    ent = _user_entitlement(rec or {})
    limit = _credit_limit_for_rec(rec, ent)
    today = datetime.utcnow().strftime("%Y-%m-%d")
    stored = (rec.get("usage_date") or "").strip()
    used = int(rec.get("usage_credits") or 0) if stored == today else 0
    remaining = max(0, limit - used)
    can = remaining > 0 and bool(ent.get("can_run"))
    if not ent.get("can_run"):
        msg = ent.get("message") or "Subscription/trial ended."
    else:
        msg = f"Credits today: {used}/{limit} used · {remaining} left"
    return {
        "date": today,
        "used": used,
        "limit": limit,
        "remaining": remaining,
        "can_run": can,
        "message": msg,
        "status": ent.get("status"),
    }


def _consume_user_credit(username: str, amount: int = 1) -> tuple:
    """Returns (ok, message, usage_dict)."""
    users = _load_users()
    rec = users.get(username)
    if not rec:
        return False, "Account not found.", {}
    usage = _get_daily_usage_user(rec)
    amount = max(1, int(amount or 1))
    if not usage.get("can_run") or usage["remaining"] < amount:
        return False, (
            f"Daily credit limit reached or access locked ({usage.get('used', 0)}/{usage.get('limit', 0)}). "
            f"Trial={DAILY_CREDITS_TRIAL}/day, Paid={DAILY_CREDITS_LICENSED}/day. Resets UTC midnight."
        ), usage
    today = usage["date"]
    rec["usage_date"] = today
    rec["usage_credits"] = usage["used"] + amount
    users[username] = rec
    _save_users(users)
    usage = _get_daily_usage_user(rec)
    return True, usage["message"], usage


def _activate_subscription(username: str, plan: str, days: int = 30, note: str = "") -> bool:
    users = _load_users()
    rec = users.get(username)
    if not rec:
        return False
    now = datetime.utcnow()
    exp_existing = _parse_iso(rec.get("subscription_expires") or "")
    start = exp_existing if exp_existing and exp_existing > now else now
    new_exp = start + timedelta(days=int(days))
    rec["plan"] = (plan or "pro").lower()
    rec["subscription_expires"] = new_exp.strftime("%Y-%m-%dT%H:%M:%SZ")
    rec["subscription_note"] = (note or "")[:200]
    rec["subscription_activated"] = now.strftime("%Y-%m-%dT%H:%M:%SZ")
    users[username] = rec
    _save_users(users)
    return True


def _payment_links() -> dict:
    return {
        "paystack_pro": os.environ.get("MH_PAYSTACK_PRO_LINK", "").strip(),
        "paystack_inst": os.environ.get("MH_PAYSTACK_INST_LINK", "").strip(),
        "stripe_pro": os.environ.get("MH_STRIPE_PRO_LINK", "").strip(),
        "stripe_inst": os.environ.get("MH_STRIPE_INST_LINK", "").strip(),
        "bank_name": "LOTUS BANK",
        "account_name": "Barkingwood Integrated Ltd",
        "account_number": "1011066887",
    }


def login_required(fn):
    @wraps(fn)
    def wrapper(*a, **k):
        if not session.get("user"):
            return redirect(url_for("login"))
        return fn(*a, **k)

    return wrapper


def _workspace() -> dict:
    ws = session.get("workspace")
    if not isinstance(ws, dict):
        ws = {}
    ws.setdefault("original_text", "")
    ws.setdefault("revised_text", "")
    ws.setdefault("enhance_notes", "")
    ws.setdefault("reviews_text", "")
    ws.setdefault("para_notes", "")
    ws.setdefault("prop_notes", "")
    ws.setdefault("essay_notes", "")
    ws.setdefault("rp_notes", "")
    ws.setdefault("thesis_notes", "")
    ws.setdefault("fp_notes", "")
    ws.setdefault("ai_scan_report", "")
    ws.setdefault("log", "")
    ws.setdefault("references", [])
    ws.setdefault("manuscript_images", [])
    ws.setdefault("manuscript_captions", [])
    return ws


def _save_workspace(ws: dict):
    # Keep references compact in session (text only, cap size)
    refs = []
    for p in (ws.get("references") or [])[:20]:
        refs.append({
            "filename": p.get("filename"),
            "text": (p.get("text") or "")[:200000],
            "images": p.get("images") or [],
            "captions": p.get("captions") or [],
            "tables_text": (p.get("tables_text") or "")[:50000],
        })
    ws["references"] = refs
    session["workspace"] = ws


def _settings() -> dict:
    s = session.get("settings")
    if not isinstance(s, dict):
        s = {}
    pre = getattr(mh, "PRELOADED_PROVIDER_DEFAULTS", {}) if mh else {}
    sec = getattr(mh, "SECONDARY_DEFAULTS", {}) if mh else {}
    providers = list(getattr(mh, "PROVIDERS", {}).keys()) if mh else ["DeepSeek", "OpenRouter"]
    default_prov = pre.get("provider", "DeepSeek")
    prov_info = (getattr(mh, "PROVIDERS", {}) or {}).get(default_prov, {}) if mh else {}
    s.setdefault("provider", default_prov)
    s.setdefault("api_key", pre.get("api_key", ""))
    s.setdefault("base_url", prov_info.get("base_url") or getattr(mh, "DEFAULT_BASE_URL", "https://api.deepseek.com/v1"))
    s.setdefault("model", prov_info.get("default_model") or getattr(mh, "DEFAULT_MODEL", "deepseek-flash"))
    s.setdefault("dual_mode", "Primary only")
    s.setdefault("sec_key", sec.get("api_key", ""))
    s.setdefault("sec_base", sec.get("base_url", "https://openrouter.ai/api/v1"))
    s.setdefault("sec_model", sec.get("model", "openai/gpt-4o-mini"))
    s.setdefault("intensity", "Deep")
    s.setdefault("multipass", True)
    s.setdefault("n_passes", 3)
    s.setdefault("humanize_level", "Moderate")
    s.setdefault("citation", "Nature")
    s.setdefault("journal", "None (generic academic)")
    s.setdefault("grammar", True)
    s.setdefault("web_research", False)
    s.setdefault("scholarly", True)
    s.setdefault("search_provider", "DuckDuckGo")
    s.setdefault("mode", "Manuscript")
    return s


def _current_user_rec():
    u = session.get("user") or {}
    users = _load_users()
    return users.get(u.get("username") or ""), u


# ---------------------------------------------------------------------------
# PDF helpers
# ---------------------------------------------------------------------------
def _extract_pdf(data: bytes, name: str) -> dict:
    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
        tmp.write(data)
        path = tmp.name
    try:
        if mh and hasattr(mh, "extract_pdf_with_structure"):
            result = mh.extract_pdf_with_structure(path, extract_images=True)
        else:
            result = {"text": "", "images": [], "captions": [], "tables_text": ""}
            if mh and getattr(mh, "fitz", None):
                doc = mh.fitz.open(path)
                result["text"] = "\n".join(page.get_text() for page in doc)
                doc.close()
        return {
            "filename": name,
            "title": name,
            "text": result.get("text") or "",
            "images": result.get("images") or [],
            "captions": result.get("captions") or [],
            "tables_text": result.get("tables_text") or "",
        }
    finally:
        try:
            os.unlink(path)
        except Exception:
            pass


def _make_client(api_key, base_url, provider=""):
    if OpenAI is None:
        raise RuntimeError("openai package not installed")
    key = (api_key or "").strip() or ("ollama" if "ollama" in (provider or "").lower() else "sk-placeholder")
    return OpenAI(api_key=key, base_url=(base_url or "").strip() or "https://api.deepseek.com/v1")


def _chat(client, model, system, user, temperature=0.42, max_tokens=65536):
    resp = client.chat.completions.create(
        model=model or "deepseek-flash",
        messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
        temperature=temperature,
        max_tokens=max_tokens,
    )
    return (resp.choices[0].message.content or "").strip()


# ---------------------------------------------------------------------------
# Routes — auth
# ---------------------------------------------------------------------------

@app.errorhandler(500)
def _err_500(e):
    import traceback as _tb
    tb = _tb.format_exc()
    print("[500]", e, tb, flush=True)
    debug = os.environ.get("MH_DEBUG", "").strip() in ("1", "true", "yes")
    body = "<h1>Internal Server Error</h1><p>The application hit an error. Check Render logs.</p>"
    if debug:
        body += f"<pre style=\"text-align:left;white-space:pre-wrap\">{tb}</pre>"
    body += f"<p><a href=\"/health\">/health</a> · <a href=\"/login\">/login</a></p>"
    return body, 500


@app.errorhandler(Exception)
def _err_any(e):
    # Let HTTPExceptions pass through with their codes
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException):
        return e
    import traceback as _tb
    tb = _tb.format_exc()
    print("[EXCEPTION]", e, tb, flush=True)
    debug = os.environ.get("MH_DEBUG", "").strip() in ("1", "true", "yes")
    body = "<h1>Application Error</h1><p>See server logs for details.</p>"
    if debug:
        body += f"<pre style=\"text-align:left;white-space:pre-wrap\">{tb}</pre>"
    return body, 500


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user"):
        return redirect(url_for("home"))
    if request.method == "POST":
        uname = (request.form.get("username") or "").strip().lower()
        pw = request.form.get("password") or ""
        users = _load_users()
        rec = users.get(uname)
        if rec and _verify_password(pw, rec.get("password", "")):
            ent = _user_entitlement(rec)
            session["user"] = {
                "username": uname,
                "name": rec.get("name") or uname,
                "email": rec.get("email", ""),
                "role": rec.get("role", "user"),
                "plan": ent.get("plan"),
            }
            flash("Logged in.", "ok")
            return redirect(url_for("home"))
        flash("Invalid username or password.", "err")
    return render_template("login.html", mode="login", title="Log in")


@app.route("/register", methods=["GET", "POST"])
def register():
    if session.get("user"):
        return redirect(url_for("home"))
    if request.method == "POST":
        uname = (request.form.get("username") or "").strip().lower()
        name = (request.form.get("name") or uname).strip()
        email = (request.form.get("email") or "").strip()
        p1 = request.form.get("password") or ""
        p2 = request.form.get("password2") or ""
        users = _load_users()
        if len(uname) < 3:
            flash("Username too short.", "err")
        elif uname in users:
            flash("Username taken.", "err")
        elif len(p1) < 6:
            flash("Password too short.", "err")
        elif p1 != p2:
            flash("Passwords do not match.", "err")
        else:
            now = datetime.utcnow()
            users[uname] = {
                "password": _hash_password(p1),
                "name": name,
                "email": email,
                "created": now.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "trial_ends": (now + timedelta(days=TRIAL_DAYS_WEB)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                "role": "user",
                "plan": "trial",
            }
            _save_users(users)
            flash("Account created. Please log in.", "ok")
            return redirect(url_for("login"))
    return render_template("login.html", mode="register", title="Register")


@app.route("/logout", methods=["POST", "GET"])
def logout():
    session.clear()
    flash("Logged out.", "ok")
    return redirect(url_for("login"))


# ---------------------------------------------------------------------------
# Main app
# ---------------------------------------------------------------------------
@app.route("/")
@login_required
def home():
    if MH_IMPORT_ERROR:
        flash(f"Backend import issue: {MH_IMPORT_ERROR}", "err")
    rec, user = _current_user_rec()
    ent = _user_entitlement(rec or {})
    usage = _get_daily_usage_user(rec or {})
    user["plan"] = ent.get("plan")
    ws = _workspace()
    settings = _settings()
    providers = list(getattr(mh, "PROVIDERS", {}).keys()) if mh else ["DeepSeek", "OpenRouter", "Ollama (Local)"]
    citation_styles = getattr(mh, "CITATION_STYLES", ["APA 7th", "Nature", "IEEE"]) if mh else ["APA 7th", "Nature"]
    journals = getattr(mh, "JOURNAL_TEMPLATES", ["None (generic academic)"]) if mh else ["None (generic academic)"]
    return render_template(
        "app.html",
        title="Manuscript Humanizer",
        version=APP_VERSION,
        user=user,
        ent=ent,
        workspace=ws,
        settings=settings,
        providers=providers,
        modes=MODES,
        citation_styles=citation_styles,
        journals=journals,
        search_providers=["DuckDuckGo", "All free providers", "Wikipedia", "arXiv", "Crossref", "PubMed", "Tavily", "Serper", "SearXNG"],
        stats={
            "ms_chars": f"{len(ws.get('original_text') or ''):,}",
            "n_refs": len(ws.get("references") or []),
            "n_img": len(ws.get("manuscript_images") or []),
            "out_chars": f"{len(ws.get('revised_text') or ''):,}",
        },
        links=_payment_links(),
        trial_days=TRIAL_DAYS_WEB,
        usage=usage,
        credit_limits={"trial": DAILY_CREDITS_TRIAL, "licensed": DAILY_CREDITS_LICENSED},
    )


@app.route("/settings", methods=["POST"])
@login_required
def save_settings():
    s = _settings()
    for key in (
        "provider", "api_key", "base_url", "model", "dual_mode", "sec_key", "sec_base", "sec_model",
        "intensity", "humanize_level", "citation", "journal", "search_provider", "mode",
    ):
        if key in request.form:
            s[key] = request.form.get(key) or s.get(key)
    s["multipass"] = request.form.get("multipass") == "1"
    try:
        s["n_passes"] = max(2, min(8, int(request.form.get("n_passes") or 3)))
    except Exception:
        s["n_passes"] = 3
    s["grammar"] = request.form.get("grammar") == "1"
    s["web_research"] = request.form.get("web_research") == "1"
    s["scholarly"] = request.form.get("scholarly") == "1"
    session["settings"] = s
    flash("Settings saved.", "ok")
    return redirect(url_for("home") + "#home")


@app.route("/upload/manuscript", methods=["POST"])
@login_required
def upload_manuscript():
    ws = _workspace()
    notes = request.form.get("enhance_notes")
    if notes is not None:
        ws["enhance_notes"] = notes
    f = request.files.get("file")
    if f and f.filename:
        name = f.filename
        data = f.read()
        if name.lower().endswith(".pdf"):
            paper = _extract_pdf(data, name)
            ws["original_text"] = paper["text"]
            ws["manuscript_images"] = paper.get("images") or []
            ws["manuscript_captions"] = paper.get("captions") or []
            flash(f"Loaded PDF · {len(paper['text']):,} chars · {len(ws['manuscript_images'])} figure(s).", "ok")
        elif name.lower().endswith(".docx") and mh and mh.Document:
            doc = mh.Document(io.BytesIO(data))
            ws["original_text"] = "\n".join(p.text for p in doc.paragraphs)
            flash(f"Loaded DOCX · {len(ws['original_text']):,} chars.", "ok")
        else:
            ws["original_text"] = data.decode("utf-8", errors="ignore")
            flash(f"Loaded text · {len(ws['original_text']):,} chars.", "ok")
    _save_workspace(ws)
    return redirect(url_for("home") + "#original")


@app.route("/save/original", methods=["POST"])
@login_required
def save_original_text():
    ws = _workspace()
    ws["original_text"] = request.form.get("original_text") or ""
    _save_workspace(ws)
    flash("Manuscript text saved.", "ok")
    return redirect(url_for("home") + "#original")


@app.route("/upload/references", methods=["POST"])
@login_required
def upload_references():
    ws = _workspace()
    files = request.files.getlist("files")
    n = 0
    for f in files:
        if not f or not f.filename:
            continue
        paper = _extract_pdf(f.read(), f.filename)
        # drop heavy image bytes for session size; keep captions
        paper["images"] = []
        ws.setdefault("references", []).append(paper)
        n += 1
    _save_workspace(ws)
    flash(f"Added {n} reference PDF(s).", "ok")
    return redirect(url_for("home") + "#references")


@app.route("/references/clear", methods=["POST"])
@login_required
def clear_references():
    ws = _workspace()
    ws["references"] = []
    _save_workspace(ws)
    flash("Reference library cleared.", "ok")
    return redirect(url_for("home") + "#references")


@app.route("/references/remove/<int:index>", methods=["POST"])
@login_required
def remove_reference(index: int):
    ws = _workspace()
    refs = ws.get("references") or []
    if 0 <= index < len(refs):
        refs.pop(index)
        ws["references"] = refs
        _save_workspace(ws)
        flash("Reference removed.", "ok")
    return redirect(url_for("home") + "#references")


@app.route("/save/notes", methods=["POST"])
@login_required
def save_notes():
    ws = _workspace()
    field = request.form.get("field") or ""
    allowed = {
        "reviews_text", "para_notes", "prop_notes", "essay_notes",
        "rp_notes", "thesis_notes", "fp_notes", "enhance_notes",
    }
    if field in allowed:
        ws[field] = request.form.get("value") or ""
        _save_workspace(ws)
        flash("Saved.", "ok")
    return redirect(url_for("home") + "#home")


@app.route("/export/txt", methods=["POST"])
@login_required
def export_txt():
    ws = _workspace()
    data = (ws.get("revised_text") or "").encode("utf-8")
    return send_file(io.BytesIO(data), as_attachment=True, download_name="revised_manuscript.txt", mimetype="text/plain")


@app.route("/export/docx", methods=["POST"])
@login_required
def export_docx():
    ws = _workspace()
    if not mh or not mh.Document:
        flash("python-docx not available.", "err")
        return redirect(url_for("home") + "#revise")
    try:
        out = Path(tempfile.gettempdir()) / "revised_manuscript.docx"
        text = ws.get("revised_text") or ""
        try:
            text = mh.ensure_manuscript_figures_preserved(
                text,
                manuscript_images=list(ws.get("manuscript_images") or []),
                manuscript_captions=list(ws.get("manuscript_captions") or []),
                original_text=ws.get("original_text") or "",
            )
        except Exception:
            pass
        mh.create_docx_from_text(
            text, str(out), title="Revised Manuscript",
            images=list(ws.get("manuscript_images") or []),
        )
        return send_file(out, as_attachment=True, download_name="revised_manuscript.docx")
    except Exception as e:
        flash(str(e), "err")
        return redirect(url_for("home") + "#revise")


@app.route("/scan", methods=["POST"])
@login_required
def ai_scan():
    ws = _workspace()
    source = request.form.get("source") or "Revised"
    pasted = request.form.get("pasted") or ""
    kind = request.form.get("kind") or "local"
    if source == "Revised":
        content = ws.get("revised_text") or ""
    elif source == "Original":
        content = ws.get("original_text") or ""
    else:
        content = pasted
    if len(content.strip()) < 50:
        flash("Not enough text to scan.", "err")
        return redirect(url_for("home") + "#scanner")
    report = ""
    try:
        if mh and hasattr(mh, "run_ai_scanner"):
            report = mh.run_ai_scanner(content)
        else:
            report = "Local scanner unavailable."
    except Exception as e:
        report = f"Local scan error: {e}"
    s = _settings()
    if kind == "llm" and s.get("api_key"):
        try:
            client = _make_client(s["api_key"], s["base_url"], s["provider"])
            llm_part = _chat(
                client, s["model"],
                "You are a careful academic integrity analyst.",
                "Assess AI-likelihood. Give score 0-100, reasons, caveats.\n\n" + content[:12000],
                temperature=0.3, max_tokens=1500,
            )
            report += "\n\n=== AI-ASSISTED ANALYSIS ===\n" + llm_part
        except Exception as e:
            report += f"\n\nAI analysis failed: {e}"
    if kind == "commercial" and mh and hasattr(mh, "run_commercial_ai_scans"):
        try:
            report += "\n\n" + str(mh.run_commercial_ai_scans(content))
        except Exception as e:
            report += f"\n\nCommercial scan failed: {e}"
    ws["ai_scan_report"] = report
    _save_workspace(ws)
    return redirect(url_for("home") + "#scanner")


@app.route("/billing/ref", methods=["POST"])
@login_required
def submit_payment_ref():
    pref = (request.form.get("pref") or "").strip()
    note = (request.form.get("note") or "").strip()
    if not pref:
        flash("Enter a payment reference.", "err")
        return redirect(url_for("home") + "#billing")
    users = _load_users()
    uname = session["user"]["username"]
    rec = users.get(uname) or {}
    rec["pending_payment_ref"] = pref[:120]
    rec["pending_payment_note"] = note[:200]
    rec["pending_payment_at"] = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    users[uname] = rec
    _save_users(users)
    flash("Reference saved. Admin will activate after confirmation.", "ok")
    return redirect(url_for("home") + "#billing")


@app.route("/admin/activate", methods=["POST"])
@login_required
def admin_activate():
    if (session.get("user") or {}).get("role") != "admin":
        flash("Admin only.", "err")
        return redirect(url_for("home") + "#billing")
    target = (request.form.get("target") or "").strip().lower()
    plan = request.form.get("plan") or "pro"
    try:
        days = int(request.form.get("days") or 30)
    except Exception:
        days = 30
    if _activate_subscription(target, plan, days, "admin activation"):
        users = _load_users()
        if target in users:
            users[target].pop("pending_payment_ref", None)
            _save_users(users)
        flash(f"Activated {target} → {plan} for {days} days.", "ok")
    else:
        flash("User not found.", "err")
    return redirect(url_for("home") + "#billing")


@app.route("/account/password", methods=["POST"])
@login_required
def change_password():
    old = request.form.get("old") or ""
    new = request.form.get("new") or ""
    new2 = request.form.get("new2") or ""
    users = _load_users()
    uname = session["user"]["username"]
    rec = users.get(uname)
    if not rec or not _verify_password(old, rec.get("password", "")):
        flash("Current password incorrect.", "err")
    elif len(new) < 6:
        flash("New password too short.", "err")
    elif new != new2:
        flash("New passwords do not match.", "err")
    else:
        rec["password"] = _hash_password(new)
        users[uname] = rec
        _save_users(users)
        flash("Password updated.", "ok")
    return redirect(url_for("home") + "#account")


@app.route("/run", methods=["POST"])
@login_required
def run_mode():
    rec, _user = _current_user_rec()
    ent = _user_entitlement(rec or {})
    if not ent.get("can_run"):
        flash("Working modes locked. See Billing.", "err")
        return redirect(url_for("home") + "#billing")
    uname = (_user or {}).get("username") or ""
    ok, msg, usage = _consume_user_credit(uname, 1)
    if not ok:
        flash(msg, "err")
        return redirect(url_for("home") + "#billing")
    flash(msg, "info")
    if not mh:
        flash(f"Backend unavailable: {MH_IMPORT_ERROR}", "err")
        return redirect(url_for("home") + "#revise")

    s = _settings()
    ws = _workspace()
    mode = s.get("mode") or "Manuscript"
    original = ws.get("original_text") or ""
    refs = ws.get("references") or []
    log = []

    try:
        if mode == "Plagiarism":
            log.append("Plagiarism scan…")
            try:
                report = mh.analyze_plagiarism(
                    original, refs, ngram_n=8, web_scan=True,
                    scholarly_scan=s.get("scholarly", True),
                    search_provider=s.get("search_provider"), search_api_key="", searxng_url="",
                )
            except TypeError:
                report = mh.analyze_plagiarism(original, refs)
            text = mh.format_plagiarism_report(report) if hasattr(mh, "format_plagiarism_report") else str(report)
            ws["revised_text"] = text
            ws["log"] = "\n".join(log)
            _save_workspace(ws)
            flash("Plagiarism report ready.", "ok")
            return redirect(url_for("home") + "#revise")

        if mode == "FindPapers":
            topic = (ws.get("fp_notes") or original or "")[:2000]
            log.append("Find papers…")
            if hasattr(mh, "search_related_papers"):
                report = mh.search_related_papers(topic, max_results=50, prefer_oa=True)
            else:
                report = "Find-papers helper not available."
            ws["revised_text"] = str(report)
            ws["log"] = "\n".join(log)
            _save_workspace(ws)
            flash("Paper search complete.", "ok")
            return redirect(url_for("home") + "#revise")

        if mode == "SubmitCheck":
            if hasattr(mh, "generate_submission_checklist"):
                report = mh.generate_submission_checklist(original, s.get("journal"), s.get("citation"))
            else:
                report = f"Checklist for {s.get('journal')} · {s.get('citation')}"
            ws["revised_text"] = str(report)
            _save_workspace(ws)
            flash("Checklist ready.", "ok")
            return redirect(url_for("home") + "#revise")

        no_key = "ollama" in (s.get("provider") or "").lower() or "ollama" in (s.get("base_url") or "").lower()
        if not s.get("api_key") and not no_key:
            flash("API key required (or use Ollama Local).", "err")
            return redirect(url_for("home") + "#home")

        client = _make_client(s.get("api_key"), s.get("base_url"), s.get("provider"))
        base = getattr(mh, "SYSTEM_PROMPT", "You are a senior academic editor.")
        intensity_map = getattr(mh, "INTENSITY_INSTRUCTIONS", {})
        system = base + "\n\n=== INTENSITY ===\n" + intensity_map.get(s.get("intensity"), intensity_map.get("Deep", ""))
        if getattr(mh, "_HUMANIZER_AVAILABLE", False) and hasattr(mh, "build_humanization_prompt_addendum"):
            try:
                system += mh.build_humanization_prompt_addendum(s.get("humanize_level", "Moderate"))
            except Exception:
                pass
        mode_systems = {
            "Response": getattr(mh, "RESPONSE_LETTER_SYSTEM", base),
            "Paraphrase": getattr(mh, "PARAPHRASE_SYSTEM", base),
            "Proposal": getattr(mh, "PROPOSAL_SYSTEM", base),
            "Essay": getattr(mh, "ESSAY_SYSTEM", base),
            "ThesisWrite": getattr(mh, "THESIS_SYSTEM", base),
            "Review": getattr(mh, "REVIEW_SYSTEM", base),
            "ReviseFromReview": getattr(mh, "REVISE_FROM_REVIEW_SYSTEM", base),
            "RefStyle": getattr(mh, "REFERENCE_FORMAT_SYSTEM", base),
        }
        if mode in mode_systems:
            system = mode_systems[mode]

        parts = [f"Intensity: {s.get('intensity')}", f"Citation: {s.get('citation')}", f"Journal: {s.get('journal')}"]
        if s.get("grammar"):
            parts.append("STRICT grammar and technical correction.")
        if s.get("web_research") and hasattr(mh, "perform_web_research"):
            log.append("Web research…")
            try:
                parts.append("=== WEB ===\n" + mh.perform_web_research(
                    original or ws.get("fp_notes") or "", max_results=12,
                    manual_queries="", provider=s.get("search_provider"),
                    search_api_key="", searxng_url="", scholarly=s.get("scholarly", True),
                ))
            except Exception as e:
                parts.append(f"[web failed: {e}]")
        if refs:
            parts.append("=== REFERENCES ===")
            for i, p in enumerate(refs[:12], 1):
                parts.append(f"--- REF {i}: {p.get('filename')} ---\n{(p.get('text') or '')[:120000]}")

        if mode == "Manuscript":
            parts.append("=== MANUSCRIPT ===\n" + original)
            if ws.get("enhance_notes"):
                parts.append("=== NOTES ===\n" + ws["enhance_notes"])
            parts.append("Return FULL revised manuscript. Retain [FIGURE n] markers. Human academic tone only.")
        elif mode == "Response":
            parts.append("=== MANUSCRIPT ===\n" + original[:200000])
            parts.append("=== COMMENTS ===\n" + (ws.get("reviews_text") or ""))
            parts.append("Write a complete peer-review response letter.")
        elif mode == "Paraphrase":
            parts.append(original)
            parts.append("Deep professional paraphrase. Human academic tone only.")
        elif mode == "Proposal":
            parts.append("Notes:\n" + (ws.get("prop_notes") or ""))
            parts.append("Context:\n" + original[:100000])
            parts.append("Full grant-style research proposal.")
        elif mode == "Essay":
            parts.append("Brief:\n" + (ws.get("essay_notes") or ""))
            parts.append("Sources:\n" + original[:100000])
            parts.append("Complete academic essay.")
        elif mode == "ThesisWrite":
            parts.append("Notes:\n" + (ws.get("thesis_notes") or ""))
            parts.append("Context:\n" + original[:150000])
            parts.append("Complete PhD thesis. Chapter 4 = combined Results and Discussion.")
        elif mode == "ReviewPaper":
            parts.append("Scope:\n" + (ws.get("rp_notes") or ""))
            parts.append("Comprehensive review paper from reference PDFs.")
        elif mode == "Review":
            parts.append("=== MANUSCRIPT ===\n" + original)
            parts.append("Critical peer-review report, ~80 years experience.")
        elif mode == "ReviseFromReview":
            parts.append("=== MANUSCRIPT ===\n" + original)
            parts.append("=== REVIEW ===\n" + (ws.get("revised_text") or "")[:200000])
            parts.append("Revise to address the review. Retain figures/tables.")
        elif mode == "RefStyle":
            parts.append(original)
            parts.append(f"Reformat to {s.get('citation')} for {s.get('journal')}.")
        else:
            parts.append(original)

        user_content = "\n\n".join(parts)
        log.append(f"Calling {s.get('provider')} / {s.get('model')}…")
        temp = 0.72 if mode == "Paraphrase" else 0.42
        out = _chat(client, s.get("model"), system, user_content, temperature=temp, max_tokens=65536)

        if s.get("dual_mode") == "Draft + review" and s.get("sec_key"):
            try:
                sec = _make_client(s["sec_key"], s["sec_base"], "OpenRouter")
                out = _chat(sec, s["sec_model"], "Senior academic editor. Improve draft; preserve claims/citations/figures.", out[:300000], 0.35)
                log.append("Second-model review done.")
            except Exception as e:
                log.append(f"Second model failed: {e}")

        if s.get("multipass") and out and len(out) > 200 and mode in (
            "Manuscript", "Paraphrase", "ThesisWrite", "ReviewPaper", "Essay", "Proposal", "ReviseFromReview"
        ):
            n = max(2, min(8, int(s.get("n_passes") or 3)))
            pass_system = (
                "Senior professor polish: rephrase, vary rhythm, remove stock AI phrases. "
                "Preserve claims, numbers, citations, [FIGURE n], tables. Return polished text only."
            )
            for p in range(2, n + 1):
                log.append(f"Multi-pass {p}/{n}")
                try:
                    polished = _chat(client, s.get("model"), pass_system, out[:400000], 0.4)
                    if polished and len(polished) > len(out) * 0.5:
                        out = polished
                except Exception:
                    break

        if getattr(mh, "_HUMANIZER_AVAILABLE", False):
            try:
                fn = getattr(mh, "humanize_pipeline_v2", None) or getattr(mh, "humanize_pipeline", None)
                if fn:
                    r = fn(out, client=None, model=None, level=s.get("humanize_level", "Moderate"), enable_refine=False)
                    out = r[0] if isinstance(r, tuple) else r
                    log.append("Humanizer applied.")
            except Exception:
                pass
        try:
            out = mh.ensure_manuscript_figures_preserved(
                out,
                manuscript_images=list(ws.get("manuscript_images") or []),
                manuscript_captions=list(ws.get("manuscript_captions") or []),
                original_text=original,
            )
        except Exception:
            pass
        try:
            out = mh.sanitize_revised_output(out)
        except Exception:
            pass

        ws["revised_text"] = out
        ws["log"] = "\n".join(log)
        _save_workspace(ws)
        flash("Done — see Revise (Outputs).", "ok")
    except Exception as e:
        flash(f"Failed: {e}", "err")
        ws["log"] = traceback.format_exc()
        _save_workspace(ws)
    return redirect(url_for("home") + "#revise")


@app.route("/health")
def health():
    return {
        "ok": True,
        "version": APP_VERSION,
        "backend": MH_IMPORT_ERROR is None,
        "backend_error": MH_IMPORT_ERROR,
        "users_file": str(USERS_FILE),
        "users_writable": os.access(USERS_FILE.parent, os.W_OK),
    }


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "10000"))
    app.run(host="0.0.0.0", port=port, debug=False)
