
import json
import logging
import os
import re
import shutil
import subprocess
import tkinter as tk
from tkinter import messagebox, ttk, filedialog
from datetime import datetime

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from hr_ui import (
    Theme, ModernButton, ModernEntry,
    create_card, create_stat_card, setup_ttk_styles,
    create_treeview, insert_row, create_header,
    create_search_bar, make_scrollable,
)
DATA_FILE = "data.json"
UPLOAD_DIR = "uploads"
GENERATED_DIR = "generated_docs"
LOG_DIR = "logs"
APP_LOG_FILE = os.path.join(LOG_DIR, "app.log")
AUDIT_LOG_FILE = os.path.join(LOG_DIR, "audit.log")

def setup_logging():
    if not os.path.exists(LOG_DIR):
        os.makedirs(LOG_DIR)

    app_log = logging.getLogger("hr.app")
    if not app_log.handlers:
        app_log.setLevel(logging.DEBUG)
        fh = logging.FileHandler(APP_LOG_FILE, encoding="utf-8")
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(logging.Formatter(
            "%(asctime)s [%(levelname)s] %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S"))
        ch = logging.StreamHandler()
        ch.setLevel(logging.INFO)
        ch.setFormatter(logging.Formatter("[%(levelname)s] %(message)s"))
        app_log.addHandler(fh)
        app_log.addHandler(ch)
        app_log.propagate = False

    audit_log = logging.getLogger("hr.audit")
    if not audit_log.handlers:
        audit_log.setLevel(logging.INFO)
        ah = logging.FileHandler(AUDIT_LOG_FILE, encoding="utf-8")
        ah.setLevel(logging.INFO)
        ah.setFormatter(logging.Formatter("%(message)s"))
        audit_log.addHandler(ah)
        audit_log.propagate = False

    return app_log, audit_log

def audit(action, actor=None, details=None):
    try:
        record = {
            "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "action": action,
            "actor_id":       (actor or {}).get("id"),
            "actor_username": (actor or {}).get("username"),
            "actor_role":     (actor or {}).get("role"),
            "details": details or {},
        }
        logging.getLogger("hr.audit").info(json.dumps(record, ensure_ascii=False))
    except Exception as e:
        logging.getLogger("hr.app").error(f"Не удалось записать аудит: {e}")

def read_audit_log(limit=500):
    if not os.path.exists(AUDIT_LOG_FILE):
        return []
    records = []
    try:
        with open(AUDIT_LOG_FILE, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    records.append(json.loads(line))
                except json.JSONDecodeError:
                    continue
    except Exception as e:
        logging.getLogger("hr.app").error(f"Ошибка чтения аудит-лога: {e}")
        return []
    return records[-limit:][::-1]

def ensure_dirs():
    for d in [UPLOAD_DIR, GENERATED_DIR]:
        if not os.path.exists(d):
            os.makedirs(d)

DEFAULT_SKILLS = [
    "Python", "Java", "SQL", "JavaScript", "C++", "Go", "Rust",
    "Управление проектами", "Agile", "Scrum", "Коммуникабельность",
    "Лидерство", "Аналитическое мышление", "Машинное обучение",
]

def migrate_data(data):
    if not data.get("available_skills"):
        data["available_skills"] = list(DEFAULT_SKILLS)
    if "vacancies" not in data:
        data["vacancies"] = []
    if "applications" not in data:
        data["applications"] = []
    if "reviews" not in data:
        data["reviews"] = []
    if "next_vacancy_id" not in data:
        data["next_vacancy_id"] = 1
    if "next_application_id" not in data:
        data["next_application_id"] = 1
    if "next_review_id" not in data:
        data["next_review_id"] = 1

    for vac in data["vacancies"]:
        if "price" not in vac:
            vac["price"] = 0
        if "duration_days" not in vac:
            vac["duration_days"] = 30

    for user in data["users"]:
        if user["role"] == "jobseeker":
            for field in ["full_name", "inn", "phone", "email", "address",
                          "passport_series", "passport_number",
                          "passport_issued_by", "passport_issue_date"]:
                if field not in user:
                    user[field] = ""
            if "skills" not in user:
                user["skills"] = []
            for skill in user["skills"]:
                if "questioned" not in skill:
                    skill["questioned"] = False
            if "hired_salary" not in user:
                user["hired_salary"] = 0
            if "total_earned" not in user:
                user["total_earned"] = 0
            if "hired_start_date" not in user:
                user["hired_start_date"] = None
            if "hired_end_date" not in user:
                user["hired_end_date"] = None
            if "work_history" not in user:
                user["work_history"] = []
        if user["role"] == "company":
            if "total_paid" not in user:
                user["total_paid"] = 0
    return data

def load_data():
    if not os.path.exists(DATA_FILE):
        default_data = {
            "users": [
                {"id": 1, "username": "admin", "password": "admin",
                 "role": "admin", "blocked": False, "full_name": "Администратор"},
                {"id": 2, "username": "company", "password": "company",
                 "role": "company", "blocked": False, "company_name": "ООО Ромашка"},
            ],
            "next_id": 3,
        }
        default_data = migrate_data(default_data)
        save_data(default_data)
        return default_data
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        logging.getLogger("hr.app").error(
            f"Не удалось прочитать {DATA_FILE}: {e}")
        messagebox.showerror(
            "Ошибка данных",
            f"Файл {DATA_FILE} повреждён или недоступен.\n"
            f"Проверьте logs/app.log.\n\n{e}")
        raise
    data = migrate_data(data)
    save_data(data)
    return data

def save_data(data):
    try:
        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except OSError as e:
        logging.getLogger("hr.app").error(
            f"Не удалось записать {DATA_FILE}: {e}")
        messagebox.showerror(
            "Ошибка сохранения",
            f"Не удалось сохранить данные.\n\n{e}")

def generate_consent_pd(user, company_name):
    doc = Document()
    title = doc.add_heading("СОГЛАСИЕ НА ОБРАБОТКУ ПЕРСОНАЛЬНЫХ ДАННЫХ", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f'Я, {user.get("full_name", "__________________")},')
    doc.add_paragraph(
        f'паспорт: серия {user.get("passport_series", "______")} '
        f'номер {user.get("passport_number", "______")}, '
        f'выдан {user.get("passport_issued_by", "______________")} '
        f'{user.get("passport_issue_date", "__________")},'
    )
    doc.add_paragraph(f'проживающий по адресу: {user.get("address", "__________________")},')
    doc.add_paragraph(
        f'телефон: {user.get("phone", "______________")}, '
        f'e-mail: {user.get("email", "______________")},'
    )
    doc.add_paragraph(f'ИНН: {user.get("inn", "______________")},')
    doc.add_paragraph()
    doc.add_paragraph(
        f'даю своё согласие компании "{company_name}" на обработку моих персональных данных.'
    )
    doc.add_paragraph(f'Дата: {datetime.now().strftime("%d.%m.%Y")}')
    doc.add_paragraph("Подпись: ___________________")
    filename = os.path.join(
        GENERATED_DIR,
        f"consent_{user['username']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx",
    )
    doc.save(filename)
    return filename

def generate_employment_consent(user, company_name, vacancy_title):
    doc = Document()
    title = doc.add_heading("СОГЛАСИЕ НА НАЙМ", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f'г. _____________                                    '
                      f'{datetime.now().strftime("%d.%m.%Y")}')
    doc.add_paragraph()
    doc.add_paragraph(f'Я, {user.get("full_name", "__________________")},')
    doc.add_paragraph(
        f'паспорт: серия {user.get("passport_series", "______")} '
        f'номер {user.get("passport_number", "______")},'
    )
    doc.add_paragraph(
        f'выдан {user.get("passport_issued_by", "______________")} '
        f'{user.get("passport_issue_date", "__________")},'
    )
    doc.add_paragraph(f'проживающий по адресу: {user.get("address", "__________________")},')
    doc.add_paragraph()
    doc.add_paragraph(
        f'настоящим подтверждаю своё согласие на трудоустройство в компанию '
        f'"{company_name}" на вакансию "{vacancy_title}".'
    )
    doc.add_paragraph()
    doc.add_paragraph(f'Дата: {datetime.now().strftime("%d.%m.%Y")}')
    doc.add_paragraph("Подпись: ___________________")
    filename = os.path.join(
        GENERATED_DIR,
        f"employment_{user['username']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx",
    )
    doc.save(filename)
    return filename

def open_file(filepath):
    if os.path.exists(filepath):
        try:
            if os.name == "nt":
                os.startfile(filepath)
            else:
                subprocess.call(["xdg-open", filepath])
        except Exception:
            pass

def is_valid_email(s):
    return bool(re.match(r"^[\w\.\-+]+@[\w\.\-]+\.[A-Za-z]{2,}$", s))

def is_valid_phone(s):
    digits = re.sub(r"\D", "", s)
    return 10 <= len(digits) <= 15

def is_valid_inn(s):
    return s.isdigit() and len(s) in (10, 12)

def is_valid_date(s):
    try:
        datetime.strptime(s, "%d.%m.%Y")
        return True
    except ValueError:
        return False

def parse_price(s):
    if s is None:
        return None
    cleaned = re.sub(r"[\s\u00a0,]", "", str(s))
    if not cleaned or not cleaned.lstrip("-").isdigit():
        return None
    val = int(cleaned)
    return val if val >= 0 else None

def format_money(amount):
    try:
        n = int(amount)
    except (TypeError, ValueError):
        n = 0
    s = f"{n:,}".replace(",", " ")
    return f"{s} ₽"

def skill_match_percent(user_skills, required_skills):
    if not required_skills:
        return 0
    confirmed = {s["name"] for s in user_skills if s.get("confirmed")}
    matches = sum(1 for r in required_skills if r in confirmed)
    return int(round(matches / len(required_skills) * 100))

def get_reviews_for(data, target_id, target_role):
    return [r for r in data.get("reviews", [])
            if r.get("target_id") == target_id and r.get("target_role") == target_role]

def avg_rating(reviews):
    if not reviews:
        return None
    return sum(r.get("rating", 0) for r in reviews) / len(reviews)

def format_stars(avg, count=None):
    if avg is None:
        return "— нет отзывов"
    rounded = int(round(avg))
    stars = "★" * rounded + "☆" * (5 - rounded)
    base = f"{stars}  {avg:.1f}"
    if count is not None:
        base += f"  ({count})"
    return base

def today_str():
    return datetime.now().strftime("%Y-%m-%d")

def add_days_str(start_str, days):
    try:
        d = datetime.strptime(start_str, "%Y-%m-%d")
    except Exception:
        d = datetime.now()
    end = d.replace() if days == 0 else d
    from datetime import timedelta
    return (d + timedelta(days=max(0, int(days)))).strftime("%Y-%m-%d")

def days_between(start_str, end_str):
    try:
        a = datetime.strptime(start_str, "%Y-%m-%d")
        b = datetime.strptime(end_str, "%Y-%m-%d")
        return (b - a).days
    except Exception:
        return None

def days_left(end_str):
    return days_between(today_str(), end_str)

CRITERIA = ["skills", "reputation", "experience", "completeness", "reliability"]

BASE_WEIGHTS = {
    "skills":       0.40,
    "reputation":   0.20,
    "experience":   0.15,
    "completeness": 0.10,
    "reliability":  0.15,
}

PROFILE_FIELDS = [
    "full_name", "inn", "phone", "email", "address",
    "passport_series", "passport_number",
    "passport_issued_by", "passport_issue_date",
]

def f_skills(user, vacancy):
    required = vacancy.get("required_skills", [])
    if not required:
        return 0.0
    confirmed = {s["name"] for s in user.get("skills", []) if s.get("confirmed")}
    return sum(1 for r in required if r in confirmed) / len(required)

def f_reputation(user, data):
    reviews = get_reviews_for(data, user["id"], "jobseeker")
    avg = avg_rating(reviews)
    if avg is None:
        return 0.5
    return max(0.0, min(1.0, avg / 5.0))

def f_experience(user):
    n = len(user.get("work_history", []))
    import math
    return 1.0 - math.exp(-n / 3.0)

def f_completeness(user):
    filled = sum(1 for field in PROFILE_FIELDS
                 if str(user.get(field, "")).strip())
    return filled / len(PROFILE_FIELDS)

def f_reliability(user):
    history = user.get("work_history", [])
    if not history:
        return 0.5
    on_time = 0
    total = 0
    for h in history:
        planned = h.get("planned_end")
        actual = h.get("end_date")
        if not planned or not actual:
            continue
        total += 1
        delta = days_between(planned, actual)
        if delta is not None and delta <= 0:
            on_time += 1
    if total == 0:
        return 0.5
    return on_time / total

def compute_features(user, vacancy, data):
    return {
        "skills":       f_skills(user, vacancy),
        "reputation":   f_reputation(user, data),
        "experience":   f_experience(user),
        "completeness": f_completeness(user),
        "reliability":  f_reliability(user),
    }

def _pearson(xs, ys):
    n = len(xs)
    if n < 3:
        return 0.0
    mx = sum(xs) / n
    my = sum(ys) / n
    num = sum((xs[i] - mx) * (ys[i] - my) for i in range(n))
    dx = sum((xs[i] - mx) ** 2 for i in range(n)) ** 0.5
    dy = sum((ys[i] - my) ** 2 for i in range(n)) ** 0.5
    if dx == 0 or dy == 0:
        return 0.0
    return num / (dx * dy)

def calibrate_weights(data, alpha=0.5):
    seekers = [u for u in data.get("users", []) if u["role"] == "jobseeker"]

    examples = []
    for s in seekers:
        reviews = get_reviews_for(data, s["id"], "jobseeker")
        if not reviews:
            continue
        target = avg_rating(reviews) / 5.0
        feats = {
            "skills":       0.0,
            "reputation":   target,
            "experience":   f_experience(s),
            "completeness": f_completeness(s),
            "reliability":  f_reliability(s),
        }
        examples.append((feats, target))

    corrs = {}
    for c in CRITERIA:
        if c == "reputation":
            continue
        xs = [ex[0][c] for ex in examples]
        ys = [ex[1]    for ex in examples]
        corrs[c] = max(0.0, _pearson(xs, ys))

    if len(examples) < 3 or sum(corrs.values()) == 0:
        return {
            "weights":        dict(BASE_WEIGHTS),
            "mode":           "base",
            "sample_size":    len(examples),
            "correlations":   corrs,
        }

    rep_base = BASE_WEIGHTS["reputation"]
    remaining = 1.0 - rep_base
    total_corr = sum(corrs.values())
    corr_weights = {c: corrs[c] / total_corr * remaining for c in corrs}
    corr_weights["reputation"] = rep_base

    final = {c: (1 - alpha) * BASE_WEIGHTS[c] + alpha * corr_weights[c]
             for c in CRITERIA}
    total = sum(final.values())
    final = {c: v / total for c, v in final.items()}

    return {
        "weights":      final,
        "mode":         "calibrated",
        "sample_size":  len(examples),
        "correlations": corrs,
    }

def match_score(user, vacancy, data, weights=None):
    if weights is None:
        calib = calibrate_weights(data)
        weights = calib["weights"]
    feats = compute_features(user, vacancy, data)
    contribs = {c: weights[c] * feats[c] for c in CRITERIA}
    score = sum(contribs.values())
    return {
        "score":         score,
        "percent":       int(round(score * 100)),
        "features":      feats,
        "contributions": contribs,
        "weights":       weights,
    }

def rank_candidates(vacancy, data, top_k=None):
    calib = calibrate_weights(data)
    weights = calib["weights"]
    seekers = [u for u in data.get("users", [])
               if u["role"] == "jobseeker"
               and not u.get("blocked")
               and u.get("status", "Свободен") != "Нанят"]
    results = []
    for s in seekers:
        r = match_score(s, vacancy, data, weights=weights)
        r["user"] = s
        results.append(r)
    results.sort(key=lambda x: x["score"], reverse=True)
    if top_k:
        results = results[:top_k]
    return {"candidates": results, "calibration": calib}

class LoginApp:
    def __init__(self, root):
        self.root = root
        self.root.title("HR Платформа — Вход")
        self.root.geometry("920x560")
        self.root.configure(bg=Theme.BG)
        self.root.resizable(False, False)
        setup_ttk_styles()
        ensure_dirs()
        setup_logging()
        logging.getLogger("hr.app").info("запускаю")
        logging.getLogger("hr.app").info("кто то будет нанят сегодня")
        self.data = load_data()

        self._center_window(920, 560)
        self._build_ui()

    def _center_window(self, w, h):
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        left = tk.Frame(self.root, bg=Theme.PRIMARY, width=400)
        left.pack(side=tk.LEFT, fill=tk.BOTH)
        left.pack_propagate(False)

        brand = tk.Frame(left, bg=Theme.PRIMARY)
        brand.place(relx=0.5, rely=0.5, anchor="center")

        tk.Label(brand, text="💼", font=(Theme.FONT, 80),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack()
        tk.Label(brand, text="HR Платформа", font=(Theme.FONT, 28, "bold"),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack(pady=(10, 4))
        tk.Label(brand, text="Система временного найма персонала",
                 font=(Theme.FONT, 11),
                 bg=Theme.PRIMARY, fg="#dbeafe").pack()

        feats = tk.Frame(brand, bg=Theme.PRIMARY)
        feats.pack(pady=(40, 0))
        for icon, text in [("⚡", "Быстрый подбор"),
                           ("🎯", "Точное соответствие"),
                           ("📄", "Автогенерация документов")]:
            row = tk.Frame(feats, bg=Theme.PRIMARY)
            row.pack(anchor="w", pady=3)
            tk.Label(row, text=icon, font=(Theme.FONT, 14),
                     bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack(side=tk.LEFT)
            tk.Label(row, text=text, font=(Theme.FONT, 11),
                     bg=Theme.PRIMARY, fg="#dbeafe").pack(side=tk.LEFT, padx=(10, 0))

        right = tk.Frame(self.root, bg=Theme.BG_CARD)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        form = tk.Frame(right, bg=Theme.BG_CARD)
        form.place(relx=0.5, rely=0.5, anchor="center", width=360)

        tk.Label(form, text="Добро пожаловать", font=Theme.FONT_TITLE,
                 bg=Theme.BG_CARD, fg=Theme.TEXT).pack(anchor="w")
        tk.Label(form, text="Войдите в свою учётную запись",
                 font=Theme.FONT_BODY,
                 bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY).pack(anchor="w", pady=(4, 24))

        tk.Label(form, text="Логин", font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG_CARD, fg=Theme.TEXT).pack(anchor="w", pady=(0, 4))
        self.entry_login = ModernEntry(form)
        self.entry_login.pack(fill=tk.X, pady=(0, 14))

        tk.Label(form, text="Пароль", font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG_CARD, fg=Theme.TEXT).pack(anchor="w", pady=(0, 4))
        self.entry_pass = ModernEntry(form, show="•")
        self.entry_pass.pack(fill=tk.X, pady=(0, 20))

        self.entry_pass.entry.bind("<Return>", lambda e: self.login())
        self.entry_login.entry.bind("<Return>", lambda e: self.login())

        ModernButton(form, text="Войти в систему", command=self.login,
                     style="primary", pady=10).pack(fill=tk.X)

        sep = tk.Frame(form, bg=Theme.BORDER, height=1)
        sep.pack(fill=tk.X, pady=20)

        tk.Label(form, text="Ещё нет аккаунта?", font=Theme.FONT_BODY,
                 bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY).pack()
        ModernButton(form, text="Зарегистрироваться как соискатель",
                     command=self.register, style="ghost", pady=10).pack(fill=tk.X, pady=(8, 0))

        self.entry_login.focus()

    def login(self):
        username = self.entry_login.get().strip()
        password = self.entry_pass.get()
        if not username or not password:
            messagebox.showerror("Ошибка", "Введите логин и пароль")
            return
        for u in self.data["users"]:
            if u["username"] == username and u["password"] == password:
                if u.get("blocked"):
                    audit("login_blocked", actor=u)
                    logging.getLogger("hr.app").warning(
                        f"Заблокированный пользователь пытался войти: {username}")
                    messagebox.showerror("Доступ запрещён",
                                         "Ваша учётная запись заблокирована.\n"
                                         "Обратитесь к администратору.")
                    return
                audit("login_success", actor=u)
                logging.getLogger("hr.app").info(f"Вход: {username} ({u['role']})")
                self.root.destroy()
                role = u["role"]
                if role == "admin":
                    AdminApp(u, self.data)
                elif role == "company":
                    CompanyApp(u, self.data)
                elif role == "jobseeker":
                    JobSeekerApp(u, self.data)
                elif role == "skill_manager":
                    SkillManagerApp(u, self.data)
                return
        audit("login_failed", details={"username": username})
        logging.getLogger("hr.app").warning(f"Неудачная попытка входа: {username}")
        messagebox.showerror("Ошибка", "Неверный логин или пароль")

    def register(self):
        RegistrationWindow(self.root, self.data)

class RegistrationWindow:
    def __init__(self, parent, data):
        self.data = data
        self.win = tk.Toplevel(parent)
        self.win.title("Регистрация соискателя")
        self.win.geometry("560x720")
        self.win.configure(bg=Theme.BG)
        self.win.grab_set()
        self.win.resizable(False, False)

        self.win.update_idletasks()
        sw = self.win.winfo_screenwidth()
        sh = self.win.winfo_screenheight()
        self.win.geometry(f"560x720+{(sw-560)//2}+{(sh-720)//2}")

        header = tk.Frame(self.win, bg=Theme.PRIMARY, height=90)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        h_inner = tk.Frame(header, bg=Theme.PRIMARY)
        h_inner.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(h_inner, text="👤 Регистрация соискателя",
                 font=(Theme.FONT, 18, "bold"),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack()
        tk.Label(h_inner, text="Заполните все поля для создания анкеты",
                 font=Theme.FONT_BODY,
                 bg=Theme.PRIMARY, fg="#dbeafe").pack(pady=(4, 0))

        container = tk.Frame(self.win, bg=Theme.BG)
        container.pack(fill=tk.BOTH, expand=True)
        canvas = tk.Canvas(container, bg=Theme.BG, highlightthickness=0)
        sb = ttk.Scrollbar(container, orient="vertical", command=canvas.yview,
                           style="Modern.Vertical.TScrollbar")
        scrollable = tk.Frame(canvas, bg=Theme.BG)
        scrollable.bind("<Configure>",
                        lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw", width=540)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        def on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", on_mousewheel)
        self.win.protocol("WM_DELETE_WINDOW",
                          lambda: (canvas.unbind_all("<MouseWheel>"), self.win.destroy()))

        form = tk.Frame(scrollable, bg=Theme.BG, padx=30, pady=20)
        form.pack(fill=tk.BOTH, expand=True)

        sections = [
            ("🔑 Учётные данные", [
                ("Логин", "login", False),
                ("Пароль", "password", True),
                ("Подтверждение пароля", "password2", True),
            ]),
            ("📝 Персональная информация", [
                ("ФИО", "fio", False),
                ("ИНН", "inn", False),
                ("Телефон", "phone", False),
                ("Email", "email", False),
                ("Адрес", "address", False),
            ]),
            ("🆔 Паспортные данные", [
                ("Серия паспорта", "pass_series", False),
                ("Номер паспорта", "pass_number", False),
                ("Кем выдан", "pass_issued", False),
                ("Дата выдачи (ДД.ММ.ГГГГ)", "pass_date", False),
            ]),
        ]

        self.entries = {}
        for section_title, fields in sections:
            tk.Label(form, text=section_title,
                     font=Theme.FONT_SUBHEADING,
                     bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(14, 8))
            card = tk.Frame(form, bg=Theme.BG_CARD, bd=1, relief="solid",
                            highlightbackground=Theme.BORDER, highlightthickness=1)
            card.pack(fill=tk.X)
            inner = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=12)
            inner.pack(fill=tk.BOTH)
            for label, key, secret in fields:
                tk.Label(inner, text=f"{label} *", font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY).pack(anchor="w",
                                                                         pady=(6, 2))
                entry = ModernEntry(inner, show="•" if secret else None)
                entry.pack(fill=tk.X, pady=(0, 4))
                self.entries[key] = entry

        tk.Label(form, text="📎 Документы", font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(14, 8))
        docs_card = tk.Frame(form, bg=Theme.BG_CARD, bd=1, relief="solid",
                             highlightbackground=Theme.BORDER, highlightthickness=1)
        docs_card.pack(fill=tk.X)
        docs_inner = tk.Frame(docs_card, bg=Theme.BG_CARD, padx=16, pady=12)
        docs_inner.pack(fill=tk.BOTH)

        self.docs_listbox = tk.Listbox(
            docs_inner, height=4, bd=1, relief="solid",
            font=Theme.FONT_BODY, bg=Theme.BG_CARD, fg=Theme.TEXT,
            selectbackground=Theme.PRIMARY_LIGHT,
            selectforeground=Theme.TEXT, highlightthickness=0,
        )
        self.docs_listbox.pack(fill=tk.X, pady=(0, 8))
        btn_row = tk.Frame(docs_inner, bg=Theme.BG_CARD)
        btn_row.pack(fill=tk.X)
        ModernButton(btn_row, text="＋ Прикрепить файл",
                     command=self._attach, style="ghost").pack(side=tk.LEFT)
        ModernButton(btn_row, text="✕ Удалить выбранный",
                     command=self._remove_doc, style="ghost").pack(side=tk.LEFT, padx=(8, 0))

        actions = tk.Frame(form, bg=Theme.BG)
        actions.pack(fill=tk.X, pady=(24, 10))
        ModernButton(actions, text="Зарегистрироваться",
                     command=self._register, style="primary",
                     pady=10).pack(fill=tk.X)
        ModernButton(actions, text="Отмена", command=self.win.destroy,
                     style="ghost", pady=10).pack(fill=tk.X, pady=(8, 0))

    def _attach(self):
        f = filedialog.askopenfilename(parent=self.win)
        if f:
            self.docs_listbox.insert(tk.END, f)

    def _remove_doc(self):
        sel = self.docs_listbox.curselection()
        if sel:
            self.docs_listbox.delete(sel[0])

    def _register(self):
        values = {k: e.get().strip() for k, e in self.entries.items()}

        empty = [k for k, v in values.items() if not v]
        if empty:
            messagebox.showerror("Ошибка", "Заполните все поля", parent=self.win)
            return

        if values["password"] != values["password2"]:
            messagebox.showerror("Ошибка", "Пароли не совпадают", parent=self.win)
            return
        if len(values["password"]) < 3:
            messagebox.showerror("Ошибка",
                                 "Пароль должен быть не короче 3 символов",
                                 parent=self.win)
            return

        if not is_valid_email(values["email"]):
            messagebox.showerror("Ошибка", "Некорректный email", parent=self.win)
            return
        if not is_valid_phone(values["phone"]):
            messagebox.showerror("Ошибка",
                                 "Некорректный телефон (10–15 цифр)",
                                 parent=self.win)
            return
        if not is_valid_inn(values["inn"]):
            messagebox.showerror("Ошибка",
                                 "ИНН должен содержать 10 или 12 цифр",
                                 parent=self.win)
            return
        if not is_valid_date(values["pass_date"]):
            messagebox.showerror("Ошибка",
                                 "Дата должна быть в формате ДД.ММ.ГГГГ",
                                 parent=self.win)
            return

        if self.docs_listbox.size() == 0:
            messagebox.showerror("Ошибка", "Прикрепите документы", parent=self.win)
            return

        if any(u["username"] == values["login"] for u in self.data["users"]):
            messagebox.showerror("Ошибка", "Логин занят", parent=self.win)
            return

        new_id = self.data["next_id"]
        self.data["next_id"] += 1

        docs = []
        for i in range(self.docs_listbox.size()):
            src = self.docs_listbox.get(i)
            if os.path.exists(src):
                dest = os.path.join(UPLOAD_DIR, f"{new_id}_{os.path.basename(src)}")
                shutil.copy2(src, dest)
                docs.append(dest)

        user = {
            "id": new_id,
            "username": values["login"], "password": values["password"],
            "role": "jobseeker", "blocked": False, "status": "Свободен",
            "hired_company": None, "hired_vacancy_title": None,
            "full_name": values["fio"], "inn": values["inn"],
            "phone": values["phone"], "email": values["email"],
            "address": values["address"],
            "passport_series": values["pass_series"],
            "passport_number": values["pass_number"],
            "passport_issued_by": values["pass_issued"],
            "passport_issue_date": values["pass_date"],
            "skills": [], "documents": docs,
        }
        self.data["users"].append(user)
        save_data(self.data)
        audit("register", actor=user, details={"documents_count": len(docs)})
        messagebox.showinfo("Успех",
                            "Регистрация завершена!\nТеперь вы можете войти в систему.",
                            parent=self.win)
        self.win.destroy()

class SidebarApp:

    def __init__(self, title, geometry="1280x760"):
        self.root = tk.Tk()
        self.root.title(title)
        self.root.geometry(geometry)
        self.root.configure(bg=Theme.BG)
        self.root.minsize(1100, 640)
        setup_ttk_styles()

        self.root.update_idletasks()
        w, h = [int(x) for x in geometry.split("x")]
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        self.sidebar = tk.Frame(self.root, bg=Theme.SIDEBAR_BG, width=240)
        self.sidebar.pack(side=tk.LEFT, fill=tk.Y)
        self.sidebar.pack_propagate(False)

        self.content = tk.Frame(self.root, bg=Theme.BG)
        self.content.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.menu_buttons = {}
        self.current_view = None

    def build_sidebar(self, brand_icon, brand_title, brand_subtitle, menu_items, on_logout):
        brand = tk.Frame(self.sidebar, bg=Theme.SIDEBAR_BG, pady=24)
        brand.pack(fill=tk.X)
        tk.Label(brand, text=brand_icon, font=(Theme.FONT, 32),
                 bg=Theme.SIDEBAR_BG, fg=Theme.TEXT_WHITE).pack()
        tk.Label(brand, text=brand_title, font=(Theme.FONT, 13, "bold"),
                 bg=Theme.SIDEBAR_BG, fg=Theme.TEXT_WHITE).pack(pady=(6, 0))
        tk.Label(brand, text=brand_subtitle, font=Theme.FONT_SMALL,
                 bg=Theme.SIDEBAR_BG, fg=Theme.TEXT_MUTED,
                 wraplength=200).pack()

        tk.Frame(self.sidebar, bg=Theme.SIDEBAR_HOVER, height=1).pack(fill=tk.X, padx=20)

        menu_area = tk.Frame(self.sidebar, bg=Theme.SIDEBAR_BG)
        menu_area.pack(fill=tk.BOTH, expand=True, pady=12)

        for key, icon, label, callback in menu_items:
            btn = self._make_menu_item(menu_area, key, icon, label, callback)
            btn.pack(fill=tk.X, padx=10, pady=2)
            self.menu_buttons[key] = btn

        bottom = tk.Frame(self.sidebar, bg=Theme.SIDEBAR_BG, pady=16)
        bottom.pack(fill=tk.X, side=tk.BOTTOM)
        tk.Frame(bottom, bg=Theme.SIDEBAR_HOVER, height=1).pack(fill=tk.X, padx=20, pady=(0, 12))
        logout = tk.Label(bottom, text="  🚪   Выйти",
                          font=Theme.FONT_BODY_BOLD, anchor="w",
                          bg=Theme.SIDEBAR_BG, fg="#f87171",
                          padx=16, pady=10, cursor="hand2")
        logout.pack(fill=tk.X, padx=10)
        logout.bind("<Button-1>", lambda e: on_logout())
        logout.bind("<Enter>", lambda e: logout.config(bg=Theme.SIDEBAR_HOVER))
        logout.bind("<Leave>", lambda e: logout.config(bg=Theme.SIDEBAR_BG))

    def _make_menu_item(self, parent, key, icon, label, callback):
        btn = tk.Label(parent, text=f"  {icon}   {label}",
                       font=Theme.FONT_BODY_BOLD, anchor="w",
                       bg=Theme.SIDEBAR_BG, fg="#cbd5e1",
                       padx=16, pady=10, cursor="hand2")

        def on_click(e):
            self.set_active_menu(key)
            callback()

        def on_enter(e):
            if self.current_view != key:
                btn.config(bg=Theme.SIDEBAR_HOVER, fg=Theme.TEXT_WHITE)

        def on_leave(e):
            if self.current_view != key:
                btn.config(bg=Theme.SIDEBAR_BG, fg="#cbd5e1")

        btn.bind("<Button-1>", on_click)
        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)
        return btn

    def set_active_menu(self, key):
        self.current_view = key
        for k, btn in self.menu_buttons.items():
            if k == key:
                btn.config(bg=Theme.SIDEBAR_ACTIVE, fg=Theme.TEXT_WHITE)
            else:
                btn.config(bg=Theme.SIDEBAR_BG, fg="#cbd5e1")

    def clear_content(self):
        for w in self.content.winfo_children():
            w.destroy()

    def confirm(self, title, message):
        return messagebox.askyesno(title, message, parent=self.root)

    def logout(self):
        audit("logout", actor=getattr(self, "user", None))
        self.root.destroy()
        root = tk.Tk()
        LoginApp(root)
        root.mainloop()

class ReviewWindow:
    def __init__(self, parent, data, author, target, on_done=None):
        self.data = data
        self.author = author
        self.target = target
        self.on_done = on_done
        self.rating = tk.IntVar(value=5)

        self.win = tk.Toplevel(parent)
        self.win.title("Оставить отзыв")
        self.win.geometry("480x420")
        self.win.configure(bg=Theme.BG)
        self.win.grab_set()
        self.win.resizable(False, False)

        self.win.update_idletasks()
        sw = self.win.winfo_screenwidth()
        sh = self.win.winfo_screenheight()
        self.win.geometry(f"480x420+{(sw-480)//2}+{(sh-420)//2}")

        header = tk.Frame(self.win, bg=Theme.PRIMARY, height=80)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        h_inner = tk.Frame(header, bg=Theme.PRIMARY)
        h_inner.place(relx=0.5, rely=0.5, anchor="center")
        target_name = (target.get("full_name")
                       or target.get("company_name")
                       or target["username"])
        tk.Label(h_inner, text=f"💬 Отзыв о {target_name}",
                 font=(Theme.FONT, 14, "bold"),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack()

        body = tk.Frame(self.win, bg=Theme.BG, padx=24, pady=20)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(body, text="Оценка", font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 6))
        stars_row = tk.Frame(body, bg=Theme.BG)
        stars_row.pack(anchor="w", pady=(0, 14))
        self.star_labels = []
        for i in range(1, 6):
            lbl = tk.Label(stars_row, text="★", font=(Theme.FONT, 30),
                           bg=Theme.BG, fg=Theme.WARNING, cursor="hand2")
            lbl.pack(side=tk.LEFT, padx=4)
            lbl.bind("<Button-1>", lambda e, v=i: self._set_rating(v))
            self.star_labels.append(lbl)
        self._set_rating(5)

        tk.Label(body, text="Комментарий", font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 6))
        txt_frame = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                             highlightbackground=Theme.BORDER, highlightthickness=1)
        txt_frame.pack(fill=tk.BOTH, expand=True)
        self.txt = tk.Text(txt_frame, height=6, bd=0, relief="flat",
                           font=Theme.FONT_BODY, bg=Theme.BG_CARD, fg=Theme.TEXT,
                           highlightthickness=0, padx=10, pady=8,
                           insertbackground=Theme.PRIMARY, wrap="word")
        self.txt.pack(fill=tk.BOTH, expand=True)

        btns = tk.Frame(body, bg=Theme.BG)
        btns.pack(fill=tk.X, pady=(14, 0))
        ModernButton(btns, text="Отправить отзыв", command=self._submit,
                     style="success", pady=10
                     ).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ModernButton(btns, text="Отмена", command=self.win.destroy,
                     style="ghost", pady=10
                     ).pack(side=tk.LEFT, padx=(8, 0))

    def _set_rating(self, value):
        self.rating.set(value)
        for i, lbl in enumerate(self.star_labels, start=1):
            lbl.config(fg=Theme.WARNING if i <= value else Theme.BORDER)

    def _submit(self):
        text = self.txt.get("1.0", tk.END).strip()
        if not text:
            messagebox.showerror("Ошибка", "Напишите комментарий",
                                 parent=self.win)
            return
        new_id = self.data.get("next_review_id", 1)
        self.data["next_review_id"] = new_id + 1
        review = {
            "id": new_id,
            "author_id":   self.author["id"],
            "author_role": self.author["role"],
            "author_name": (self.author.get("full_name")
                            or self.author.get("company_name")
                            or self.author["username"]),
            "target_id":   self.target["id"],
            "target_role": self.target["role"],
            "rating":      self.rating.get(),
            "text":        text,
            "created_at":  datetime.now().strftime("%Y-%m-%d %H:%M"),
        }
        self.data.setdefault("reviews", []).append(review)
        save_data(self.data)
        audit("submit_review", actor=self.author,
              details={"review_id": new_id,
                       "target_id": self.target["id"],
                       "target_role": self.target["role"],
                       "rating": self.rating.get()})
        messagebox.showinfo("Спасибо!", "Отзыв сохранён", parent=self.win)
        self.win.destroy()
        if self.on_done:
            self.on_done()

class VacancyDetailsWindow:
    def __init__(self, parent, data, vacancy, current_user=None):
        self.data = data
        self.vacancy = vacancy
        self.current_user = current_user

        self.win = tk.Toplevel(parent)
        self.win.title(f"Вакансия: {vacancy['title']}")
        self.win.geometry("620x640")
        self.win.configure(bg=Theme.BG)
        self.win.grab_set()

        self.win.update_idletasks()
        sw = self.win.winfo_screenwidth()
        sh = self.win.winfo_screenheight()
        self.win.geometry(f"620x640+{(sw-620)//2}+{(sh-640)//2}")

        company = next((u for u in data["users"]
                        if u["id"] == vacancy["company_id"]), None)
        company_name = company.get("company_name") if company else "—"

        header = tk.Frame(self.win, bg=Theme.PRIMARY, height=110)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        h_inner = tk.Frame(header, bg=Theme.PRIMARY)
        h_inner.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(h_inner, text=f"💼 {vacancy['title']}",
                 font=(Theme.FONT, 18, "bold"),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack()
        tk.Label(h_inner, text=f"{company_name}",
                 font=Theme.FONT_BODY,
                 bg=Theme.PRIMARY, fg="#dbeafe").pack(pady=(2, 0))

        body = tk.Frame(self.win, bg=Theme.BG, padx=20, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        info_row = tk.Frame(body, bg=Theme.BG)
        info_row.pack(fill=tk.X, pady=(0, 14))
        for i in range(3):
            info_row.grid_columnconfigure(i, weight=1)

        self._info_tile(info_row, "Оплата",
                        format_money(vacancy.get("price", 0)),
                        Theme.SUCCESS, "💰").grid(row=0, column=0, sticky="ew",
                                                  padx=(0, 6))
        self._info_tile(info_row, "Срок",
                        f"{vacancy.get('duration_days', 30)} дн.",
                        Theme.PRIMARY, "📅").grid(row=0, column=1, sticky="ew",
                                                   padx=6)
        if current_user and current_user.get("role") == "jobseeker":
            pct = skill_match_percent(current_user.get("skills", []),
                                      vacancy.get("required_skills", []))
            color = (Theme.SUCCESS if pct >= 70
                     else Theme.WARNING if pct >= 40
                     else Theme.DANGER)
            self._info_tile(info_row, "Совпадение навыков",
                            f"{pct}%", color, "🎯"
                            ).grid(row=0, column=2, sticky="ew", padx=(6, 0))
        else:
            self._info_tile(info_row, "Создано",
                            vacancy.get("created_at", "—"),
                            Theme.INFO, "🕐"
                            ).grid(row=0, column=2, sticky="ew", padx=(6, 0))

        tk.Label(body, text="Описание", font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(6, 6))
        desc_card = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                             highlightbackground=Theme.BORDER, highlightthickness=1)
        desc_card.pack(fill=tk.X)
        tk.Label(desc_card, text=vacancy.get("description", "—"),
                 font=Theme.FONT_BODY, bg=Theme.BG_CARD, fg=Theme.TEXT,
                 justify="left", anchor="w", wraplength=560,
                 padx=14, pady=12).pack(anchor="w")

        tk.Label(body, text="Требуемые навыки", font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(14, 6))
        skills_row = tk.Frame(body, bg=Theme.BG)
        skills_row.pack(fill=tk.X)
        user_confirmed = (set(s["name"] for s in current_user.get("skills", [])
                              if s.get("confirmed"))
                          if current_user else set())
        for s in vacancy.get("required_skills", []):
            has_it = s in user_confirmed
            chip_bg = Theme.SUCCESS_LIGHT if has_it else Theme.HOVER
            chip_fg = Theme.SUCCESS_DARK if has_it else Theme.TEXT_SECONDARY
            prefix = "✓  " if has_it else ""
            tk.Label(skills_row, text=f"  {prefix}{s}  ",
                     font=Theme.FONT_SMALL, bg=chip_bg, fg=chip_fg,
                     padx=6, pady=4, bd=1, relief="solid"
                     ).pack(side=tk.LEFT, padx=(0, 6), pady=4)

        tk.Label(body, text="Отзывы о компании", font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(14, 6))
        rev_card = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                            highlightbackground=Theme.BORDER, highlightthickness=1)
        rev_card.pack(fill=tk.BOTH, expand=True)
        reviews = get_reviews_for(data, vacancy["company_id"], "company")
        avg = avg_rating(reviews)
        tk.Label(rev_card, text=format_stars(avg, len(reviews)),
                 font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG_CARD, fg=Theme.WARNING,
                 padx=14, pady=10).pack(anchor="w")
        tk.Frame(rev_card, bg=Theme.BORDER, height=1).pack(fill=tk.X)

        rev_inner = tk.Frame(rev_card, bg=Theme.BG_CARD)
        rev_inner.pack(fill=tk.BOTH, expand=True, padx=14, pady=10)
        if reviews:
            for r in reviews[-5:]:
                row = tk.Frame(rev_inner, bg=Theme.BG_CARD)
                row.pack(fill=tk.X, pady=4)
                stars = "★" * r["rating"] + "☆" * (5 - r["rating"])
                tk.Label(row, text=stars, font=Theme.FONT_BODY,
                         bg=Theme.BG_CARD, fg=Theme.WARNING
                         ).pack(side=tk.LEFT)
                tk.Label(row, text=f"  от {r.get('author_name', '—')}  ·  "
                                   f"{r.get('created_at', '')}",
                         font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED
                         ).pack(side=tk.LEFT)
                tk.Label(rev_inner, text=r.get("text", ""),
                         font=Theme.FONT_BODY,
                         bg=Theme.BG_CARD, fg=Theme.TEXT,
                         anchor="w", justify="left", wraplength=540
                         ).pack(anchor="w", pady=(0, 6))
        else:
            tk.Label(rev_inner, text="Пока нет отзывов",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED).pack(anchor="w")

        btns = tk.Frame(body, bg=Theme.BG)
        btns.pack(fill=tk.X, pady=(14, 0))
        ModernButton(btns, text="Закрыть", command=self.win.destroy,
                     style="ghost", pady=10
                     ).pack(side=tk.RIGHT)

    def _info_tile(self, parent, title, value, color, icon):
        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        tk.Frame(card, bg=color, width=3).pack(side=tk.LEFT, fill=tk.Y)
        inner = tk.Frame(card, bg=Theme.BG_CARD)
        inner.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=12, pady=10)
        tk.Label(inner, text=f"{icon} {title}", font=Theme.FONT_SMALL,
                 bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY).pack(anchor="w")
        tk.Label(inner, text=str(value), font=(Theme.FONT, 16, "bold"),
                 bg=Theme.BG_CARD, fg=Theme.TEXT).pack(anchor="w")
        return card

class CandidateProfileWindow:

    def __init__(self, parent, data, candidate, viewer, vacancy=None):
        self.data = data
        self.candidate = candidate
        self.viewer = viewer
        self.vacancy = vacancy
        self._passport_revealed = False

        audit("view_candidate_profile", actor=viewer,
              details={"candidate_id": candidate["id"],
                       "vacancy_id": vacancy["id"] if vacancy else None})

        name = candidate.get("full_name") or candidate["username"]

        self.win = tk.Toplevel(parent)
        self.win.title(f"Кандидат: {name}")
        self.win.geometry("780x720")
        self.win.configure(bg=Theme.BG)
        self.win.grab_set()

        self.win.update_idletasks()
        sw = self.win.winfo_screenwidth()
        sh = self.win.winfo_screenheight()
        self.win.geometry(f"780x720+{(sw-780)//2}+{(sh-720)//2}")

        header = tk.Frame(self.win, bg=Theme.PRIMARY, height=120)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        h_inner = tk.Frame(header, bg=Theme.PRIMARY)
        h_inner.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(h_inner, text=f"👤 {name}",
                 font=(Theme.FONT, 20, "bold"),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack()

        status = candidate.get("status", "Свободен")
        status_icon = "✅" if status == "Нанят" else "🔍"
        tk.Label(h_inner, text=f"{status_icon}  {status}  ·  @{candidate['username']}",
                 font=Theme.FONT_BODY,
                 bg=Theme.PRIMARY, fg="#dbeafe").pack(pady=(4, 0))

        outer, scroll = make_scrollable(self.win)
        outer.pack(fill=tk.BOTH, expand=True)
        body = tk.Frame(scroll, bg=Theme.BG, padx=22, pady=18)
        body.pack(fill=tk.BOTH, expand=True)

        self._render_flags(body)
        if vacancy is not None:
            self._render_match_section(body)

        self._render_contacts(body)

        self._render_skills(body)

        self._render_metrics(body)

        self._render_history(body)

        self._render_reviews(body)

        self._render_documents(body)

        self._passport_container = tk.Frame(body, bg=Theme.BG)
        self._passport_container.pack(fill=tk.X, pady=(18, 8))
        self._render_passport()

        ModernButton(body, text="Закрыть", command=self.win.destroy,
                     style="ghost", pady=10
                     ).pack(fill=tk.X, pady=(16, 0))

    def _render_flags(self, parent):
        flags = []
        history = self.candidate.get("work_history", [])
        reviews = get_reviews_for(self.data, self.candidate["id"], "jobseeker")

        if not history:
            flags.append(("🆕 Новичок", "нет завершённых работ", Theme.INFO))

        if history:
            late = sum(1 for h in history
                       if h.get("planned_end") and h.get("end_date")
                       and (days_between(h["planned_end"], h["end_date"]) or 0) > 0)
            if late > 0:
                flags.append((f"⏰ Просрочки: {late}",
                              f"из {len(history)} работ завершены с опозданием",
                              Theme.WARNING))

        avg = avg_rating(reviews)
        if avg is not None and avg < 3.0 and len(reviews) >= 2:
            flags.append((f"⚠ Низкий рейтинг {avg:.1f}★",
                          f"{len(reviews)} отзывов", Theme.DANGER))
        if avg is not None and avg >= 4.5 and len(reviews) >= 3:
            flags.append((f"🌟 Высокий рейтинг {avg:.1f}★",
                          f"{len(reviews)} отзывов", Theme.SUCCESS))

        filled = sum(1 for f in PROFILE_FIELDS
                     if str(self.candidate.get(f, "")).strip())
        if filled < len(PROFILE_FIELDS):
            flags.append((f"📝 Профиль {filled}/{len(PROFILE_FIELDS)}",
                          "не все поля заполнены", Theme.WARNING))

        if len(history) >= 3:
            flags.append((f"📜 Опытный ({len(history)} работ)",
                          "проверенный соискатель", Theme.SUCCESS))

        if not flags:
            return

        tk.Label(parent, text="🏷️ Теги кандидата",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 6))
        chips = tk.Frame(parent, bg=Theme.BG)
        chips.pack(fill=tk.X, pady=(0, 14))
        row = tk.Frame(chips, bg=Theme.BG)
        row.pack(fill=tk.X)
        for i, (text, tooltip, color) in enumerate(flags):
            if i > 0 and i % 3 == 0:
                row = tk.Frame(chips, bg=Theme.BG)
                row.pack(fill=tk.X, pady=(4, 0))
            chip = tk.Frame(row, bg=Theme.BG_CARD, bd=1, relief="solid",
                            highlightbackground=color, highlightthickness=1)
            chip.pack(side=tk.LEFT, padx=(0, 8))
            inner = tk.Frame(chip, bg=Theme.BG_CARD)
            inner.pack(padx=10, pady=4)
            tk.Label(inner, text=text, font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG_CARD, fg=color).pack(anchor="w")
            tk.Label(inner, text=tooltip, font=Theme.FONT_SMALL,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED).pack(anchor="w")

    def _render_match_section(self, parent):
        result = match_score(self.candidate, self.vacancy, self.data)
        pct = result["percent"]
        color = (Theme.SUCCESS if pct >= 70
                 else Theme.WARNING if pct >= 40
                 else Theme.DANGER)

        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=color, highlightthickness=2)
        card.pack(fill=tk.X, pady=(0, 14))
        inner = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=12)
        inner.pack(fill=tk.X)

        top = tk.Frame(inner, bg=Theme.BG_CARD)
        top.pack(fill=tk.X)
        tk.Label(top, text="🧠 AdaptiveMatch для этой вакансии",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG_CARD, fg=Theme.TEXT).pack(side=tk.LEFT)
        tk.Label(top, text=f"{pct}%",
                 font=(Theme.FONT, 22, "bold"),
                 bg=Theme.BG_CARD, fg=color).pack(side=tk.RIGHT)

        labels = {
            "skills":       "🎯 Навыки",
            "reputation":   "⭐ Репутация",
            "experience":   "📜 Опыт",
            "completeness": "📝 Профиль",
            "reliability":  "⏰ Срок",
        }
        feats_row = tk.Frame(inner, bg=Theme.BG_CARD)
        feats_row.pack(fill=tk.X, pady=(8, 8))
        for c in CRITERIA:
            v = result["features"][c]
            tk.Label(feats_row,
                     text=f"{labels[c]} {int(v*100)}%",
                     font=Theme.FONT_SMALL,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY
                     ).pack(side=tk.LEFT, padx=(0, 14))

        ModernButton(inner, text="📐 Почему такой балл?",
                     command=self._show_explanation,
                     style="ghost", padx=10, pady=6
                     ).pack(anchor="w")

    def _show_explanation(self):
        from types import SimpleNamespace
        result = match_score(self.candidate, self.vacancy, self.data)
        _show_match_explanation_window(self.win, self.candidate,
                                       self.vacancy, result)

    def _render_contacts(self, parent):
        tk.Label(parent, text="📞 Контактная информация",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(6, 6))
        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        card.pack(fill=tk.X, pady=(0, 14))
        inner = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=12)
        inner.pack(fill=tk.X)

        rows = [
            ("Телефон", self.candidate.get("phone", "—")),
            ("Email",   self.candidate.get("email", "—")),
            ("ИНН",     self.candidate.get("inn", "—")),
            ("Адрес",   self.candidate.get("address", "—")),
        ]
        for label, value in rows:
            r = tk.Frame(inner, bg=Theme.BG_CARD)
            r.pack(fill=tk.X, pady=3)
            tk.Label(r, text=f"{label}:", font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY,
                     width=12, anchor="w").pack(side=tk.LEFT)
            tk.Label(r, text=value, font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG_CARD, fg=Theme.TEXT,
                     anchor="w", wraplength=580, justify="left"
                     ).pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _render_skills(self, parent):
        tk.Label(parent, text="⭐ Навыки",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(6, 6))
        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        card.pack(fill=tk.X, pady=(0, 14))
        inner = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=12)
        inner.pack(fill=tk.X)

        skills = self.candidate.get("skills", [])
        if not skills:
            tk.Label(inner, text="Соискатель не указал навыков",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED).pack(anchor="w")
            return

        required = set()
        if self.vacancy is not None:
            required = set(self.vacancy.get("required_skills", []))

        for i, s in enumerate(skills):
            if i % 4 == 0:
                row = tk.Frame(inner, bg=Theme.BG_CARD)
                row.pack(fill=tk.X, pady=2)
            confirmed = s.get("confirmed")
            questioned = s.get("questioned")
            is_required = s["name"] in required

            if confirmed and not questioned:
                prefix = "✓"
                bg_c = Theme.SUCCESS_LIGHT
                fg_c = Theme.SUCCESS_DARK
            elif questioned:
                prefix = "⚠"
                bg_c = Theme.WARNING_LIGHT
                fg_c = "#92400e"
            else:
                prefix = "○"
                bg_c = Theme.HOVER
                fg_c = Theme.TEXT_SECONDARY

            border_c = Theme.PRIMARY if is_required else Theme.BORDER

            chip = tk.Frame(row, bg=bg_c, bd=1, relief="solid",
                            highlightbackground=border_c,
                            highlightthickness=(2 if is_required else 1))
            chip.pack(side=tk.LEFT, padx=(0, 8), pady=2)
            marker = " ⭐" if is_required else ""
            tk.Label(chip, text=f"  {prefix}  {s['name']}{marker}  ",
                     font=Theme.FONT_SMALL, bg=bg_c, fg=fg_c,
                     padx=4, pady=4).pack()

        legend = tk.Frame(inner, bg=Theme.BG_CARD)
        legend.pack(fill=tk.X, pady=(10, 0))
        for text, color in [("✓ подтверждён", Theme.SUCCESS_DARK),
                            ("○ заявлен", Theme.TEXT_SECONDARY),
                            ("⚠ под сомнением", "#92400e"),
                            ("⭐ требуется в вакансии", Theme.PRIMARY)]:
            tk.Label(legend, text=text, font=Theme.FONT_SMALL,
                     bg=Theme.BG_CARD, fg=color).pack(side=tk.LEFT, padx=(0, 14))

    def _render_metrics(self, parent):
        history = self.candidate.get("work_history", [])
        reviews = get_reviews_for(self.data, self.candidate["id"], "jobseeker")

        total_earned = self.candidate.get("total_earned", 0)
        jobs_total = len(history)
        if history:
            checked = [h for h in history
                       if h.get("planned_end") and h.get("end_date")]
            if checked:
                on_time = sum(1 for h in checked
                              if (days_between(h["planned_end"],
                                               h["end_date"]) or 0) <= 0)
                reliability_pct = int(round(on_time / len(checked) * 100))
                reliability_str = f"{reliability_pct}%"
            else:
                reliability_str = "—"
        else:
            reliability_str = "—"

        avg = avg_rating(reviews)
        rating_str = (f"{avg:.1f} ★ ({len(reviews)})" if avg is not None
                      else "— нет отзывов")

        tk.Label(parent, text="📊 Метрики",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(6, 6))

        grid = tk.Frame(parent, bg=Theme.BG)
        grid.pack(fill=tk.X, pady=(0, 14))
        for i in range(4):
            grid.grid_columnconfigure(i, weight=1)

        create_stat_card(grid, "Заработано",
                         format_money(total_earned),
                         color=Theme.SUCCESS, icon="💰"
                        ).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        create_stat_card(grid, "Работ",
                         str(jobs_total),
                         color=Theme.PRIMARY, icon="📜"
                        ).grid(row=0, column=1, sticky="ew", padx=6)
        create_stat_card(grid, "Рейтинг",
                         rating_str,
                         color=Theme.WARNING, icon="⭐"
                        ).grid(row=0, column=2, sticky="ew", padx=6)
        create_stat_card(grid, "Без просрочки",
                         reliability_str,
                         color=Theme.INFO, icon="⏰"
                        ).grid(row=0, column=3, sticky="ew", padx=(6, 0))

    def _render_history(self, parent):
        history = self.candidate.get("work_history", [])
        tk.Label(parent, text="📜 История работы",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(6, 6))
        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        card.pack(fill=tk.X, pady=(0, 14))

        if not history:
            tk.Label(card, text="Пока нет завершённых мест работы",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED,
                     padx=16, pady=14).pack(anchor="w")
            return

        for i, h in enumerate(history[::-1]):
            row = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=10)
            row.pack(fill=tk.X)
            if i > 0:
                tk.Frame(card, bg=Theme.BORDER, height=1).pack(fill=tk.X)

            line1 = tk.Frame(row, bg=Theme.BG_CARD)
            line1.pack(fill=tk.X)
            tk.Label(line1, text=f"💼  {h.get('vacancy_title', '—')}",
                     font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG_CARD, fg=Theme.TEXT).pack(side=tk.LEFT)
            tk.Label(line1, text=format_money(h.get("salary", 0)),
                     font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG_CARD, fg=Theme.SUCCESS_DARK
                     ).pack(side=tk.RIGHT)

            line2 = tk.Frame(row, bg=Theme.BG_CARD)
            line2.pack(fill=tk.X, pady=(2, 0))
            tk.Label(line2,
                     text=f"{h.get('company_name', '—')}  ·  "
                          f"{h.get('start_date', '—')} → {h.get('end_date', '—')}",
                     font=Theme.FONT_SMALL,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED).pack(side=tk.LEFT)

            planned = h.get("planned_end")
            actual = h.get("end_date")
            if planned and actual:
                delta = days_between(planned, actual)
                if delta is not None and delta > 0:
                    tk.Label(line2,
                             text=f"⏰ просрочка {delta} д.",
                             font=Theme.FONT_SMALL,
                             bg=Theme.BG_CARD, fg=Theme.DANGER
                             ).pack(side=tk.RIGHT)
                elif delta is not None and delta <= 0:
                    tk.Label(line2, text="✓ в срок",
                             font=Theme.FONT_SMALL,
                             bg=Theme.BG_CARD, fg=Theme.SUCCESS_DARK
                             ).pack(side=tk.RIGHT)

    def _render_reviews(self, parent):
        reviews = get_reviews_for(self.data, self.candidate["id"], "jobseeker")
        tk.Label(parent, text="💬 Отзывы о соискателе",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(6, 6))
        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        card.pack(fill=tk.X, pady=(0, 14))

        if not reviews:
            tk.Label(card, text="Пока нет отзывов",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED,
                     padx=16, pady=14).pack(anchor="w")
            return

        avg = avg_rating(reviews)
        summary = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=10)
        summary.pack(fill=tk.X)
        tk.Label(summary, text=format_stars(avg, len(reviews)),
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG_CARD, fg=Theme.WARNING).pack(anchor="w")
        tk.Frame(card, bg=Theme.BORDER, height=1).pack(fill=tk.X)

        for i, r in enumerate(reviews[::-1]):
            row = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=10)
            row.pack(fill=tk.X)
            if i > 0:
                tk.Frame(card, bg=Theme.BORDER, height=1).pack(fill=tk.X)
            head = tk.Frame(row, bg=Theme.BG_CARD)
            head.pack(fill=tk.X)
            stars = "★" * r["rating"] + "☆" * (5 - r["rating"])
            tk.Label(head, text=stars, font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG_CARD, fg=Theme.WARNING).pack(side=tk.LEFT)
            tk.Label(head,
                     text=f"  {r.get('author_name', '—')}  ·  "
                          f"{r.get('created_at', '')}",
                     font=Theme.FONT_SMALL,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED).pack(side=tk.LEFT)
            tk.Label(row, text=r.get("text", ""),
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT,
                     wraplength=700, justify="left", anchor="w"
                     ).pack(anchor="w", pady=(4, 0))

    def _render_documents(self, parent):
        docs = self.candidate.get("documents", [])
        tk.Label(parent, text="📎 Документы соискателя",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(6, 6))
        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        card.pack(fill=tk.X, pady=(0, 6))

        if not docs:
            tk.Label(card, text="Не прикреплено документов",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED,
                     padx=16, pady=14).pack(anchor="w")
            return

        for i, path in enumerate(docs):
            row = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=8)
            row.pack(fill=tk.X)
            if i > 0:
                tk.Frame(card, bg=Theme.BORDER, height=1).pack(fill=tk.X)
            exists = os.path.exists(path)
            tk.Label(row,
                     text=f"📄  {os.path.basename(path)}",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD,
                     fg=Theme.TEXT if exists else Theme.TEXT_MUTED
                     ).pack(side=tk.LEFT)
            if exists:
                ModernButton(row, text="Открыть",
                             command=lambda p=path: (
                                 open_file(p),
                                 audit("open_document", actor=self.viewer,
                                       details={"candidate_id":
                                                self.candidate["id"],
                                                "filename":
                                                os.path.basename(p)}),
                             ),
                             style="ghost", padx=10, pady=4
                             ).pack(side=tk.RIGHT)
            else:
                tk.Label(row, text="файл недоступен",
                         font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.DANGER
                         ).pack(side=tk.RIGHT)

    def _render_passport(self):
        for w in self._passport_container.winfo_children():
            w.destroy()
        parent = self._passport_container

        tk.Label(parent, text="🆔 Паспортные данные",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 6))

        if not self._passport_revealed:
            card = tk.Frame(parent, bg=Theme.WARNING_LIGHT, bd=1, relief="solid",
                            highlightbackground=Theme.WARNING,
                            highlightthickness=1)
            card.pack(fill=tk.X)
            inner = tk.Frame(card, bg=Theme.WARNING_LIGHT, padx=16, pady=12)
            inner.pack(fill=tk.X)
            tk.Label(inner,
                     text="🔒 Паспортные данные скрыты. Раскрытие будет "
                          "зафиксировано в журнале событий.",
                     font=Theme.FONT_BODY,
                     bg=Theme.WARNING_LIGHT, fg="#92400e",
                     wraplength=700, justify="left"
                     ).pack(anchor="w")
            ModernButton(inner, text="👁 Показать паспортные данные",
                         command=self._reveal_passport,
                         style="warning", pady=8
                         ).pack(anchor="w", pady=(10, 0))
        else:
            card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                            highlightbackground=Theme.BORDER, highlightthickness=1)
            card.pack(fill=tk.X)
            inner = tk.Frame(card, bg=Theme.BG_CARD, padx=16, pady=12)
            inner.pack(fill=tk.X)
            rows = [
                ("Серия",       self.candidate.get("passport_series", "—")),
                ("Номер",       self.candidate.get("passport_number", "—")),
                ("Кем выдан",   self.candidate.get("passport_issued_by", "—")),
                ("Дата выдачи", self.candidate.get("passport_issue_date", "—")),
            ]
            for label, value in rows:
                r = tk.Frame(inner, bg=Theme.BG_CARD)
                r.pack(fill=tk.X, pady=3)
                tk.Label(r, text=f"{label}:", font=Theme.FONT_BODY,
                         bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY,
                         width=14, anchor="w").pack(side=tk.LEFT)
                tk.Label(r, text=value, font=Theme.FONT_BODY_BOLD,
                         bg=Theme.BG_CARD, fg=Theme.TEXT,
                         anchor="w").pack(side=tk.LEFT)
            tk.Label(inner,
                     text="⚠ Просмотр этих данных зафиксирован в журнале",
                     font=Theme.FONT_SMALL,
                     bg=Theme.BG_CARD, fg=Theme.WARNING).pack(anchor="w",
                                                               pady=(8, 0))

    def _reveal_passport(self):
        audit("reveal_passport", actor=self.viewer,
              details={"candidate_id": self.candidate["id"]})
        self._passport_revealed = True
        self._render_passport()

def _show_match_explanation_window(parent, candidate, vacancy, result):
    win = tk.Toplevel(parent)
    win.title("Объяснение подбора")
    win.geometry("620x560")
    win.configure(bg=Theme.BG)
    win.grab_set()
    win.update_idletasks()
    sw = win.winfo_screenwidth()
    sh = win.winfo_screenheight()
    win.geometry(f"620x560+{(sw-620)//2}+{(sh-560)//2}")

    header = tk.Frame(win, bg=Theme.PRIMARY, height=80)
    header.pack(fill=tk.X)
    header.pack_propagate(False)
    h_inner = tk.Frame(header, bg=Theme.PRIMARY)
    h_inner.place(relx=0.5, rely=0.5, anchor="center")
    tk.Label(h_inner, text=f"📐 Почему {result['percent']}%",
             font=(Theme.FONT, 16, "bold"),
             bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack()
    tk.Label(h_inner,
             text=f"{candidate.get('full_name') or candidate['username']}  "
                  f"·  «{vacancy['title']}»",
             font=Theme.FONT_BODY,
             bg=Theme.PRIMARY, fg="#dbeafe").pack(pady=(2, 0))

    body = tk.Frame(win, bg=Theme.BG, padx=22, pady=18)
    body.pack(fill=tk.BOTH, expand=True)

    tk.Label(body, text="Разбивка по критериям",
             font=Theme.FONT_SUBHEADING,
             bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 8))

    card = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                    highlightbackground=Theme.BORDER, highlightthickness=1)
    card.pack(fill=tk.X, pady=(0, 10))
    inner = tk.Frame(card, bg=Theme.BG_CARD, padx=14, pady=12)
    inner.pack(fill=tk.X)

    criterion_labels = {
        "skills":       ("🎯  Совпадение навыков",
                         "доля подтверждённых требуемых навыков"),
        "reputation":   ("⭐  Репутация",
                         "средний рейтинг по отзывам"),
        "experience":   ("📜  Опыт",
                         "число завершённых работ, 1-exp(-n/3)"),
        "completeness": ("📝  Полнота профиля",
                         "доля заполненных полей анкеты"),
        "reliability":  ("⏰  Надёжность по срокам",
                         "доля работ, завершённых не с опозданием"),
    }
    for c in CRITERIA:
        label, tooltip = criterion_labels[c]
        f_val = result["features"][c]
        w_val = result["weights"][c]
        contrib = result["contributions"][c]

        r = tk.Frame(inner, bg=Theme.BG_CARD)
        r.pack(fill=tk.X, pady=6)
        head = tk.Frame(r, bg=Theme.BG_CARD)
        head.pack(fill=tk.X)
        tk.Label(head, text=label, font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG_CARD, fg=Theme.TEXT).pack(side=tk.LEFT)
        tk.Label(head,
                 text=f"w={w_val:.2f}  ·  f={f_val:.2f}  ·  вклад={contrib:.3f}",
                 font=Theme.FONT_SMALL,
                 bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED).pack(side=tk.RIGHT)
        tk.Label(r, text=f"   {tooltip}",
                 font=Theme.FONT_SMALL,
                 bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED
                 ).pack(anchor="w", pady=(2, 2))
        bar_bg = tk.Frame(r, bg=Theme.BORDER, height=10)
        bar_bg.pack(fill=tk.X, padx=2)
        width_pct = max(0.01, min(1.0, f_val))
        fill_frame = tk.Frame(bar_bg, bg=Theme.PRIMARY, height=10)
        fill_frame.place(relx=0, rely=0, relwidth=width_pct, relheight=1)

    total = tk.Frame(body, bg=Theme.SUCCESS_LIGHT, bd=1, relief="solid",
                     highlightbackground=Theme.SUCCESS, highlightthickness=1)
    total.pack(fill=tk.X, pady=(8, 0))
    tk.Label(total,
             text=f"🎯 Итоговый балл: {result['score']:.3f}   "
                  f"({result['percent']}%)",
             font=Theme.FONT_SUBHEADING,
             bg=Theme.SUCCESS_LIGHT, fg=Theme.SUCCESS_DARK,
             padx=14, pady=10).pack(anchor="w")

    ModernButton(body, text="Закрыть", command=win.destroy,
                 style="ghost", pady=10
                 ).pack(fill=tk.X, pady=(12, 0))

class AdminApp(SidebarApp):
    def __init__(self, user, data):
        super().__init__("HR Платформа — Администратор")
        self.user = user
        self.data = data

        self.build_sidebar(
            brand_icon="🛡️",
            brand_title="Панель администратора",
            brand_subtitle=user.get("full_name", user["username"]),
            menu_items=[
                ("dashboard", "📊", "Обзор",             self.view_dashboard),
                ("users",     "👥", "Пользователи",      self.view_users),
                ("skills",    "⭐", "Навыки системы",    self.view_system_skills),
                ("managers",  "⚙️", "Создать менеджера", self.view_create_manager),
                ("company",   "🏢", "Создать компанию",  self.view_create_company),
                ("audit",     "📜", "Журнал событий",    self.view_audit_log),
            ],
            on_logout=self.logout,
        )
        self.set_active_menu("dashboard")
        self.view_dashboard()
        self.root.mainloop()

    def view_dashboard(self):
        self.clear_content()
        outer, scroll_area = make_scrollable(self.content)
        outer.pack(fill=tk.BOTH, expand=True)
        wrap = tk.Frame(scroll_area, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Обзор платформы",
                      "Ключевые показатели работы всей системы",
                      icon="📊").pack(fill=tk.X, pady=(0, 20))

        users = self.data["users"]
        vacs = self.data["vacancies"]
        apps = self.data["applications"]
        reviews = self.data.get("reviews", [])
        seekers = [u for u in users if u["role"] == "jobseeker"]
        companies = [u for u in users if u["role"] == "company"]

        hired = [u for u in seekers if u.get("status") == "Нанят"]
        active_vacs = [v for v in vacs if v.get("active", True)]
        pending = [a for a in apps if a["status"] == "pending"]

        total_turnover = sum(c.get("total_paid", 0) for c in companies)
        total_earned = sum(s.get("total_earned", 0) for s in seekers)

        tk.Label(wrap, text="Пользователи и активность",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 8))
        row1 = tk.Frame(wrap, bg=Theme.BG)
        row1.pack(fill=tk.X, pady=(0, 16))
        for i in range(4):
            row1.grid_columnconfigure(i, weight=1)
        stats1 = [
            ("Соискатели",   len(seekers),      Theme.PRIMARY, "🧑‍💼"),
            ("Компании",     len(companies),    Theme.INFO,    "🏢"),
            ("Работают",     len(hired),        Theme.SUCCESS, "✅"),
            ("Заблокированы",
             len([u for u in users if u.get("blocked")]),
             Theme.DANGER,   "🚫"),
        ]
        for i, (t, v, c, ic) in enumerate(stats1):
            create_stat_card(row1, t, v, color=c, icon=ic
                            ).grid(row=0, column=i, sticky="ew",
                                   padx=(0 if i == 0 else 8, 0))

        tk.Label(wrap, text="Вакансии и заявки",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(8, 8))
        row2 = tk.Frame(wrap, bg=Theme.BG)
        row2.pack(fill=tk.X, pady=(0, 16))
        for i in range(4):
            row2.grid_columnconfigure(i, weight=1)
        stats2 = [
            ("Всего вакансий",   len(vacs),         Theme.PRIMARY, "💼"),
            ("Активных",         len(active_vacs),  Theme.SUCCESS, "✅"),
            ("Всего заявок",     len(apps),         Theme.INFO,    "📨"),
            ("Ожидают решения",  len(pending),      Theme.WARNING, "⏳"),
        ]
        for i, (t, v, c, ic) in enumerate(stats2):
            create_stat_card(row2, t, v, color=c, icon=ic
                            ).grid(row=0, column=i, sticky="ew",
                                   padx=(0 if i == 0 else 8, 0))

        tk.Label(wrap, text="Финансы и репутация",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(8, 8))
        row3 = tk.Frame(wrap, bg=Theme.BG)
        row3.pack(fill=tk.X, pady=(0, 16))
        for i in range(3):
            row3.grid_columnconfigure(i, weight=1)
        avg_all = avg_rating(reviews)
        stats3 = [
            ("Общий оборот",        format_money(total_turnover), Theme.SUCCESS, "💰"),
            ("Выплачено соискателям", format_money(total_earned), Theme.PRIMARY, "💵"),
            ("Средний рейтинг",
             (f"{avg_all:.1f} ★" if avg_all is not None else "—"),
             Theme.WARNING, "⭐"),
        ]
        for i, (t, v, c, ic) in enumerate(stats3):
            create_stat_card(row3, t, v, color=c, icon=ic
                            ).grid(row=0, column=i, sticky="ew",
                                   padx=(0 if i == 0 else 8, 0))

        tk.Label(wrap, text="🏆 Топ компаний по выплатам",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(8, 8))
        top_card = tk.Frame(wrap, bg=Theme.BG_CARD, bd=1, relief="solid",
                            highlightbackground=Theme.BORDER, highlightthickness=1)
        top_card.pack(fill=tk.X, pady=(0, 16))
        top_companies = sorted(companies,
                               key=lambda c: c.get("total_paid", 0),
                               reverse=True)[:5]
        if top_companies and any(c.get("total_paid", 0) > 0 for c in top_companies):
            for i, c in enumerate(top_companies):
                if c.get("total_paid", 0) == 0:
                    continue
                r = tk.Frame(top_card, bg=Theme.BG_CARD, padx=16, pady=10)
                r.pack(fill=tk.X)
                if i > 0:
                    tk.Frame(top_card, bg=Theme.BORDER, height=1).pack(fill=tk.X)
                medal = ["🥇", "🥈", "🥉"][i] if i < 3 else "  "
                tk.Label(r, text=f"{medal}  {c['company_name']}",
                         font=Theme.FONT_BODY_BOLD,
                         bg=Theme.BG_CARD, fg=Theme.TEXT
                         ).pack(side=tk.LEFT)
                tk.Label(r, text=format_money(c.get("total_paid", 0)),
                         font=Theme.FONT_BODY_BOLD,
                         bg=Theme.BG_CARD, fg=Theme.SUCCESS_DARK
                         ).pack(side=tk.RIGHT)
        else:
            tk.Label(top_card, text="Пока нет данных о выплатах",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED,
                     padx=16, pady=14).pack(anchor="w")

    def view_audit_log(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Журнал событий",
                      "Аудит действий пользователей в системе",
                      icon="📜").pack(fill=tk.X, pady=(0, 12))

        action_names = {
            "login_success":       ("✅ Вход",                Theme.SUCCESS_DARK),
            "login_failed":        ("❌ Неверный логин",      Theme.DANGER),
            "login_blocked":       ("🚫 Вход заблокирован",  Theme.WARNING),
            "logout":              ("🚪 Выход",              Theme.TEXT_SECONDARY),
            "register":            ("👤 Регистрация",        Theme.INFO),
            "create_manager":      ("⚙️ Создан менеджер",    Theme.INFO),
            "create_company":      ("🏢 Создана компания",   Theme.INFO),
            "create_vacancy":      ("💼 Создана вакансия",   Theme.PRIMARY),
            "submit_application":  ("📨 Подана заявка",      Theme.PRIMARY),
            "accept_application":  ("✅ Заявка принята",     Theme.SUCCESS_DARK),
            "reject_application":  ("❌ Заявка отклонена",   Theme.DANGER),
            "fire_employee":       ("🚪 Увольнение",         Theme.WARNING),
            "block_user":          ("🚫 Блокировка",         Theme.DANGER),
            "unblock_user":        ("✅ Разблокировка",      Theme.SUCCESS_DARK),
            "submit_review":       ("💬 Отзыв оставлен",     Theme.WARNING),
            "adaptive_match_run":  ("🧠 Запуск AdaptiveMatch", Theme.PRIMARY),
            "view_candidate_profile": ("👁 Просмотр профиля", Theme.INFO),
            "reveal_passport":     ("🔓 Раскрытие паспорта", Theme.DANGER),
            "open_document":       ("📄 Открыт документ",    Theme.INFO),
        }

        top = tk.Frame(wrap, bg=Theme.BG)
        top.pack(fill=tk.X, pady=(0, 10))
        bar, search_var = create_search_bar(top, lambda t: refresh(t))
        bar.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ModernButton(top, text="🔄  Обновить",
                     command=lambda: refresh(search_var.get()), style="ghost"
                     ).pack(side=tk.LEFT, padx=(8, 0))

        columns = ("Время", "Действие", "Пользователь", "Роль", "Детали")
        frame, tree = create_treeview(
            wrap, columns,
            column_widths=[150, 200, 160, 130, 400], height=20)
        frame.pack(fill=tk.BOTH, expand=True)

        def refresh(filter_text=""):
            for r in tree.get_children():
                tree.delete(r)
            records = read_audit_log(limit=500)
            f = filter_text.lower().strip()
            for rec in records:
                action_label, _ = action_names.get(
                    rec.get("action", ""),
                    (rec.get("action", "—"), Theme.TEXT))
                actor = rec.get("actor_username") or "—"
                role = rec.get("actor_role") or "—"
                det = rec.get("details", {}) or {}
                pieces = []
                for k, v in det.items():
                    if v is None or v == "":
                        continue
                    if len(str(v)) > 40:
                        v = str(v)[:37] + "…"
                    pieces.append(f"{k}={v}")
                details_str = ", ".join(pieces)[:200]
                row_text = " ".join([rec.get("ts", ""), action_label,
                                     actor, role, details_str]).lower()
                if f and f not in row_text:
                    continue
                insert_row(tree, (rec.get("ts", "—"), action_label,
                                  actor, role, details_str))

        refresh()

        tk.Label(wrap,
                 text=f"💾 Файл журнала: {AUDIT_LOG_FILE}",
                 font=Theme.FONT_SMALL,
                 bg=Theme.BG, fg=Theme.TEXT_MUTED
                 ).pack(anchor="w", pady=(8, 0))

    def view_users(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Пользователи системы",
                      "Управление всеми учётными записями",
                      icon="👥").pack(fill=tk.X)

        users = self.data["users"]
        stats = tk.Frame(wrap, bg=Theme.BG)
        stats.pack(fill=tk.X, pady=20)
        for i in range(4):
            stats.grid_columnconfigure(i, weight=1)

        counts = {
            "Всего":      (len(users),                                   Theme.PRIMARY, "👤"),
            "Соискатели": (len([u for u in users if u["role"] == "jobseeker"]),    Theme.SUCCESS, "🧑‍💼"),
            "Компании":   (len([u for u in users if u["role"] == "company"]),      Theme.INFO,    "🏢"),
            "Блокировки": (len([u for u in users if u.get("blocked")]),            Theme.DANGER,  "🚫"),
        }
        for i, (title, (val, color, icon)) in enumerate(counts.items()):
            create_stat_card(stats, title, val, color=color, icon=icon
                            ).grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0))

        tk.Label(wrap, text="Список пользователей", font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(10, 8))

        top_bar = tk.Frame(wrap, bg=Theme.BG)
        top_bar.pack(fill=tk.X, pady=(0, 10))
        search_bar, self.search_var = create_search_bar(top_bar, self._filter_users)
        search_bar.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ModernButton(top_bar, text="🚫  Блок / Разблок",
                     command=self.toggle_block, style="warning"
                     ).pack(side=tk.LEFT, padx=(10, 0))
        ModernButton(top_bar, text="⭐  Навыки",
                     command=self.manage_skills, style="primary"
                     ).pack(side=tk.LEFT, padx=(8, 0))

        columns = ("ID", "Логин", "ФИО / Компания", "Роль", "Статус")
        frame, self.tree = create_treeview(wrap, columns,
                                           column_widths=[70, 180, 260, 180, 120],
                                           height=16)
        frame.pack(fill=tk.BOTH, expand=True)
        self.refresh_users_table()

    def refresh_users_table(self, filter_text=""):
        for row in self.tree.get_children():
            self.tree.delete(row)
        role_names = {
            "admin":         "👑 Администратор",
            "company":       "🏢 Компания",
            "jobseeker":     "🧑‍💼 Соискатель",
            "skill_manager": "⚙️ Менеджер навыков",
        }
        f = filter_text.lower().strip()
        for u in self.data["users"]:
            name = u.get("full_name") or u.get("company_name") or "—"
            role = role_names.get(u["role"], u["role"])
            status = "🚫 Заблокирован" if u.get("blocked") else "✅ Активен"
            if f and not (f in u["username"].lower() or f in str(name).lower()
                          or f in role.lower()):
                continue
            insert_row(self.tree, (u["id"], u["username"], name, role, status))

    def _filter_users(self, text):
        self.refresh_users_table(text)

    def _get_selected_user(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите пользователя", parent=self.root)
            return None
        uid = self.tree.item(sel[0])["values"][0]
        for u in self.data["users"]:
            if u["id"] == uid:
                return u
        return None

    def toggle_block(self):
        u = self._get_selected_user()
        if not u:
            return
        if u["role"] == "admin":
            messagebox.showwarning("Запрет", "Нельзя блокировать администратора",
                                   parent=self.root)
            return
        action = "разблокировать" if u.get("blocked") else "заблокировать"
        if not self.confirm("Подтверждение",
                            f"Вы уверены, что хотите {action} пользователя "
                            f"'{u['username']}'?"):
            return
        u["blocked"] = not u.get("blocked", False)
        save_data(self.data)
        audit("block_user" if u["blocked"] else "unblock_user",
              actor=self.user,
              details={"target_id": u["id"], "target_username": u["username"]})
        self.refresh_users_table(self.search_var.get() if hasattr(self, "search_var") else "")

    def manage_skills(self):
        u = self._get_selected_user()
        if not u:
            return
        if u["role"] != "jobseeker":
            messagebox.showerror("Ошибка", "Выберите соискателя", parent=self.root)
            return
        SkillsEditorWindow(self.root, self.data, u, allow_question=True)

    def view_system_skills(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Навыки системы",
                      "Список навыков, доступных для выбора соискателям",
                      icon="⭐").pack(fill=tk.X, pady=(0, 20))

        top = tk.Frame(wrap, bg=Theme.BG)
        top.pack(fill=tk.X, pady=(0, 10))

        new_entry = ModernEntry(top)
        new_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=0)

        def add_skill():
            name = new_entry.get().strip()
            if not name:
                messagebox.showerror("Ошибка", "Введите название навыка",
                                     parent=self.root)
                return
            if name in self.data["available_skills"]:
                messagebox.showinfo("Информация", "Такой навык уже есть",
                                    parent=self.root)
                return
            self.data["available_skills"].append(name)
            save_data(self.data)
            new_entry.set("")
            refresh_list()

        def remove_skill():
            sel = lb.curselection()
            if not sel:
                messagebox.showerror("Ошибка", "Выберите навык", parent=self.root)
                return
            name = lb.get(sel[0])
            if not self.confirm("Удаление",
                                f"Удалить навык '{name}' из системы?\n"
                                f"Он останется у соискателей, у которых уже добавлен."):
                return
            self.data["available_skills"].remove(name)
            save_data(self.data)
            refresh_list()

        def reset_defaults():
            if not self.confirm("Сброс",
                                "Вернуть список навыков по умолчанию?\n"
                                "Текущий список будет заменён."):
                return
            self.data["available_skills"] = list(DEFAULT_SKILLS)
            save_data(self.data)
            refresh_list()

        new_entry.entry.bind("<Return>", lambda e: add_skill())

        ModernButton(top, text="＋  Добавить", command=add_skill,
                     style="success").pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="✕  Удалить", command=remove_skill,
                     style="danger").pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="↺  По умолчанию", command=reset_defaults,
                     style="ghost").pack(side=tk.LEFT, padx=(8, 0))

        list_frame = tk.Frame(wrap, bg=Theme.BG_CARD, bd=1, relief="solid",
                              highlightbackground=Theme.BORDER, highlightthickness=1)
        list_frame.pack(fill=tk.BOTH, expand=True)
        lb = tk.Listbox(list_frame, bd=0, highlightthickness=0,
                        font=Theme.FONT_BODY,
                        bg=Theme.BG_CARD, fg=Theme.TEXT,
                        selectbackground=Theme.PRIMARY_LIGHT,
                        selectforeground=Theme.TEXT, activestyle="none")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=lb.yview,
                           style="Modern.Vertical.TScrollbar")
        lb.configure(yscrollcommand=sb.set)
        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        def refresh_list():
            lb.delete(0, tk.END)
            for s in sorted(self.data["available_skills"]):
                lb.insert(tk.END, s)

        refresh_list()

    def view_create_manager(self):
        self.clear_content()
        self._create_form_page(
            title="Создание менеджера по навыкам",
            icon="⚙️",
            subtitle="Добавление нового сотрудника для управления навыками соискателей",
            fields=[("Логин", "login", False), ("Пароль", "password", True)],
            save_callback=self._save_manager,
        )

    def view_create_company(self):
        self.clear_content()
        self._create_form_page(
            title="Создание компании",
            icon="🏢",
            subtitle="Регистрация новой компании-работодателя",
            fields=[("Название компании", "name", False),
                    ("Логин", "login", False),
                    ("Пароль", "password", True)],
            save_callback=self._save_company,
        )

    def _create_form_page(self, title, icon, subtitle, fields, save_callback):
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)
        create_header(wrap, title, subtitle, icon=icon).pack(fill=tk.X, pady=(0, 20))

        card = create_card(wrap, padding=24)
        card.pack(anchor="n", pady=10)
        form = card.inner
        form.configure(width=440)

        entries = {}
        for label, key, secret in fields:
            tk.Label(form, text=label, font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG_CARD, fg=Theme.TEXT).pack(anchor="w", pady=(8, 4))
            e = ModernEntry(form, show="•" if secret else None)
            e.pack(fill=tk.X, pady=(0, 6), ipadx=140)
            entries[key] = e

        btns = tk.Frame(form, bg=Theme.BG_CARD)
        btns.pack(fill=tk.X, pady=(20, 0))
        ModernButton(btns, text="Создать",
                     command=lambda: save_callback(entries),
                     style="success", pady=10
                     ).pack(side=tk.LEFT)
        ModernButton(btns, text="Очистить",
                     command=lambda: [e.set("") for e in entries.values()],
                     style="ghost", pady=10
                     ).pack(side=tk.LEFT, padx=(10, 0))

    def _save_manager(self, entries):
        l = entries["login"].get().strip()
        p = entries["password"].get()
        if not l or not p:
            messagebox.showerror("Ошибка", "Заполните все поля", parent=self.root)
            return
        if any(u["username"] == l for u in self.data["users"]):
            messagebox.showerror("Ошибка", "Логин занят", parent=self.root)
            return
        new_id = self.data["next_id"]
        self.data["next_id"] += 1
        new_user = {
            "id": new_id, "username": l, "password": p,
            "role": "skill_manager", "blocked": False,
        }
        self.data["users"].append(new_user)
        save_data(self.data)
        audit("create_manager", actor=self.user,
              details={"new_id": new_id, "username": l})
        messagebox.showinfo("Успех", "Менеджер создан", parent=self.root)
        for e in entries.values():
            e.set("")

    def _save_company(self, entries):
        n = entries["name"].get().strip()
        l = entries["login"].get().strip()
        p = entries["password"].get()
        if not n or not l or not p:
            messagebox.showerror("Ошибка", "Заполните все поля", parent=self.root)
            return
        if any(u["username"] == l for u in self.data["users"]):
            messagebox.showerror("Ошибка", "Логин занят", parent=self.root)
            return
        new_id = self.data["next_id"]
        self.data["next_id"] += 1
        new_user = {
            "id": new_id, "username": l, "password": p, "role": "company",
            "blocked": False, "company_name": n,
        }
        self.data["users"].append(new_user)
        save_data(self.data)
        audit("create_company", actor=self.user,
              details={"new_id": new_id, "username": l, "company_name": n})
        messagebox.showinfo("Успех", "Компания создана", parent=self.root)
        for e in entries.values():
            e.set("")

class SkillsEditorWindow:
    def __init__(self, parent, data, user, allow_question=False):
        self.data = data
        self.user = user
        self.allow_question = allow_question

        self.win = tk.Toplevel(parent)
        self.win.title(f"Навыки: {user['username']}")
        self.win.geometry("760x540")
        self.win.configure(bg=Theme.BG)
        self.win.grab_set()

        self.win.update_idletasks()
        sw = self.win.winfo_screenwidth()
        sh = self.win.winfo_screenheight()
        self.win.geometry(f"760x540+{(sw-760)//2}+{(sh-540)//2}")

        header = tk.Frame(self.win, bg=Theme.PRIMARY, height=80)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        h_inner = tk.Frame(header, bg=Theme.PRIMARY)
        h_inner.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(h_inner, text=f"⭐ Навыки пользователя: {user['username']}",
                 font=(Theme.FONT, 16, "bold"),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE).pack()
        tk.Label(h_inner, text=user.get("full_name", ""),
                 font=Theme.FONT_BODY, bg=Theme.PRIMARY, fg="#dbeafe").pack()

        body = tk.Frame(self.win, bg=Theme.BG, padx=20, pady=20)
        body.pack(fill=tk.BOTH, expand=True)

        left = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        right = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                         highlightbackground=Theme.BORDER, highlightthickness=1)
        right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(16, 0))

        tk.Label(left, text="Доступные навыки",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG_CARD, fg=Theme.TEXT,
                 padx=14, pady=10).pack(anchor="w")
        tk.Frame(left, bg=Theme.BORDER, height=1).pack(fill=tk.X)

        self.available = tk.Listbox(left, selectmode=tk.MULTIPLE, bd=0,
                                    highlightthickness=0, font=Theme.FONT_BODY,
                                    bg=Theme.BG_CARD, fg=Theme.TEXT,
                                    selectbackground=Theme.PRIMARY_LIGHT,
                                    selectforeground=Theme.TEXT, activestyle="none")
        self.available.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        btns_left = tk.Frame(left, bg=Theme.BG_CARD)
        btns_left.pack(fill=tk.X, padx=10, pady=(0, 10))
        ModernButton(btns_left, text="→ Добавить",
                     command=self._add, style="primary"
                     ).pack(fill=tk.X)

        tk.Label(right, text="Навыки пользователя",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG_CARD, fg=Theme.TEXT,
                 padx=14, pady=10).pack(anchor="w")
        tk.Frame(right, bg=Theme.BORDER, height=1).pack(fill=tk.X)

        self.user_skills = tk.Listbox(right, bd=0, highlightthickness=0,
                                      font=Theme.FONT_BODY,
                                      bg=Theme.BG_CARD, fg=Theme.TEXT,
                                      selectbackground=Theme.PRIMARY_LIGHT,
                                      selectforeground=Theme.TEXT, activestyle="none")
        self.user_skills.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        btns_right = tk.Frame(right, bg=Theme.BG_CARD)
        btns_right.pack(fill=tk.X, padx=10, pady=(0, 10))
        ModernButton(btns_right, text="✓ Подтвердить",
                     command=self._confirm, style="success"
                     ).pack(fill=tk.X, pady=(0, 4))
        if allow_question:
            ModernButton(btns_right, text="⚠ Снять сомнение",
                         command=self._clear_question, style="warning"
                         ).pack(fill=tk.X, pady=4)
        ModernButton(btns_right, text="✕ Удалить",
                     command=self._remove, style="danger"
                     ).pack(fill=tk.X, pady=(4, 0))

        self._refresh()

    def _refresh(self):
        self.available.delete(0, tk.END)
        self.user_skills.delete(0, tk.END)
        user_skill_names = [s["name"] for s in self.user["skills"]]
        for skill in self.data["available_skills"]:
            if skill not in user_skill_names:
                self.available.insert(tk.END, skill)
        for skill in self.user["skills"]:
            status = "✓" if skill["confirmed"] else "○"
            if skill.get("questioned"):
                status += " ⚠"
            self.user_skills.insert(tk.END, f"  {status}   {skill['name']}")

    def _add(self):
        sel = self.available.curselection()
        for i in sel:
            skill_name = self.available.get(i)
            self.user["skills"].append({"name": skill_name, "confirmed": False,
                                        "questioned": False})
        save_data(self.data)
        self._refresh()

    def _remove(self):
        sel = self.user_skills.curselection()
        if sel:
            del self.user["skills"][sel[0]]
            save_data(self.data)
            self._refresh()

    def _confirm(self):
        sel = self.user_skills.curselection()
        if sel:
            self.user["skills"][sel[0]]["confirmed"] = True
            save_data(self.data)
            self._refresh()

    def _clear_question(self):
        sel = self.user_skills.curselection()
        if sel:
            self.user["skills"][sel[0]]["questioned"] = False
            save_data(self.data)
            self._refresh()

class SkillManagerApp(SidebarApp):
    def __init__(self, user, data):
        super().__init__("HR Платформа — Менеджер по навыкам")
        self.user = user
        self.data = data

        self.build_sidebar(
            brand_icon="⚙️",
            brand_title="Менеджер навыков",
            brand_subtitle=user["username"],
            menu_items=[
                ("seekers", "🧑‍💼", "Соискатели", self.view_seekers),
            ],
            on_logout=self.logout,
        )
        self.set_active_menu("seekers")
        self.view_seekers()
        self.root.mainloop()

    def view_seekers(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Соискатели",
                      "Подтверждайте и редактируйте навыки кандидатов",
                      icon="🧑‍💼").pack(fill=tk.X, pady=(0, 20))

        top_bar = tk.Frame(wrap, bg=Theme.BG)
        top_bar.pack(fill=tk.X, pady=(0, 10))
        bar, self.search_var = create_search_bar(top_bar, self._filter)
        bar.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ModernButton(top_bar, text="🔄  Обновить",
                     command=self.refresh, style="ghost"
                     ).pack(side=tk.LEFT, padx=(10, 0))
        ModernButton(top_bar, text="✏️  Редактировать навыки",
                     command=self.edit_selected, style="primary"
                     ).pack(side=tk.LEFT, padx=(8, 0))

        columns = ("ID", "Логин", "ФИО", "Навыки", "Подтверждено")
        frame, self.tree = create_treeview(wrap, columns,
                                           column_widths=[70, 140, 220, 280, 130])
        frame.pack(fill=tk.BOTH, expand=True)
        self.tree.bind("<Double-1>", lambda e: self.edit_selected())
        self.refresh()

    def refresh(self, filter_text=""):
        for row in self.tree.get_children():
            self.tree.delete(row)
        f = filter_text.lower().strip()
        for u in self.data["users"]:
            if u["role"] != "jobseeker":
                continue
            skills = [s["name"] for s in u.get("skills", [])]
            confirmed = sum(1 for s in u.get("skills", []) if s.get("confirmed"))
            total = len(skills)
            skill_str = ", ".join(skills) if skills else "—"
            conf_str = f"{confirmed} / {total}" if total else "—"
            name = u.get("full_name", "—")
            if f and not (f in u["username"].lower() or f in str(name).lower()
                          or f in skill_str.lower()):
                continue
            insert_row(self.tree, (u["id"], u["username"], name, skill_str, conf_str))

    def _filter(self, text):
        self.refresh(text)

    def edit_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите соискателя", parent=self.root)
            return
        uid = self.tree.item(sel[0])["values"][0]
        user = next((u for u in self.data["users"] if u["id"] == uid), None)
        if user:
            win = SkillsEditorWindow(self.root, self.data, user, allow_question=True)
            self.root.wait_window(win.win)
            self.refresh(self.search_var.get() if hasattr(self, "search_var") else "")

class CompanyApp(SidebarApp):
    def __init__(self, user, data):
        super().__init__(f"HR Платформа — {user['company_name']}")
        self.user = user
        self.data = data

        self.build_sidebar(
            brand_icon="🏢",
            brand_title=user["company_name"],
            brand_subtitle="Панель компании",
            menu_items=[
                ("dashboard",    "📊", "Обзор",         self.view_dashboard),
                ("employees",    "👥", "Сотрудники",    self.view_employees),
                ("vacancies",    "💼", "Вакансии",      self.view_vacancies),
                ("applications", "📨", "Заявки",        self.view_applications),
                ("match",        "🧠", "AdaptiveMatch", self.view_adaptive_match),
            ],
            on_logout=self.logout,
        )
        self.set_active_menu("dashboard")
        self.view_dashboard()
        self.root.mainloop()

    def view_dashboard(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Обзор",
                      f"Добро пожаловать, {self.user['company_name']}",
                      icon="📊").pack(fill=tk.X, pady=(0, 20))

        my_vacs = [v for v in self.data["vacancies"] if v["company_id"] == self.user["id"]]
        my_vac_ids = [v["id"] for v in my_vacs]
        active = len([v for v in my_vacs if v.get("active", True)])
        pending = len([a for a in self.data["applications"]
                       if a["vacancy_id"] in my_vac_ids and a["status"] == "pending"])
        employee_list = [u for u in self.data["users"]
                         if u["role"] == "jobseeker"
                         and u.get("hired_company") == self.user["company_name"]]
        employees = len(employee_list)
        current_payroll = sum(u.get("hired_salary", 0) for u in employee_list)
        total_paid = self.user.get("total_paid", 0)

        stats = tk.Frame(wrap, bg=Theme.BG)
        stats.pack(fill=tk.X, pady=(0, 20))
        for i in range(4):
            stats.grid_columnconfigure(i, weight=1)
        cards = [
            ("Всего вакансий", len(my_vacs), Theme.PRIMARY, "💼"),
            ("Активных", active, Theme.SUCCESS, "✅"),
            ("Ожидают заявок", pending, Theme.WARNING, "📨"),
            ("Сотрудников", employees, Theme.INFO, "👥"),
        ]
        for i, (t, v, c, ic) in enumerate(cards):
            create_stat_card(stats, t, v, color=c, icon=ic
                            ).grid(row=0, column=i, sticky="ew",
                                   padx=(0 if i == 0 else 8, 0))

        tk.Label(wrap, text="Финансы", font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 8))
        fin = tk.Frame(wrap, bg=Theme.BG)
        fin.pack(fill=tk.X, pady=(0, 20))
        for i in range(2):
            fin.grid_columnconfigure(i, weight=1)
        create_stat_card(fin, "Текущие обязательства",
                         format_money(current_payroll),
                         color=Theme.WARNING, icon="💳"
                        ).grid(row=0, column=0, sticky="ew", padx=(0, 8))
        create_stat_card(fin, "Всего выплачено",
                         format_money(total_paid),
                         color=Theme.SUCCESS, icon="💰"
                        ).grid(row=0, column=1, sticky="ew", padx=(8, 0))

        tk.Label(wrap, text="Ожидающие заявки", font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(14, 8))

        columns = ("ID", "Соискатель", "Вакансия", "Дата")
        frame, tree = create_treeview(wrap, columns,
                                      column_widths=[70, 200, 280, 180], height=8)
        frame.pack(fill=tk.BOTH, expand=True)
        for app in self.data["applications"]:
            if app["vacancy_id"] in my_vac_ids and app["status"] == "pending":
                user = next((u for u in self.data["users"] if u["id"] == app["user_id"]), None)
                vac = next((v for v in self.data["vacancies"] if v["id"] == app["vacancy_id"]), None)
                if user and vac:
                    insert_row(tree, (app["id"],
                                      user.get("full_name") or user["username"],
                                      vac["title"],
                                      app.get("applied_at", "—")))

    def view_employees(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Мои сотрудники",
                      "Управление нанятым персоналом",
                      icon="👥").pack(fill=tk.X, pady=(0, 20))

        top = tk.Frame(wrap, bg=Theme.BG)
        top.pack(fill=tk.X, pady=(0, 10))
        ModernButton(top, text="👁  Профиль",
                     command=self.show_employee_profile, style="primary"
                     ).pack(side=tk.LEFT)
        ModernButton(top, text="📄  Согласие на ПД",
                     command=self.generate_consent, style="ghost"
                     ).pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="📄  Согласие на найм",
                     command=self.generate_employment, style="ghost"
                     ).pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="🔄  Обновить",
                     command=self.refresh_employees, style="ghost"
                     ).pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="🚪  Уволить",
                     command=self.fire_employee, style="danger"
                     ).pack(side=tk.RIGHT)

        columns = ("ID", "ФИО", "Телефон", "Email", "Вакансия", "Оплата", "Осталось")
        frame, self.emp_tree = create_treeview(
            wrap, columns,
            column_widths=[50, 180, 130, 180, 170, 100, 110])
        frame.pack(fill=tk.BOTH, expand=True)
        self.emp_tree.bind("<Double-1>",
                           lambda e: self.show_employee_profile())
        self.refresh_employees()

    def refresh_employees(self):
        if not hasattr(self, "emp_tree"):
            return
        for row in self.emp_tree.get_children():
            self.emp_tree.delete(row)
        employees = [u for u in self.data["users"]
                     if u["role"] == "jobseeker"
                     and u.get("hired_company") == self.user["company_name"]]
        for emp in employees:
            end = emp.get("hired_end_date")
            if end:
                left = days_left(end)
                if left is None:
                    remaining = "—"
                elif left < 0:
                    remaining = f"⚠ просрочено {-left} д."
                elif left == 0:
                    remaining = "сегодня"
                else:
                    remaining = f"{left} д."
            else:
                remaining = "—"
            insert_row(self.emp_tree, (
                emp["id"], emp.get("full_name", "—"), emp.get("phone", "—"),
                emp.get("email", "—"), emp.get("hired_vacancy_title", "—"),
                format_money(emp.get("hired_salary", 0)),
                remaining,
            ))

    def _get_selected_employee(self):
        sel = self.emp_tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите сотрудника", parent=self.root)
            return None
        uid = self.emp_tree.item(sel[0])["values"][0]
        return next((u for u in self.data["users"] if u["id"] == uid), None)

    def show_employee_profile(self):
        emp = self._get_selected_employee()
        if not emp:
            return
        vacancy = None
        title = emp.get("hired_vacancy_title")
        if title:
            vacancy = next((v for v in self.data["vacancies"]
                            if v["company_id"] == self.user["id"]
                            and v["title"] == title), None)
        CandidateProfileWindow(self.root, self.data, emp,
                               viewer=self.user, vacancy=vacancy)

    def fire_employee(self):
        emp = self._get_selected_employee()
        if not emp:
            return
        salary = emp.get("hired_salary", 0)
        if not self.confirm(
            "Подтверждение увольнения",
            f"Уволить сотрудника '{emp.get('full_name', emp['username'])}'?\n"
            f"Сумма к выплате: {format_money(salary)}\n"
            f"Эта операция не может быть отменена."
        ):
            return
        emp["total_earned"] = emp.get("total_earned", 0) + salary
        self.user["total_paid"] = self.user.get("total_paid", 0) + salary

        start = emp.get("hired_start_date") or today_str()
        end = today_str()
        history_entry = {
            "company_id":     self.user["id"],
            "company_name":   self.user["company_name"],
            "vacancy_title":  emp.get("hired_vacancy_title", "—"),
            "start_date":     start,
            "end_date":       end,
            "planned_end":    emp.get("hired_end_date"),
            "salary":         salary,
            "reviewed":       False,
        }
        emp.setdefault("work_history", []).append(history_entry)

        emp["status"] = "Свободен"
        emp["hired_company"] = None
        emp["hired_vacancy_title"] = None
        emp["hired_salary"] = 0
        emp["hired_start_date"] = None
        emp["hired_end_date"] = None
        save_data(self.data)
        audit("fire_employee", actor=self.user,
              details={"user_id": emp["id"],
                       "salary_paid": salary,
                       "planned_end": history_entry.get("planned_end"),
                       "actual_end": end})
        self.refresh_employees()

        if messagebox.askyesno(
            "Отзыв",
            f"Сотрудник уволен. Выплачено: {format_money(salary)}.\n\n"
            f"Оставить отзыв о '{emp.get('full_name', emp['username'])}'?",
            parent=self.root,
        ):
            ReviewWindow(self.root, self.data, author=self.user, target=emp,
                         on_done=self.refresh_employees)

    def generate_consent(self):
        emp = self._get_selected_employee()
        if emp:
            path = generate_consent_pd(emp, self.user["company_name"])
            open_file(path)
            messagebox.showinfo("Успех",
                                f"Документ создан:\n{path}", parent=self.root)

    def generate_employment(self):
        emp = self._get_selected_employee()
        if emp:
            path = generate_employment_consent(
                emp, self.user["company_name"],
                emp.get("hired_vacancy_title", "Вакансия"))
            open_file(path)
            messagebox.showinfo("Успех",
                                f"Документ создан:\n{path}", parent=self.root)

    def view_vacancies(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Вакансии",
                      "Создание и управление вакансиями компании",
                      icon="💼").pack(fill=tk.X, pady=(0, 20))

        top = tk.Frame(wrap, bg=Theme.BG)
        top.pack(fill=tk.X, pady=(0, 10))
        ModernButton(top, text="＋  Создать вакансию",
                     command=self.create_vacancy, style="success"
                     ).pack(side=tk.LEFT)
        ModernButton(top, text="🔄  Закрыть / Открыть",
                     command=self.toggle_vacancy, style="warning"
                     ).pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="🔄  Обновить",
                     command=self.refresh_vacancies, style="ghost"
                     ).pack(side=tk.LEFT, padx=(8, 0))

        columns = ("ID", "Название", "Оплата", "Срок", "Требуемые навыки", "Создано", "Статус")
        frame, self.vac_tree = create_treeview(
            wrap, columns,
            column_widths=[50, 180, 110, 80, 240, 110, 100])
        frame.pack(fill=tk.BOTH, expand=True)
        self.refresh_vacancies()

    def refresh_vacancies(self):
        if not hasattr(self, "vac_tree"):
            return
        for row in self.vac_tree.get_children():
            self.vac_tree.delete(row)
        my_vacs = [v for v in self.data["vacancies"] if v["company_id"] == self.user["id"]]
        for vac in my_vacs:
            active = vac.get("active", True)
            status = "✅ Активна" if active else "⏸ Закрыта"
            insert_row(self.vac_tree, (
                vac["id"], vac["title"],
                format_money(vac.get("price", 0)),
                f"{vac.get('duration_days', 30)} дн.",
                ", ".join(vac["required_skills"]),
                vac.get("created_at", "—"),
                status,
            ))

    def create_vacancy(self):
        win = tk.Toplevel(self.root)
        win.title("Создание вакансии")
        win.geometry("560x720")
        win.configure(bg=Theme.BG)
        win.grab_set()

        win.update_idletasks()
        sw = win.winfo_screenwidth()
        sh = win.winfo_screenheight()
        win.geometry(f"560x720+{(sw-560)//2}+{(sh-720)//2}")

        header = tk.Frame(win, bg=Theme.PRIMARY, height=70)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        tk.Label(header, text="💼 Новая вакансия",
                 font=(Theme.FONT, 16, "bold"),
                 bg=Theme.PRIMARY, fg=Theme.TEXT_WHITE
                 ).place(relx=0.5, rely=0.5, anchor="center")

        body = tk.Frame(win, bg=Theme.BG, padx=24, pady=20)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(body, text="Название вакансии",
                 font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 4))
        title = ModernEntry(body)
        title.pack(fill=tk.X, pady=(0, 12))

        tk.Label(body, text="Оплата за найм (₽)",
                 font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 4))
        price = ModernEntry(body)
        price.pack(fill=tk.X, pady=(0, 12))

        tk.Label(body, text="Срок работы (дней)",
                 font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 4))
        duration = ModernEntry(body)
        duration.pack(fill=tk.X, pady=(0, 12))
        duration.set("30")

        tk.Label(body, text="Описание", font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(0, 4))
        desc_frame = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                              highlightbackground=Theme.BORDER,
                              highlightthickness=1)
        desc_frame.pack(fill=tk.X)
        desc = tk.Text(desc_frame, height=5, bd=0, relief="flat",
                       font=Theme.FONT_BODY, bg=Theme.BG_CARD, fg=Theme.TEXT,
                       highlightthickness=0, padx=10, pady=8,
                       insertbackground=Theme.PRIMARY, wrap="word")
        desc.pack(fill=tk.X)

        tk.Label(body, text="Требуемые навыки (можно выбрать несколько)",
                 font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(14, 4))
        lb_frame = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                            highlightbackground=Theme.BORDER, highlightthickness=1)
        lb_frame.pack(fill=tk.BOTH, expand=True)
        skills_list = tk.Listbox(
            lb_frame, selectmode=tk.MULTIPLE, bd=0, highlightthickness=0,
            font=Theme.FONT_BODY, bg=Theme.BG_CARD, fg=Theme.TEXT,
            selectbackground=Theme.PRIMARY_LIGHT,
            selectforeground=Theme.TEXT, activestyle="none",
        )
        skills_list.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)
        for s in self.data["available_skills"]:
            skills_list.insert(tk.END, s)

        def save():
            t = title.get().strip()
            d = desc.get("1.0", tk.END).strip()
            sel = skills_list.curselection()
            price_val = parse_price(price.get())
            dur_val = parse_price(duration.get())
            if not t or not d or not sel:
                messagebox.showerror("Ошибка",
                                     "Заполните все поля и выберите хотя бы один навык",
                                     parent=win)
                return
            if price_val is None:
                messagebox.showerror("Ошибка",
                                     "Оплата: введите целое неотрицательное число",
                                     parent=win)
                return
            if dur_val is None or dur_val < 1:
                messagebox.showerror("Ошибка",
                                     "Срок: введите целое число дней (≥ 1)",
                                     parent=win)
                return
            required = [skills_list.get(i) for i in sel]
            new_id = self.data["next_vacancy_id"]
            self.data["next_vacancy_id"] += 1
            new_vac = {
                "id": new_id, "company_id": self.user["id"], "title": t,
                "description": d, "required_skills": required, "active": True,
                "price": price_val,
                "duration_days": dur_val,
                "created_at": datetime.now().strftime("%Y-%m-%d"),
            }
            self.data["vacancies"].append(new_vac)
            save_data(self.data)
            audit("create_vacancy", actor=self.user,
                  details={"vacancy_id": new_id, "title": t,
                           "price": price_val, "duration_days": dur_val})
            self.refresh_vacancies()
            win.destroy()

        btns = tk.Frame(body, bg=Theme.BG)
        btns.pack(fill=tk.X, pady=(16, 0))
        ModernButton(btns, text="Создать вакансию",
                     command=save, style="success", pady=10
                     ).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ModernButton(btns, text="Отмена", command=win.destroy,
                     style="ghost", pady=10
                     ).pack(side=tk.LEFT, padx=(8, 0))

    def toggle_vacancy(self):
        sel = self.vac_tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите вакансию", parent=self.root)
            return
        vid = self.vac_tree.item(sel[0])["values"][0]
        for v in self.data["vacancies"]:
            if v["id"] == vid:
                v["active"] = not v.get("active", True)
                break
        save_data(self.data)
        self.refresh_vacancies()

    def view_applications(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Заявки на вакансии",
                      "Просмотр и обработка входящих заявок",
                      icon="📨").pack(fill=tk.X, pady=(0, 20))

        top = tk.Frame(wrap, bg=Theme.BG)
        top.pack(fill=tk.X, pady=(0, 10))
        ModernButton(top, text="🔄  Обновить",
                     command=self.refresh_applications, style="ghost"
                     ).pack(side=tk.LEFT)
        ModernButton(top, text="👁  Профиль кандидата",
                     command=self.show_applicant_profile, style="primary"
                     ).pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="✓  Принять",
                     command=self.accept_application, style="success"
                     ).pack(side=tk.RIGHT)
        ModernButton(top, text="✕  Отказать",
                     command=self.reject_application, style="danger"
                     ).pack(side=tk.RIGHT, padx=(0, 8))

        columns = ("ID", "Соискатель", "Вакансия", "Дата", "Статус")
        frame, self.app_tree = create_treeview(wrap, columns,
                                               column_widths=[60, 220, 240, 160, 120])
        frame.pack(fill=tk.BOTH, expand=True)
        self.app_tree.bind("<Double-1>",
                           lambda e: self.show_applicant_profile())
        self.refresh_applications()

    def refresh_applications(self):
        if not hasattr(self, "app_tree"):
            return
        for row in self.app_tree.get_children():
            self.app_tree.delete(row)
        my_vac_ids = [v["id"] for v in self.data["vacancies"]
                      if v["company_id"] == self.user["id"]]
        for app in self.data["applications"]:
            if app["vacancy_id"] in my_vac_ids and app["status"] == "pending":
                user = next((u for u in self.data["users"] if u["id"] == app["user_id"]), None)
                vac = next((v for v in self.data["vacancies"] if v["id"] == app["vacancy_id"]), None)
                if user and vac:
                    insert_row(self.app_tree, (
                        app["id"],
                        user.get("full_name") or user["username"],
                        vac["title"],
                        app.get("applied_at", "—"),
                        "⏳ Ожидает",
                    ))

    def show_applicant_profile(self):
        sel = self.app_tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите заявку", parent=self.root)
            return
        app_id = self.app_tree.item(sel[0])["values"][0]
        app = next((a for a in self.data["applications"]
                    if a["id"] == app_id), None)
        if not app:
            return
        candidate = next((u for u in self.data["users"]
                          if u["id"] == app["user_id"]), None)
        vacancy = next((v for v in self.data["vacancies"]
                        if v["id"] == app["vacancy_id"]), None)
        if not candidate:
            messagebox.showerror("Ошибка",
                                 "Соискатель не найден",
                                 parent=self.root)
            return
        CandidateProfileWindow(self.root, self.data, candidate,
                               viewer=self.user, vacancy=vacancy)

    def accept_application(self):
        sel = self.app_tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите заявку", parent=self.root)
            return
        app_id = self.app_tree.item(sel[0])["values"][0]
        for app in self.data["applications"]:
            if app["id"] == app_id:
                user = next((u for u in self.data["users"] if u["id"] == app["user_id"]), None)
                vacancy = next((v for v in self.data["vacancies"] if v["id"] == app["vacancy_id"]), None)
                if user and vacancy:
                    if not self.confirm("Подтверждение",
                                        f"Принять '{user.get('full_name') or user['username']}' "
                                        f"на вакансию '{vacancy['title']}'?\n"
                                        f"Вакансия будет автоматически закрыта."):
                        return
                    user["status"] = "Нанят"
                    user["hired_company"] = self.user["company_name"]
                    user["hired_vacancy_title"] = vacancy["title"]
                    user["hired_salary"] = vacancy.get("price", 0)
                    user["hired_start_date"] = today_str()
                    user["hired_end_date"] = add_days_str(
                        user["hired_start_date"],
                        vacancy.get("duration_days", 30),
                    )
                    app["status"] = "accepted"
                    vacancy["active"] = False
                    save_data(self.data)
                    audit("accept_application", actor=self.user,
                          details={"application_id": app["id"],
                                   "vacancy_id": vacancy["id"],
                                   "vacancy_title": vacancy["title"],
                                   "user_id": user["id"],
                                   "salary": vacancy.get("price", 0)})
                    self.refresh_applications()
                    self.refresh_employees()
                    self.refresh_vacancies()
                    messagebox.showinfo("Успех",
                                        f"{user.get('full_name') or user['username']} нанят",
                                        parent=self.root)
                break

    def reject_application(self):
        sel = self.app_tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите заявку", parent=self.root)
            return
        if not self.confirm("Подтверждение", "Отказать в заявке?"):
            return
        app_id = self.app_tree.item(sel[0])["values"][0]
        for app in self.data["applications"]:
            if app["id"] == app_id:
                app["status"] = "rejected"
                save_data(self.data)
                audit("reject_application", actor=self.user,
                      details={"application_id": app_id,
                               "vacancy_id": app["vacancy_id"],
                               "user_id": app["user_id"]})
                self.refresh_applications()
                break

    def view_adaptive_match(self):
        self.clear_content()
        outer, scroll_area = make_scrollable(self.content)
        outer.pack(fill=tk.BOTH, expand=True)
        wrap = tk.Frame(scroll_area, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(
            wrap, "AdaptiveMatch",
            "Алгоритм многокритериального подбора кандидатов "
            "с адаптивной калибровкой весов",
            icon="🧠").pack(fill=tk.X, pady=(0, 16))

        sci = tk.Frame(wrap, bg=Theme.PRIMARY_LIGHT, bd=1, relief="solid",
                       highlightbackground=Theme.PRIMARY, highlightthickness=1)
        sci.pack(fill=tk.X, pady=(0, 16))
        inner = tk.Frame(sci, bg=Theme.PRIMARY_LIGHT, padx=16, pady=12)
        inner.pack(fill=tk.X)
        tk.Label(inner, text="📐  Модель",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.PRIMARY_LIGHT, fg=Theme.PRIMARY_DARK
                 ).pack(anchor="w")
        tk.Label(inner,
                 text="Match(s, v) = Σ wᵢ · fᵢ(s, v),     Σ wᵢ = 1",
                 font=(Theme.FONT, 11, "italic"),
                 bg=Theme.PRIMARY_LIGHT, fg=Theme.TEXT
                 ).pack(anchor="w", pady=(4, 6))
        tk.Label(inner,
                 text="Критерии fᵢ: навыки · репутация · опыт · "
                      "полнота профиля · надёжность по срокам.\n"
                      "Веса wᵢ адаптируются: базовые значения из литературы "
                      "по e-HRM смешиваются с корреляциями Пирсона между "
                      "значением критерия и итоговым рейтингом работы.",
                 font=Theme.FONT_SMALL, justify="left",
                 bg=Theme.PRIMARY_LIGHT, fg=Theme.TEXT,
                 wraplength=900
                 ).pack(anchor="w")

        tk.Label(wrap, text="Вакансия для подбора",
                 font=Theme.FONT_BODY_BOLD,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(4, 4))

        my_vacs = [v for v in self.data["vacancies"]
                   if v["company_id"] == self.user["id"]
                   and v.get("active", True)]

        if not my_vacs:
            tk.Label(wrap,
                     text="ℹ Нет активных вакансий. Создайте вакансию во "
                          "вкладке «Вакансии», чтобы запустить подбор.",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG, fg=Theme.TEXT_SECONDARY
                     ).pack(anchor="w", pady=(4, 10))
            return

        combo_frame = tk.Frame(wrap, bg=Theme.BG)
        combo_frame.pack(fill=tk.X, pady=(0, 10))

        vac_labels = [f"[{v['id']}] {v['title']}  —  "
                      f"{format_money(v.get('price', 0))}"
                      for v in my_vacs]
        vac_var = tk.StringVar(value=vac_labels[0])
        combo = ttk.Combobox(combo_frame, values=vac_labels,
                             textvariable=vac_var, state="readonly",
                             font=Theme.FONT_BODY, width=70)
        combo.pack(side=tk.LEFT, fill=tk.X, expand=True)

        results_frame = tk.Frame(wrap, bg=Theme.BG)
        results_frame.pack(fill=tk.BOTH, expand=True, pady=(4, 0))

        def run_match():
            idx = vac_labels.index(vac_var.get())
            vacancy = my_vacs[idx]
            for w in results_frame.winfo_children():
                w.destroy()
            result = rank_candidates(vacancy, self.data, top_k=20)
            candidates = result["candidates"]
            calib = result["calibration"]

            audit("adaptive_match_run", actor=self.user,
                  details={"vacancy_id": vacancy["id"],
                           "candidates_count": len(candidates),
                           "calibration_mode": calib["mode"],
                           "sample_size": calib["sample_size"]})

            calib_bar = tk.Frame(results_frame, bg=Theme.BG)
            calib_bar.pack(fill=tk.X, pady=(10, 6))

            if calib["mode"] == "calibrated":
                calib_text = (f"🧠  Веса откалиброваны по "
                              f"{calib['sample_size']} примерам "
                              f"истории (режим: calibrated)")
                calib_color = Theme.SUCCESS_DARK
            else:
                calib_text = (f"📘  Используются базовые веса "
                              f"(данных недостаточно для калибровки: "
                              f"{calib['sample_size']} < 3 примеров)")
                calib_color = Theme.TEXT_SECONDARY

            tk.Label(calib_bar, text=calib_text,
                     font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG, fg=calib_color).pack(anchor="w")

            weights_row = tk.Frame(results_frame, bg=Theme.BG)
            weights_row.pack(fill=tk.X, pady=(4, 10))
            criterion_labels = {
                "skills":       "🎯 Навыки",
                "reputation":   "⭐ Репутация",
                "experience":   "📜 Опыт",
                "completeness": "📝 Профиль",
                "reliability":  "⏰ Срок",
            }
            for c in CRITERIA:
                w = calib["weights"][c]
                chip = tk.Frame(weights_row, bg=Theme.BG_CARD, bd=1,
                                relief="solid",
                                highlightbackground=Theme.BORDER,
                                highlightthickness=1)
                chip.pack(side=tk.LEFT, padx=(0, 8))
                tk.Label(chip,
                         text=f"  {criterion_labels[c]}: {w:.2f}  ",
                         font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.TEXT,
                         padx=4, pady=6).pack()

            if not candidates:
                tk.Label(results_frame,
                         text="Нет свободных кандидатов для подбора.",
                         font=Theme.FONT_BODY,
                         bg=Theme.BG, fg=Theme.TEXT_SECONDARY
                         ).pack(anchor="w", pady=10)
                return

            tk.Label(results_frame,
                     text=f"🏆 Ранжированный список кандидатов "
                          f"({len(candidates)})",
                     font=Theme.FONT_SUBHEADING,
                     bg=Theme.BG, fg=Theme.TEXT
                     ).pack(anchor="w", pady=(8, 6))

            list_card = tk.Frame(results_frame, bg=Theme.BG_CARD, bd=1,
                                 relief="solid",
                                 highlightbackground=Theme.BORDER,
                                 highlightthickness=1)
            list_card.pack(fill=tk.X)

            for rank, item in enumerate(candidates, start=1):
                cand = item["user"]
                pct = item["percent"]
                color = (Theme.SUCCESS if pct >= 70
                         else Theme.WARNING if pct >= 40
                         else Theme.DANGER)
                row = tk.Frame(list_card, bg=Theme.BG_CARD,
                               padx=14, pady=10)
                row.pack(fill=tk.X)
                if rank > 1:
                    tk.Frame(list_card, bg=Theme.BORDER, height=1
                             ).pack(fill=tk.X)

                left = tk.Frame(row, bg=Theme.BG_CARD)
                left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
                medal = ("🥇" if rank == 1 else "🥈" if rank == 2
                         else "🥉" if rank == 3 else f"#{rank}")
                tk.Label(left, text=f"{medal}  "
                                    f"{cand.get('full_name') or cand['username']}",
                         font=Theme.FONT_BODY_BOLD,
                         bg=Theme.BG_CARD, fg=Theme.TEXT
                         ).pack(anchor="w")
                feat_bits = []
                for c in CRITERIA:
                    v = item["features"][c]
                    feat_bits.append(f"{criterion_labels[c]} {int(v*100)}%")
                tk.Label(left, text="   ·   ".join(feat_bits),
                         font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED
                         ).pack(anchor="w", pady=(2, 0))

                right = tk.Frame(row, bg=Theme.BG_CARD)
                right.pack(side=tk.RIGHT)
                tk.Label(right, text=f"{pct}%",
                         font=(Theme.FONT, 18, "bold"),
                         bg=Theme.BG_CARD, fg=color
                         ).pack(side=tk.LEFT, padx=(0, 10))
                ModernButton(right, text="📐 Почему?",
                             command=lambda c=cand, v=vacancy, r=item:
                                 self._show_match_explanation(c, v, r),
                             style="ghost", padx=10, pady=6
                             ).pack(side=tk.LEFT)

        ModernButton(combo_frame, text="🧠  Подобрать",
                     command=run_match, style="primary"
                     ).pack(side=tk.LEFT, padx=(10, 0))

        run_match()

    def _show_match_explanation(self, candidate, vacancy, result):
        _show_match_explanation_window(self.root, candidate, vacancy, result)

class JobSeekerApp(SidebarApp):
    def __init__(self, user, data):
        super().__init__(f"HR Платформа — {user['username']}")
        self.user = user
        self.data = data

        self.build_sidebar(
            brand_icon="🧑‍💼",
            brand_title=user.get("full_name") or user["username"],
            brand_subtitle=("✅ " + user.get("status", "Свободен")),
            menu_items=[
                ("profile",      "📋", "Мой профиль",   self.view_profile),
                ("skills",       "⭐", "Мои навыки",    self.view_skills),
                ("vacancies",    "💼", "Вакансии",      self.view_vacancies),
                ("applications", "📨", "Мои заявки",   self.view_applications),
            ],
            on_logout=self.logout,
        )
        self.set_active_menu("profile")
        self.view_profile()
        self.root.mainloop()

    def view_profile(self):
        self.clear_content()
        outer, scroll_area = make_scrollable(self.content)
        outer.pack(fill=tk.BOTH, expand=True)
        wrap = tk.Frame(scroll_area, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Мой профиль",
                      "Персональная информация и статус",
                      icon="📋").pack(fill=tk.X, pady=(0, 20))

        status_card = tk.Frame(wrap, bg=Theme.BG_CARD, bd=1, relief="solid",
                               highlightbackground=Theme.BORDER, highlightthickness=1)
        status_card.pack(fill=tk.X, pady=(0, 20))
        inner = tk.Frame(status_card, bg=Theme.BG_CARD, padx=20, pady=16)
        inner.pack(fill=tk.X)

        if self.user.get("status") == "Нанят":
            tk.Label(inner, text="✅", font=(Theme.FONT, 24),
                     bg=Theme.BG_CARD, fg=Theme.SUCCESS).pack(side=tk.LEFT)
            txt = tk.Frame(inner, bg=Theme.BG_CARD)
            txt.pack(side=tk.LEFT, padx=(12, 0), fill=tk.BOTH, expand=True)
            tk.Label(txt, text="Вы приняты на работу",
                     font=Theme.FONT_SUBHEADING,
                     bg=Theme.BG_CARD, fg=Theme.SUCCESS_DARK).pack(anchor="w")
            tk.Label(txt,
                     text=f"{self.user.get('hired_company', '—')} · "
                          f"{self.user.get('hired_vacancy_title', '—')}",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY).pack(anchor="w")
            start = self.user.get("hired_start_date")
            end = self.user.get("hired_end_date")
            if start and end:
                left = days_left(end)
                if left is None:
                    remaining = ""
                elif left < 0:
                    remaining = f"  ·  ⚠ срок вышел {-left} д. назад"
                elif left == 0:
                    remaining = "  ·  ⏰ последний день"
                else:
                    remaining = f"  ·  осталось {left} дн."
                tk.Label(txt, text=f"Период: {start} — {end}{remaining}",
                         font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED
                         ).pack(anchor="w", pady=(4, 0))
        else:
            tk.Label(inner, text="🔍", font=(Theme.FONT, 24),
                     bg=Theme.BG_CARD, fg=Theme.PRIMARY).pack(side=tk.LEFT)
            txt = tk.Frame(inner, bg=Theme.BG_CARD)
            txt.pack(side=tk.LEFT, padx=(12, 0))
            tk.Label(txt, text="Вы в поиске работы",
                     font=Theme.FONT_SUBHEADING,
                     bg=Theme.BG_CARD, fg=Theme.PRIMARY).pack(anchor="w")
            tk.Label(txt, text="Подайте заявки на подходящие вакансии",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY).pack(anchor="w")

        my_reviews = get_reviews_for(self.data, self.user["id"], "jobseeker")
        my_rating = avg_rating(my_reviews)

        fin = tk.Frame(wrap, bg=Theme.BG)
        fin.pack(fill=tk.X, pady=(0, 20))
        for i in range(3):
            fin.grid_columnconfigure(i, weight=1)
        create_stat_card(fin, "Текущая зарплата",
                         format_money(self.user.get("hired_salary", 0)),
                         color=Theme.PRIMARY, icon="💼"
                        ).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        create_stat_card(fin, "Всего заработано",
                         format_money(self.user.get("total_earned", 0)),
                         color=Theme.SUCCESS, icon="💰"
                        ).grid(row=0, column=1, sticky="ew", padx=6)
        create_stat_card(fin, "Мой рейтинг",
                         format_stars(my_rating, len(my_reviews)),
                         color=Theme.WARNING, icon="⭐"
                        ).grid(row=0, column=2, sticky="ew", padx=(6, 0))

        grid = tk.Frame(wrap, bg=Theme.BG)
        grid.pack(fill=tk.BOTH, expand=True)
        grid.grid_columnconfigure(0, weight=1)
        grid.grid_columnconfigure(1, weight=1)

        personal = [
            ("ФИО",     self.user.get("full_name", "—")),
            ("ИНН",     self.user.get("inn", "—")),
            ("Телефон", self.user.get("phone", "—")),
            ("Email",   self.user.get("email", "—")),
            ("Адрес",   self.user.get("address", "—")),
        ]
        passport = [
            ("Серия",       self.user.get("passport_series", "—")),
            ("Номер",       self.user.get("passport_number", "—")),
            ("Кем выдан",   self.user.get("passport_issued_by", "—")),
            ("Дата выдачи", self.user.get("passport_issue_date", "—")),
        ]
        self._build_info_card(grid, "📝 Личные данные", personal
                             ).grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        self._build_info_card(grid, "🆔 Паспорт", passport
                             ).grid(row=0, column=1, sticky="nsew", padx=(10, 0))

        tk.Label(wrap, text="📜 История работы",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(20, 8))
        history = self.user.get("work_history", [])
        hist_card = tk.Frame(wrap, bg=Theme.BG_CARD, bd=1, relief="solid",
                             highlightbackground=Theme.BORDER, highlightthickness=1)
        hist_card.pack(fill=tk.X)
        if history:
            for i, h in enumerate(history[::-1]):
                row = tk.Frame(hist_card, bg=Theme.BG_CARD,
                               padx=16, pady=10)
                row.pack(fill=tk.X)
                if i > 0:
                    tk.Frame(hist_card, bg=Theme.BORDER, height=1).pack(fill=tk.X)
                line1 = tk.Frame(row, bg=Theme.BG_CARD)
                line1.pack(fill=tk.X)
                tk.Label(line1, text=f"💼  {h.get('vacancy_title', '—')}",
                         font=Theme.FONT_BODY_BOLD,
                         bg=Theme.BG_CARD, fg=Theme.TEXT
                         ).pack(side=tk.LEFT)
                tk.Label(line1, text=format_money(h.get("salary", 0)),
                         font=Theme.FONT_BODY_BOLD,
                         bg=Theme.BG_CARD, fg=Theme.SUCCESS_DARK
                         ).pack(side=tk.RIGHT)
                line2 = tk.Frame(row, bg=Theme.BG_CARD)
                line2.pack(fill=tk.X, pady=(2, 0))
                tk.Label(line2,
                         text=f"{h.get('company_name', '—')}  ·  "
                              f"{h.get('start_date', '—')} — {h.get('end_date', '—')}",
                         font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED
                         ).pack(side=tk.LEFT)
                if not h.get("reviewed"):
                    ModernButton(
                        line2, text="💬 Оставить отзыв",
                        command=lambda entry=h: self._leave_review(entry),
                        style="ghost", padx=10, pady=4,
                    ).pack(side=tk.RIGHT)
                else:
                    tk.Label(line2, text="✓ отзыв оставлен",
                             font=Theme.FONT_SMALL,
                             bg=Theme.BG_CARD, fg=Theme.SUCCESS_DARK
                             ).pack(side=tk.RIGHT)
        else:
            tk.Label(hist_card, text="Пока нет завершённых мест работы",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED,
                     padx=16, pady=14).pack(anchor="w")

        tk.Label(wrap, text="💬 Отзывы обо мне",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w", pady=(20, 8))
        rev_card = tk.Frame(wrap, bg=Theme.BG_CARD, bd=1, relief="solid",
                            highlightbackground=Theme.BORDER, highlightthickness=1)
        rev_card.pack(fill=tk.X, pady=(0, 20))
        if my_reviews:
            for i, r in enumerate(my_reviews[::-1]):
                row = tk.Frame(rev_card, bg=Theme.BG_CARD,
                               padx=16, pady=10)
                row.pack(fill=tk.X)
                if i > 0:
                    tk.Frame(rev_card, bg=Theme.BORDER, height=1
                             ).pack(fill=tk.X)
                head = tk.Frame(row, bg=Theme.BG_CARD)
                head.pack(fill=tk.X)
                stars = "★" * r["rating"] + "☆" * (5 - r["rating"])
                tk.Label(head, text=stars, font=Theme.FONT_BODY_BOLD,
                         bg=Theme.BG_CARD, fg=Theme.WARNING
                         ).pack(side=tk.LEFT)
                tk.Label(head,
                         text=f"  {r.get('author_name', '—')}  ·  "
                              f"{r.get('created_at', '')}",
                         font=Theme.FONT_SMALL,
                         bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED
                         ).pack(side=tk.LEFT)
                tk.Label(row, text=r.get("text", ""),
                         font=Theme.FONT_BODY,
                         bg=Theme.BG_CARD, fg=Theme.TEXT,
                         wraplength=900, justify="left", anchor="w"
                         ).pack(anchor="w", pady=(4, 0))
        else:
            tk.Label(rev_card, text="Пока нет отзывов",
                     font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED,
                     padx=16, pady=14).pack(anchor="w")

    def _build_info_card(self, parent, title, items):
        card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        tk.Label(card, text=title, font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG_CARD, fg=Theme.TEXT,
                 padx=20, pady=14).pack(anchor="w")
        tk.Frame(card, bg=Theme.BORDER, height=1).pack(fill=tk.X)
        content = tk.Frame(card, bg=Theme.BG_CARD, padx=20, pady=16)
        content.pack(fill=tk.BOTH, expand=True)
        for label, value in items:
            row = tk.Frame(content, bg=Theme.BG_CARD)
            row.pack(fill=tk.X, pady=4)
            tk.Label(row, text=f"{label}:", font=Theme.FONT_BODY,
                     bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY,
                     width=14, anchor="w").pack(side=tk.LEFT)
            tk.Label(row, text=value, font=Theme.FONT_BODY_BOLD,
                     bg=Theme.BG_CARD, fg=Theme.TEXT, anchor="w",
                     wraplength=260, justify="left").pack(side=tk.LEFT,
                                                          fill=tk.X, expand=True)
        return card

    def _leave_review(self, history_entry):
        company = next((u for u in self.data["users"]
                        if u["id"] == history_entry.get("company_id")), None)
        if not company:
            messagebox.showerror("Ошибка",
                                 "Компания больше не существует",
                                 parent=self.root)
            return

        def after():
            history_entry["reviewed"] = True
            save_data(self.data)
            self.view_profile()

        ReviewWindow(self.root, self.data, author=self.user,
                     target=company, on_done=after)

    def view_skills(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Мои навыки",
                      "Добавляйте навыки — менеджер их подтвердит",
                      icon="⭐").pack(fill=tk.X, pady=(0, 20))

        body = tk.Frame(wrap, bg=Theme.BG)
        body.pack(fill=tk.BOTH, expand=True)

        left = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                        highlightbackground=Theme.BORDER, highlightthickness=1)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        right = tk.Frame(body, bg=Theme.BG_CARD, bd=1, relief="solid",
                         highlightbackground=Theme.BORDER, highlightthickness=1)
        right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(16, 0))

        tk.Label(left, text="Доступные навыки",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG_CARD, fg=Theme.TEXT,
                 padx=14, pady=10).pack(anchor="w")
        tk.Frame(left, bg=Theme.BORDER, height=1).pack(fill=tk.X)
        self.available_list = tk.Listbox(
            left, selectmode=tk.MULTIPLE, bd=0, highlightthickness=0,
            font=Theme.FONT_BODY, bg=Theme.BG_CARD, fg=Theme.TEXT,
            selectbackground=Theme.PRIMARY_LIGHT,
            selectforeground=Theme.TEXT, activestyle="none")
        self.available_list.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        ModernButton(left, text="→ Добавить выбранные",
                     command=self._add_skill, style="primary"
                     ).pack(fill=tk.X, padx=10, pady=(0, 10))

        tk.Label(right, text="Мои навыки",
                 font=Theme.FONT_SUBHEADING,
                 bg=Theme.BG_CARD, fg=Theme.TEXT,
                 padx=14, pady=10).pack(anchor="w")
        tk.Frame(right, bg=Theme.BORDER, height=1).pack(fill=tk.X)
        self.my_skills_list = tk.Listbox(
            right, bd=0, highlightthickness=0, font=Theme.FONT_BODY,
            bg=Theme.BG_CARD, fg=Theme.TEXT,
            selectbackground=Theme.PRIMARY_LIGHT,
            selectforeground=Theme.TEXT, activestyle="none")
        self.my_skills_list.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        ModernButton(right, text="✕ Удалить выбранный",
                     command=self._remove_skill, style="danger"
                     ).pack(fill=tk.X, padx=10, pady=(0, 10))

        legend = tk.Frame(wrap, bg=Theme.BG)
        legend.pack(fill=tk.X, pady=(12, 0))
        for text, color in [("✓ подтверждён", Theme.SUCCESS_DARK),
                            ("○ ожидает подтверждения", Theme.TEXT_SECONDARY),
                            ("⚠ сомнение менеджера", Theme.WARNING)]:
            tk.Label(legend, text=text, font=Theme.FONT_SMALL,
                     bg=Theme.BG, fg=color).pack(side=tk.LEFT, padx=(0, 16))

        self._refresh_skills()

    def _refresh_skills(self):
        self.available_list.delete(0, tk.END)
        self.my_skills_list.delete(0, tk.END)
        my_names = [s["name"] for s in self.user["skills"]]
        for s in self.data["available_skills"]:
            if s not in my_names:
                self.available_list.insert(tk.END, s)
        for s in self.user["skills"]:
            status = "✓" if s["confirmed"] else "○"
            if s.get("questioned"):
                status += " ⚠"
            self.my_skills_list.insert(tk.END, f"  {status}   {s['name']}")

    def _add_skill(self):
        sel = self.available_list.curselection()
        for i in sel:
            skill = self.available_list.get(i)
            self.user["skills"].append({"name": skill, "confirmed": False,
                                        "questioned": False})
        save_data(self.data)
        self._refresh_skills()

    def _remove_skill(self):
        sel = self.my_skills_list.curselection()
        if sel:
            del self.user["skills"][sel[0]]
            save_data(self.data)
            self._refresh_skills()

    def view_vacancies(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Открытые вакансии",
                      "Выберите вакансию и подайте заявку",
                      icon="💼").pack(fill=tk.X, pady=(0, 20))

        if self.user.get("status") == "Нанят":
            info = tk.Frame(wrap, bg=Theme.WARNING_LIGHT, bd=1, relief="solid",
                            highlightbackground=Theme.WARNING, highlightthickness=1)
            info.pack(fill=tk.X, pady=(0, 16))
            tk.Label(info,
                     text="ℹ Вы уже наняты. Новые заявки сейчас недоступны.",
                     font=Theme.FONT_BODY_BOLD,
                     bg=Theme.WARNING_LIGHT, fg="#92400e",
                     padx=16, pady=12).pack(anchor="w")

        top = tk.Frame(wrap, bg=Theme.BG)
        top.pack(fill=tk.X, pady=(0, 10))
        ModernButton(top, text="🔄  Обновить",
                     command=self.refresh_vacancies, style="ghost"
                     ).pack(side=tk.LEFT)
        ModernButton(top, text="📄  Детали",
                     command=self.show_vacancy_details, style="ghost"
                     ).pack(side=tk.LEFT, padx=(8, 0))
        ModernButton(top, text="📨  Подать заявку",
                     command=self.apply_for_vacancy, style="primary"
                     ).pack(side=tk.RIGHT)

        columns = ("ID", "Компания", "Вакансия", "Оплата", "Срок", "Совп.", "Навыки")
        frame, self.vac_tree = create_treeview(
            wrap, columns,
            column_widths=[50, 160, 200, 110, 70, 70, 280])
        frame.pack(fill=tk.BOTH, expand=True)
        self.vac_tree.bind("<Double-1>", lambda e: self.show_vacancy_details())
        self.refresh_vacancies()

    def refresh_vacancies(self):
        if not hasattr(self, "vac_tree"):
            return
        for row in self.vac_tree.get_children():
            self.vac_tree.delete(row)
        if self.user.get("status") == "Нанят":
            return
        for vac in self.data["vacancies"]:
            if vac.get("active", True):
                company = next((u["company_name"] for u in self.data["users"]
                                if u["id"] == vac["company_id"]), "—")
                pct = skill_match_percent(self.user.get("skills", []),
                                          vac.get("required_skills", []))
                insert_row(self.vac_tree, (
                    vac["id"], company, vac["title"],
                    format_money(vac.get("price", 0)),
                    f"{vac.get('duration_days', 30)} дн.",
                    f"{pct}%",
                    ", ".join(vac["required_skills"]),
                ))

    def _get_selected_vacancy(self):
        sel = self.vac_tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите вакансию", parent=self.root)
            return None
        vid = self.vac_tree.item(sel[0])["values"][0]
        return next((v for v in self.data["vacancies"] if v["id"] == vid), None)

    def show_vacancy_details(self):
        vac = self._get_selected_vacancy()
        if vac:
            VacancyDetailsWindow(self.root, self.data, vac,
                                 current_user=self.user)

    def apply_for_vacancy(self, event=None):
        if self.user.get("status") == "Нанят":
            messagebox.showerror("Ошибка", "Вы уже наняты", parent=self.root)
            return
        sel = self.vac_tree.selection()
        if not sel:
            messagebox.showerror("Ошибка", "Выберите вакансию", parent=self.root)
            return
        vid = self.vac_tree.item(sel[0])["values"][0]
        existing = any(a for a in self.data["applications"]
                       if a["user_id"] == self.user["id"]
                       and a["vacancy_id"] == vid
                       and a["status"] == "pending")
        if existing:
            messagebox.showinfo("Информация", "Заявка на эту вакансию уже отправлена",
                                parent=self.root)
            return
        new_id = self.data["next_application_id"]
        self.data["next_application_id"] += 1
        self.data["applications"].append({
            "id": new_id, "vacancy_id": vid, "user_id": self.user["id"],
            "status": "pending",
            "applied_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        })
        save_data(self.data)
        audit("submit_application", actor=self.user,
              details={"application_id": new_id, "vacancy_id": vid})
        self.refresh_vacancies()
        self.refresh_applications()
        messagebox.showinfo("Успех", "Заявка отправлена!", parent=self.root)

    def view_applications(self):
        self.clear_content()
        wrap = tk.Frame(self.content, bg=Theme.BG, padx=30, pady=24)
        wrap.pack(fill=tk.BOTH, expand=True)

        create_header(wrap, "Мои заявки",
                      "История ваших откликов на вакансии",
                      icon="📨").pack(fill=tk.X, pady=(0, 20))

        top = tk.Frame(wrap, bg=Theme.BG)
        top.pack(fill=tk.X, pady=(0, 10))
        ModernButton(top, text="🔄  Обновить",
                     command=self.refresh_applications, style="ghost"
                     ).pack(side=tk.LEFT)

        columns = ("Вакансия", "Компания", "Оплата", "Дата подачи", "Статус")
        frame, self.app_tree = create_treeview(wrap, columns,
                                               column_widths=[220, 200, 120, 180, 160])
        frame.pack(fill=tk.BOTH, expand=True)
        self.refresh_applications()

    def refresh_applications(self):
        if not hasattr(self, "app_tree"):
            return
        for row in self.app_tree.get_children():
            self.app_tree.delete(row)
        status_map = {
            "pending":  "⏳ Ожидает",
            "accepted": "✅ Принята",
            "rejected": "❌ Отказано",
        }
        for app in self.data["applications"]:
            if app["user_id"] == self.user["id"]:
                vac = next((v for v in self.data["vacancies"]
                            if v["id"] == app["vacancy_id"]), None)
                if vac:
                    company = next((u["company_name"] for u in self.data["users"]
                                    if u["id"] == vac["company_id"]), "—")
                    insert_row(self.app_tree, (
                        vac["title"], company,
                        format_money(vac.get("price", 0)),
                        app.get("applied_at", "—"),
                        status_map.get(app["status"], app["status"]),
                    ))

if __name__ == "__main__":
    root = tk.Tk()
    LoginApp(root)
    root.mainloop()
