"""Blog Prompt Generator – polished ttkbootstrap UI."""

from __future__ import annotations

import json
import os
import sys
import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox, simpledialog
from datetime import datetime, timedelta
from ttkbootstrap import Style
import pyperclip
import random
import re
import shutil
from copy import deepcopy


# --------------------------------------------------------------------------- #
# 1. Settings
# --------------------------------------------------------------------------- #
APP_TITLE = "Blog Prompt Generator"
WIN_MIN_SIZE = (820, 580)
# Light theme with mint accent
THEME_NAME = "flatly"
ACCENT_COLOR = "#3EB489"  # mint point color
BG_LIGHT = "#F8FFFC"

AUTH_PASSWORD = "dkdbsrnldudnj1009!!"
AUTH_INTERVAL = timedelta(days=60)
AUTH_STATE_FILE = os.path.join(os.path.expanduser("~"), ".blog_prompt_auth.json")

APP_DATA_DIR_NAME = "BlogPromptGenerator"
BACKUP_DIRNAME = "backups"
SAVE_DIRNAME = "saved_templates"
EXCEL_SCHEMA_DIRNAME = "excel_schemas"
SAVE_TEMPLATE_PREFIX = "템플릿"
SAVE_NOTE_SUFFIX = "_수정내용"
LEGACY_INPUT_MAPPING_FILENAME = "input_mapping_legacy.json"
TEMPLATES_FILENAME = "templates.json"

MULTILINE_LABEL_KEYS = ("원문", "내용", "전문", "차별화 포인트", "혜택", "비포&애프터", "스펙&가격")

PLACEHOLDER_FG = "#7a7a7a"
# Use Pretendard for a clean unified look with larger, bolder fonts
FONTS = {
    "header": ("Pretendard", 18, "bold"),
    "label": ("Pretendard", 13, "bold"),
    "entry": ("Pretendard", 13, "bold"),
    "mono": ("Pretendard", 12, "bold"),
}

# Global text color
TEXT_COLOR = "#253831"

# Service options for the 집수리 고집 장점 추가 template
SERVICE_OPTIONS = [
    "집수리 및 복원",
    "주방후드&사각싱크볼",
    "가구장리폼",
    "샤시교체",
    "샤시수리",
]

# Legal terms used for Excel batch processing (서브키워드2 자동 생성)
LEGAL_TERMS = [
    "법률적",
    "법리적",
    "법조인의",
    "법조계의",
    "소송 실무상의",
]


# Excel 메인키워드 값에 따라 자동으로 선택(Combobox)할 라벨 후보
AB_SELECT_A_LABELS = [
    "a메인키워드",
    "A메인키워드",
    "A 메인키워드",
    "메인키워드A",
    "메인키워드 A",
]

AB_SELECT_B_LABELS = [
    "b메인키워드",
    "B메인키워드",
    "B 메인키워드",
    "메인키워드B",
    "메인키워드 B",
]


# --------------------------------------------------------------------------- #
# 2. Utility
# --------------------------------------------------------------------------- #
def get_template_path() -> str:
    """Return absolute path of templates.json supporting installed mode."""
    base_dir = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
    primary = os.path.join(base_dir, "templates.json")
    return primary if os.path.exists(primary) else os.path.join(base_dir, "main", "templates.json")


def load_templates(path: str) -> list[dict]:
    """Load templates from the given path."""
    if not os.path.exists(path):
        messagebox.showerror("Error", f"Template file not found:\n{path}")
        return []
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception as exc:  # pylint: disable=broad-except
        messagebox.showerror("Error", f"Failed to load templates:\n{exc}")
        return []



def split_subkeyword_for_excel(raw: str) -> tuple[str, str]:
    """
    Excel 입력용 서브키워드 분리 규칙
    - raw 예: '강아지 화장실 루틴'
    - 반환: ('강아지 화장실', '법률적 루틴')  # 법률용어는 랜덤
    """
    raw = (raw or '').strip()
    if not raw:
        return '', ''
    parts = raw.split()
    last = parts[-1]
    front = ' '.join(parts[:-1]).strip()
    term = random.choice(LEGAL_TERMS) if LEGAL_TERMS else ''
    sub2 = (f'{term} {last}').strip()
    return front, sub2


def get_app_data_dir() -> str:
    """Return per-user writable data folder (for templates/backup)."""
    if sys.platform.startswith("win"):
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
    elif sys.platform == "darwin":
        base = os.path.join(os.path.expanduser("~"), "Library", "Application Support")
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
    path = os.path.join(base, APP_DATA_DIR_NAME)
    os.makedirs(path, exist_ok=True)
    return path


def get_user_templates_path() -> str:
    return os.path.join(get_app_data_dir(), TEMPLATES_FILENAME)


def get_legacy_input_mapping_path() -> str:
    return os.path.join(get_app_data_dir(), LEGACY_INPUT_MAPPING_FILENAME)


def ensure_user_templates_file() -> str:
    """Copy bundled templates.json to user data dir on first run; return user path."""
    user_path = get_user_templates_path()
    if not os.path.exists(user_path):
        try:
            os.makedirs(os.path.dirname(user_path), exist_ok=True)
            shutil.copy2(get_template_path(), user_path)
        except Exception as exc:  # pylint: disable=broad-except
            messagebox.showerror("Error", f"templates.json 생성 실패:\n{exc}")
            return get_template_path()
    return user_path


def save_templates(path: str, templates: list[dict]) -> bool:
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(templates, f, ensure_ascii=False, indent=2)
        return True
    except Exception as exc:  # pylint: disable=broad-except
        messagebox.showerror("Error", f"templates.json 저장 실패:\n{exc}")
        return False


def _timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def create_backup_dir(reason: str = "") -> str:
    base = get_app_data_dir()
    stamp = _timestamp()
    name = f"{stamp}_{reason}" if reason else stamp
    backup_dir = os.path.join(base, BACKUP_DIRNAME, name)
    os.makedirs(backup_dir, exist_ok=True)
    return backup_dir


def backup_files(backup_dir: str, paths: list[str]) -> None:
    for p in paths:
        if p and os.path.exists(p):
            try:
                shutil.copy2(p, os.path.join(backup_dir, os.path.basename(p)))
            except Exception:  # pylint: disable=broad-except
                pass




def get_saved_dir() -> str:
    """Folder where each applied template edit is saved with a short change note."""
    base = get_app_data_dir()
    path = os.path.join(base, SAVE_DIRNAME)
    os.makedirs(path, exist_ok=True)
    return path

def get_excel_schema_dir() -> str:
    """Folder where excel input schemas per category are stored."""
    base = get_app_data_dir()
    path = os.path.join(base, EXCEL_SCHEMA_DIRNAME)
    os.makedirs(path, exist_ok=True)
    return path



def _template_key(t: dict) -> tuple[str, str]:
    return (str(t.get("category", "")), str(t.get("template_name", "")))


def _canon(v) -> str:
    try:
        return json.dumps(v, ensure_ascii=False, sort_keys=True)
    except Exception:  # pylint: disable=broad-except
        return str(v)


def summarize_template_changes(old_templates: list[dict], new_templates: list[dict], max_lines: int = 60) -> str:
    """Create a short, human-readable summary of what changed."""
    old_map: dict[tuple[str, str], dict] = {}
    new_map: dict[tuple[str, str], dict] = {}

    for t in old_templates or []:
        if isinstance(t, dict):
            old_map[_template_key(t)] = t
    for t in new_templates or []:
        if isinstance(t, dict):
            new_map[_template_key(t)] = t

    old_keys = set(old_map)
    new_keys = set(new_map)

    added = sorted(new_keys - old_keys)
    removed = sorted(old_keys - new_keys)
    common = sorted(old_keys & new_keys)

    modified: list[tuple[tuple[str, str], list[str]]] = []
    for k in common:
        o = old_map[k]
        n = new_map[k]
        parts: list[str] = []
        if (o.get("body") or "") != (n.get("body") or ""):
            parts.append("body")
        if _canon(o.get("prompts")) != _canon(n.get("prompts")):
            parts.append("prompts")
        if _canon(o.get("fields")) != _canon(n.get("fields")):
            parts.append("fields")
        if _canon(o.get("copy_labels")) != _canon(n.get("copy_labels")):
            parts.append("copy_labels")
        if _canon(o.get("pros")) != _canon(n.get("pros")):
            parts.append("pros")

        if parts:
            modified.append((k, parts))

    lines: list[str] = []
    lines.append(f"추가: {len(added)}개 / 삭제: {len(removed)}개 / 수정: {len(modified)}개")

    def fmt_key(k: tuple[str, str]) -> str:
        return f"[{k[0]}] {k[1]}"

    if added:
        lines.append("")
        lines.append("추가된 템플릿:")
        for k in added[: max_lines]:
            lines.append(f"+ {fmt_key(k)}")
        if len(added) > max_lines:
            lines.append(f"... 외 {len(added) - max_lines}개")

    if removed:
        lines.append("")
        lines.append("삭제된 템플릿:")
        for k in removed[: max_lines]:
            lines.append(f"- {fmt_key(k)}")
        if len(removed) > max_lines:
            lines.append(f"... 외 {len(removed) - max_lines}개")

    if modified:
        lines.append("")
        lines.append("수정된 템플릿:")
        for (k, parts) in modified[: max_lines]:
            lines.append(f"* {fmt_key(k)}  ({', '.join(parts)})")
        if len(modified) > max_lines:
            lines.append(f"... 외 {len(modified) - max_lines}개")

    return "\n".join(lines).strip()


def write_template_save_record(
    old_templates: list[dict],
    new_templates: list[dict],
    user_note: str | None = None,
    reason: str = "",
) -> tuple[str, str]:
    """Save a snapshot of templates + a short note into the save folder."""
    save_dir = get_saved_dir()
    stamp = _timestamp()

    json_name = f"{SAVE_TEMPLATE_PREFIX}_{stamp}.json"
    note_name = f"{SAVE_TEMPLATE_PREFIX}_{stamp}{SAVE_NOTE_SUFFIX}.txt"

    json_path = os.path.join(save_dir, json_name)
    note_path = os.path.join(save_dir, note_name)

    # Save snapshot (after-apply)
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(new_templates, f, ensure_ascii=False, indent=2)

    summary = summarize_template_changes(old_templates or [], new_templates or [])
    note_lines: list[str] = [f"저장시각: {stamp}"]
    if reason:
        note_lines.append(f"사유: {reason}")
    if user_note:
        note_lines.append(f"메모: {user_note}")
    note_lines.append("")
    note_lines.append("변경 요약:")
    note_lines.append(summary if summary else "(변경 없음)")

    with open(note_path, "w", encoding="utf-8") as f:
        f.write("\n".join(note_lines))

    return json_path, note_path
def _to_jsonable(obj):
    if isinstance(obj, dict):
        return {k: _to_jsonable(v) for k, v in obj.items()}
    if isinstance(obj, tuple):
        return [_to_jsonable(x) for x in obj]
    if isinstance(obj, list):
        return [_to_jsonable(x) for x in obj]
    return obj


def export_legacy_input_mapping(path: str) -> None:
    """Dump legacy INPUT_MAPPING to json (for backup/reference)."""
    try:
        data = _to_jsonable(INPUT_MAPPING)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:  # pylint: disable=broad-except
        pass


def extract_placeholders(template: dict) -> list[str]:
    texts: list[str] = []
    body = template.get("body", "")
    if isinstance(body, str):
        texts.append(body)
    prompts = template.get("prompts", [])
    if isinstance(prompts, list):
        texts.extend([p for p in prompts if isinstance(p, str)])
    joined = "\n".join(texts)
    return re.findall(r"\{([^{}]+)\}", joined)


def infer_field_type(label: str, key: str) -> str:
    if key == "서비스":
        return "select"
    if any(k in label for k in MULTILINE_LABEL_KEYS) or any(k in key for k in MULTILINE_LABEL_KEYS):
        return "textarea"
    return "text"


def build_fields_from_legacy(template: dict) -> list[dict]:
    cat = template.get("category", "")
    name = template.get("template_name", "")
    mapping_for_cat = INPUT_MAPPING.get(cat, {})
    legacy_fields = mapping_for_cat.get(name)
    if legacy_fields is None:
        legacy_fields = mapping_for_cat.get(name.strip(), [])

    fields: list[dict] = []
    if legacy_fields:
        for label, key in legacy_fields:
            ftype = infer_field_type(label, key)
            field = {"key": key, "label": label, "type": ftype}
            if ftype == "select":
                if isinstance(template.get("pros"), dict) and template.get("pros"):
                    field["options"] = list(template["pros"].keys())
                else:
                    field["options"] = SERVICE_OPTIONS
            fields.append(field)

    existing = {f.get("key") for f in fields}
    for key in extract_placeholders(template):
        if key not in existing:
            label = key
            ftype = infer_field_type(label, key)
            field = {"key": key, "label": label, "type": ftype}
            if ftype == "select":
                field["options"] = SERVICE_OPTIONS
            fields.append(field)
            existing.add(key)

    if template.get("pros") and not fields:
        opts = list(template["pros"].keys()) if isinstance(template.get("pros"), dict) else SERVICE_OPTIONS
        fields = [{"key": "서비스", "label": "서비스", "type": "select", "options": opts}]
    return fields


def migrate_templates_if_needed(templates: list[dict], templates_path: str) -> tuple[list[dict], bool]:
    needs = any(isinstance(t, dict) and "fields" not in t for t in templates)
    if not needs:
        return templates, False

    backup_dir = create_backup_dir("migration")
    backup_files(backup_dir, [templates_path])

    legacy_path = get_legacy_input_mapping_path()
    if not os.path.exists(legacy_path):
        export_legacy_input_mapping(legacy_path)
    backup_files(backup_dir, [legacy_path])

    migrated: list[dict] = []
    for t in templates:
        if not isinstance(t, dict):
            continue
        if "fields" not in t:
            t = deepcopy(t)
            t["fields"] = build_fields_from_legacy(t)
        migrated.append(t)

    return migrated, True


def load_or_init_templates() -> tuple[str, list[dict]]:
    path = ensure_user_templates_file()
    temps = load_templates(path)
    before = deepcopy(temps)
    temps, changed = migrate_templates_if_needed(temps, path)
    if changed:
        save_templates(path, temps)
        # Save a migration snapshot + note (for easy rollback/trace)
        try:
            write_template_save_record(before, temps, user_note="자동 마이그레이션(fields 생성)", reason="migration")
        except Exception:  # pylint: disable=broad-except
            pass
    return path, temps



def group_by_category(templates: list[dict]) -> dict[str, list[dict]]:
    """Group template list by category."""
    grouped: dict[str, list[dict]] = {}
    for temp in templates:
        grouped.setdefault(temp["category"], []).append(temp)
    return grouped


def template_body(templates: list[dict], category: str, name: str) -> str:
    """Return body text for the given category and template name."""
    for temp in templates:
        if temp["category"] == category and temp["template_name"] == name:
            return temp.get("body", "")
    return ""


def load_last_auth() -> datetime | None:
    """Return the timestamp of the last successful authentication if available."""
    if not os.path.exists(AUTH_STATE_FILE):
        return None
    try:
        with open(AUTH_STATE_FILE, encoding="utf-8") as f:
            data = json.load(f)
        timestamp = data.get("last_authenticated")
        if not timestamp:
            return None
        return datetime.fromisoformat(timestamp)
    except Exception:  # pylint: disable=broad-except
        return None


def save_last_auth(moment: datetime) -> None:
    """Persist the timestamp of the latest successful authentication."""
    try:
        with open(AUTH_STATE_FILE, "w", encoding="utf-8") as f:
            json.dump({"last_authenticated": moment.isoformat()}, f)
    except Exception:  # pylint: disable=broad-except
        messagebox.showwarning("Warning", "인증 정보를 저장하지 못했습니다. 다음 실행 시 다시 입력이 필요할 수 있습니다.")


def ensure_authenticated(root: tk.Tk) -> bool:
    """Prompt for password if the last authentication is older than the allowed interval."""
    last_auth = load_last_auth()
    if last_auth and datetime.now() - last_auth < AUTH_INTERVAL:
        return True
    while True:
        password = simpledialog.askstring(
            "비밀번호 확인",
            "비밀번호를 입력해주세요.",
            show="*",
            parent=root,
        )
        if password is None:
            return False
        if password == AUTH_PASSWORD:
            now = datetime.now()
            save_last_auth(now)
            messagebox.showinfo("확인", "인증이 완료되었습니다.")
            return True
        messagebox.showerror("오류", "비밀번호가 일치하지 않습니다. 다시 시도해주세요.")


# --------------------------------------------------------------------------- #
# 3. Widgets
# --------------------------------------------------------------------------- #
class PlaceholderEntry(ttk.Entry):
    """Entry widget with placeholder text."""

    def __init__(self, master, placeholder: str = "", **kw):
        super().__init__(master, **kw)
        self.placeholder = placeholder
        self.placeholder_shown = False
        self.bind("<FocusIn>", self._hide_ph)
        self.bind("<FocusOut>", self._show_ph)
        self._show_ph()

    def _show_ph(self, event=None):  # pylint: disable=unused-argument
        if not self.get():
            self.insert(0, self.placeholder)
            self.configure(foreground=PLACEHOLDER_FG)
            self.placeholder_shown = True

    def _hide_ph(self, event=None):  # pylint: disable=unused-argument
        if self.placeholder_shown:
            self.delete(0, "end")
            self.configure(foreground=TEXT_COLOR)
            self.placeholder_shown = False


class PromptApp(ttk.Frame):
    """Main application frame."""

    def __init__(self, master: tk.Tk):
        super().__init__(master, padding=10)
        master.title(APP_TITLE)
        master.minsize(*WIN_MIN_SIZE)

        self.style = Style(theme=THEME_NAME)
        # Apply global font, text color, and accent styling
        self.style.configure('.', font=FONTS["label"], foreground=TEXT_COLOR)
        self.style.configure(
            "Accent.TButton",
            font=FONTS["label"],
            foreground="white",
            background=ACCENT_COLOR,
            borderwidth=0,
        )
        self.style.configure(
            "Mini.Accent.TButton",
            font=(FONTS["label"][0], 10, "bold"),
            foreground="white",
            background=ACCENT_COLOR,
            borderwidth=0,
            padding=(8, 2),
        )
        self.style.configure(
            "Mini.TButton",
            font=(FONTS["label"][0], 10, "bold"),
            padding=(6, 2),
        )
        self.style.configure(
            "MiniDone.TButton",
            font=(FONTS["label"][0], 10, "bold"),
            padding=(6, 2),
            foreground="#6c757d",
        )
        self.style.configure(
            "Arrow.TButton",
            font=FONTS["label"],
            foreground=ACCENT_COLOR,
            background="#daf5eb",
            borderwidth=0,
        )
        self.style.configure(
            "Image.TButton",
            font=FONTS["label"],
            foreground="white",
            background=ACCENT_COLOR,
            borderwidth=0,
        )
        master.configure(bg=BG_LIGHT)
        self.style.configure("TEntry", fieldbackground=BG_LIGHT, foreground=TEXT_COLOR)

        self.templates_path, self.templates = load_or_init_templates()
        self.grouped = group_by_category(self.templates)
        self.inputs_map: dict[str, tk.Widget] = {}
        self.current_prompts: list[str] = []
        self.current_copy_labels: list[str] = []
        self.page_index = 0
        self.prompts_per_page = 1
        self.current_template = ""

        # Excel batch rows (TAB-separated) – kept only while the app is running
        self.batch_rows: list[dict] = []
        self.batch_block_start = 0  # 0, 8, 16 ...
        self.batch_selected_index: int | None = None
        self.batch_done: set[int] = set()

        self._build_panes()
        self._bind_shortcuts(master)

    # ------------------------------------------------------------------ #
    def _bind_shortcuts(self, root: tk.Tk) -> None:
        root.bind_all("<Control-Return>", lambda *_: self._generate())
        root.bind_all("<Control-c>", lambda *_: self._copy())

    def _build_panes(self) -> None:
        topbar = ttk.Frame(self)
        topbar.pack(fill="x", pady=(0, 6))
        ttk.Button(
            topbar,
            text="템플릿 편집",
            style="Mini.Accent.TButton",
            command=self._open_template_editor,
        ).pack(side="right")
        ttk.Button(
            topbar,
            text="엑셀 입력",
            style="Mini.Accent.TButton",
            command=self._open_excel_input,
        ).pack(side="right", padx=(0, 6))

        pane = ttk.PanedWindow(self, orient="horizontal")
        pane.pack(fill="both", expand=True)

        left = ttk.Frame(pane, padding=10)
        right = ttk.Frame(pane, padding=10)
        pane.add(left, weight=6)
        pane.add(right, weight=1)

        ttk.Label(left, text="블로그 프롬프트 생성기", font=FONTS["header"]).pack(anchor="w", pady=(0, 15))

        combo_frame = ttk.Frame(left)
        combo_frame.pack(fill="x", pady=(0, 10))

        ttk.Label(combo_frame, text="카테고리", font=FONTS["label"]).grid(row=0, column=0, sticky="w")
        ttk.Label(combo_frame, text="템플릿", font=FONTS["label"]).grid(row=0, column=1, sticky="w", padx=(15, 0))

        self.category_var = tk.StringVar()
        self.template_var = tk.StringVar()

        self.category_cb = ttk.Combobox(
            combo_frame,
            state="readonly",
            textvariable=self.category_var,
            values=list(self.grouped.keys()),
            width=18,
            font=FONTS["entry"],
        )
        self.category_cb.grid(row=1, column=0, sticky="ew", padx=(0, 15))
        self.category_cb.bind("<<ComboboxSelected>>", self._update_template_combo)

        self.template_cb = ttk.Combobox(
            combo_frame,
            state="readonly",
            textvariable=self.template_var,
            width=20,
            font=FONTS["entry"],
        )
        self.template_cb.grid(row=1, column=1, sticky="ew")
        self.template_cb.bind("<<ComboboxSelected>>", self._rebuild_inputs)

        self.inputs_frame = ttk.Frame(left)
        self.inputs_frame.pack(fill="both", expand=True)

        btn_frame = ttk.Frame(left)
        btn_frame.pack(pady=5, fill="x")

        ttk.Button(btn_frame, text="생성", style="Accent.TButton", command=self._generate).pack(
            side="left", expand=True, fill="x", padx=(0, 5)
        )
        ttk.Button(btn_frame, text="복사", style="Accent.TButton", command=self._copy).pack(
            side="left", expand=True, fill="x"
        )

        # 엑셀(탭 구분) 대량 입력 페이지 (프로그램 실행 중에만 유지)
        self.batch_pager = ttk.Frame(left)
        self.batch_pager.pack(fill="x", pady=(6, 0))

        self.batch_prev_btn = ttk.Button(
            self.batch_pager, text="<", width=3, style="Mini.TButton", command=self._batch_prev_block
        )
        self.batch_prev_btn.pack(side="left")

        self.batch_page_buttons: list[ttk.Button] = []
        for i in range(8):
            b = ttk.Button(
                self.batch_pager,
                text="-",
                width=3,
                style="Mini.TButton",
                command=lambda idx=i: self._batch_select_visible(idx),
            )
            b.pack(side="left", padx=2)
            self.batch_page_buttons.append(b)

        self.batch_next_btn = ttk.Button(
            self.batch_pager, text=">", width=3, style="Mini.TButton", command=self._batch_next_block
        )
        self.batch_next_btn.pack(side="left")

        self._refresh_batch_pager()



        self.status = ttk.Label(left, text="Ready", anchor="w", font=(FONTS["label"][0], 9))
        self.status.pack(fill="x", pady=(5, 0))

        self.preview_container = ttk.Frame(right)
        self.preview_container.pack(fill="both", expand=True)
        self.preview_container.columnconfigure(1, weight=1)

        self.prev_btn = ttk.Button(
            self.preview_container,
            text="❮",
            style="Arrow.TButton",
            command=self._prev_prompt,
            width=2,
        )
        self.prev_btn.grid(row=0, column=0, sticky="ns", padx=2)

        self.preview = scrolledtext.ScrolledText(
            self.preview_container,
            wrap="word",
            font=FONTS["mono"],
            undo=True,
            borderwidth=1,
            relief="solid",
            foreground=TEXT_COLOR,
            background=BG_LIGHT,
            insertbackground=ACCENT_COLOR,
        )
        self.preview.grid(row=0, column=1, sticky="nsew")

        self.next_btn = ttk.Button(
            self.preview_container,
            text="❯",
            style="Arrow.TButton",
            command=self._next_prompt,
            width=2,
        )
        self.next_btn.grid(row=0, column=2, sticky="ns", padx=2)

        self.prompt_num = ttk.Label(self.preview_container, text="", font=FONTS["label"])
        self.prompt_num.grid(row=1, column=1, pady=(2,0))

        self.prev_btn.grid_remove()
        self.next_btn.grid_remove()
        self.prompt_num.grid_remove()

        self.copy_frame = ttk.Frame(right)
        self.copy_buttons: list[ttk.Button] = []
        self.copy_frame.pack(side="bottom", anchor="e", pady=(10, 0))
        self.copy_frame.pack_forget()

    def _update_template_combo(self, event=None) -> None:  # pylint: disable=unused-argument
        cat = self.category_var.get()
        self.template_cb["values"] = [t["template_name"] for t in self.grouped.get(cat, [])]
        self.template_var.set("")
        self._rebuild_inputs()

    def _rebuild_inputs(self, event=None) -> None:  # pylint: disable=unused-argument
        for child in self.inputs_frame.winfo_children():
            child.destroy()
        self.inputs_map.clear()

        cat = self.category_var.get()
        tmpl = self.template_var.get()
        if not cat or not tmpl:
            return

        selected = next(
            (t for t in self.templates if t.get("category") == cat and t.get("template_name") == tmpl),
            None,
        )
        if not selected:
            return

        fields = selected.get("fields") or []
        # (구버전 호환) fields가 (label, key) 튜플 리스트 형태로 들어온 경우
        if fields and isinstance(fields[0], (list, tuple)) and len(fields[0]) == 2:
            fields = [{"label": a, "key": b, "type": infer_field_type(a, b)} for a, b in fields]

        # fields가 비어있는데 플레이스홀더가 있으면 최소 입력칸 자동 생성
        if not fields:
            placeholders = extract_placeholders(selected)
            fields = [{"label": ph, "key": ph, "type": infer_field_type(ph, ph)} for ph in placeholders]

        for row, field in enumerate(fields):
            label = field.get("label") or field.get("key", "")
            ph = field.get("key", "")
            ftype = field.get("type", "text")

            ttk.Label(self.inputs_frame, text=label, font=FONTS["label"]).grid(
                row=row, column=0, sticky="nw", pady=2
            )

            if ftype == "textarea":
                widget = scrolledtext.ScrolledText(
                    self.inputs_frame,
                    height=int(field.get("height", 4)),
                    font=FONTS["entry"],
                    foreground=TEXT_COLOR,
                    background=BG_LIGHT,
                    insertbackground=ACCENT_COLOR,
                    wrap="word",
                )
            elif ftype == "select":
                options = field.get("options")
                if not options:
                    if isinstance(selected.get("pros"), dict) and selected.get("pros"):
                        options = list(selected["pros"].keys())
                    elif ph == "서비스":
                        options = SERVICE_OPTIONS
                    else:
                        options = []
                widget = ttk.Combobox(
                    self.inputs_frame,
                    state="readonly",
                    values=options,
                    font=FONTS["entry"],
                    width=30,
                )
                if options:
                    widget.set(options[0])
            else:
                widget = PlaceholderEntry(
                    self.inputs_frame,
                    placeholder=ph,
                    font=FONTS["entry"],
                    width=30,
                )

            stick = "nsew" if isinstance(widget, scrolledtext.ScrolledText) else "ew"
            widget.grid(row=row, column=1, sticky=stick, pady=2, padx=(8, 0))
            self.inputs_frame.columnconfigure(1, weight=1)
            self.inputs_map[ph] = widget

        # Image templates no longer display copy buttons here
    # NEW: (원고생성) X / (도입부) X를 한 번에 만들어주는 도우미
    def _maybe_generate_dual_prompts(self, category: str, template_name: str) -> bool:
        """'(원고생성) 베이스' 또는 '(도입부) 베이스' 선택 시
        동일 베이스의 두 템플릿을 한 번에 생성/복사 버튼 노출.
        항상 '원고생성 프롬프트', '도입부 프롬프트' 순서로 보여준다.
        """
        if not (template_name.startswith("(원고생성) ") or template_name.startswith("(도입부) ")):
            return False

        # 베이스 추출 (') ' 기준 분리)
        base = template_name.split(") ", 1)[1]
        pair_names = [f"(원고생성) {base}", f"(도입부) {base}"]

        # 두 템플릿의 본문(body) 가져오기
        bodies: list[str] = []
        for name in pair_names:
            b = template_body(self.templates, category, name)
            # body가 비어있으면 듀얼 생성 포기(원래 로직으로 진행)
            if not b:
                return False
            bodies.append(b)

        # 입력값으로 치환
        prompts = [self._replace_placeholders(b) for b in bodies]

        # 우측 미리보기/복사버튼 세팅 (복사 라벨 2개)
        self.current_prompts = prompts
        self.current_copy_labels = ["원고생성 프롬프트", "도입부 프롬프트"]
        self.prompts_per_page = len(prompts)  # 2개를 한 화면에
        self.page_index = 0

        self.copy_frame.pack_forget()
        self._setup_copy_buttons()
        self._show_current_prompt()

        # 페이저 숨김
        self.prev_btn.grid_remove()
        self.next_btn.grid_remove()
        self.prompt_num.grid_remove()

        # 우측 하단 초록색 복사 버튼 영역 표시
        self.copy_frame.pack(side="bottom", anchor="e", pady=(10, 0))
        self.status.config(text="✔ 복사 버튼을 눌러주세요")
        return True

    def _generate(self) -> None:
        cat = self.category_var.get()
        tmpl = self.template_var.get()
        self.current_template = tmpl
        # NEW: (원고생성)/(도입부) 페어 템플릿이면 여기서 두 프롬프트를 한 번에 처리
        if self._maybe_generate_dual_prompts(cat, tmpl):
            return
        body = template_body(self.templates, cat, tmpl)
        selected = next((t for t in self.templates if t["category"] == cat and t["template_name"] == tmpl), None)
        if not body and not (selected and ("prompts" in selected or "pros" in selected)):
            messagebox.showwarning("Warning", "템플릿을 선택하세요.")
            return
        self.copy_frame.pack_forget()
        self.current_copy_labels = []
        if selected and "prompts" in selected:
            self.current_prompts = [self._replace_placeholders(p) for p in selected["prompts"]]
            self.current_copy_labels = selected.get("copy_labels", [])
            if self.current_copy_labels:
                self.prompts_per_page = len(self.current_prompts)
            elif tmpl == "이미지(학점)":
                self.prompts_per_page = 2
            elif tmpl == "고집 원고생성":
                self.prompts_per_page = len(self.current_prompts)
            else:
                self.prompts_per_page = 1
            self.page_index = 0
            self._setup_copy_buttons()
            self._show_current_prompt()
            if self.prompts_per_page < len(self.current_prompts):
                self.prev_btn.grid()
                self.next_btn.grid()
                self.prompt_num.grid()
            else:
                self.prev_btn.grid_remove()
                self.next_btn.grid_remove()
                self.prompt_num.grid_remove()
            self.copy_frame.pack(side="bottom", anchor="e", pady=(10, 0))
            self.status.config(text="✔ 복사 버튼을 눌러주세요")
            return
        if selected and "pros" in selected:
            service_widget = self.inputs_map.get("서비스")
            service = service_widget.get().strip() if service_widget else ""
            pros = selected["pros"].get(service, [])
            if not pros:
                body = ""
            else:
                picks = random.sample(pros, k=2 if len(pros) >= 2 else len(pros))
                body = "\n".join(picks)
        for ph, widget in self.inputs_map.items():
            if isinstance(widget, scrolledtext.ScrolledText):
                value = widget.get("1.0", "end").strip()
            else:
                value = widget.get().strip()
            body = body.replace(f"{{{ph}}}", value)
        self.current_prompts = []
        self.current_copy_labels = []
        self.prompts_per_page = 1
        self.page_index = 0
        self.prev_btn.grid_remove()
        self.next_btn.grid_remove()
        self.prompt_num.grid_remove()
        self.copy_frame.pack_forget()
        self.preview.delete("1.0", "end")
        self.preview.insert("1.0", body)
        self.status.config(text="✔ 생성 완료 (Ctrl+C로 복사)")

    def _replace_placeholders(self, text: str) -> str:
        """Replace placeholders in the given text using current inputs."""
        for ph, widget in self.inputs_map.items():
            if isinstance(widget, scrolledtext.ScrolledText):
                value = widget.get("1.0", "end").strip()
            else:
                value = widget.get().strip()
            text = text.replace(f"{{{ph}}}", value)
        return text

    def _show_current_prompt(self) -> None:
        if not self.current_prompts:
            return
        start = self.page_index * self.prompts_per_page
        end = start + self.prompts_per_page
        texts = self.current_prompts[start:end]
        self.preview.delete("1.0", "end")
        if self.current_copy_labels and len(texts) == len(self.current_copy_labels):
            display = "\n\n".join(
                f"{label}\n{text}" for label, text in zip(self.current_copy_labels, texts, strict=False)
            )
        elif len(texts) > 1 and self.current_template in ("이미지(학점)", "고집 원고생성"):
            display = f"{texts[0]}\n{'-'*40}\n{texts[1]}"
        else:
            display = "\n\n".join(texts)
        self.preview.insert("1.0", display)
        self.prompt_num.config(
            text=f"{start + 1}-{min(end, len(self.current_prompts))}/{len(self.current_prompts)}"
        )
        if self.current_template == "이미지(학점)":
            for i, btn in enumerate(self.copy_buttons):
                idx = start + i
                if idx < len(self.current_prompts):
                    btn.config(text=f"{idx+1}번 복사", command=lambda c=idx: self._copy_specific(c))
                    btn.pack(side="left", padx=2)
                else:
                    btn.pack_forget()

    def _setup_copy_buttons(self) -> None:
        for btn in self.copy_buttons:
            btn.destroy()
        self.copy_buttons.clear()
        if self.current_copy_labels:
            for idx, label in enumerate(self.current_copy_labels):
                if idx >= len(self.current_prompts):
                    break
                btn = ttk.Button(
                    self.copy_frame,
                    text=label,
                    style="Image.TButton",
                    command=lambda c=idx: self._copy_specific(c),
                )
                btn.pack(side="left", padx=2)
                self.copy_buttons.append(btn)
        elif self.current_template == "이미지(학점)":
            for i in range(self.prompts_per_page):
                btn = ttk.Button(
                    self.copy_frame,
                    text=f"{i+1}번 복사",
                    style="Image.TButton",
                )
                btn.pack(side="left", padx=2)
                self.copy_buttons.append(btn)
        elif self.current_template == "고집 원고생성":
            labels = ["고집 프롬프트 上 복사", "고집 프롬프트 下 복사"]
            for i, lbl in enumerate(labels):
                btn = ttk.Button(
                    self.copy_frame,
                    text=lbl,
                    style="Image.TButton",
                    command=lambda c=i: self._copy_specific(c),
                )
                btn.pack(side="left", padx=2)
                self.copy_buttons.append(btn)
        else:
            btn = ttk.Button(
                self.copy_frame,
                text="프롬프트 복사",
                style="Image.TButton",
                command=lambda: self._copy_specific(self.page_index),
            )
            btn.pack()
            self.copy_buttons.append(btn)

    def _copy_specific(self, index: int) -> None:
        if 0 <= index < len(self.current_prompts):
            # 복사 시 현재 엑셀 행 입력값 저장 + 완료 표시
            self._save_current_batch_edits()
            pyperclip.copy(self.current_prompts[index])
            self._mark_batch_done()
            if self.current_copy_labels and index < len(self.current_copy_labels):
                self.status.config(text=f"✔ {self.current_copy_labels[index]} 복사됨")
            elif self.current_template == "고집 원고생성":
                label = "上" if index == 0 else "下"
                self.status.config(text=f"✔ 고집 프롬프트 {label} 복사됨")
            else:
                self.status.config(text=f"✔ {index+1}번 프롬프트 복사됨")

    def _prev_prompt(self) -> None:
        if self.current_prompts:
            num_pages = (len(self.current_prompts) - 1) // self.prompts_per_page + 1
            self.page_index = (self.page_index - 1) % num_pages
            self._show_current_prompt()

    def _next_prompt(self) -> None:
        if self.current_prompts:
            num_pages = (len(self.current_prompts) - 1) // self.prompts_per_page + 1
            self.page_index = (self.page_index + 1) % num_pages
            self._show_current_prompt()

    def _copy(self) -> None:
        # 복사 시 현재 엑셀 행 입력값 저장 + 완료 표시
        self._save_current_batch_edits()
        if self.current_prompts:
            idx = self.page_index * self.prompts_per_page
            text = "\n\n".join(self.current_prompts[idx:idx + self.prompts_per_page])
        else:
            text = self.preview.get("1.0", "end").strip()
        if text:
            pyperclip.copy(text)
            self._mark_batch_done()
            self.status.config(text="✔ 클립보드에 복사됨")
        else:
            self.status.config(text="⚠ 복사할 내용이 없습니다")

    # ------------------------------ Excel Batch Input ------------------------------ #

    # ------------------------------ Excel Batch Input ------------------------------ #

    def _open_excel_input(self) -> None:
        """카테고리별 엑셀(TAB) 입력 창.

        - 카테고리별로 "엑셀 입력 열(헤더)" / "제목 조합 규칙"을 따로 저장/불러옵니다.
        - 헤더/제목 규칙은 버튼(칩) 형태로 표시되며, 드래그로 순서를 바꿀 수 있습니다.
          * 헤더 칩: 더블클릭=이름 변경, 우클릭=삭제
          * 제목 칩: 드래그=순서 변경, 우클릭=삭제
        """
        win = tk.Toplevel(self.master)
        win.title("엑셀 입력 (TAB 구분)")
        win.geometry("980x650")

        # ----------------- Category select ----------------- #
        header = ttk.Frame(win)
        header.pack(fill="x", padx=10, pady=(10, 6))

        ttk.Label(header, text="카테고리", font=FONTS["label"]).pack(side="left")
        cat_var = tk.StringVar()
        cat_cb = ttk.Combobox(
            header,
            state="readonly",
            textvariable=cat_var,
            values=list(self.grouped.keys()),
            width=18,
            font=FONTS["entry"],
        )
        cat_cb.pack(side="left", padx=(8, 0))

        ttk.Label(
            win,
            text=(
                "① 카테고리 선택 → ② 헤더/제목 규칙(칩)을 필요에 맞게 편집 → ③ 아래에 TAB 데이터를 붙여넣고 [적용]\n"
                "- 헤더는 첫 칸이 '템플릿'이고, 나머지 칸이 입력값(키)입니다.\n"
                "- 제목은 선택한 키들을 순서대로 합쳐 자동 생성합니다(제목이 비어있을 때만)."
            ),
            justify="left",
            wraplength=940,
        ).pack(anchor="w", padx=10, pady=(0, 8))

        # ----------------- state ----------------- #
        state = {
            "category": "",
            "schema_keys": [],
            "title_keys": [],
            "drag": {"which": None, "key": None},
        }
        ui = {
            "schema_widgets": [],
            "title_widgets": [],
        }

        CHIP_BG_SCHEMA = "#e9f7f1"
        CHIP_BG_TITLE = "#eef2f6"

        # ----------------- helpers ----------------- #
        def _uniq_keep_order(items):
            seen = set()
            out = []
            for x in items:
                x = (str(x) or "").strip()
                if not x or x in seen:
                    continue
                seen.add(x)
                out.append(x)
            return out

        def refresh_title_add_options():
            common = ["아파트명", "메인키워드", "서브키워드1", "서브키워드2", "서브키워드", "업체명", "제목"]
            opts = _uniq_keep_order(common + state.get("schema_keys", []) + state.get("title_keys", []))
            title_add_cb["values"] = opts
            if opts and (title_add_var.get() not in opts):
                title_add_var.set(opts[0])

        def clear_frame(frame):
            for w in list(frame.winfo_children()):
                try:
                    w.destroy()
                except Exception:
                    pass

        def rebuild_schema_chips():
            clear_frame(schema_chips)
            ui["schema_widgets"] = []
            for key in state.get("schema_keys", []):
                lbl = tk.Label(
                    schema_chips,
                    text=key,
                    bg=CHIP_BG_SCHEMA,
                    fg=TEXT_COLOR,
                    bd=1,
                    relief="ridge",
                    padx=10,
                    pady=6,
                    font=(FONTS["entry"][0], 11, "bold"),
                    cursor="hand2",
                )
                lbl.pack(side="left", padx=4, pady=4)

                # Drag reorder
                lbl.bind("<ButtonPress-1>", lambda e, k=key: _start_drag(e, "schema", k))
                lbl.bind("<B1-Motion>", lambda e: _on_drag(e))
                lbl.bind("<ButtonRelease-1>", lambda e: _end_drag())

                # Rename / Delete
                lbl.bind("<Double-Button-1>", lambda e, k=key: _rename_schema_key(k))
                lbl.bind("<Button-3>", lambda e, k=key: _remove_schema_key(k))

                ui["schema_widgets"].append(lbl)
            schema_chips.update_idletasks()
            schema_canvas.configure(scrollregion=schema_canvas.bbox("all"))
            refresh_title_add_options()

        def rebuild_title_chips():
            clear_frame(title_chips)
            ui["title_widgets"] = []
            for key in state.get("title_keys", []):
                lbl = tk.Label(
                    title_chips,
                    text=key,
                    bg=CHIP_BG_TITLE,
                    fg=TEXT_COLOR,
                    bd=1,
                    relief="ridge",
                    padx=10,
                    pady=6,
                    font=(FONTS["entry"][0], 11, "bold"),
                    cursor="hand2",
                )
                lbl.pack(side="left", padx=4, pady=4)

                lbl.bind("<ButtonPress-1>", lambda e, k=key: _start_drag(e, "title", k))
                lbl.bind("<B1-Motion>", lambda e: _on_drag(e))
                lbl.bind("<ButtonRelease-1>", lambda e: _end_drag())

                lbl.bind("<Button-3>", lambda e, k=key: _remove_title_key(k))

                ui["title_widgets"].append(lbl)
            title_chips.update_idletasks()
            title_canvas.configure(scrollregion=title_canvas.bbox("all"))
            refresh_title_add_options()

        def _start_drag(event, which: str, key: str):
            state["drag"]["which"] = which
            state["drag"]["key"] = key

        def _end_drag():
            state["drag"]["which"] = None
            state["drag"]["key"] = None

        def _reorder_list(which: str, event):
            drag_key = state["drag"].get("key")
            if not drag_key:
                return
            keys = state["schema_keys"] if which == "schema" else state["title_keys"]
            widgets = ui["schema_widgets"] if which == "schema" else ui["title_widgets"]
            frame = schema_chips if which == "schema" else title_chips
            if drag_key not in keys:
                return
            if not widgets:
                return

            try:
                cur = keys.index(drag_key)
            except ValueError:
                return

            # mouse x in frame coords
            x = event.x_root - frame.winfo_rootx()

            target = len(widgets)
            for i, w in enumerate(widgets):
                cx = w.winfo_x() + (w.winfo_width() / 2)
                if x < cx:
                    target = i
                    break

            # adjust when moving forward
            if target > cur:
                target -= 1

            if target == cur or target < 0:
                return

            item = keys.pop(cur)
            keys.insert(target, item)

            if which == "schema":
                rebuild_schema_chips()
            else:
                rebuild_title_chips()

        def _on_drag(event):
            which = state["drag"].get("which")
            if which in ("schema", "title"):
                _reorder_list(which, event)

        def _rename_schema_key(old_key: str):
            old_key = (old_key or "").strip()
            if not old_key:
                return
            new_key = simpledialog.askstring("열 이름 변경", "새 열 이름을 입력하세요.", initialvalue=old_key, parent=win)
            if new_key is None:
                return
            new_key = (new_key or "").strip()
            if not new_key:
                messagebox.showwarning("안내", "빈 이름은 사용할 수 없습니다.")
                return
            if new_key != old_key and new_key in state["schema_keys"]:
                messagebox.showerror("오류", "이미 같은 이름의 열이 있습니다.")
                return

            # update schema
            idx = state["schema_keys"].index(old_key)
            state["schema_keys"][idx] = new_key

            # title 규칙에 같은 키가 있으면 같이 변경
            state["title_keys"] = [new_key if k == old_key else k for k in state.get("title_keys", [])]

            rebuild_schema_chips()
            rebuild_title_chips()

        def _remove_schema_key(key: str):
            key = (key or "").strip()
            if not key:
                return
            if key in state["schema_keys"]:
                state["schema_keys"].remove(key)
            # title에서도 제거
            state["title_keys"] = [k for k in state.get("title_keys", []) if k != key]
            rebuild_schema_chips()
            rebuild_title_chips()

        def _remove_title_key(key: str):
            key = (key or "").strip()
            if not key:
                return
            state["title_keys"] = [k for k in state.get("title_keys", []) if k != key]
            rebuild_title_chips()

        def set_defaults(schema: bool = False, title: bool = False):
            cat = (cat_var.get() or "").strip()
            if not cat:
                return
            if schema:
                state["schema_keys"] = self._compute_excel_schema_from_templates(cat)
            if title:
                state["title_keys"] = self._default_title_keys_for_category(cat)
            rebuild_schema_chips()
            rebuild_title_chips()

        def add_schema_col():
            cat = (cat_var.get() or "").strip()
            if not cat:
                messagebox.showwarning("안내", "먼저 카테고리를 선택해주세요.")
                return
            new_key = simpledialog.askstring("열 추가", "추가할 열 이름(키)을 입력하세요.", parent=win)
            if new_key is None:
                return
            new_key = (new_key or "").strip()
            if not new_key:
                return
            if new_key in state["schema_keys"]:
                messagebox.showerror("오류", "이미 같은 이름의 열이 있습니다.")
                return
            state["schema_keys"].append(new_key)
            rebuild_schema_chips()

        def remove_schema_col():
            if state.get("schema_keys"):
                key = state["schema_keys"].pop()
                # title에서도 제거
                state["title_keys"] = [k for k in state.get("title_keys", []) if k != key]
                rebuild_schema_chips()
                rebuild_title_chips()

        def copy_schema_line():
            cat = (cat_var.get() or "").strip()
            if not cat:
                messagebox.showwarning("안내", "먼저 카테고리를 선택해주세요.")
                return
            line = self._format_excel_schema_line(state.get("schema_keys", []))
            pyperclip.copy(line)
            self.status.config(text="✔ 엑셀 헤더(첫 줄)가 복사되었습니다")

        def save_config():
            cat = (cat_var.get() or "").strip()
            if not cat:
                messagebox.showwarning("안내", "먼저 카테고리를 선택해주세요.")
                return
            # validate
            keys = _uniq_keep_order(state.get("schema_keys", []))
            if len(keys) != len(state.get("schema_keys", [])):
                state["schema_keys"] = keys
            if len(set(keys)) != len(keys):
                messagebox.showerror("오류", "헤더(열 이름)에 중복이 있습니다.")
                return
            title_keys = _uniq_keep_order(state.get("title_keys", []))
            state["title_keys"] = title_keys

            self._save_excel_schema_keys(cat, keys, title_keys=title_keys)

        def on_category_change():
            cat = (cat_var.get() or "").strip()
            state["category"] = cat
            if not cat:
                state["schema_keys"] = []
                state["title_keys"] = []
                rebuild_schema_chips()
                rebuild_title_chips()
                return

            # load
            state["schema_keys"] = list(self._get_excel_schema_for_category(cat) or [])
            state["title_keys"] = list(self._get_title_keys_for_category(cat) or [])
            rebuild_schema_chips()
            rebuild_title_chips()

        # ----------------- schema UI ----------------- #
        schema_bar = ttk.Frame(win)
        schema_bar.pack(fill="x", padx=10, pady=(0, 4))
        ttk.Label(schema_bar, text="엑셀 입력 열(헤더)", font=(FONTS["label"][0], 11, "bold")).pack(side="left")

        schema_btns = ttk.Frame(schema_bar)
        schema_btns.pack(side="right")
        ttk.Button(schema_btns, text="열+", style="Mini.TButton", command=add_schema_col).pack(side="right")
        ttk.Button(schema_btns, text="열-", style="Mini.TButton", command=remove_schema_col).pack(side="right", padx=(0, 6))
        ttk.Button(schema_btns, text="기본값", style="Mini.TButton", command=lambda: set_defaults(schema=True, title=False)).pack(side="right", padx=(0, 6))
        ttk.Button(schema_btns, text="양식 복사", style="Mini.Accent.TButton", command=copy_schema_line).pack(side="right", padx=(0, 6))
        ttk.Button(schema_btns, text="저장", style="Mini.Accent.TButton", command=save_config).pack(side="right", padx=(0, 6))

        schema_wrap = ttk.Frame(win)
        schema_wrap.pack(fill="x", padx=10, pady=(0, 8))

        schema_canvas = tk.Canvas(schema_wrap, height=60, highlightthickness=0, bg=BG_LIGHT)
        schema_hsb = ttk.Scrollbar(schema_wrap, orient="horizontal", command=schema_canvas.xview)
        schema_canvas.configure(xscrollcommand=schema_hsb.set)
        schema_canvas.pack(fill="x", expand=True)
        schema_hsb.pack(fill="x")

        schema_inner = ttk.Frame(schema_canvas)
        schema_canvas.create_window((0, 0), window=schema_inner, anchor="nw")

        schema_chips = tk.Frame(schema_inner, bg=BG_LIGHT)
        schema_chips.pack(anchor="w")

        schema_inner.bind("<Configure>", lambda _e: schema_canvas.configure(scrollregion=schema_canvas.bbox("all")))

        # ----------------- title rule UI ----------------- #
        title_bar = ttk.Frame(win)
        title_bar.pack(fill="x", padx=10, pady=(4, 4))
        ttk.Label(title_bar, text="제목 조합(자동)", font=(FONTS["label"][0], 11, "bold")).pack(side="left")

        title_btns = ttk.Frame(title_bar)
        title_btns.pack(side="right")

        title_add_var = tk.StringVar()
        title_add_cb = ttk.Combobox(
            title_btns,
            state="readonly",
            textvariable=title_add_var,
            values=[],
            width=18,
            font=(FONTS["entry"][0], 11, "bold"),
        )
        title_add_cb.pack(side="left", padx=(0, 6))

        def add_title_key():
            k = (title_add_var.get() or "").strip()
            if not k:
                return
            if k in state.get("title_keys", []):
                return
            state["title_keys"].append(k)
            rebuild_title_chips()

        ttk.Button(title_btns, text="추가", style="Mini.TButton", command=add_title_key).pack(side="left", padx=(0, 6))
        ttk.Button(title_btns, text="기본값", style="Mini.TButton", command=lambda: set_defaults(schema=False, title=True)).pack(side="left")

        title_wrap = ttk.Frame(win)
        title_wrap.pack(fill="x", padx=10, pady=(0, 8))

        title_canvas = tk.Canvas(title_wrap, height=60, highlightthickness=0, bg=BG_LIGHT)
        title_hsb = ttk.Scrollbar(title_wrap, orient="horizontal", command=title_canvas.xview)
        title_canvas.configure(xscrollcommand=title_hsb.set)
        title_canvas.pack(fill="x", expand=True)
        title_hsb.pack(fill="x")

        title_inner = ttk.Frame(title_canvas)
        title_canvas.create_window((0, 0), window=title_inner, anchor="nw")

        title_chips = tk.Frame(title_inner, bg=BG_LIGHT)
        title_chips.pack(anchor="w")

        title_inner.bind("<Configure>", lambda _e: title_canvas.configure(scrollregion=title_canvas.bbox("all")))

        # ----------------- paste area ----------------- #
        ttk.Label(
            win,
            text=(
                "아래에 엑셀에서 복사한 TAB 구분 데이터를 붙여넣으세요. (첫 칸은 템플릿 이름)\n"
                "※ 첫 줄에 헤더를 넣어도 자동으로 건너뜁니다."
            ),
            justify="left",
        ).pack(anchor="w", padx=10, pady=(0, 6))

        txt = tk.Text(win, height=14)
        txt.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        btns = ttk.Frame(win)
        btns.pack(fill="x", padx=10, pady=(0, 10))

        def apply():
            cat = (cat_var.get() or "").strip()
            if not cat:
                messagebox.showwarning("안내", "카테고리를 먼저 선택해주세요.")
                return
            keys = _uniq_keep_order(state.get("schema_keys", []))
            if not keys:
                messagebox.showwarning("안내", "헤더(열)가 비어있습니다.\n열을 추가하거나 [기본값]을 눌러주세요.")
                return
            if len(set(keys)) != len(keys):
                messagebox.showerror("오류", "헤더(열 이름)에 중복이 있습니다.")
                return

            title_keys = _uniq_keep_order(state.get("title_keys", []))

            raw = txt.get("1.0", "end").strip()
            rows = self._parse_excel_text(
                raw,
                selected_category=cat,
                schema_keys=keys,
                title_keys_override=title_keys,
            )
            if not rows:
                messagebox.showwarning(
                    "안내",
                    "가져올 데이터가 없습니다. (TAB 구분)\n[양식 복사]로 헤더를 만든 뒤 엑셀에서 작성해 붙여넣어 보세요.",
                )
                return
            self._set_batch_rows(rows)
            win.destroy()

        ttk.Button(btns, text="적용", command=apply).pack(side="right")
        ttk.Button(btns, text="취소", command=win.destroy).pack(side="right", padx=(0, 6))

        # bind category
        cat_cb.bind("<<ComboboxSelected>>", lambda _e: on_category_change())

        # init
        on_category_change()


    def _excel_schema_paths(self, category: str) -> tuple[str, str]:
        """Return (json_path, txt_path) for the category's excel schema."""
        d = get_excel_schema_dir()
        safe_cat = re.sub(r"[^0-9A-Za-z가-힣 _-]", "_", (category or "")).strip() or "category"
        json_path = os.path.join(d, f"엑셀양식_{safe_cat}.json")
        txt_path = os.path.join(d, f"엑셀양식_{safe_cat}.txt")
        return json_path, txt_path

    def _load_excel_schema_keys(self, category: str) -> list[str] | None:
        """Load saved schema keys for category.

        Priority:
        1) 엑셀양식_<카테고리>.json  (keys: [...])
        2) 엑셀양식_<카테고리>.txt   (첫 줄: 템플릿	키1	키2...)
        """
        json_path, txt_path = self._excel_schema_paths(category)

        # 1) JSON
        if os.path.exists(json_path):
            try:
                with open(json_path, encoding="utf-8") as f:
                    data = json.load(f)
                keys = data.get("keys") or data.get("columns") or []
                if isinstance(keys, list):
                    keys = [str(k).strip() for k in keys if str(k).strip()]
                    return keys or None
            except Exception:
                pass

        # 2) TXT
        if os.path.exists(txt_path):
            try:
                with open(txt_path, encoding="utf-8") as f:
                    line = (f.readline() or "").strip("\n")
                if not line:
                    return None
                cols = [c.strip() for c in line.split("	") if c.strip()]
                if not cols:
                    return None
                # 첫 칸이 템플릿이면 제거
                if cols and cols[0] in ("템플릿", "template", "template_name"):
                    cols = cols[1:]
                return cols or None
            except Exception:
                return None

        return None


    def _load_excel_title_keys(self, category: str) -> list[str] | None:
        """Load saved title composition keys for a category (from 엑셀양식_<카테고리>.json)."""
        json_path, _ = self._excel_schema_paths(category)
        if os.path.exists(json_path):
            try:
                with open(json_path, encoding="utf-8") as f:
                    data = json.load(f)
                title_keys = data.get("title_keys") or data.get("title") or []
                if isinstance(title_keys, list):
                    title_keys = [str(k).strip() for k in title_keys if str(k).strip()]
                    return title_keys or None
            except Exception:
                return None
        return None

    def _default_title_keys_for_category(self, category: str) -> list[str]:
        """Default title composition keys per category (used when not saved)."""
        category = (category or "").strip()
        if category == "법률":
            return ["아파트명", "메인키워드", "서브키워드2"]
        return ["아파트명", "메인키워드", "서브키워드1"]

    def _get_title_keys_for_category(self, category: str) -> list[str]:
        """Return saved title keys for category, or default if none."""
        category = (category or "").strip()
        if not category:
            return []
        saved = self._load_excel_title_keys(category)
        if saved:
            return saved
        return self._default_title_keys_for_category(category)


    def _save_excel_schema_keys(self, category: str, keys: list[str], title_keys: list[str] | None = None) -> None:
        """Save schema keys (+title composition keys) to json(+txt export) for the category."""
        category = (category or "").strip()
        if not category:
            messagebox.showwarning("안내", "카테고리를 먼저 선택해주세요.")
            return

        # clean keys
        keys = [str(k).strip() for k in (keys or []) if str(k).strip()]
        if len(set(keys)) != len(keys):
            messagebox.showerror("오류", "엑셀 양식 열 이름에 중복이 있습니다.\n중복을 제거한 뒤 저장해주세요.")
            return

        # clean title keys (keep order, remove dup)
        cleaned_title: list[str] = []
        if title_keys is not None:
            seen = set()
            for k in title_keys:
                k = (str(k) or "").strip()
                if not k or k in seen:
                    continue
                seen.add(k)
                cleaned_title.append(k)

        json_path, txt_path = self._excel_schema_paths(category)

        # preserve existing title_keys if not provided
        if title_keys is None and os.path.exists(json_path):
            try:
                with open(json_path, encoding="utf-8") as f:
                    data = json.load(f)
                prev = data.get("title_keys")
                if isinstance(prev, list):
                    prev = [str(k).strip() for k in prev if str(k).strip()]
                    cleaned_title = prev
            except Exception:
                cleaned_title = []

        try:
            payload = {
                "category": category,
                "keys": keys,
                "title_keys": cleaned_title,
                "updated_at": datetime.now().isoformat(timespec="seconds"),
            }
            with open(json_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)

            # TXT export (header only)
            with open(txt_path, "w", encoding="utf-8") as f:
                f.write(self._format_excel_schema_line(keys) + "\n")

            messagebox.showinfo("저장 완료", f"엑셀 양식을 저장했습니다:\n{json_path}\n{txt_path}")
        except Exception as exc:  # pylint: disable=broad-except
            messagebox.showerror("Error", f"엑셀 양식 저장 실패:\n{exc}")


    def _compute_excel_schema_from_templates(self, category: str) -> list[str]:
        """(템플릿 기준) 선택된 카테고리의 fields.key를 모아서 기본 스키마를 만든다."""
        category = (category or "").strip()
        if not category or category not in self.grouped:
            return []

        # key -> (freq, first_seen)
        freq = {}
        first_seen = {}
        seen_counter = 0

        for t in self.grouped.get(category, []):
            fields = t.get("fields") or []
            keys_in_this_template = set()
            for f in fields:
                k = str(f.get("key") or "").strip()
                if not k:
                    continue
                keys_in_this_template.add(k)
                if k not in first_seen:
                    first_seen[k] = seen_counter
                    seen_counter += 1
            for k in keys_in_this_template:
                freq[k] = freq.get(k, 0) + 1

        keys = list(freq.keys())
        keys.sort(key=lambda k: (-freq.get(k, 0), first_seen.get(k, 10**9), k))

        # 내부 예약 키는 제외
        reserved = {"category", "template", "template_name"}
        keys = [k for k in keys if k not in reserved]
        return keys

    def _get_excel_schema_for_category(self, category: str) -> list[str]:
        """카테고리별 저장된 엑셀 양식이 있으면 그것을, 없으면 템플릿 기준 기본 스키마를 반환."""
        category = (category or "").strip()
        if not category:
            return []
        saved = self._load_excel_schema_keys(category)
        if saved:
            return saved
        return self._compute_excel_schema_from_templates(category)

    def _format_excel_schema_line(self, keys: list[str]) -> str:
        """헤더(복사용) 문자열."""
        return "	".join(["템플릿"] + (keys or []))

    def _save_excel_schema_file(self, category: str, schema_line: str) -> None:
        """(호환용) 텍스트 헤더 라인을 받아 저장."""
        cols = [c.strip() for c in (schema_line or "").split("	") if c.strip()]
        if cols and cols[0] in ("템플릿", "template", "template_name"):
            cols = cols[1:]
        self._save_excel_schema_keys(category, cols)


    def _parse_excel_text(self, raw: str, selected_category: str | None = None, schema_keys: list[str] | None = None, title_keys_override: list[str] | None = None) -> list[dict]:
        """엑셀 TAB 텍스트를 파싱해서 batch_rows(list[dict])로 만든다.

        - selected_category가 주어지면, 해당 카테고리 기준으로 파싱
        - schema_keys는 해당 카테고리의 열(키) 리스트
        """
        rows: list[dict] = []
        raw = (raw or "").strip()
        if not raw:
            return rows

        if not selected_category:
            # (구버전 호환) 기존 5열 포맷
            return self._parse_excel_text_legacy(raw)

        cat = (selected_category or "").strip()
        keys = schema_keys or self._get_excel_schema_for_category(cat)
        if not cat or cat not in self.grouped:
            return rows

        valid_templates = {str(t.get("template_name", "")).strip() for t in self.grouped.get(cat, [])}

        invalid_lines = 0
        for line in raw.splitlines():
            line = (line or "").rstrip()
            if not line:
                continue

            cols = [c.strip() for c in line.split("	")]
            if not cols:
                continue

            # 헤더 자동 스킵
            if cols[0] in ("템플릿", "template", "template_name"):
                continue

            # 예전 형식(카테고리	템플릿	...)이 섞여 들어온 경우
            # - 선택한 카테고리와 일치하면, 첫 칸(카테고리) 제거하고 처리
            if cols[0] == cat and len(cols) >= 2:
                cols = cols[1:]
                if not cols:
                    continue
                if cols[0] in ("템플릿", "template", "template_name"):
                    continue

            tmpl = (cols[0] or "").strip()
            if not tmpl:
                continue
            if tmpl not in valid_templates:
                invalid_lines += 1
                continue

            values = cols[1:]
            rec = {"category": cat, "template_name": tmpl}

            for i, k in enumerate(keys):
                rec[k] = values[i] if i < len(values) else ""

            # 후처리(선택): 서브키워드 자동 분리, 제목 자동 생성, A/B 매칭용 값 보강
            self._excel_postprocess_record(rec, title_keys_override=title_keys_override)

            rows.append(rec)

        if invalid_lines:
            messagebox.showwarning("안내", f"선택한 카테고리[{cat}]에 없는 템플릿명이 포함된 줄 {invalid_lines}개는 건너뛰었습니다.")

        return rows


    def _excel_postprocess_record(self, rec: dict, title_keys_override: list[str] | None = None) -> None:
        """엑셀 입력 후, 기존 자동 규칙을 가능한 범위에서 유지."""
        # (제목 조합에 쓰기 위해) 서브키워드1 원본을 먼저 보관
        raw_sub1_for_title = str(rec.get("서브키워드1") or rec.get("서브키워드") or "").strip()

        # 서브키워드1/2 자동 생성(서브키워드2가 비었을 때)
        if (rec.get("서브키워드1") and not rec.get("서브키워드2") and " " in str(rec.get("서브키워드1"))):
            sub1, sub2 = split_subkeyword_for_excel(str(rec.get("서브키워드1")))
            if sub1:
                rec["서브키워드1"] = sub1
            if sub2:
                rec["서브키워드2"] = sub2


        # 제목 자동 생성: (제목이 비었을 때)
        # - 카테고리별로 title_keys(조합 키) 설정 가능
        # - 기본값: 법률=아파트명+메인키워드+서브키워드2, 그 외=아파트명+메인키워드+서브키워드1
        if not str(rec.get("제목") or "").strip():
            apt = str(rec.get("아파트명") or "").strip()
            main = str(rec.get("메인키워드") or rec.get("메인키워드1") or "").strip()
            cat = str(rec.get("category") or rec.get("카테고리") or "").strip()

            title_keys = title_keys_override if isinstance(title_keys_override, list) and title_keys_override else self._get_title_keys_for_category(cat)

            def _val(k: str) -> str:
                k = (k or "").strip()
                if not k:
                    return ""
                if k == "아파트명":
                    return apt
                if k == "메인키워드":
                    return main
                # 제목에서 서브키워드1은 "원본"을 우선 사용(분리 규칙 적용 전 값)
                if k == "서브키워드1":
                    return raw_sub1_for_title or str(rec.get("서브키워드1") or rec.get("서브키워드") or "").strip()
                if k == "서브키워드":
                    return str(rec.get("서브키워드") or rec.get("서브키워드1") or "").strip()
                return str(rec.get(k) or "").strip()

            parts = []
            for k in title_keys:
                v = _val(k)
                if v:
                    parts.append(v)

            title = " ".join(parts).strip()
            if title:
                rec["제목"] = title

        # 메인키워드 A/B 자동 매칭(값 자체를 별도 key로도 넣어두면 템플릿에서 활용 가능)
        main_kw_stripped = str(rec.get("메인키워드") or "").strip()
        mk_a = main_kw_stripped if main_kw_stripped == "분양 계약 해지 포기 취소" else ""
        mk_b = main_kw_stripped if main_kw_stripped == "분양권 포기 취소 해제" else ""
        if mk_a:
            rec.setdefault("메인키워드A", mk_a)
            rec.setdefault("메인키워드 A", mk_a)
        if mk_b:
            rec.setdefault("메인키워드B", mk_b)
            rec.setdefault("메인키워드 B", mk_b)

    def _parse_excel_text_legacy(self, raw: str) -> list[dict]:
        """구버전 5열(카테고리	템플릿	아파트명	메인키워드	서브키워드1) 파서."""
        rows: list[dict] = []
        if not raw:
            return rows

        for line in raw.splitlines():
            line = (line or '').rstrip()
            if not line:
                continue
            cols = [c.strip() for c in line.split('	')]
            if len(cols) < 5:
                continue
            # 헤더 행 자동 스킵
            if cols[0] in ("카테고리", "category") and cols[1] in ("템플릿", "template"):
                continue

            category = cols[0]
            template_name = cols[1]
            apt_name = cols[2]
            main_kw = cols[3]
            sub1_raw = cols[4]

            sub1, sub2 = split_subkeyword_for_excel(sub1_raw)

            # 제목 규칙
            # - 기본: 아파트명 + 메인키워드 + (원본)서브키워드1
            # - 법률: 아파트명 + 메인키워드 + (입력된)서브키워드2
            if (category or "").strip() == "법률":
                title_sub = sub2
            else:
                title_sub = sub1_raw
            title = " ".join([x for x in [apt_name, main_kw, title_sub] if x]).strip()

            rows.append({
                'category': category,
                'template_name': template_name,
                '아파트명': apt_name,
                '메인키워드': main_kw,
                '서브키워드1': sub1,
                '서브키워드2': sub2,
                '제목': title,
            })

        return rows

    def _set_batch_rows(self, rows: list[dict]) -> None:
        self.batch_rows = rows
        self.batch_block_start = 0
        self.batch_selected_index = None
        self.batch_done.clear()
        self._refresh_batch_pager()
        # 첫 번째 행 자동 적용
        if self.batch_rows:
            self._apply_batch_index(0)

    def _refresh_batch_pager(self) -> None:
        total = len(self.batch_rows)
        start = self.batch_block_start

        # < > 버튼
        self.batch_prev_btn.configure(state=("normal" if start >= 8 else "disabled"))
        self.batch_next_btn.configure(state=("normal" if start + 8 < total else "disabled"))

        # 숫자 버튼 8개 갱신
        for i, btn in enumerate(self.batch_page_buttons):
            idx = start + i
            if idx < total:
                style = "MiniDone.TButton" if idx in self.batch_done else "Mini.TButton"
                btn.configure(text=str(idx + 1), state="normal", style=style)
            else:
                btn.configure(text='-', state="disabled", style="Mini.TButton")

    def _batch_prev_block(self) -> None:
        if self.batch_block_start >= 8:
            self.batch_block_start -= 8
            self._refresh_batch_pager()

    def _batch_next_block(self) -> None:
        if self.batch_block_start + 8 < len(self.batch_rows):
            self.batch_block_start += 8
            self._refresh_batch_pager()

    def _batch_select_visible(self, visible_idx: int) -> None:
        real_idx = self.batch_block_start + int(visible_idx)
        if 0 <= real_idx < len(self.batch_rows):
            self._apply_batch_index(real_idx)

    def _apply_batch_index(self, index: int) -> None:
        if not (0 <= index < len(self.batch_rows)):
            return
        # 이전 행에서 입력을 수정했을 수 있으므로, 행 이동 전 현재 입력값을 저장
        if self.batch_selected_index is not None and self.batch_selected_index != index:
            self._save_current_batch_edits()

        rec = self.batch_rows[index]
        cat = rec.get('category', '').strip()
        tmpl = rec.get('template_name', '').strip()

        if not cat or not tmpl:
            return
        if cat not in self.grouped:
            messagebox.showwarning('안내', f'카테고리를 찾을 수 없습니다: {cat}')
            return

        # 카테고리/템플릿 선택
        self.category_var.set(cat)
        self.category_cb.set(cat)
        self._update_template_combo()

        values = list(self.template_cb['values'])
        if tmpl not in values:
            messagebox.showwarning('안내', f'템플릿을 찾을 수 없습니다: [{cat}] {tmpl}')
            return

        self.template_var.set(tmpl)
        self.template_cb.set(tmpl)
        self._rebuild_inputs()

        # 입력값 적용
        self._fill_inputs_from_record(rec)
        self.batch_selected_index = index
        self.status.config(text=f'✔ 엑셀 {index + 1}번 입력값 적용됨')

    def _fill_inputs_from_record(self, rec: dict) -> None:
        if not self.inputs_map:
            return
        # 먼저 모두 초기화
        for _, w in self.inputs_map.items():
            self._set_widget_value(w, '')

        for k, v in rec.items():
            if k in ('category', 'template_name'):
                continue
            w = self.inputs_map.get(k)
            if w is not None:
                self._set_widget_value(w, v)

        # (추가) 엑셀 메인키워드 값에 따라 A/B 선택용 Combobox가 있으면 자동 선택
        self._auto_select_main_keyword_ab(rec.get('메인키워드', ''))


    def _auto_select_main_keyword_ab(self, main_kw: str) -> None:
        """엑셀 메인키워드가 특정 문구일 때,
        입력폼 중 A/B 선택용 Combobox가 있으면 자동으로 a메인키워드/B메인키워드로 선택한다.

        - '분양 계약 해지 포기 취소' -> A
        - '분양권 포기 취소 해제' -> B
        """
        if not self.inputs_map:
            return

        kw = (main_kw or '').strip()
        target = None
        if kw == '분양 계약 해지 포기 취소':
            target = 'A'
        elif kw == '분양권 포기 취소 해제':
            target = 'B'
        else:
            return

        # 후보 라벨 중, 해당 Combobox values에 존재하는 걸 우선 선택
        a_cands = AB_SELECT_A_LABELS
        b_cands = AB_SELECT_B_LABELS

        def pick(values: list[str], cands: list[str]) -> str | None:
            lower_map = {v.lower(): v for v in values}
            for c in cands:
                v = lower_map.get(c.lower())
                if v:
                    return v
            return None

        for _, w in self.inputs_map.items():
            if not isinstance(w, ttk.Combobox):
                continue
            try:
                values = [str(v).strip() for v in (w['values'] or []) if str(v).strip()]
            except Exception:
                values = []
            if not values:
                continue

            # 이 Combobox가 A/B 선택용인지(둘 다 포함하는지) 확인
            has_a = any(v.lower() in {c.lower() for c in a_cands} for v in values)
            has_b = any(v.lower() in {c.lower() for c in b_cands} for v in values)
            if not (has_a and has_b):
                continue

            if target == 'A':
                choice = pick(values, a_cands)
            else:
                choice = pick(values, b_cands)

            if choice:
                try:
                    w.set(choice)
                except Exception:
                    pass

    def _set_widget_value(self, widget: tk.Widget, value) -> None:
        value = '' if value is None else str(value)

        # Text/ScrolledText
        if isinstance(widget, scrolledtext.ScrolledText) or widget.__class__.__name__ == 'Text':
            try:
                widget.delete('1.0', 'end')
                widget.insert('1.0', value)
            except Exception:
                pass
            return

        # Combobox
        if isinstance(widget, ttk.Combobox):
            try:
                widget.set(value)
            except Exception:
                pass
            return

        # PlaceholderEntry
        if isinstance(widget, PlaceholderEntry):
            try:
                widget._hide_ph()
                widget.delete(0, 'end')
                if value:
                    widget.insert(0, value)
                    widget.configure(foreground=TEXT_COLOR)
                    widget.placeholder_shown = False
                else:
                    widget.placeholder_shown = False
                    widget._show_ph()
            except Exception:
                pass
            return

        # Entry
        try:
            widget.delete(0, 'end')
            if value:
                widget.insert(0, value)
        except Exception:
            pass

    def _get_widget_value(self, widget: tk.Widget) -> str:
        if isinstance(widget, scrolledtext.ScrolledText) or widget.__class__.__name__ == 'Text':
            return widget.get('1.0', 'end').strip()
        if isinstance(widget, ttk.Combobox):
            return widget.get().strip()
        try:
            return widget.get().strip()
        except Exception:
            return ''

    def _save_current_batch_edits(self) -> None:
        """현재 선택된 엑셀 행에 대한 입력값 변경사항을 메모리에 저장한다(앱 종료 전까지 유지)."""
        if self.batch_selected_index is None:
            return
        if not (0 <= self.batch_selected_index < len(self.batch_rows)):
            return
        if not self.inputs_map:
            return
        rec = self.batch_rows[self.batch_selected_index]
        for key, widget in self.inputs_map.items():
            rec[key] = self._get_widget_value(widget)

    def _mark_batch_done(self) -> None:
        if self.batch_selected_index is None:
            return
        if not (0 <= self.batch_selected_index < len(self.batch_rows)):
            return
        self.batch_done.add(self.batch_selected_index)
        self._refresh_batch_pager()





    def reload_templates(self) -> None:
        """Reload templates from disk and refresh UI."""
        self.templates = load_templates(self.templates_path)
        self.grouped = group_by_category(self.templates)

        self.category_cb["values"] = list(self.grouped.keys())
        current_cat = self.category_var.get()

        if current_cat not in self.grouped:
            self.category_var.set("")
            self.template_var.set("")
            self.template_cb["values"] = []
        else:
            self.template_cb["values"] = [t["template_name"] for t in self.grouped.get(current_cat, [])]
            if self.template_var.get() not in self.template_cb["values"]:
                self.template_var.set("")

        self._rebuild_inputs()
        self.status.config(text="✔ 템플릿이 갱신되었습니다.")

    def _open_template_editor(self) -> None:
        TemplateEditor(
            self.master,
            templates_path=self.templates_path,
            on_saved=self.reload_templates,
        )

# --------------------------------------------------------------------------- #
# 4. Input mapping per category/template
# --------------------------------------------------------------------------- #
INPUT_MAPPING: dict[str, dict[str, list[tuple[str, str]]]] = {
    "학점": {
        "자격증 전문지식": [
            ("메인키워드", "메인키워드"),
        ],
        "자격증 원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("자격증", "자격증"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "기타학점 전문지식": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "기타 학점 원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "학사&학위 전문지식": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "학사&학위 원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드1", "서브키워드1"),
            ("서브키워드2", "서브키워드2"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "(전문지식 추출)옛날": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("자격증", "자격증"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "전문지식(유학)": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "원고생성(유학)": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "전문지식 (막글)": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "막글(원고생성)": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
        ],
        "이미지(학점)": [
            ("나이", "나이"),
            ("성별", "성별"),
            ("배경", "배경"),
            ("복장", "복장"),
        ],
        "이미지(분양권)": [
            ("요청사항", "요청사항"),
        ],
        "FAQ": [],
        "줄바꿈": [
            ("블로그 원문", "블로그원문"),
        ],
        "소주제 늘리기": [
            ("블로그 원문", "블로그원문"),
        ],
    },
    "법률": {
        "(전문지식 추출)옛날": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "전문지식 추출": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("업체명", "업체명"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "이미지(명예훼손)": [
            ("요청사항", "요청사항"),
        ],
        "이미지(성범죄)": [
            ("요청사항", "요청사항"),
        ],
        "이미지(청소년범죄)": [
            ("요청사항", "요청사항"),
        ],
        "이미지(공통이미지)": [
            ("요청사항", "요청사항"),
        ],
        "이미지(분양권)": [
            ("요청사항", "요청사항"),
        ],
        "FAQ": [],
        "요약": [
            ("블로그 원문", "블로그원문"),
        ],
        "소주제 늘리기": [
            ("블로그 원문", "블로그원문"),
        ],
    },
    "집수리": {
        "샤시 원고생성": [
            ("제목", "제목"),
        ],
        "집수리 원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드1", "서브키워드1"),
            ("서브키워드2", "서브키워드2"),
            ("차별화 포인트", "차별화포인트"),
            ("혜택", "혜택"),
            ("비포&애프터", "비포&애프터"),
            ("작업과정", "작업과정"),
        ],
        "일반 원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드1", "서브키워드1"),
            ("서브키워드2", "서브키워드2"),
            ("업체명", "업체명"),
            ("차별화 포인트", "차별화포인트"),
            ("혜택", "혜택"),
            ("비포&애프터", "비포&애프터"),
            ("작업과정", "작업과정"),
        ],
        "전문지식 추출": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출)옛날": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출)샷시": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출) 주방후드": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출) 로봇청소기장": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출) 싱크대볼 교체": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출)냉장고장": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출) 식기세척기장": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(전문지식 추출) 붙박이장": [
            ("메인키워드", "메인키워드"),
            ("작업내용", "작업내용"),
            ("블로그 원문", "블로그원문"),
        ],
        "(원고생성) 샷시": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드1", "서브키워드1"),
            ("서브키워드2", "서브키워드2"),
            ("메인키워드 동의어", "메인키워드동의어"),
            ("업체명", "업체명"),
            ("니즈&걱정", "니즈걱정"),
            ("작업과정 4단계", "작업과정4단계"),
        ],
        "(원고생성) 집수리": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드1", "서브키워드1"),
            ("서브키워드2", "서브키워드2"),
            ("메인키워드 동의어", "메인키워드동의어"),
            ("업체명", "업체명"),
            ("니즈&걱정", "니즈걱정"),
            ("작업과정 4단계", "작업과정4단계"),
        ],
        "(원고생성) 옛날": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("업체명", "업체명"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("업체명", "업체명"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "FAQ": [],
        "요약": [
            ("블로그 원문", "블로그원문"),
        ],
        "소주제 늘리기": [
            ("블로그 원문", "블로그원문"),
        ],
        "고집 원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("업체명", "업체명"),
            ("차별화 포인트", "차별화포인트"),
            ("혜택", "혜택"),
            ("비포&애프터", "비포&애프터"),
            ("스펙&가격 정보", "스펙&가격 정보"),
        ],
        "고집 장점 추가": [
            ("서비스", "서비스"),
        ],
    },
    "인테리어": {
        "전문지식 추출": [
            ("메인키워드", "메인키워드"),
            ("인테리어 내용", "인테리어내용"),
            ("인테리어 구역", "인테리어구역"),
            ("인테리어 톤", "인테리어톤"),
            ("블로그 원문", "블로그원문"),
        ],
        "원고생성": [
            ("제목", "제목"),
            ("메인키워드", "메인키워드"),
            ("서브키워드", "서브키워드"),
            ("업체명", "업체명"),
            ("블로그 전문지식", "블로그전문지식"),
        ],
        "이미지생성": [
            ("인테리어 업종", "인테리어업종"),
        ],
        "FAQ": [],
        "소주제 늘리기": [
            ("블로그 원문", "블로그원문"),
        ],
    },
    "후기글": {
        "전문지식(후기글)": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
        "원고생성(후기글)": [
            ("메인키워드", "메인키워드"),
            ("블로그 원문", "블로그원문"),
        ],
    },
}


# --------------------------------------------------------------------------- #
# 5. Entry point
# --------------------------------------------------------------------------- #

# --------------------------------------------------------------------------- #
# 5. Template / Input-form Editor (in-app)
# --------------------------------------------------------------------------- #
PROMPT_DELIMITER = "\n\n---PROMPT---\n\n"


class FieldEditorDialog(tk.Toplevel):
    '''Simple dialog to add/edit a single input field.'''

    def __init__(self, parent: tk.Misc, title: str, field: dict | None = None):
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.result: dict | None = None

        field = field or {}
        self.key_var = tk.StringVar(value=field.get("key", ""))
        self.label_var = tk.StringVar(value=field.get("label", ""))
        self.type_var = tk.StringVar(value=field.get("type", "text"))
        options = field.get("options", [])
        self.options_var = tk.StringVar(value=", ".join(options) if isinstance(options, list) else "")

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="key (플레이스홀더)", font=FONTS["label"]).grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(frm, textvariable=self.key_var, width=35, font=FONTS["entry"]).grid(
            row=0, column=1, sticky="ew", pady=3
        )

        ttk.Label(frm, text="label (화면표시)", font=FONTS["label"]).grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(frm, textvariable=self.label_var, width=35, font=FONTS["entry"]).grid(
            row=1, column=1, sticky="ew", pady=3
        )

        ttk.Label(frm, text="type", font=FONTS["label"]).grid(row=2, column=0, sticky="w", pady=3)
        ttk.Combobox(
            frm,
            state="readonly",
            values=["text", "textarea", "select"],
            textvariable=self.type_var,
            font=FONTS["entry"],
            width=33,
        ).grid(row=2, column=1, sticky="ew", pady=3)

        ttk.Label(frm, text="options (select만)", font=FONTS["label"]).grid(row=3, column=0, sticky="w", pady=3)
        ttk.Entry(frm, textvariable=self.options_var, width=35, font=FONTS["entry"]).grid(
            row=3, column=1, sticky="ew", pady=3
        )

        frm.columnconfigure(1, weight=1)

        btns = ttk.Frame(frm)
        btns.grid(row=4, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(btns, text="취소", command=self._cancel).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="확인", style="Accent.TButton", command=self._ok).pack(side="right")

        self.grab_set()
        self.transient(parent)
        self.bind("<Escape>", lambda *_: self._cancel())
        self.bind("<Return>", lambda *_: self._ok())

    def _ok(self) -> None:
        key = self.key_var.get().strip()
        label = self.label_var.get().strip() or key
        ftype = self.type_var.get().strip() or "text"

        if not key:
            messagebox.showwarning("확인", "key(플레이스홀더)는 비울 수 없습니다.")
            return

        field = {"key": key, "label": label, "type": ftype}

        if ftype == "select":
            raw = self.options_var.get().strip()
            opts = [x.strip() for x in raw.split(",") if x.strip()]
            field["options"] = opts

        self.result = field
        self.destroy()

    def _cancel(self) -> None:
        self.result = None
        self.destroy()


class TemplateEditor(tk.Toplevel):
    '''Edit templates + fields inside the app.'''

    def __init__(self, parent: tk.Misc, templates_path: str, on_saved=None):
        super().__init__(parent)
        self.title("템플릿/입력폼 편집")
        self.geometry("1060x680")
        self.minsize(900, 620)

        self.templates_path = templates_path
        self.on_saved = on_saved

        self.templates: list[dict] = load_templates(self.templates_path)
        self.current_index: int | None = None
        self.current_fields: list[dict] = []

        self._build_ui()
        self._refresh_list()
        if self.templates:
            self.listbox.selection_set(0)
            self._on_select()

    # ------------------------------ UI ------------------------------ #
    def _build_ui(self) -> None:
        pane = ttk.PanedWindow(self, orient="horizontal")
        pane.pack(fill="both", expand=True)

        left = ttk.Frame(pane, padding=10)
        right = ttk.Frame(pane, padding=10)
        pane.add(left, weight=3)
        pane.add(right, weight=7)

        # Left: template list
        ttk.Label(left, text="템플릿 목록", font=FONTS["header"]).pack(anchor="w", pady=(0, 8))

        self.listbox = tk.Listbox(left, height=20, activestyle="none")
        sb = ttk.Scrollbar(left, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.listbox.bind("<<ListboxSelect>>", lambda *_: self._on_select())

        btns = ttk.Frame(left)
        btns.pack(fill="x", pady=(10, 0))
        ttk.Button(btns, text="새 템플릿", command=self._add_template).pack(side="left", expand=True, fill="x", padx=(0, 5))
        ttk.Button(btns, text="삭제", command=self._delete_template).pack(side="left", expand=True, fill="x")

        # Right: editor
        top = ttk.Frame(right)
        top.pack(fill="x")

        ttk.Label(top, text="카테고리", font=FONTS["label"]).grid(row=0, column=0, sticky="w", pady=2)
        ttk.Label(top, text="템플릿명", font=FONTS["label"]).grid(row=0, column=1, sticky="w", pady=2, padx=(10, 0))

        self.category_var = tk.StringVar()
        self.name_var = tk.StringVar()

        ttk.Entry(top, textvariable=self.category_var, font=FONTS["entry"]).grid(row=1, column=0, sticky="ew", pady=2)
        ttk.Entry(top, textvariable=self.name_var, font=FONTS["entry"]).grid(
            row=1, column=1, sticky="ew", pady=2, padx=(10, 0)
        )
        top.columnconfigure(0, weight=1)
        top.columnconfigure(1, weight=1)

        # Top-right actions: apply/close
        # (Using default button style so the text is always visible across themes.)
        actions = ttk.Frame(top)
        actions.grid(row=0, column=2, rowspan=2, sticky="e", padx=(10, 0))
        ttk.Button(actions, text="닫기", command=self.destroy).pack(side="right")
        ttk.Button(actions, text="편집 완료", command=self._apply).pack(side="right", padx=(0, 6))
        top.columnconfigure(2, weight=0)

        nb = ttk.Notebook(right)
        nb.pack(fill="both", expand=True, pady=(10, 0))

        # Tab 1: body/prompts
        tab1 = ttk.Frame(nb, padding=8)
        nb.add(tab1, text="본문/프롬프트")

        ttk.Label(tab1, text="body (단일 프롬프트)", font=FONTS["label"]).pack(anchor="w")
        self.body_txt = scrolledtext.ScrolledText(tab1, height=12, wrap="word", font=FONTS["entry"])
        self.body_txt.pack(fill="both", expand=True, pady=(4, 10))

        ttk.Label(tab1, text="prompts (여러 개일 때)  — 구분자:  ---PROMPT---", font=FONTS["label"]).pack(anchor="w")
        self.prompts_txt = scrolledtext.ScrolledText(tab1, height=10, wrap="word", font=FONTS["entry"])
        self.prompts_txt.pack(fill="both", expand=True, pady=(4, 0))

        # Tab 2: fields editor
        tab2 = ttk.Frame(nb, padding=8)
        nb.add(tab2, text="입력폼(fields)")

        self.fields_tree = ttk.Treeview(tab2, columns=("key", "label", "type"), show="headings", height=12)
        self.fields_tree.heading("key", text="key")
        self.fields_tree.heading("label", text="label")
        self.fields_tree.heading("type", text="type")
        self.fields_tree.column("key", width=160)
        self.fields_tree.column("label", width=240)
        self.fields_tree.column("type", width=90, anchor="center")
        self.fields_tree.pack(fill="both", expand=True, side="left")

        fsb = ttk.Scrollbar(tab2, orient="vertical", command=self.fields_tree.yview)
        self.fields_tree.configure(yscrollcommand=fsb.set)
        fsb.pack(side="left", fill="y")

        fbtns = ttk.Frame(tab2)
        fbtns.pack(side="left", fill="y", padx=(10, 0))
        ttk.Button(fbtns, text="추가", command=self._field_add).pack(fill="x", pady=(0, 6))
        ttk.Button(fbtns, text="수정", command=self._field_edit).pack(fill="x", pady=(0, 6))
        ttk.Button(fbtns, text="삭제", command=self._field_delete).pack(fill="x", pady=(0, 6))
        ttk.Separator(fbtns, orient="horizontal").pack(fill="x", pady=8)
        ttk.Button(fbtns, text="▲ 위로", command=lambda: self._field_move(-1)).pack(fill="x", pady=(0, 6))
        ttk.Button(fbtns, text="▼ 아래로", command=lambda: self._field_move(1)).pack(fill="x")

        # Bottom bar removed (actions are placed at top-right)

    # ------------------------------ List ------------------------------ #
    def _refresh_list(self) -> None:
        self.listbox.delete(0, "end")
        for t in self.templates:
            cat = t.get("category", "")
            name = t.get("template_name", "")
            self.listbox.insert("end", f"[{cat}] {name}")

    def _on_select(self) -> None:
        sel = self.listbox.curselection()
        if not sel:
            return
        idx = int(sel[0])

        # commit previous
        self._commit_current()

        self.current_index = idx
        t = self.templates[idx]
        self.category_var.set(t.get("category", ""))
        self.name_var.set(t.get("template_name", ""))

        self.body_txt.delete("1.0", "end")
        self.body_txt.insert("1.0", t.get("body", "") or "")

        prompts = t.get("prompts", [])
        self.prompts_txt.delete("1.0", "end")
        if isinstance(prompts, list) and prompts:
            self.prompts_txt.insert("1.0", PROMPT_DELIMITER.join(prompts))

        self.current_fields = deepcopy(t.get("fields", []) or [])
        self._render_fields_tree()

    def _commit_current(self) -> None:
        if self.current_index is None:
            return
        t = self.templates[self.current_index]

        t["category"] = self.category_var.get().strip()
        t["template_name"] = self.name_var.get().strip()

        t["body"] = self.body_txt.get("1.0", "end").rstrip()

        raw_prompts = self.prompts_txt.get("1.0", "end").strip()
        if raw_prompts:
            prompts = [p.strip() for p in raw_prompts.split(PROMPT_DELIMITER)]
            prompts = [p for p in prompts if p]
            if prompts:
                t["prompts"] = prompts
            else:
                t.pop("prompts", None)
        else:
            t.pop("prompts", None)

        t["fields"] = deepcopy(self.current_fields)

    def _add_template(self) -> None:
        self._commit_current()
        self.templates.append({"category": "새카테고리", "template_name": "새 템플릿", "body": "", "fields": []})
        self._refresh_list()
        self.listbox.selection_clear(0, "end")
        self.listbox.selection_set(len(self.templates) - 1)
        self.listbox.see(len(self.templates) - 1)
        self._on_select()

    def _delete_template(self) -> None:
        sel = self.listbox.curselection()
        if not sel:
            return
        idx = int(sel[0])
        name = self.templates[idx].get("template_name", "")
        if not messagebox.askyesno("삭제", f"'{name}' 템플릿을 삭제할까요?"):
            return
        self.templates.pop(idx)
        self.current_index = None
        self.current_fields = []
        self._refresh_list()
        self.body_txt.delete("1.0", "end")
        self.prompts_txt.delete("1.0", "end")
        self.fields_tree.delete(*self.fields_tree.get_children())
        if self.templates:
            new_idx = min(idx, len(self.templates) - 1)
            self.listbox.selection_set(new_idx)
            self._on_select()

    # ------------------------------ Fields ------------------------------ #
    def _render_fields_tree(self) -> None:
        self.fields_tree.delete(*self.fields_tree.get_children())
        for i, f in enumerate(self.current_fields):
            self.fields_tree.insert(
                "", "end", iid=str(i),
                values=(f.get("key", ""), f.get("label", ""), f.get("type", ""))
            )

    def _selected_field_index(self) -> int | None:
        sel = self.fields_tree.selection()
        if not sel:
            return None
        try:
            return int(sel[0])
        except Exception:  # pylint: disable=broad-except
            return None

    def _field_add(self) -> None:
        dlg = FieldEditorDialog(self, "입력항목 추가")
        self.wait_window(dlg)
        if dlg.result:
            self.current_fields.append(dlg.result)
            self._render_fields_tree()

    def _field_edit(self) -> None:
        idx = self._selected_field_index()
        if idx is None or idx >= len(self.current_fields):
            return
        dlg = FieldEditorDialog(self, "입력항목 수정", field=deepcopy(self.current_fields[idx]))
        self.wait_window(dlg)
        if dlg.result:
            self.current_fields[idx] = dlg.result
            self._render_fields_tree()

    def _field_delete(self) -> None:
        idx = self._selected_field_index()
        if idx is None or idx >= len(self.current_fields):
            return
        self.current_fields.pop(idx)
        self._render_fields_tree()

    def _field_move(self, delta: int) -> None:
        idx = self._selected_field_index()
        if idx is None:
            return
        new_idx = idx + delta
        if new_idx < 0 or new_idx >= len(self.current_fields):
            return
        self.current_fields[idx], self.current_fields[new_idx] = self.current_fields[new_idx], self.current_fields[idx]
        self._render_fields_tree()
        self.fields_tree.selection_set(str(new_idx))

    # ------------------------------ Save ------------------------------ #

    def _apply(self) -> None:
        self._commit_current()

        if not messagebox.askyesno("적용", "이 내용들로 적용시키겠습니까?"):
            return

        user_note = simpledialog.askstring(
            "수정내용",
            "수정내용을 짧게 적어주세요. (선택)",
            parent=self,
        )
        if user_note is None:
            user_note = ""
        user_note = user_note.strip()

        # Load old templates (for change summary)
        old_templates = load_templates(self.templates_path)

        # Backup current on-disk files (pre-apply)
        backup_dir = create_backup_dir("manual_save")
        backup_files(backup_dir, [self.templates_path])

        legacy_path = get_legacy_input_mapping_path()
        if not os.path.exists(legacy_path):
            export_legacy_input_mapping(legacy_path)
        backup_files(backup_dir, [legacy_path])

        if save_templates(self.templates_path, self.templates):
            # Save snapshot + short note (for easy history tracking)
            snap_path = ""
            note_path = ""
            try:
                snap_path, note_path = write_template_save_record(
                    old_templates,
                    self.templates,
                    user_note=user_note or None,
                    reason="manual_save",
                )
            except Exception:  # pylint: disable=broad-except
                pass

            msg_lines = ["적용되었습니다."]
            msg_lines.append(f"백업 폴더: {backup_dir}")
            msg_lines.append(f"저장 폴더: {get_saved_dir()}")
            if snap_path:
                msg_lines.append(f"저장 파일: {snap_path}")
            if note_path:
                msg_lines.append(f"수정내용 메모: {note_path}")

            messagebox.showinfo("완료", "\n".join(msg_lines))

            if callable(self.on_saved):
                self.on_saved()
            self._refresh_list()




def main() -> None:
    root = tk.Tk()
    root.withdraw()
    if not ensure_authenticated(root):
        root.destroy()
        return
    root.deiconify()
    PromptApp(root).pack(fill="both", expand=True)
    root.mainloop()


if __name__ == "__main__":
    main()