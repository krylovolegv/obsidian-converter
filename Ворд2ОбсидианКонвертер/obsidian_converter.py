#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Obsidian Converter v5
Google Drive — публичные папки, без credentials
Notion — по токену
Локальные файлы — doc/docx/txt/md → markdown
"""

import os, sys, shutil, subprocess, threading, json, re, io, zipfile, tempfile
from pathlib import Path
import urllib.request
import urllib.parse
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

SETTINGS_FILE = Path(__file__).parent / "converter_settings.json"

# ─── Цвета Material Design 3 ──────────────────────────────────────────────────
C = {
    "bg":           "#F8F9FA",
    "surface":      "#FFFFFF",
    "surface2":     "#F1F3F4",
    "primary":      "#1A73E8",
    "primary_dark": "#1558B0",
    "primary_light":"#E8F0FE",
    "on_primary":   "#FFFFFF",
    "secondary":    "#188038",
    "error":        "#C5221F",
    "warning":      "#E37400",
    "text":         "#202124",
    "text2":        "#5F6368",
    "text3":        "#9AA0A6",
    "border":       "#DADCE0",
    "focus":        "#1A73E8",
    "ok":           "#188038",
    "divider":      "#E8EAED",
    "chip_bg":      "#E8F0FE",
    "chip_text":    "#1558B0",
    "warn_bg":      "#FEF7E0",
    "warn_text":    "#B06000",
}

# ─── Настройки ────────────────────────────────────────────────────────────────
def load_settings():
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}

def save_settings(data):
    try:
        cur = load_settings()
        cur.update(data)
        SETTINGS_FILE.write_text(json.dumps(cur, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass

# ─── Конвертация ──────────────────────────────────────────────────────────────
def check_pandoc():
    return shutil.which("pandoc") is not None

def convert_file(src: Path, dst: Path):
    dst.parent.mkdir(parents=True, exist_ok=True)
    ext = src.suffix.lower()
    if ext == ".md":
        try: shutil.copy2(src, dst); return True, "скопирован"
        except Exception as e: return False, str(e)
    if ext == ".txt":
        try:
            dst.write_text(src.read_text(encoding="utf-8", errors="replace"), encoding="utf-8")
            return True, "скопирован"
        except Exception as e: return False, str(e)
    if ext in (".doc", ".docx"):
        cmd = ["pandoc", str(src), "-o", str(dst),
               "--from", "docx", "--to", "markdown", "--wrap=none"]
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            return (True, "конвертирован") if r.returncode == 0 \
                else (False, r.stderr.strip() or "ошибка Pandoc")
        except subprocess.TimeoutExpired: return False, "таймаут (>60 сек)"
        except Exception as e: return False, str(e)
    return False, "неподдерживаемый формат"

# ─── Google Drive (публичные папки, без авторизации) ──────────────────────────
def gdrive_extract_folder_id(url: str):
    m = re.search(r'/folders/([a-zA-Z0-9_-]+)', url)
    if m: return m.group(1)
    m = re.search(r'[?&]id=([a-zA-Z0-9_-]+)', url)
    return m.group(1) if m else None

def gdrive_download_public(folder_url: str, output_dir: str, log, progress):
    """
    Скачивает публичную папку Google Drive как ZIP через export.
    Работает без авторизации — папка должна быть расшарена по ссылке.
    """
    folder_id = gdrive_extract_folder_id(folder_url)
    if not folder_id:
        log("✗  Не удалось извлечь ID папки из ссылки.", "err")
        log("   Ссылка должна быть вида: drive.google.com/drive/folders/XXXX", "muted")
        return

    log(f"ID папки: {folder_id}", "info")
    log("Скачиваю папку как ZIP…", "info")

    # Google Drive позволяет скачать папку как ZIP без авторизации
    # если папка расшарена «Все у кого есть ссылка»
    zip_url = f"https://drive.google.com/drive/folders/{folder_id}?export=zip"
    # Альтернативный URL через download endpoint
    dl_url = f"https://drive.usercontent.google.com/download?id={folder_id}&export=zip&authuser=0"

    out_root = Path(output_dir)
    out_root.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmpdir:
        zip_path = Path(tmpdir) / "gdrive_export.zip"

        # Пробуем скачать
        try:
            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
            }
            req = urllib.request.Request(dl_url, headers=headers)
            log("Подключаюсь к Google Drive…", "muted")

            with urllib.request.urlopen(req, timeout=60) as resp:
                # Проверяем что это ZIP (не страница ошибки)
                content_type = resp.headers.get("Content-Type", "")
                if "text/html" in content_type:
                    log("✗  Google вернул HTML вместо ZIP.", "err")
                    log("   Убедись что папка расшарена: Доступ → Все у кого есть ссылка.", "muted")
                    log("   Также убедись что в ссылке именно папка, а не файл.", "muted")
                    return

                total_size = int(resp.headers.get("Content-Length", 0))
                downloaded = 0
                chunk = 8192

                with open(zip_path, 'wb') as f:
                    while True:
                        data = resp.read(chunk)
                        if not data: break
                        f.write(data)
                        downloaded += len(data)
                        if total_size:
                            pct = downloaded / total_size * 100
                            progress(downloaded, total_size)
                            log(f"   Скачано: {downloaded//1024} КБ / {total_size//1024} КБ ({pct:.0f}%)", "muted")

        except urllib.error.HTTPError as e:
            log(f"✗  HTTP ошибка {e.code}: {e.reason}", "err")
            if e.code == 403:
                log("   Папка закрыта. Расшарь её: ПКМ на папке → Поделиться →", "muted")
                log("   Общий доступ → Все у кого есть ссылка → Роль: Читатель", "muted")
            return
        except Exception as e:
            log(f"✗  Ошибка скачивания: {e}", "err")
            return

        # Распаковываем ZIP
        log(f"ZIP скачан ({zip_path.stat().st_size // 1024} КБ), распаковываю…", "info")
        extract_dir = Path(tmpdir) / "extracted"

        try:
            with zipfile.ZipFile(zip_path, 'r') as zf:
                names = zf.namelist()
                log(f"Файлов в архиве: {len(names)}", "info")
                zf.extractall(extract_dir)
        except zipfile.BadZipFile:
            log("✗  Файл не является ZIP.", "err")
            log("   Google Drive иногда требует подтверждения скачивания больших папок.", "muted")
            log("   Попробуй скачать папку вручную и используй вкладку «Локальные файлы».", "muted")
            return

        # Конвертируем извлечённые файлы
        log("─" * 64, "muted")
        exts = {".doc", ".docx", ".txt", ".md"}
        all_files = [p for p in extract_dir.rglob("*")
                     if p.is_file() and p.suffix.lower() in exts]

        if not all_files:
            log("⚠  В папке нет файлов .doc/.docx/.txt/.md", "warn")
            # Показываем что есть
            all_any = list(extract_dir.rglob("*"))
            if all_any:
                log(f"   Найдены файлы других типов ({len(all_any)} шт):", "muted")
                for f in all_any[:5]:
                    log(f"   · {f.name}", "muted")
            return

        log(f"Файлов для конвертации: {len(all_files)}", "info")
        ok = fail = skip = 0

        for i, src in enumerate(sorted(all_files), 1):
            # Путь относительно папки архива (убираем верхний уровень)
            parts = src.relative_to(extract_dir).parts
            # Google Drive архив содержит папку с именем оригинальной папки
            rel = Path(*parts[1:]) if len(parts) > 1 else Path(src.name)
            dst = out_root / rel.with_suffix(".md")

            success, msg = convert_file(src, dst)
            if success:
                log(f"✓  {rel}", "ok"); ok += 1
            else:
                log(f"✗  {rel}", "err")
                log(f"   └─ {msg}", "err"); fail += 1
            progress(i, len(all_files))

    log("─" * 64, "muted")
    parts_msg = []
    if ok:   parts_msg.append(f"✓ Готово: {ok}")
    if skip: parts_msg.append(f"~ Пропущено: {skip}")
    if fail: parts_msg.append(f"✗ Ошибки: {fail}")
    log("   |   ".join(parts_msg) if parts_msg else "Нет файлов", "ok" if not fail else "warn")

# ─── Notion ───────────────────────────────────────────────────────────────────
def notion_available():
    try:
        import notion_client; return True
    except ImportError:
        return False

def notion_extract_id(s):
    s = s.strip().split('?')[0].rstrip('/')
    m = re.search(r'([0-9a-f]{32})$', s.replace('-', '').lower())
    if m:
        raw = m.group(1)
        return f"{raw[:8]}-{raw[8:12]}-{raw[12:16]}-{raw[16:20]}-{raw[20:]}"
    if re.match(r'^[0-9a-f-]{36}$', s): return s
    return s

def rich_text_to_md(rt_list):
    out = ""
    for rt in rt_list:
        t = rt.get("plain_text", "")
        a = rt.get("annotations", {})
        if a.get("bold"):          t = f"**{t}**"
        if a.get("italic"):        t = f"*{t}*"
        if a.get("code"):          t = f"`{t}`"
        if a.get("strikethrough"): t = f"~~{t}~~"
        h = rt.get("href")
        if h: t = f"[{t}]({h})"
        out += t
    return out

def blocks_to_md(blocks, level=0):
    lines = []
    pad = "  " * level
    for b in blocks:
        t = b.get("type", "")
        d = b.get(t, {})
        rt = rich_text_to_md(d.get("rich_text", []))
        if t == "paragraph":
            lines += [pad + (rt or ""), ""]
        elif t in ("heading_1","heading_2","heading_3"):
            n = int(t[-1]); lines += [pad + "#"*n + " " + rt, ""]
        elif t == "bulleted_list_item":
            lines += [pad + "- " + rt]
            if b.get("has_children") and "children" in b:
                lines.append(blocks_to_md(b["children"], level+1))
        elif t == "numbered_list_item":
            lines += [pad + "1. " + rt]
            if b.get("has_children") and "children" in b:
                lines.append(blocks_to_md(b["children"], level+1))
        elif t == "to_do":
            ch = "x" if d.get("checked") else " "
            lines += [pad + f"- [{ch}] " + rt]
        elif t == "toggle":
            lines += [pad + "- " + rt]
            if b.get("has_children") and "children" in b:
                lines.append(blocks_to_md(b["children"], level+1))
        elif t == "code":
            lang = d.get("language", "")
            lines += [f"```{lang}", rt, "```", ""]
        elif t == "quote":
            lines += [pad + "> " + rt, ""]
        elif t == "divider":
            lines += ["---", ""]
        elif t == "callout":
            emoji = d.get("icon", {}).get("emoji", "💡")
            lines += [f"> {emoji} {rt}", ""]
        elif t == "image":
            url = d.get("external", {}).get("url") or d.get("file", {}).get("url", "")
            cap = rich_text_to_md(d.get("caption", []))
            lines += [f"![{cap}]({url})", ""]
        elif t == "table_row":
            cells = " | ".join(rich_text_to_md(c) for c in d.get("cells", []))
            lines += [f"| {cells} |"]
        elif t == "child_page":
            lines += [f"→ *{d.get('title', 'подстраница')}*", ""]
    return "\n".join(lines)

def notion_download(token, page_url, output_dir, log, progress):
    try:
        from notion_client import Client
    except ImportError:
        log("✗  pip install notion-client", "err"); return

    client = Client(auth=token)
    out_root = Path(output_dir)
    out_root.mkdir(parents=True, exist_ok=True)
    ok = fail = 0

    def safe_name(s):
        return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', s).strip() or "untitled"

    def get_blocks(block_id):
        blocks, cursor = [], None
        while True:
            params = {"block_id": block_id, "page_size": 100}
            if cursor: params["start_cursor"] = cursor
            resp = client.blocks.children.list(**params)
            for b in resp.get("results", []):
                if b.get("has_children") and b["type"] not in ("child_page","child_database"):
                    b["children"] = get_blocks(b["id"])
            blocks.extend(resp.get("results", []))
            if not resp.get("has_more"): break
            cursor = resp.get("next_cursor")
        return blocks

    def get_title(page):
        for v in page.get("properties", {}).values():
            if v.get("type") == "title":
                t = "".join(x.get("plain_text","") for x in v.get("title", []))
                if t: return t
        return f"page_{page['id'][:8]}"

    def save_page(page_id, path, depth=0):
        nonlocal ok, fail
        try:
            page = client.pages.retrieve(page_id=page_id)
            title = get_title(page)
            blocks = get_blocks(page_id)
            child_pages = [b for b in blocks if b["type"] == "child_page"]
            body = blocks_to_md([b for b in blocks if b["type"] != "child_page"])
            md = f"# {title}\n\n{body}"
            (path / (safe_name(title) + ".md")).write_text(md, encoding="utf-8")
            log(f"✓  {'  '*depth}{title}.md", "ok"); ok += 1
            progress(ok + fail, ok + fail + max(len(child_pages), 1))
            if child_pages:
                sub = path / safe_name(title)
                sub.mkdir(exist_ok=True)
                for cp in child_pages:
                    log(f"   {'  '*depth}↳ {cp['child_page'].get('title','...')}", "muted")
                    save_page(cp["id"], sub, depth+1)
        except Exception as e:
            log(f"✗  Ошибка [{page_id[:8]}…]: {e}", "err"); fail += 1

    pid = notion_extract_id(page_url)
    try:
        client.pages.retrieve(page_id=pid)
        log("Тип: страница Notion", "info")
        log("─" * 64, "muted")
        save_page(pid, out_root)
    except Exception:
        try:
            db = client.databases.query(database_id=pid)
            pages = db.get("results", [])
            log(f"Тип: база данных, страниц: {len(pages)}", "info")
            log("─" * 64, "muted")
            for i, p in enumerate(pages, 1):
                save_page(p["id"], out_root)
                progress(i, len(pages))
        except Exception as e:
            log(f"✗  Не удалось получить объект: {e}", "err")
            log("   Проверь: токен верный и интеграция добавлена к странице.", "muted")

    log("─" * 64, "muted")
    parts = []
    if ok:   parts.append(f"✓ Сохранено: {ok}")
    if fail: parts.append(f"✗ Ошибки: {fail}")
    log("   |   ".join(parts) if parts else "Нет данных", "ok" if not fail else "warn")

# ─── UI компоненты ────────────────────────────────────────────────────────────
def lbl(parent, text, size=11, bold=False, color=None, bg=None, **kw):
    return tk.Label(parent, text=text,
                    font=("Segoe UI", size, "bold" if bold else "normal"),
                    fg=color or C["text"],
                    bg=bg if bg is not None else parent.cget("bg"), **kw)

def entry_w(parent, var=None, password=False, **kw):
    return tk.Entry(parent, textvariable=var,
                    font=("Segoe UI", 10), fg=C["text"], bg=C["surface"],
                    insertbackground=C["text"], relief="solid", bd=1,
                    highlightthickness=2, highlightcolor=C["focus"],
                    highlightbackground=C["border"],
                    show="•" if password else "", **kw)

def btn_filled(parent, text, cmd, **kw):
    return tk.Button(parent, text=text, command=cmd,
                     font=("Segoe UI", 10, "bold"),
                     fg=C["on_primary"], bg=C["primary"],
                     activebackground=C["primary_dark"],
                     activeforeground=C["on_primary"],
                     relief="flat", bd=0, padx=20, pady=8,
                     cursor="hand2", **kw)

def btn_outlined(parent, text, cmd, **kw):
    return tk.Button(parent, text=text, command=cmd,
                     font=("Segoe UI", 10), fg=C["primary"], bg=C["surface"],
                     activebackground=C["primary_light"],
                     activeforeground=C["primary_dark"],
                     relief="solid", bd=1, padx=14, pady=7,
                     cursor="hand2", **kw)

def btn_text_w(parent, text, cmd, color=None, **kw):
    return tk.Button(parent, text=text, command=cmd,
                     font=("Segoe UI", 9), fg=color or C["text2"],
                     bg=parent.cget("bg"),
                     activebackground=C["divider"],
                     activeforeground=C["text"],
                     relief="flat", bd=0, padx=8, pady=4,
                     cursor="hand2", **kw)

def card(parent, **kw):
    return tk.Frame(parent, bg=C["surface"],
                    highlightthickness=1, highlightbackground=C["border"], **kw)

def warn_box(parent, text):
    f = tk.Frame(parent, bg=C["warn_bg"],
                 highlightthickness=1, highlightbackground="#FBBC04")
    f.pack(fill="x", padx=20, pady=(8, 0))
    lbl(f, "⚠  " + text, size=9, color=C["warn_text"], bg=C["warn_bg"]).pack(
        anchor="w", padx=12, pady=8)

def info_steps(parent, title, steps):
    """Карточка с пронумерованными шагами."""
    ic = card(parent)
    ic.pack(fill="x", padx=20, pady=(12, 0))
    ih = tk.Frame(ic, bg=C["surface"], padx=16, pady=12)
    ih.pack(fill="x")
    lbl(ih, title, size=10, bold=True, color=C["text"], bg=C["surface"]).pack(anchor="w")
    tk.Frame(ih, bg=C["divider"], height=1).pack(fill="x", pady=(6, 8))
    for num, text in steps:
        row = tk.Frame(ih, bg=C["surface"])
        row.pack(fill="x", pady=2)
        tk.Label(row, text=str(num), font=("Segoe UI", 8, "bold"),
                 fg=C["on_primary"], bg=C["primary"],
                 width=2, padx=4, pady=1).pack(side="left", anchor="nw", padx=(0, 10))
        lbl(row, text, size=9, color=C["text2"], bg=C["surface"],
            justify="left", wraplength=580).pack(side="left", anchor="w")

class LogPanel(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C["bg"])
        hdr = tk.Frame(self, bg=C["bg"])
        hdr.pack(fill="x", pady=(0, 5))
        lbl(hdr, "Журнал", size=10, bold=True, color=C["text2"]).pack(side="left")
        btn_text_w(hdr, "✕ Очистить", self.clear, color=C["text3"]).pack(side="right")
        self._copy_btn = btn_text_w(hdr, "⎘ Копировать", self._copy, color=C["primary"])
        self._copy_btn.pack(side="right")

        wrap = card(self)
        wrap.pack(fill="both", expand=True)
        sy = ttk.Scrollbar(wrap, orient="vertical")
        sy.pack(side="right", fill="y")
        sx = ttk.Scrollbar(wrap, orient="horizontal")
        sx.pack(side="bottom", fill="x")
        self._t = tk.Text(wrap, font=("Consolas", 10),
                          fg=C["text"], bg=C["surface"],
                          selectbackground=C["primary_light"],
                          selectforeground=C["text"],
                          relief="flat", bd=0, padx=12, pady=10,
                          wrap="none",
                          yscrollcommand=sy.set, xscrollcommand=sx.set,
                          state="disabled")
        self._t.pack(fill="both", expand=True)
        sy.config(command=self._t.yview)
        sx.config(command=self._t.xview)
        self._t.tag_config("ok",    foreground=C["ok"])
        self._t.tag_config("err",   foreground=C["error"])
        self._t.tag_config("warn",  foreground=C["warning"])
        self._t.tag_config("info",  foreground=C["primary"])
        self._t.tag_config("muted", foreground=C["text3"])

    def write(self, text, tag=""):
        self._t.config(state="normal")
        self._t.insert("end", text + "\n", tag)
        self._t.see("end")
        self._t.config(state="disabled")

    def clear(self):
        self._t.config(state="normal")
        self._t.delete("1.0", "end")
        self._t.config(state="disabled")

    def _copy(self):
        content = self._t.get("1.0", "end").strip()
        if not content:
            messagebox.showinfo("Лог пустой", "Нечего копировать."); return
        self.winfo_toplevel().clipboard_clear()
        self.winfo_toplevel().clipboard_append(content)
        self._copy_btn.config(text="✓ Скопировано")
        self.after(2000, lambda: self._copy_btn.config(text="⎘ Копировать"))

class ProgressBar(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C["bg"])
        st = ttk.Style(); st.theme_use("clam")
        st.configure("MD.Horizontal.TProgressbar",
                      troughcolor=C["divider"], background=C["primary"],
                      lightcolor=C["primary"], darkcolor=C["primary"],
                      bordercolor=C["divider"], thickness=5)
        self._v = tk.DoubleVar(value=0)
        ttk.Progressbar(self, variable=self._v, style="MD.Horizontal.TProgressbar",
                        mode="determinate").pack(fill="x")
        self._lbl = tk.Label(self, text="", font=("Segoe UI", 9),
                             fg=C["text3"], bg=C["bg"])
        self._lbl.pack(anchor="e", pady=(2, 0))

    def update(self, cur, total):
        pct = cur / total * 100 if total else 0
        self._v.set(pct)
        self._lbl.config(text=f"{cur} / {total}  ({pct:.0f}%)")

    def reset(self):
        self._v.set(0); self._lbl.config(text="")

class FolderPicker(tk.Frame):
    def __init__(self, parent, label, hint, var, title="Выбери папку"):
        super().__init__(parent, bg=C["bg"])
        lbl(self, label, size=9, bold=True, color=C["text2"]).pack(anchor="w")
        row = tk.Frame(self, bg=C["bg"])
        row.pack(fill="x", pady=(4, 0))
        entry_w(row, var).pack(side="left", fill="x", expand=True, ipady=5, ipadx=6)
        def browse():
            d = filedialog.askdirectory(title=title)
            if d: var.set(d)
        btn_outlined(row, "Выбрать", browse).pack(side="left", padx=(8, 0))
        lbl(self, hint, size=9, color=C["text3"]).pack(anchor="w", pady=(3, 0))

# ─── ВКЛАДКА: Локальные файлы ─────────────────────────────────────────────────
class LocalTab(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C["bg"])
        s = load_settings()
        self._iv = tk.StringVar(value=s.get("local_input", ""))
        self._ov = tk.StringVar(value=s.get("local_output", ""))
        self._skip  = tk.BooleanVar(value=True)
        self._recur = tk.BooleanVar(value=True)
        self._running = False
        self._build()

    def _build(self):
        # Статус Pandoc
        pc = card(self)
        pc.pack(fill="x", padx=20, pady=(16, 0))
        prow = tk.Frame(pc, bg=C["surface"], padx=14, pady=10)
        prow.pack(fill="x")
        self._dot = tk.Label(prow, text="●", font=("Segoe UI", 13), bg=C["surface"])
        self._dot.pack(side="left")
        self._plbl = lbl(prow, "Проверяю Pandoc…", size=10, color=C["text3"])
        self._plbl.config(bg=C["surface"])
        self._plbl.pack(side="left", padx=(8, 0))
        self.after(100, self._check_pandoc)

        # Папки
        fp = tk.Frame(self, bg=C["bg"], padx=20, pady=14)
        fp.pack(fill="x")
        self._iv.trace_add("write", lambda *_: save_settings({"local_input": self._iv.get()}))
        self._ov.trace_add("write", lambda *_: save_settings({"local_output": self._ov.get()}))
        FolderPicker(fp, "ИСТОЧНИК", "Папка с документами (.doc .docx .txt .md)",
                     self._iv).pack(fill="x", pady=(0, 12))
        FolderPicker(fp, "НАЗНАЧЕНИЕ", "Папка Obsidian Vault", self._ov).pack(fill="x")

        # Опции
        of = tk.Frame(self, bg=C["bg"], padx=20, pady=4)
        of.pack(fill="x")
        for text, var in [("Пропускать уже конвертированные", self._skip),
                          ("Включать подпапки", self._recur)]:
            tk.Checkbutton(of, text=text, variable=var,
                           font=("Segoe UI", 10), fg=C["text2"], bg=C["bg"],
                           activebackground=C["bg"], activeforeground=C["text"],
                           selectcolor=C["surface"], relief="flat", bd=0,
                           cursor="hand2").pack(side="left", padx=(0, 20))

        bf = tk.Frame(self, bg=C["bg"], padx=20, pady=10)
        bf.pack(fill="x")
        self._btn = btn_filled(bf, "▶  Конвертировать", self._start)
        self._btn.pack(side="left")

        self._prog = ProgressBar(self)
        self._prog.pack(fill="x", padx=20, pady=(0, 8))

        self._log = LogPanel(self)
        self._log.pack(fill="both", expand=True, padx=20, pady=(0, 16))

    def _check_pandoc(self):
        if check_pandoc():
            r = subprocess.run(["pandoc", "--version"], capture_output=True, text=True)
            self._dot.config(fg=C["secondary"])
            self._plbl.config(text=r.stdout.split('\n')[0] + " — готов", fg=C["secondary"])
        else:
            self._dot.config(fg=C["error"])
            self._plbl.config(text="Pandoc не найден! pandoc.org/installing.html", fg=C["error"])

    def _start(self):
        if self._running: return
        if not check_pandoc():
            messagebox.showerror("Pandoc не найден", "pandoc.org/installing.html"); return
        s, d = self._iv.get().strip(), self._ov.get().strip()
        if not s: messagebox.showwarning("Укажи папку", "Выбери ИСТОЧНИК."); return
        if not d: messagebox.showwarning("Укажи папку", "Выбери НАЗНАЧЕНИЕ."); return
        if not Path(s).exists():
            messagebox.showerror("Не найдено", f"Папка не существует:\n{s}"); return
        self._running = True
        self._btn.config(state="disabled", text="⏳  Конвертирую…")
        self._prog.reset(); self._log.clear()
        threading.Thread(target=self._run, args=(s, d), daemon=True).start()

    def _run(self, src_dir, dst_dir):
        sr, dr = Path(src_dir), Path(dst_dir)
        exts = {".doc", ".docx", ".txt", ".md"}
        pat = "**/*" if self._recur.get() else "*"
        files = sorted(p for p in sr.glob(pat) if p.is_file() and p.suffix.lower() in exts)
        if not files:
            self._log.write("⚠  Файлов не найдено.", "warn"); self._done(); return
        self._log.write(f"Найдено: {len(files)}", "info")
        self._log.write(f"Источник:    {sr}", "muted")
        self._log.write(f"Назначение:  {dr}", "muted")
        self._log.write("─" * 64, "muted")
        ok = skip = fail = 0
        for i, src in enumerate(files, 1):
            rel = src.relative_to(sr)
            dst = dr / rel.with_suffix(".md")
            if self._skip.get() and dst.exists():
                self._log.write(f"~  {rel}  →  пропущен", "muted"); skip += 1
            else:
                ok_, msg = convert_file(src, dst)
                if ok_: self._log.write(f"✓  {rel}", "ok"); ok += 1
                else:
                    self._log.write(f"✗  {rel}", "err")
                    self._log.write(f"   └─ {msg}", "err"); fail += 1
            self.after(0, lambda c=i, t=len(files): self._prog.update(c, t))
        self._log.write("─" * 64, "muted")
        parts = []
        if ok:   parts.append(f"✓ Готово: {ok}")
        if skip: parts.append(f"~ Пропущено: {skip}")
        if fail: parts.append(f"✗ Ошибки: {fail}")
        self._log.write("   |   ".join(parts), "ok" if not fail else "warn")
        self._done()

    def _done(self):
        self._running = False
        self.after(0, lambda: self._btn.config(state="normal", text="▶  Конвертировать"))


# ─── ВКЛАДКА: Google Drive (публичные папки) ──────────────────────────────────
class GDriveTab(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C["bg"])
        s = load_settings()
        self._url = tk.StringVar(value=s.get("gdrive_url", ""))
        self._out = tk.StringVar(value=s.get("gdrive_output", ""))
        self._running = False
        self._build()

    def _build(self):
        info_steps(self, "Как расшарить папку Google Drive", [
            ("1", "Открой drive.google.com → найди нужную папку"),
            ("2", "Правая кнопка мыши на папке → «Открыть доступ»"),
            ("3", "Нажми «Изменить» рядом с «Ограниченный доступ»"),
            ("4", "Выбери «Все у кого есть ссылка» → Роль: Читатель → «Готово»"),
            ("5", "Нажми «Копировать ссылку» → вставь её в поле ниже"),
        ])

        fields = tk.Frame(self, bg=C["bg"], padx=20, pady=14)
        fields.pack(fill="x")

        lbl(fields, "ССЫЛКА НА ПАПКУ GOOGLE DRIVE", size=9, bold=True,
            color=C["text2"]).pack(anchor="w")
        entry_w(fields, self._url).pack(fill="x", pady=(4, 2), ipady=5, ipadx=6)
        lbl(fields, "drive.google.com/drive/folders/XXXXX  (папка должна быть расшарена)",
            size=9, color=C["text3"]).pack(anchor="w")

        tk.Frame(fields, bg=C["divider"], height=1).pack(fill="x", pady=10)

        self._out.trace_add("write", lambda *_: save_settings({"gdrive_output": self._out.get()}))
        FolderPicker(fields, "СОХРАНИТЬ В", "Папка Obsidian Vault", self._out).pack(fill="x")

        bf = tk.Frame(self, bg=C["bg"], padx=20, pady=8)
        bf.pack(fill="x")
        self._btn = btn_filled(bf, "↓  Скачать и конвертировать", self._start)
        self._btn.pack(side="left")

        # Подсказка про ручное скачивание
        hint = card(self)
        hint.pack(fill="x", padx=20, pady=(8, 0))
        hf = tk.Frame(hint, bg=C["surface2"], padx=14, pady=10)
        hf.pack(fill="x")
        lbl(hf, "💡 Если автоскачивание не сработало", size=9, bold=True,
            color=C["text2"], bg=C["surface2"]).pack(anchor="w")
        lbl(hf, "Google иногда блокирует ZIP-скачивание больших папок.\n"
                "В таком случае: скачай папку вручную через Drive → «Скачать» →\n"
                "распакуй ZIP → используй вкладку «Локальные файлы».",
            size=9, color=C["text3"], bg=C["surface2"], justify="left").pack(anchor="w", pady=(4, 0))

        self._prog = ProgressBar(self)
        self._prog.pack(fill="x", padx=20, pady=(12, 8))

        self._log = LogPanel(self)
        self._log.pack(fill="both", expand=True, padx=20, pady=(0, 16))

    def _start(self):
        if self._running: return
        url = self._url.get().strip()
        out = self._out.get().strip()
        if not url: messagebox.showwarning("Укажи ссылку", "Вставь ссылку на папку."); return
        if not out: messagebox.showwarning("Укажи папку", "Выбери папку назначения."); return
        if not gdrive_extract_folder_id(url):
            messagebox.showerror("Неверная ссылка",
                "Не удалось найти ID папки в ссылке.\n"
                "Ссылка должна быть вида:\n"
                "drive.google.com/drive/folders/XXXXX"); return
        save_settings({"gdrive_url": url, "gdrive_output": out})
        self._running = True
        self._btn.config(state="disabled", text="⏳  Скачиваю…")
        self._prog.reset(); self._log.clear()
        threading.Thread(target=self._run, args=(url, out), daemon=True).start()

    def _run(self, url, out):
        gdrive_download_public(url, out, self._log.write,
                               lambda c, t: self.after(0, lambda: self._prog.update(c, t)))
        self._running = False
        self.after(0, lambda: self._btn.config(state="normal",
                                                text="↓  Скачать и конвертировать"))


# ─── ВКЛАДКА: Notion ─────────────────────────────────────────────────────────
class NotionTab(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C["bg"])
        s = load_settings()
        self._token = tk.StringVar(value=s.get("notion_token", ""))
        self._page  = tk.StringVar(value=s.get("notion_page", ""))
        self._out   = tk.StringVar(value=s.get("notion_output", ""))
        self._running = False
        self._build()

    def _build(self):
        if not notion_available():
            warn_box(self, "Нужна библиотека:  pip install notion-client")

        info_steps(self, "Как получить Notion токен (один раз)", [
            ("1", "Открой notion.so/my-integrations → «New integration»"),
            ("2", "Назови интеграцию, выбери workspace → Submit"),
            ("3", "Скопируй токен — начинается на  ntn_  или  secret_"),
            ("4", "Открой нужную страницу → меню «...» → Connections → подключи интеграцию"),
            ("5", "Скопируй ссылку на страницу из адресной строки браузера"),
        ])

        fields = tk.Frame(self, bg=C["bg"], padx=20, pady=14)
        fields.pack(fill="x")

        lbl(fields, "INTEGRATION TOKEN", size=9, bold=True, color=C["text2"]).pack(anchor="w")
        tr = tk.Frame(fields, bg=C["bg"])
        tr.pack(fill="x", pady=(4, 2))
        self._tok_e = entry_w(tr, self._token, password=True)
        self._tok_e.pack(side="left", fill="x", expand=True, ipady=5, ipadx=6)
        self._show = tk.BooleanVar(value=False)
        def toggle():
            self._tok_e.config(show="" if self._show.get() else "•")
        tk.Checkbutton(tr, text="Показать", variable=self._show, command=toggle,
                       font=("Segoe UI", 9), fg=C["text3"], bg=C["bg"],
                       activebackground=C["bg"], selectcolor=C["surface"],
                       relief="flat", bd=0, cursor="hand2").pack(side="left", padx=(8, 0))
        lbl(fields, "Хранится только локально на твоём компьютере",
            size=9, color=C["text3"]).pack(anchor="w")

        tk.Frame(fields, bg=C["divider"], height=1).pack(fill="x", pady=10)

        lbl(fields, "ССЫЛКА НА СТРАНИЦУ / БАЗУ ДАННЫХ", size=9, bold=True,
            color=C["text2"]).pack(anchor="w")
        entry_w(fields, self._page).pack(fill="x", pady=(4, 2), ipady=5, ipadx=6)
        lbl(fields, "notion.so/...  или ID страницы",
            size=9, color=C["text3"]).pack(anchor="w")

        tk.Frame(fields, bg=C["divider"], height=1).pack(fill="x", pady=10)

        self._out.trace_add("write", lambda *_: save_settings({"notion_output": self._out.get()}))
        FolderPicker(fields, "СОХРАНИТЬ В", "Папка Obsidian Vault", self._out).pack(fill="x")

        bf = tk.Frame(self, bg=C["bg"], padx=20, pady=8)
        bf.pack(fill="x")
        self._btn = btn_filled(bf, "↓  Скачать страницы", self._start)
        self._btn.pack(side="left")

        self._prog = ProgressBar(self)
        self._prog.pack(fill="x", padx=20, pady=(0, 8))

        self._log = LogPanel(self)
        self._log.pack(fill="both", expand=True, padx=20, pady=(0, 16))

    def _start(self):
        if self._running: return
        if not notion_available():
            messagebox.showerror("Нет библиотеки", "pip install notion-client"); return
        tok  = self._token.get().strip()
        page = self._page.get().strip()
        out  = self._out.get().strip()
        if not tok:  messagebox.showwarning("Укажи токен", "Вставь Integration Token."); return
        if not page: messagebox.showwarning("Укажи страницу", "Вставь ссылку на страницу."); return
        if not out:  messagebox.showwarning("Укажи папку", "Выбери папку назначения."); return
        save_settings({"notion_token": tok, "notion_page": page, "notion_output": out})
        self._running = True
        self._btn.config(state="disabled", text="⏳  Скачиваю…")
        self._prog.reset(); self._log.clear()
        threading.Thread(target=self._run, args=(tok, page, out), daemon=True).start()

    def _run(self, tok, page, out):
        notion_download(tok, page, out, self._log.write,
                        lambda c, t: self.after(0, lambda: self._prog.update(c, t)))
        self._running = False
        self.after(0, lambda: self._btn.config(state="normal", text="↓  Скачать страницы"))


# ─── ГЛАВНОЕ ОКНО ─────────────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Obsidian Converter")
        self.configure(bg=C["bg"])
        self.minsize(720, 660)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = 800, int(sh * 0.84)
        self.geometry(f"{w}x{max(h,720)}+{(sw-w)//2}+{(sh-max(h,720))//2}")
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=C["surface"])
        hdr.pack(fill="x")
        tk.Frame(hdr, bg=C["primary"], height=4).pack(fill="x")
        hrow = tk.Frame(hdr, bg=C["surface"], padx=20, pady=12)
        hrow.pack(fill="x")
        lbl(hrow, "Obsidian Converter", size=15, bold=True,
            color=C["primary"], bg=C["surface"]).pack(side="left")
        for tag, bg in [("md",""), ("txt",""), ("docx",""), ("Drive",""), ("Notion","")]:
            tk.Label(hrow, text=tag, font=("Segoe UI", 8),
                     fg=C["chip_text"], bg=C["chip_bg"],
                     padx=8, pady=3).pack(side="right", padx=2)

        tab_bar = tk.Frame(self, bg=C["surface"])
        tab_bar.pack(fill="x")
        self._tab_btns = {}
        self._tabs = {}
        self._content = tk.Frame(self, bg=C["bg"])
        self._content.pack(fill="both", expand=True)

        btn_row = tk.Frame(tab_bar, bg=C["surface"])
        btn_row.pack(fill="x", padx=8)
        for key, label in [("local","Локальные файлы"),("gdrive","Google Drive"),("notion","Notion")]:
            b = tk.Button(btn_row, text=label, font=("Segoe UI", 10),
                          relief="flat", bd=0, padx=18, pady=10, cursor="hand2",
                          command=lambda k=key: self._switch(k))
            b.pack(side="left")
            self._tab_btns[key] = b

        tk.Frame(tab_bar, bg=C["divider"], height=1).pack(fill="x")

        self._tabs["local"]  = LocalTab(self._content)
        self._tabs["gdrive"] = GDriveTab(self._content)
        self._tabs["notion"] = NotionTab(self._content)
        self._switch("local")

    def _switch(self, key):
        for f in self._tabs.values(): f.pack_forget()
        self._tabs[key].pack(fill="both", expand=True)
        for k, b in self._tab_btns.items():
            if k == key:
                b.config(fg=C["primary"], bg=C["primary_light"],
                         font=("Segoe UI", 10, "bold"))
            else:
                b.config(fg=C["text2"], bg=C["surface"],
                         font=("Segoe UI", 10))

if __name__ == "__main__":
    app = App()
    app.mainloop()
