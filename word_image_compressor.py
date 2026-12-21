#!/usr/bin/env python3
"""Word Image Compressor: GUI and experimental PNG→JPEG with OPC link updates."""
from __future__ import annotations

import copy
import io
import logging
import math
import os
import posixpath
from pathlib import Path
import queue
import shutil
import tempfile
import threading
import time
import traceback
from dataclasses import dataclass
from datetime import datetime
from uuid import uuid4
from urllib.parse import quote, unquote, urlsplit, urlunsplit
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from PIL import Image, ImageOps


@dataclass
class Picture:
    name: str
    original: bytes
    format: str
    width: int
    height: int
    result: bytes | None = None
    approved: bool = False
    note: str = "Не обработано"

    @property
    def output_format(self):
        if self.result is not None:
            with Image.open(io.BytesIO(self.result)) as image:
                return image.format
        return self.format


PROFILES = {"Бережное": 90, "Среднее": 75, "Сильное": 50}
PNG_NOTE = "PNG: уровень 0–9 — без потерь; палитра уменьшает число цветов с потерями."
PNG_MODES = {"Без потерь": 0, "256 цветов (с потерями)": 256,
             "128 цветов (с потерями)": 128, "64 цвета (с потерями)": 64}
ZOOMS = ["Вписать", "10%", "25%", "50%", "75%", "100%", "150%", "200%", "400%", "800%"]


def inspect_document(path: Path, on_log=None) -> list[Picture]:
    log = on_log or (lambda message: None)
    pictures = []
    with ZipFile(path) as archive:
        names = archive.namelist()
        if len(set(names)) != len(names):
            raise ValueError("В документе повторяются имена ZIP-частей.")
        if "word/document.xml" not in names or "[Content_Types].xml" not in names:
            raise ValueError("Это не документ Word DOCX.")
        if any(n.lower().startswith("_xmlsignatures/") for n in names):
            raise ValueError("Документ подписан цифровой подписью. Сначала сохраните неподписанную копию.")
        total = 0
        for info in archive.infolist():
            name = info.filename
            if not name.startswith("word/media/") or Path(name).suffix.lower() not in {".jpg", ".jpeg", ".png"}:
                if name.startswith("word/media/"):
                    log(f"Пропущен неподдерживаемый формат: {name}")
                continue
            total += info.file_size
            if info.file_size > 128 * 1024**2 or total > 512 * 1024**2:
                raise ValueError("Изображения слишком велики для этой лёгкой программы (128 МБ на одно, 512 МБ всего).")
            data = archive.read(info)
            try:
                with Image.open(io.BytesIO(data)) as im:
                    if im.format not in {"JPEG", "PNG"}:
                        log(f"Пропущен неподдерживаемый формат содержимого: {name}")
                        continue
                    if getattr(im, "n_frames", 1) > 1:
                        log(f"Пропущено анимированное изображение: {name}")
                        continue
                    im.verify()
                with Image.open(io.BytesIO(data)) as im:
                    pictures.append(Picture(name, data, im.format, im.width, im.height))
                    log(f"Найдено: {name}; {im.format}; {im.width}×{im.height}; {size_text(len(data))}")
            except (OSError, SyntaxError, Image.DecompressionBombError) as exc:
                log(f"Пропущено повреждённое/слишком большое изображение: {name}; {exc}")
                # Unsupported or damaged images stay byte-for-byte unchanged.
                continue
    return pictures


def make_backup(source: Path) -> Path:
    folder = source.parent / "backups"
    folder.mkdir(exist_ok=True)
    backup = folder / f"{source.stem}_{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex[:8]}.docx"
    try:
        with source.open("rb") as src, backup.open("xb") as dst:
            shutil.copyfileobj(src, dst)
    except Exception:
        backup.unlink(missing_ok=True)
        raise
    return backup


def compress_picture(picture: Picture, quality: int, max_edge: int = 0,
                     png_level: int = 9, png_colors: int = 0,
                     png_to_jpeg: bool = False, background: str = "#ffffff") -> bytes:
    """Always start from original bytes, retain image format and common metadata."""
    if not 1 <= quality <= 95 or not 0 <= png_level <= 9 or png_colors not in {0, 64, 128, 256} or max_edge < 0:
        raise ValueError("Некорректные параметры сжатия.")
    with Image.open(io.BytesIO(picture.original)) as im:
        im.load()
        metadata = im.info.copy()
        text_metadata = getattr(im, "text", {}).copy()
        if max_edge:
            im.thumbnail((max_edge, max_edge), Image.Resampling.LANCZOS)
        options = {k: metadata[k] for k in ("icc_profile", "exif", "dpi") if k in metadata}
        output_format = "JPEG" if png_to_jpeg and picture.format == "PNG" else picture.format
        if output_format == "JPEG":
            if picture.format == "PNG":
                rgba = im.convert("RGBA")
                canvas = Image.new("RGB", rgba.size, background)
                canvas.paste(rgba, mask=rgba.getchannel("A"))
                im = canvas
            options.update(quality=quality, optimize=True)
            if im.mode not in {"RGB", "L", "CMYK"}:
                im = im.convert("RGB")
        else:
            # optimize=True would override the user's compress_level with 9.
            options.update(optimize=False, compress_level=png_level)
            if png_colors:
                # Convert first so palette transparency is not treated as an old index.
                has_alpha = "A" in im.getbands() or "transparency" in metadata
                im = im.convert("RGBA" if has_alpha else "RGB")
                im = im.quantize(colors=png_colors, method=Image.Quantize.FASTOCTREE if has_alpha else Image.Quantize.MEDIANCUT)
            elif "transparency" in metadata:
                options["transparency"] = metadata["transparency"]
            from PIL.PngImagePlugin import PngInfo
            pnginfo = PngInfo()
            for key, value in text_metadata.items():
                pnginfo.add_text(key, value)
            options["pnginfo"] = pnginfo
        output = io.BytesIO()
        im.save(output, format=output_format, **options)
        return output.getvalue()


def xml_bytes(root):
    if root.tag.startswith("{"):
        ET.register_namespace("", root.tag[1:].split("}")[0])
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def conversion_parts(archive: ZipFile, renames: dict[str, str], log) -> dict[str, bytes]:
    """Update OPC relationships and content types, never perform text replacement."""
    patches = {}
    references = dict.fromkeys(renames, 0)
    for name in archive.namelist():
        if not name.endswith(".rels"):
            continue
        root = ET.fromstring(archive.read(name))
        changed = False
        base = posixpath.dirname(posixpath.dirname(name)) if name != "_rels/.rels" else ""
        for relation in root:
            if relation.tag.split("}")[-1] != "Relationship" or relation.get("TargetMode", "").lower() == "external":
                continue
            target = urlsplit(relation.get("Target", ""))
            if target.scheme or target.netloc:
                continue
            absolute = target.path.startswith("/")
            resolved = posixpath.normpath(unquote(target.path).lstrip("/") if absolute else posixpath.join(base, unquote(target.path)))
            if resolved not in renames:
                continue
            replacement = "/" + renames[resolved] if absolute else posixpath.relpath(renames[resolved], base or ".")
            replacement = quote(replacement, safe="/!$&'()*+,;=:@-._~")
            relation.set("Target", urlunsplit(("", "", replacement, target.query, target.fragment)))
            references[resolved] += 1
            changed = True
            log(f"Обновлена связь: {name}, {relation.get('Id')}: {relation.get('Target')}")
        if changed:
            patches[name] = xml_bytes(root)
    missing = [name for name, count in references.items() if not count]
    if missing:
        raise ValueError("Не найдены внутренние связи для конвертации: " + ", ".join(missing))
    root = ET.fromstring(archive.read("[Content_Types].xml"))
    ns = root.tag[1:].split("}")[0] if root.tag.startswith("{") else ""
    tag = f"{{{ns}}}Override" if ns else "Override"
    for child in list(root):
        if child.tag.split("}")[-1] == "Override" and unquote(child.get("PartName", "")).lstrip("/") in renames:
            root.remove(child)
    # Per-part overrides also work when the package's jpg default is unusual.
    for old, new in renames.items():
        ET.SubElement(root, tag, {"PartName": "/" + quote(new, safe="/"), "ContentType": "image/jpeg"})
        log(f"Часть PNG → JPEG: {old} → {new}; ссылок: {references[old]}")
    patches["[Content_Types].xml"] = xml_bytes(root)
    return patches


def commit_document(backup: Path, output: Path, pictures: list[Picture], source: Path, on_log=None) -> int:
    log = on_log or (lambda message: None)
    output = output.resolve()
    if output.suffix.lower() != ".docx":
        raise ValueError("Результат должен иметь расширение .docx.")
    if output in {source.resolve(), backup.resolve()} or output.exists():
        raise ValueError("Выберите новое имя: существующие файлы не перезаписываются.")
    replacements = {p.name: p.result for p in pictures if p.approved and p.result is not None and len(p.result) < len(p.original)}
    if not replacements:
        raise ValueError("Нет одобренных изображений с уменьшенным размером.")
    handle, filename = tempfile.mkstemp(suffix=".docx", dir=output.parent)
    os.close(handle)
    temporary = Path(filename)
    created = False
    try:
        with ZipFile(backup) as src, ZipFile(temporary, "w") as dst:
            occupied = {name.casefold() for name in src.namelist()}
            renames = {}
            for p in pictures:
                if p.name not in replacements or p.output_format == p.format:
                    continue
                if p.format != "PNG" or p.output_format != "JPEG":
                    raise ValueError("Экспериментальная конвертация поддерживает только PNG → JPG.")
                stem = posixpath.splitext(p.name)[0] + "_converted"
                candidate, counter = stem + ".jpg", 2
                while candidate.casefold() in occupied:
                    candidate = f"{stem}_{counter}.jpg"
                    counter += 1
                occupied.add(candidate.casefold())
                renames[p.name] = candidate
            patches = conversion_parts(src, renames, log) if renames else {}
            dst.comment = src.comment
            for info in src.infolist():
                target_info = copy.copy(info)
                if info.filename in renames:
                    target_info.filename = renames[info.filename]
                if info.filename in replacements:
                    dst.writestr(target_info, replacements[info.filename])
                    log(f"Заменено одобренное изображение: {info.filename}")
                elif info.filename in patches:
                    dst.writestr(target_info, patches[info.filename])
                    log(f"Обновлены служебные данные конвертации: {info.filename}")
                else:
                    with src.open(info) as reader, dst.open(target_info, "w") as writer:
                        shutil.copyfileobj(reader, writer)
                    log(f"Без изменений: {info.filename}")
        log("Проверка CRC всех частей итогового DOCX…")
        with ZipFile(temporary) as check:
            bad = check.testzip()
            if bad:
                raise ValueError(f"Ошибка проверки результата: {bad}")
        with temporary.open("rb") as reader, output.open("xb") as writer:
            created = True
            shutil.copyfileobj(reader, writer)
        log(f"DOCX проверен и сохранён: {output}")
    except Exception:
        if created:
            output.unlink(missing_ok=True)
        raise
    finally:
        temporary.unlink(missing_ok=True)
    return len(replacements)


def size_text(size: int) -> str:
    return f"{size / 1024:.1f} КБ" if size < 1024**2 else f"{size / 1024**2:.2f} МБ"


def get_app_class():
    import tkinter as tk
    import customtkinter as ctk
    import psutil
    from tkinter import ttk, filedialog, messagebox
    from PIL import ImageTk

    class App:
        def __init__(self, root):
            self.root = root
            self.pictures = []
            self.checked = set()
            self.kept = set()
            self.current = None
            self.check_anchor = None
            self.refreshing = False
            self.dirty = False
            self.source = self.backup = None
            self.busy = False
            self.events = queue.Queue()
            self.input_controls = []
            self.png_controls = []
            try:
                log_folder = Path(__file__).resolve().parent / "logs"
                log_folder.mkdir(exist_ok=True)
                self.log_path = log_folder / f"session_{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex[:6]}.log"
                handler = logging.FileHandler(self.log_path, encoding="utf-8")
            except OSError:
                self.log_path = Path(tempfile.mkdtemp(prefix="word_compressor_logs_")) / "session.log"
                handler = logging.FileHandler(self.log_path, encoding="utf-8")
            handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
            self.logger = logging.Logger("word_compressor", logging.DEBUG)
            self.logger.addHandler(handler)
            self.sort_key = "original"
            self.descending = True
            self.photos = [None, None]
            self.zoom_job = None
            root.title("Сжатие изображений в Word · 2.2")
            root.geometry("1200x900")
            root.minsize(1000, 740)
            root.protocol("WM_DELETE_WINDOW", self.close)
            self.path = tk.StringVar(value="Выберите документ Word (.docx)")
            self.backup_status = tk.StringVar(value="Резервная копия будет создана перед обработкой")
            self.status = tk.StringVar(value="Выберите файл, затем отметьте изображения для сжатия.")
            self.query = tk.StringVar()
            self.kind = tk.StringVar(value="Все форматы")
            self.state = tk.StringVar(value="Все результаты")
            self.minimum = tk.StringVar(value="0")
            self.profile = tk.StringVar(value="Среднее")
            self.quality = tk.DoubleVar(value=75)
            self.quality_label = tk.StringVar(value="75 / 95")
            self.png_level = tk.IntVar(value=9)
            self.png_mode = tk.StringVar(value="Без потерь")
            self.convert_png = tk.BooleanVar(value=False)
            self.jpeg_background = tk.StringVar(value="#ffffff")
            self.edge = tk.StringVar(value="Не уменьшать")
            self.zooms = [tk.StringVar(value="Вписать"), tk.StringVar(value="Вписать")]
            self.sync = tk.BooleanVar(value=True)
            self.compensate_zoom = tk.BooleanVar(value=False)
            self.regular_zoom_step = tk.BooleanVar(value=False)
            self.limit_preview = tk.BooleanVar(value=True)
            self.memory_info = tk.StringVar(value="Память: —")
            self.process = psutil.Process()
            self.preview_info = [tk.StringVar(value="—"), tk.StringVar(value="—")]
            self.preview_title = tk.StringVar(value="Выберите изображение для сравнения")
            self.decision = tk.StringVar(value="Результат можно одобрить после сжатия.")
            self.selection_info = tk.StringVar(value="Выбрано для обработки: 0")
            self.summary = tk.StringVar(value="Одобрено 0 из 0")
            style = ttk.Style(root)
            outer = ttk.Frame(root, padding=12)
            outer.grid(row=0, column=0, sticky="nsew")
            root.columnconfigure(0, weight=1)
            root.rowconfigure(0, weight=1)
            outer.columnconfigure(0, weight=1)
            outer.rowconfigure(2, weight=1)

            self._build_document_controls(outer)
            self._build_workspace(outer, style, root)
            self._build_status_bar(outer)

            for var in (self.query, self.kind, self.state, self.minimum):
                var.trace_add("write", lambda *_: self.refresh())
            self.emit("Программа запущена. Версия 2.2. Журнал: " + str(self.log_path))
            root.report_callback_exception = self.callback_error
            root.bind("<Configure>", self.resize_labels, add="+")
            root.after(100, self.poll)
            root.after(120, self.initial_split)
            self.update_memory()
            self.refresh()

        def _build_document_controls(self, outer):
            bar = ttk.Frame(outer, padding=(0, 0, 0, 4))
            bar.grid(row=0, column=0, sticky="ew")
            bar.columnconfigure(0, weight=1)
            self.file_label = ttk.Label(bar, textvariable=self.path, width=1)
            self.file_label.grid(row=0, column=0, sticky="ew")
            self.backup_label = ttk.Label(bar, textvariable=self.backup_status)
            self.backup_label.grid(row=0, column=1, sticky="e", padx=(8, 0))
            self.open_button = ctk.CTkButton(bar, text="Выбрать Word-файл…", command=self.open_file)
            self.open_button.grid(row=0, column=2, padx=(8, 0), sticky="e")

            filters = self.filters = ttk.Frame(outer, padding=(0, 0, 0, 4))
            filters.grid(row=1, column=0, sticky="ew")
            filters.columnconfigure(1, weight=1)
            ttk.Label(filters, text="Найти:").grid(row=0, column=0, padx=(0, 6))
            self.search_entry = ctk.CTkEntry(filters, textvariable=self.query, width=160)
            self.search_entry.grid(row=0, column=1, sticky="ew", padx=(0, 10))
            self.kind_combo = ttk.Combobox(filters, textvariable=self.kind,
                values=["Все форматы", "JPG", "PNG"], state="readonly", width=12)
            self.kind_combo.grid(row=0, column=2, padx=(0, 8))
            ttk.Combobox(filters, textvariable=self.state, values=["Все результаты", "Нужна проверка", "Одобрены",
                "Оставлен оригинал", "Без результата", "Ошибки"], state="readonly", width=20).grid(row=0, column=3, padx=(0, 10))
            ttk.Label(filters, text="От КБ:").grid(row=0, column=4, padx=(0, 5))
            ctk.CTkEntry(filters, textvariable=self.minimum, width=65).grid(row=0, column=5)

        def _build_workspace(self, outer, style, root):
            self.main_split = ttk.Panedwindow(outer, orient="vertical")
            self.main_split.grid(row=2, column=0, sticky="nsew")
            table = self.table = ttk.Frame(self.main_split)
            self.table_sash = None
            table.rowconfigure(0, weight=1)
            table.columnconfigure(0, weight=1)
            self.main_split.add(table, weight=1)
            columns = ("checked", "name", "original", "result", "saving", "decision")
            self.tree = ttk.Treeview(table, columns=columns, show="headings", selectmode="browse", height=7)
            self.headings = dict(zip(columns, ["☐", "Изображение", "До", "После", "Экономия", "Решение"]))
            for key, width in zip(columns, [48, 280, 100, 100, 95, 190]):
                self.tree.heading(key, text=self.headings[key], command=self.toggle_visible if key == "checked" else lambda k=key: self.sort(k))
                self.tree.column(key, width=width, minwidth=40, stretch=key in {"name", "decision"},
                                 anchor="center" if key == "checked" else "e" if key in {"original", "result", "saving"} else "w")
            self.tree.grid(row=0, column=0, sticky="nsew")
            sy = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
            sy.grid(row=0, column=1, sticky="ns")
            sx = ttk.Scrollbar(table, orient="horizontal", command=self.tree.xview)
            sx.grid(row=1, column=0, sticky="ew")
            self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
            self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)
            self.tree.bind("<Button-1>", self.click_check)
            self.tree.bind("<space>", self.toggle_current)
            self.tree.bind("<Control-a>", lambda _: self.check_visible(True))
            self.tree.bind("<Control-A>", lambda _: self.check_visible(True))
            for key in ("Up", "Down", "Left", "Right"):
                self.tree.bind(f"<{key}>", self.arrow_key)
                root.bind(f"<{key}>", self.arrow_key, add="+")

            body = ttk.Frame(self.main_split, padding=(0, 3, 0, 0))
            self.main_split.add(body, weight=3)
            body.rowconfigure(0, weight=1)
            body.columnconfigure(0, weight=1)
            canvas_bg = style.lookup("TFrame", "background") or root.cget("background")
            self._build_comparison(body, canvas_bg)
            self._build_settings(body, canvas_bg)

        def _build_comparison(self, body, canvas_bg):
            comparison = ttk.Frame(body)
            comparison.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
            comparison.columnconfigure(0, weight=1)
            comparison.rowconfigure(1, weight=1)
            compare_bar = ttk.Frame(comparison)
            compare_bar.grid(row=0, column=0, sticky="ew", pady=(0, 3))
            compare_bar.columnconfigure(0, weight=1)
            self.preview_label = ttk.Label(compare_bar, textvariable=self.preview_title, width=1)
            self.preview_label.grid(row=0, column=0, sticky="ew")
            ctk.CTkCheckBox(compare_bar, text="Общий", variable=self.sync, width=70,
                            command=self.sync_changed).grid(row=0, column=1, padx=(4, 0))
            ctk.CTkCheckBox(compare_bar, text="Компенсация", variable=self.compensate_zoom, width=105,
                            command=lambda: self.preview(preserve=True)).grid(row=0, column=2, padx=(4, 0))
            ttk.Label(compare_bar, textvariable=self.memory_info).grid(row=0, column=3, padx=(6, 0))
            options_button = ttk.Menubutton(compare_bar, text="Просмотр ▾", width=9)
            options_button.grid(row=0, column=4, padx=(6, 0))
            options_menu = tk.Menu(options_button, tearoff=False)
            options_menu.add_checkbutton(label="Шаг колеса ×1,2", variable=self.regular_zoom_step)
            options_menu.add_checkbutton(label="Лимит 40 Мп", variable=self.limit_preview,
                                         command=lambda: self.preview(preserve=True))
            options_menu.add_separator()
            options_menu.add_command(label="Справка по выбору", command=lambda: messagebox.showinfo(
                "Выбор изображений", "Флажки — для сжатия. Нажмите строку для сравнения. Пробел переключает флажок; Ctrl+A отмечает видимые строки, Shift выбирает диапазон."))
            options_button.configure(menu=options_menu)
            self.table_button = ctk.CTkButton(compare_bar, text="Список ▴", width=70, command=self.toggle_table)
            self.table_button.grid(row=0, column=5, padx=(6, 0))
            self.settings_button = ctk.CTkButton(compare_bar, text="Настройки ▸", width=90, command=self.toggle_settings)
            self.settings_button.grid(row=0, column=6, padx=(6, 0))
            previews = ttk.Frame(comparison)
            previews.grid(row=1, column=0, sticky="nsew")
            previews.rowconfigure(0, weight=1)
            self.canvases = []
            for col, title in enumerate(["Оригинал", "Результат"]):
                frame = ttk.Frame(previews, padding=3, relief="groove", borderwidth=1)
                frame.grid(row=0, column=col, sticky="nsew", padx=(0, 5) if col == 0 else (5, 0))
                previews.columnconfigure(col, weight=1, uniform="preview")
                frame.columnconfigure(0, weight=1)
                frame.rowconfigure(2, weight=1)
                header = ttk.Frame(frame)
                header.grid(row=0, column=0, columnspan=2, sticky="ew")
                ttk.Label(header, text=title).pack(side="left")
                controls = ttk.Frame(header)
                controls.pack(side="right")
                ctk.CTkButton(controls, text="−", width=32, height=24, command=lambda i=col: self.step_zoom(i, -1)).pack(side="left")
                zoom = ttk.Combobox(controls, textvariable=self.zooms[col], values=ZOOMS, width=9, state="readonly")
                zoom.pack(side="left", padx=4)
                zoom.bind("<<ComboboxSelected>>", lambda _, i=col: self.change_zoom(i))
                ctk.CTkButton(controls, text="+", width=32, height=24, command=lambda i=col: self.step_zoom(i, 1)).pack(side="left")
                ttk.Label(frame, textvariable=self.preview_info[col], wraplength=320).grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 2))
                canvas = tk.Canvas(frame, background=canvas_bg, height=230, width=220, highlightthickness=0)
                canvas.grid(row=2, column=0, sticky="nsew")
                sy = ttk.Scrollbar(frame, orient="vertical", command=lambda *a, i=col: self.pan(i, "y", *a))
                sy.grid(row=2, column=1, sticky="ns")
                sx = ttk.Scrollbar(frame, orient="horizontal", command=lambda *a, i=col: self.pan(i, "x", *a))
                sx.grid(row=3, column=0, sticky="ew")
                canvas.configure(xscrollcommand=sx.set, yscrollcommand=sy.set)
                canvas.bind("<Control-MouseWheel>", lambda e, i=col: self.wheel_zoom(e, i))
                canvas.bind("<Control-Button-4>", lambda e, i=col: self.wheel_zoom(e, i, 1))
                canvas.bind("<Control-Button-5>", lambda e, i=col: self.wheel_zoom(e, i, -1))
                canvas.bind("<MouseWheel>", lambda e, i=col: self.wheel_zoom(e, i))
                canvas.bind("<Button-4>", lambda e, i=col: self.wheel_zoom(e, i, 1))
                canvas.bind("<Button-5>", lambda e, i=col: self.wheel_zoom(e, i, -1))
                canvas.bind("<ButtonPress-1>", lambda e, i=col: self.start_drag(e, i))
                canvas.bind("<B1-Motion>", lambda e, i=col: self.drag_preview(e, i))
                canvas.bind("<ButtonRelease-1>", lambda e, i=col: self.end_drag(e, i))
                canvas.bind("<Configure>", self.resize_preview)
                self.canvases.append(canvas)
            decisions = ttk.Frame(comparison)
            decisions.grid(row=2, column=0, sticky="ew", pady=(3, 0))
            self.decision_label = ttk.Label(decisions, textvariable=self.decision, wraplength=700)
            self.decision_label.pack(anchor="w", pady=(0, 2))
            decision_buttons = ttk.Frame(decisions)
            decision_buttons.pack(fill="x")
            self.yes_button = ctk.CTkButton(decision_buttons, text="✓ Одобрить результат", command=lambda: self.approve(True))
            self.yes_button.pack(side="left")
            self.no_button = ctk.CTkButton(decision_buttons, text="Оставить оригинал", command=lambda: self.approve(False))
            self.no_button.pack(side="left", padx=6)
            self.bulk_button = ttk.Menubutton(decision_buttons, text="Для отмеченных ▾")
            self.bulk_button.pack(side="right")
            self.bulk_menu = tk.Menu(self.bulk_button, tearoff=False)
            self.bulk_menu.add_command(label="Одобрить подходящие результаты", command=lambda: self.approve_checked(True))
            self.bulk_menu.add_command(label="Оставить оригиналы", command=lambda: self.approve_checked(False))
            self.bulk_button.configure(menu=self.bulk_menu)

        def _build_settings(self, body, canvas_bg):
            sidebar = self.sidebar = ttk.Frame(body, width=280)
            sidebar.grid(row=0, column=1, sticky="ns")
            sidebar.grid_propagate(False)
            sidebar.rowconfigure(0, weight=1)
            sidebar.columnconfigure(0, weight=1)
            self.settings_canvas = tk.Canvas(sidebar, highlightthickness=0, width=260, background=canvas_bg)
            self.settings_canvas.grid(row=0, column=0, sticky="nsew")
            settings_scroll = ttk.Scrollbar(sidebar, orient="vertical", command=self.settings_canvas.yview)
            settings_scroll.grid(row=0, column=1, sticky="ns")
            self.settings_canvas.configure(yscrollcommand=settings_scroll.set)
            settings = ttk.Frame(self.settings_canvas, padding=(3, 0, 5, 3))
            settings_window = self.settings_canvas.create_window(0, 0, window=settings, anchor="nw")
            settings.bind("<Configure>", self.update_settings_scrollregion)
            def resize_settings(event):
                self.settings_canvas.itemconfigure(settings_window, width=event.width)
                self.update_settings_scrollregion()
            self.settings_canvas.bind("<Configure>", resize_settings)
            ttk.Label(settings, text="Настройки сжатия").pack(anchor="w", pady=(0, 5))
            quality_bar = ttk.Frame(settings)
            quality_bar.pack(fill="x")
            ttk.Label(quality_bar, text="Качество JPG").pack(side="left")
            ttk.Label(quality_bar, textvariable=self.quality_label).pack(side="right")
            self.control(ctk.CTkSlider(settings, variable=self.quality, from_=1, to=95, command=self.quality_changed)).pack(fill="x", pady=(4, 0))
            ttk.Label(settings, text="Меньше файл ↔ выше качество").pack(anchor="w", pady=(0, 6))
            preset = self.control(ttk.Combobox(settings, textvariable=self.profile, values=list(PROFILES), state="readonly"), "readonly")
            preset.pack(fill="x", pady=(0, 5))
            preset.bind("<<ComboboxSelected>>", lambda _: self.use_preset())
            ttk.Label(settings, text="Максимальная сторона").pack(anchor="w", pady=(0, 5))
            self.control(ttk.Combobox(settings, textvariable=self.edge, values=["Не уменьшать", "2560", "1920", "1280", "960"], state="readonly"), "readonly").pack(fill="x", pady=(0, 4))
            png = self.collapsible(settings, "Настройки PNG")
            ttk.Label(png, text="Уровень без потерь (0–9)").pack(anchor="w", pady=(0, 4))
            level = self.control(ttk.Combobox(png, textvariable=self.png_level, values=list(range(10)), state="readonly"), "readonly")
            level.pack(fill="x", pady=(0, 4))
            self.png_controls.append(level)
            ttk.Label(png, text="Цвета").pack(anchor="w", pady=(0, 4))
            mode = self.control(ttk.Combobox(png, textvariable=self.png_mode, values=list(PNG_MODES), state="readonly"), "readonly")
            mode.pack(fill="x")
            self.png_controls.append(mode)
            ttk.Label(png, text="Уменьшение палитры меняет цвета с потерями.", wraplength=235).pack(anchor="w", pady=(6, 0))
            experimental = self.collapsible(settings, "Экспериментальные")
            self.control(ctk.CTkCheckBox(experimental, text="PNG → JPG (с потерями)", variable=self.convert_png, command=self.update_actions)).pack(anchor="w")
            self.background_button = self.control(ctk.CTkButton(experimental, text="Фон прозрачности…", command=self.choose_background))
            self.background_button.pack(fill="x", pady=(7, 3))
            ttk.Label(experimental, textvariable=self.jpeg_background).pack(anchor="w")
            ttk.Label(experimental, text="Качество — слайдер JPG. Уровень и палитра PNG не применяются.", wraplength=235).pack(anchor="w", pady=(6, 0))
            ttk.Label(settings, text="Настройки применятся при следующем сжатии.", wraplength=235).pack(anchor="w", pady=(8, 0))
            self.bind_settings_wheel(self.settings_canvas)
            processing = ttk.Frame(sidebar, padding=(3, 5, 5, 0))
            processing.grid(row=1, column=0, columnspan=2, sticky="ew")
            ttk.Label(processing, textvariable=self.selection_info, wraplength=255).pack(anchor="w", pady=(0, 6))
            self.compress_button = ctk.CTkButton(processing, text="Сжать выбранные · 0", command=self.compress)
            self.compress_button.pack(fill="x")
            ttk.Label(processing, text="Повторное сжатие сбросит их одобрение.", wraplength=255).pack(anchor="w", pady=(5, 0))

        def _build_status_bar(self, outer):
            status_bar = ttk.Frame(outer, padding=(0, 4, 0, 0))
            status_bar.grid(row=3, column=0, sticky="ew")
            status_bar.columnconfigure(0, weight=1)
            self.progress = ttk.Progressbar(status_bar, mode="indeterminate")
            self.progress.grid(row=0, column=0, columnspan=4, sticky="ew", pady=(0, 3))
            self.progress.grid_remove()
            self.status_label = ttk.Label(status_bar, textvariable=self.status, width=1)
            self.status_label.grid(row=1, column=0, sticky="ew")
            ttk.Label(status_bar, textvariable=self.summary).grid(row=1, column=1, padx=(8, 0))
            self.log_button = ctk.CTkButton(status_bar, text="Журнал ▾", width=90, command=self.toggle_log)
            self.log_button.grid(row=1, column=2, padx=(8, 0))
            self.commit_button = ctk.CTkButton(status_bar, text="Сохранить копию · 0 изменений", command=self.commit)
            self.commit_button.grid(row=1, column=3, padx=(8, 0))
            self.logs_frame = ttk.Frame(outer, padding=(0, 8, 0, 0))
            self.logs_frame.columnconfigure(0, weight=1)
            ttk.Label(self.logs_frame, text=f"Автоматический журнал: {self.log_path}", wraplength=900).grid(row=0, column=0, sticky="w")
            ctk.CTkButton(self.logs_frame, text="Сохранить журнал как…", command=self.save_log).grid(row=0, column=1, sticky="e", padx=(8, 0))
            from tkinter.scrolledtext import ScrolledText
            self.log_text = ScrolledText(self.logs_frame, height=6, wrap="word", state="disabled")
            self.log_text.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        def control(self, widget, normal_state="normal"):
            self.input_controls.append((widget, normal_state))
            return widget

        def update_memory(self):
            try:
                self.memory_info.set(f"Память: {size_text(self.process.memory_info().rss)}")
            except (psutil.Error, OSError):
                self.memory_info.set("Память: —")
            self.root.after(2000, self.update_memory)

        def toggle_settings(self):
            if self.sidebar.winfo_manager():
                self.sidebar.grid_remove()
                self.settings_button.configure(text="Настройки ◂")
            else:
                self.sidebar.grid()
                self.settings_button.configure(text="Настройки ▸")

        def toggle_table(self):
            if str(self.table) in self.main_split.panes():
                self.table_sash = self.main_split.sashpos(0)
                self.main_split.forget(self.table)
                self.filters.grid_remove()
                self.table_button.configure(text="Список ▾")
                self.canvases[0].focus_set()
            else:
                self.filters.grid()
                self.main_split.insert(0, self.table, weight=1)
                self.table_button.configure(text="Список ▴")
                self.root.after_idle(self.restore_table_sash)

        def restore_table_sash(self):
            if self.table_sash is not None and str(self.table) in self.main_split.panes():
                self.main_split.sashpos(0, self.table_sash)

        def bind_settings_wheel(self, widget):
            # Bind the actual Tk children of CustomTkinter controls as well.
            if not isinstance(widget, ctk.CTkBaseClass):
                widget.bind("<MouseWheel>", self.scroll_settings, add="+")
                widget.bind("<Button-4>", self.scroll_settings, add="+")
                widget.bind("<Button-5>", self.scroll_settings, add="+")
            for child in widget.winfo_children():
                self.bind_settings_wheel(child)

        def update_settings_scrollregion(self, _event=None):
            canvas = self.settings_canvas
            bounds = canvas.bbox("all")
            if not bounds:
                return
            height = max(bounds[3], canvas.winfo_height())
            canvas.configure(scrollregion=(0, 0, bounds[2], height))
            if bounds[3] <= canvas.winfo_height():
                canvas.yview_moveto(0)

        def scroll_settings(self, event):
            if event.num == 4:
                steps = -1
            elif event.num == 5:
                steps = 1
            elif event.delta:
                steps = -(1 if event.delta > 0 else -1) * max(1, abs(event.delta) // 120)
            else:
                return "break"
            self.settings_canvas.yview_scroll(steps, "units")
            return "break"

        def collapsible(self, parent, title):
            container = ttk.Frame(parent)
            container.pack(fill="x", pady=(1, 2))
            body = ttk.Frame(container, padding=(3, 3, 0, 3))
            def toggle():
                if body.winfo_manager():
                    body.pack_forget()
                    button.configure(text="▸ " + title)
                else:
                    body.pack(fill="x")
                    button.configure(text="▾ " + title)
            button = ctk.CTkButton(container, text="▸ " + title, command=toggle)
            button.pack(fill="x")
            return body

        def initial_split(self):
            if len(self.main_split.panes()) > 1 and self.main_split.winfo_height() > 200:
                self.main_split.sashpos(0, min(235, round(self.main_split.winfo_height() * .29)))

        def resize_labels(self, event):
            if event.widget is not self.root:
                return
            self.decision_label.configure(wraplength=max(300, event.width - 350))

        def quality_changed(self, value):
            quality = round(float(value))
            self.quality_label.set(f"{quality} / 95")
            self.profile.set(next((name for name, q in PROFILES.items() if q == quality), "Вручную"))

        def toggle_log(self):
            if self.logs_frame.winfo_manager():
                self.logs_frame.grid_remove()
                self.log_button.configure(text="Журнал ▾")
            else:
                self.logs_frame.grid(row=4, column=0, sticky="ew")
                self.log_button.configure(text="Журнал ▴")

        def current_picture(self):
            return self.pictures[self.current] if self.current is not None and 0 <= self.current < len(self.pictures) else None

        def can_approve(self, p):
            return p is not None and p.result is not None and len(p.result) < len(p.original)

        def decision_text(self, index):
            p = self.pictures[index]
            if p.approved:
                return "✓ Одобрено"
            if index in self.kept:
                return "Оставлен оригинал"
            if p.note.startswith("Ошибка:"):
                return "Ошибка сжатия"
            if p.result is not None:
                return "Проверить" if self.can_approve(p) else "Размер не уменьшился"
            return p.note

        def update_actions(self):
            checked = self.checked.intersection(range(len(self.pictures)))
            visible = {int(i) for i in self.tree.get_children()}
            hidden = len(checked - visible)
            self.selection_info.set(f"Выбрано для обработки: {len(checked)}" + (f" (скрыто фильтром: {hidden})" if hidden else ""))
            self.compress_button.configure(text=f"Сжать выбранные · {len(checked)}", state="normal" if checked and not self.busy else "disabled")
            approved = [p for p in self.pictures if p.approved and self.can_approve(p)]
            savings = sum(len(p.original)-len(p.result) for p in approved)
            self.summary.set(f"Одобрено {len(approved)} из {len(self.pictures)} · экономия изображений: {size_text(savings)}")
            count = len(approved)
            noun = "изменение" if count % 10 == 1 and count % 100 != 11 else "изменения" if count % 10 in {2, 3, 4} and count % 100 not in {12, 13, 14} else "изменений"
            self.commit_button.configure(text=f"Сохранить копию · {count} {noun}", state="normal" if count and not self.busy else "disabled")
            p = self.current_picture()
            self.yes_button.configure(state="normal" if self.can_approve(p) and not p.approved and not self.busy else "disabled")
            self.no_button.configure(state="normal" if p is not None and p.result is not None and self.current not in self.kept and not self.busy else "disabled")
            self.bulk_button.configure(state="normal" if checked and not self.busy else "disabled")
            self.open_button.configure(state="disabled" if self.busy else "normal")
            if p is None:
                decision = "Выберите строку для сравнения и решения по результату."
            elif p.approved:
                decision = "✓ Одобрен — в отдельный DOCX попадёт результат."
            elif self.current in self.kept:
                decision = "Оставлен оригинал — результат не попадёт в файл."
            elif p.note.startswith("Ошибка:"):
                decision = p.note
            elif p.result is None:
                decision = "Результата пока нет. Отметьте изображение флажком и нажмите «Сжать выбранные»."
            elif not self.can_approve(p):
                decision = "Размер не уменьшился — при сохранении останется оригинал."
            else:
                decision = "Результат ещё не одобрен — при сохранении останется оригинал."
            self.decision.set(decision)
            for widget, normal_state in self.input_controls:
                widget.configure(state="disabled" if self.busy else normal_state)
            for widget in self.png_controls:
                widget.configure(state="disabled" if self.busy or self.convert_png.get() else "readonly")
            self.background_button.configure(state="normal" if self.convert_png.get() and not self.busy else "disabled")
            for key, label in self.headings.items():
                if key == "checked":
                    all_checked = bool(visible) and visible.issubset(checked)
                    self.tree.heading(key, text="☑" if all_checked else "☐")
                else:
                    self.tree.heading(key, text=label + ((" ↓" if self.descending else " ↑") if key == self.sort_key else ""))

        def on_tree_select(self, _event=None):
            if self.refreshing:
                return
            rows = self.tree.selection()
            if rows:
                self.current = int(rows[0])
            self.update_actions()
            self.preview()

        def arrow_key(self, event):
            if event.widget not in (self.root, self.tree, *self.canvases) or event.state & 0xD:
                return
            rows = list(self.tree.get_children())
            if event.keysym in ("Up", "Down"):
                if rows:
                    position = rows.index(str(self.current)) if str(self.current) in rows else 0
                    position = max(0, min(len(rows) - 1, position + (-1 if event.keysym == "Up" else 1)))
                    row = rows[position]
                    if str(self.current) != row:
                        self.tree.selection_set(row)
                        self.tree.focus(row)
                        self.tree.see(row)
                        self.on_tree_select()
            elif not self.busy:
                picture = self.current_picture()
                if event.keysym == "Left" and self.can_approve(picture) and not picture.approved:
                    self.approve(True)
                elif event.keysym == "Right" and picture is not None and picture.result is not None and self.current not in self.kept:
                    self.approve(False)
            return "break"

        def check_visible(self, value):
            if self.busy:
                return "break"
            visible = {int(i) for i in self.tree.get_children()}
            if value:
                self.checked.update(visible)
            else:
                self.checked.difference_update(visible)
            self.refresh()
            return "break"

        def toggle_visible(self):
            visible = {int(i) for i in self.tree.get_children()}
            self.check_visible(not visible.issubset(self.checked))

        def toggle_current(self, _event=None):
            if not self.busy and self.current is not None:
                self.toggle_checked(self.current)
            return "break"

        def toggle_checked(self, index):
            if index in self.checked:
                self.checked.remove(index)
            else:
                self.checked.add(index)
            self.refresh()

        def approve_checked(self, value):
            if self.busy:
                return
            for index in sorted(self.checked):
                if index < len(self.pictures):
                    self.set_approved(index, value)
            self.refresh()
            self.status.set("Решение применено к отмеченным изображениям; одобряются только уменьшенные результаты.")

        def use_preset(self):
            value = PROFILES.get(self.profile.get(), round(self.quality.get()))
            self.quality.set(value)
            self.quality_label.set(f"{value} / 95")

        def choose_background(self):
            from tkinter import colorchooser
            color = colorchooser.askcolor(color=self.jpeg_background.get(), title="Фон для прозрачных областей PNG → JPG")[1]
            if color:
                self.jpeg_background.set(color)

        def pan(self, index, axis, *args):
            for i in ([0, 1] if self.sync.get() else [index]):
                canvas = self.canvases[i]
                getattr(canvas, axis + "view")(*args)
                self.render_preview_canvas(i)

        def start_drag(self, event, index):
            if not getattr(self.canvases[index], "preview_bounds", None):
                return
            self.canvases[index].focus_set()
            self.drag_canvases = [self.canvases[i] for i in ([0, 1] if self.sync.get() else [index])]
            for canvas in self.drag_canvases:
                canvas.scan_mark(event.x, event.y)
            self.canvases[index].configure(cursor="fleur")

        def drag_preview(self, event, index):
            for canvas in getattr(self, "drag_canvases", []):
                canvas.scan_dragto(event.x, event.y, gain=1)
                self.render_preview_canvas(self.canvases.index(canvas))

        def end_drag(self, event, index):
            self.drag_canvases = []
            self.canvases[index].configure(cursor="")

        def sync_changed(self):
            if self.sync.get():
                self.zooms[1].set(self.zooms[0].get())
            self.preview(preserve=True)

        def change_zoom(self, index, anchor=None):
            if self.sync.get():
                self.zooms[1-index].set(self.zooms[index].get())
            self.preview(preserve=True, anchor=anchor)

        def step_zoom(self, index, direction, anchor=None, regular=False):
            value = self.zooms[index].get()
            if value == "Вписать":
                canvas = self.canvases[index]
                value = f"{getattr(canvas, 'scale_percent', 100):.0f}%"
            current = float(value.rstrip("%"))
            if regular:
                new = min(800, max(10, round(current * (1.2 if direction > 0 else 1 / 1.2))))
            else:
                levels = [10, 25, 50, 75, 100, 150, 200, 400, 800]
                choices = [v for v in levels if (v > current + 0.5 if direction > 0 else v < current - 0.5)]
                new = (min(choices) if direction > 0 else max(choices)) if choices else (800 if direction > 0 else 10)
            self.zooms[index].set(f"{new}%")
            self.change_zoom(index, anchor=anchor)

        def wheel_zoom(self, event, index, direction=None):
            if direction is not None or event.delta:
                self.step_zoom(index, direction if direction is not None else (1 if event.delta > 0 else -1),
                               anchor=(index, event.x, event.y), regular=self.regular_zoom_step.get())
            return "break"

        def resize_preview(self, _event=None):
            if self.zoom_job:
                self.root.after_cancel(self.zoom_job)
            self.zoom_job = self.root.after(180, self.finish_resize)

        def finish_resize(self):
            self.zoom_job = None
            self.preview(preserve=True)

        def emit(self, message, level=logging.INFO):
            self.logger.log(level, message)
            self.events.put(("log", f"{datetime.now():%H:%M:%S} [{logging.getLevelName(level)}] {message}", None))

        def callback_error(self, kind, value, tb):
            self.emit("Ошибка интерфейса:\n" + "".join(traceback.format_exception(kind, value, tb)), logging.ERROR)
            messagebox.showerror("Ошибка интерфейса", f"{value}\nПодробности в журнале операций.")

        def save_log(self):
            filename = filedialog.asksaveasfilename(title="Сохранить журнал", defaultextension=".log", filetypes=[("Журнал", "*.log"), ("Текст", "*.txt")])
            if not filename:
                return
            try:
                output = Path(filename)
                if output.suffix.lower() not in {".log", ".txt"}:
                    raise ValueError("Используйте расширение .log или .txt.")
                for handler in self.logger.handlers:
                    handler.flush()
                with self.log_path.open("rb") as src, output.open("xb") as dst:
                    shutil.copyfileobj(src, dst)
                self.emit(f"Копия журнала сохранена: {output}")
            except Exception as exc:
                messagebox.showerror("Журнал", str(exc))

        def run(self, work, done, total=None):
            if self.busy:
                return
            self.busy = True
            self.update_actions()
            self.progress.grid()
            self.progress.configure(mode="determinate" if total is not None else "indeterminate", value=0, maximum=total or 100)
            if total is None:
                self.progress.start(15)
            def worker():
                try:
                    self.events.put((done, work(), None))
                except Exception as exc:
                    self.emit(traceback.format_exc(), logging.ERROR)
                    self.events.put((done, None, str(exc)))
            threading.Thread(target=worker, daemon=True).start()

        def poll(self):
            self.root.after(100, self.poll)
            for _ in range(200):
                try:
                    done, result, error = self.events.get_nowait()
                except queue.Empty:
                    break
                if done == "log":
                    self.log_text.configure(state="normal")
                    self.log_text.insert("end", result + "\n")
                    self.log_text.see("end")
                    self.log_text.configure(state="disabled")
                    continue
                if done == "item":
                    i, data, error, completed, total = result
                    p = self.pictures[i]
                    p.approved = False
                    p.result = data
                    p.note = ("Ошибка: " + error) if error else ("Готово; проверьте" if len(data) < len(p.original) else "Размер не уменьшился")
                    self.progress.configure(value=completed)
                    self.status.set(f"Обработано {completed}/{total}: {Path(p.name).name}")
                    self.refresh()
                    continue
                self.busy = False
                self.progress.stop()
                self.progress.grid_remove()
                if error:
                    self.status.set("Операция не выполнена. Исходный файл не изменён.")
                    messagebox.showerror("Ошибка", error)
                else:
                    done(result)
                self.update_actions()

        def open_file(self):
            if self.busy:
                return
            if self.dirty and any(p.result is not None for p in self.pictures):
                if not messagebox.askyesno("Открыть другой файл?", "Несохранённые результаты сжатия будут закрыты. Продолжить?"):
                    return
            filename = filedialog.askopenfilename(filetypes=[("Word DOCX", "*.docx")])
            if not filename:
                return
            source = Path(filename).resolve()
            if source.suffix.lower() != ".docx":
                messagebox.showerror("Формат", "Поддерживается .docx. Старый .doc сначала сохраните из Word как .docx.")
                return
            self.status.set("Создание отдельной резервной копии и чтение изображений…")
            self.emit(f"Открытие документа: {source}")
            def work():
                backup = make_backup(source)
                self.emit(f"Резервная копия создана: {backup}")
                return backup, inspect_document(backup, self.emit)
            def done(result):
                self.source, self.backup, self.pictures = source, result[0], result[1]
                self.checked.clear()
                self.check_anchor = None
                self.kept.clear()
                self.current = None
                self.dirty = False
                self.preview_cache_key = None
                self.path.set(f"{source.name} · {size_text(self.backup.stat().st_size)}")
                self.backup_status.set("✓ Резервная копия создана в папке backups")
                self.open_button.configure(text="Выбрать другой файл…")
                self.query.set("")
                self.minimum.set("0")
                self.kind.set("Все форматы")
                self.state.set("Все результаты")
                self.refresh()
                self.preview()
                self.status.set(f"Изображений JPG/PNG: {len(self.pictures)}. Резервная копия: {self.backup}")
                self.emit(f"Документ загружен. Доступных изображений: {len(self.pictures)}")
                if not self.pictures:
                    messagebox.showinfo("Изображения", "Доступных JPG/PNG нет. Другие форматы, анимация и повреждённые картинки пропускаются.")
            self.run(work, done)

        def visible(self, p, index=None):
            try:
                minimum = max(0, float(self.minimum.get().replace(",", "."))) * 1024
            except ValueError:
                minimum = 0
            if index is None:
                index = next((i for i, item in enumerate(self.pictures) if item is p), None)
            return (self.query.get().lower() in p.name.lower()
                    and (self.kind.get() == "Все форматы" or p.format == ("JPEG" if self.kind.get() == "JPG" else self.kind.get()))
                    and len(p.original) >= minimum
                    and (self.state.get() == "Все результаты"
                         or self.state.get() == "Одобрены" and p.approved
                         or self.state.get() == "Нужна проверка" and p.result is not None and not p.approved and index not in self.kept
                         or self.state.get() == "Оставлен оригинал" and index in self.kept
                         or self.state.get() == "Без результата" and p.result is None
                         or self.state.get() == "Ошибки" and p.note.startswith("Ошибка:")))

        def sort(self, key):
            self.descending = not self.descending if key == self.sort_key else key in {"original", "result", "saving"}
            self.sort_key = key
            self.refresh()

        def refresh(self):
            old_current = self.current
            yview = self.tree.yview()
            def sort_value(index):
                p = self.pictures[index]
                return {"checked": index in self.checked, "name": p.name, "original": len(p.original),
                        "result": len(p.result) if p.result is not None else -1,
                        "saving": (1 - len(p.result) / len(p.original)) if p.result else -1,
                        "decision": self.decision_text(index)}[self.sort_key]
            indices = sorted((i for i, p in enumerate(self.pictures) if self.visible(p, i)), key=sort_value, reverse=self.descending)
            self.refreshing = True
            self.tree.delete(*self.tree.get_children())
            for i in indices:
                p = self.pictures[i]
                saving = f"{100 * (1 - len(p.result) / len(p.original)):.1f}%" if p.result else "—"
                display_format = f"{p.format}→{p.output_format}" if p.output_format != p.format else p.format
                self.tree.insert("", "end", iid=str(i), values=("☑" if i in self.checked else "☐",
                                 f"{Path(p.name).name} · {display_format}", size_text(len(p.original)),
                                 size_text(len(p.result)) if p.result else "—", saving, self.decision_text(i)))
            if self.current not in indices:
                self.current = indices[0] if indices else None
            if self.current is not None:
                self.tree.selection_set(str(self.current))
                self.tree.focus(str(self.current))
            if yview:
                self.tree.yview_moveto(yview[0])
            self.refreshing = False
            self.update_actions()
            self.preview(preserve=old_current == self.current)

        def selected(self):
            return [self.current] if self.current is not None else []

        def click_check(self, event):
            if self.busy or self.tree.identify_region(event.x, event.y) != "cell":
                return
            row = self.tree.identify_row(event.y)
            if row and self.tree.identify_column(event.x) == "#1":
                self.tree.focus_set()
                index = int(row)
                rows = list(self.tree.get_children())
                anchor = getattr(self, "check_anchor", None)
                if event.state & 0x0001 and str(anchor) in rows:
                    start, end = sorted((rows.index(str(anchor)), rows.index(row)))
                    indices = {int(item) for item in rows[start:end + 1]}
                    if anchor in self.checked:
                        self.checked.update(indices)
                    else:
                        self.checked.difference_update(indices)
                    self.refresh()
                else:
                    self.toggle_checked(index)
                    self.check_anchor = index
                return "break"

        def set_approved(self, index, value):
            p = self.pictures[index]
            old = p.approved
            if not value:
                p.approved = False
                if p.result is not None:
                    self.kept.add(index)
                    self.dirty = True
                    self.emit(f"Оставлен оригинал: {p.name}")
            elif self.can_approve(p):
                p.approved = True
                self.kept.discard(index)
            if old != p.approved:
                self.dirty = True
                self.emit(f"{'Одобрено' if p.approved else 'Одобрение снято'}: {p.name}")

        def approve(self, value):
            if self.busy:
                return
            rows = list(self.tree.get_children())
            current = self.current
            position = rows.index(str(current)) if str(current) in rows else -1
            for i in self.selected():
                self.set_approved(i, value)
            if position >= 0 and self.pictures[current].result is not None and (not value or self.pictures[current].approved):
                self.current = next((int(row) for row in rows[position + 1:]
                                     if self.visible(self.pictures[int(row)], int(row))), current)
            self.refresh()
            if self.current is not None:
                self.tree.see(str(self.current))
            count = sum(p.approved for p in self.pictures)
            self.status.set(f"Одобрено: {count}. Одобрить можно только результаты, которые меньше оригинала.")

        def compress(self):
            if self.busy:
                return
            indices = sorted(self.checked.intersection(range(len(self.pictures))))
            if not indices:
                messagebox.showinfo("Выбор", "Отметьте флажками изображения для обработки. Нажатие строки открывает сравнение.")
                return
            quality = round(self.quality.get())
            png_level = self.png_level.get()
            png_colors = PNG_MODES[self.png_mode.get()]
            convert_png = self.convert_png.get()
            background = self.jpeg_background.get()
            edge = 0 if self.edge.get() == "Не уменьшать" else int(self.edge.get())
            self.status.set(f"Сжатие выбранных изображений: {len(indices)}…")
            self.emit(f"Начато сжатие: {len(indices)} изображений; качество JPG={quality}; PNG уровень={png_level}, цветов={png_colors or 'без ограничения'}; макс. сторона={edge or 'без уменьшения'}")
            self.emit(f"Эксперимент PNG → JPG: {'включён' if convert_png else 'выключен'}; фон={background}. При конвертации настройки уровня и палитры PNG не применяются.")
            self.dirty = True
            for i in indices:
                p = self.pictures[i]
                if p.approved:
                    self.emit(f"Сброшено одобрение перед повторной обработкой: {p.name}")
                p.approved = False
                p.result = None
                p.note = "В очереди"
                self.kept.discard(i)
            self.refresh()
            def work():
                errors = 0
                started = time.perf_counter()
                for completed, i in enumerate(indices, 1):
                    p = self.pictures[i]
                    self.emit(f"[{completed}/{len(indices)}] Сжатие {p.name}; {p.format}; {p.width}×{p.height}; {size_text(len(p.original))}")
                    began = time.perf_counter()
                    try:
                        data = compress_picture(p, quality, edge, png_level, png_colors, convert_png, background)
                        with Image.open(io.BytesIO(data)) as image:
                            dimensions = f"{image.format}; {image.width}×{image.height}"
                        error = None
                        self.emit(f"[{completed}/{len(indices)}] Готово: {p.name}; {size_text(len(p.original))} → {size_text(len(data))}; {dimensions}; экономия {100 * (1-len(data)/len(p.original)):.1f}%; {time.perf_counter()-began:.2f} с")
                    except Exception as exc:
                        errors += 1
                        data, error = None, str(exc)
                        self.emit(f"Ошибка сжатия {p.name}:\n{traceback.format_exc()}", logging.ERROR)
                    self.events.put(("item", (i, data, error, completed, len(indices)), None))
                self.emit(f"Сжатие завершено. Изображений: {len(indices)}; ошибок: {errors}; время: {time.perf_counter()-started:.2f} с")
                return errors
            def done(errors):
                self.refresh()
                self.preview()
                self.status.set(f"Обработано: {len(indices)}; ошибок: {errors}. Сравните результаты и отметьте подходящие. Подробности — в журнале.")
            self.run(work, done, total=len(indices))

        def preview(self, preserve=False, anchor=None):
            centers = []
            for canvas in self.canvases:
                bounds = getattr(canvas, "preview_bounds", None)
                if bounds:
                    centers.append(((canvas.canvasx(canvas.winfo_width()/2) - bounds[0]) / max(1, bounds[2] - bounds[0]),
                                    (canvas.canvasy(canvas.winfo_height()/2) - bounds[1]) / max(1, bounds[3] - bounds[1])))
                else:
                    centers.append((0.5, 0.5))
            pointer = None
            if anchor is not None:
                source, px, py = anchor
                canvas = self.canvases[source]
                bounds = getattr(canvas, "preview_bounds", None)
                if bounds:
                    pointer = ((canvas.canvasx(px) - bounds[0]) / max(1, bounds[2] - bounds[0]),
                               (canvas.canvasy(py) - bounds[1]) / max(1, bounds[3] - bounds[1]),
                               px / max(1, canvas.winfo_width()), py / max(1, canvas.winfo_height()))
            indices = self.selected()
            if not indices:
                for canvas in self.canvases:
                    canvas.delete("all")
                    canvas.configure(scrollregion=(0, 0, 1, 1))
                    canvas.preview_bounds = None
                    canvas.preview_source = None
                self.photos = [None, None]
                self.preview_title.set("Нет изображений по текущим фильтрам" if self.pictures else "Выберите изображение для сравнения")
                for title, var in zip(["До", "После"], self.preview_info):
                    var.set(f"{title}: —")
                self.preview_cache_key = None
                self.preview_cache = []
                return
            p = self.pictures[indices[0]]
            self.preview_title.set(Path(p.name).name)
            try:
                cache_key = (id(p.original), id(p.result))
                if getattr(self, "preview_cache_key", None) != cache_key:
                    self.preview_cache_key = None
                    self.preview_cache = []
                    for data in (p.original, p.result):
                        if data is None:
                            self.preview_cache.append(None)
                        else:
                            with Image.open(io.BytesIO(data)) as original:
                                self.preview_cache.append(ImageOps.exif_transpose(original).convert("RGBA"))
                    self.preview_cache_key = cache_key
                fit_box = (max(1, min(c.winfo_width() for c in self.canvases) - 12),
                           max(1, min(c.winfo_height() for c in self.canvases) - 12))
                reference = self.preview_cache[0]
                compensation = (reference.width / self.preview_cache[1].width
                                if self.compensate_zoom.get() and self.preview_cache[1] is not None else 1.0)
                factors = (1.0, compensation)
                shared_fit = min([1.0] + [min(fit_box[0]/(im.width * factor), fit_box[1]/(im.height * factor))
                                          for im, factor in zip(self.preview_cache, factors) if im is not None])
                for index, (canvas, data) in enumerate(zip(self.canvases, [p.original, p.result])):
                    if data is None:
                        self.preview_info[index].set("После: ещё не обработано")
                        canvas.delete("all")
                        canvas.configure(scrollregion=(0, 0, canvas.winfo_width(), canvas.winfo_height()))
                        canvas.xview_moveto(0)
                        canvas.yview_moveto(0)
                        canvas.preview_bounds = None
                        canvas.preview_source = None
                        self.photos[index] = None
                        canvas.create_text(canvas.winfo_width() / 2, canvas.winfo_height() / 2,
                                           text="Сначала нажмите «Сжать выбранные»",
                                           width=max(1, canvas.winfo_width() - 20))
                        continue
                    with Image.open(io.BytesIO(data)) as original:
                        resolution = f"{original.format} • {original.width}×{original.height} пикс."
                    image = self.preview_cache[index]
                    if self.zooms[index].get() == "Вписать":
                        factor = shared_fit if self.sync.get() else min(1, (canvas.winfo_width()-12)/(image.width * factors[index]), (canvas.winfo_height()-12)/(image.height * factors[index]))
                        factor = max(0.001, factor)
                    else:
                        factor = int(self.zooms[index].get().rstrip("%")) / 100
                    canvas.scale_percent = factor * 100
                    factor *= factors[index]
                    self.preview_info[index].set(f"{'До' if index == 0 else 'После'}: {resolution} • {size_text(len(data))} • масштаб {factor*100:.1f}%")
                    target = (max(1, round(image.width * factor)), max(1, round(image.height * factor)))
                    region_width = max(canvas.winfo_width(), target[0] + 12)
                    region_height = max(canvas.winfo_height(), target[1] + 12)
                    x = (region_width - target[0]) / 2
                    y = (region_height - target[1]) / 2
                    canvas.preview_bounds = (x, y, x + target[0], y + target[1])
                    canvas.preview_source = image
                    canvas.configure(scrollregion=(0, 0, region_width, region_height))
                    if pointer is not None and (index == source or self.sync.get()):
                        point_x, point_y, view_x, view_y = pointer
                    else:
                        point_x, point_y = centers[0 if self.sync.get() else index] if preserve else (0.5, 0.5)
                        view_x = view_y = 0.5
                    canvas.xview_moveto(max(0, (x + point_x * target[0] - canvas.winfo_width() * view_x) / region_width))
                    canvas.yview_moveto(max(0, (y + point_y * target[1] - canvas.winfo_height() * view_y) / region_height))
                    self.render_preview_canvas(index)
            except Exception as exc:
                self.preview_title.set(f"Предпросмотр недоступен: {exc}")
                self.emit("Ошибка предпросмотра:\n" + traceback.format_exc(), logging.ERROR)

        def render_preview_canvas(self, index):
            canvas = self.canvases[index]
            bounds = getattr(canvas, "preview_bounds", None)
            image = getattr(canvas, "preview_source", None)
            if bounds is None or image is None:
                return
            left = max(bounds[0], canvas.canvasx(0))
            top = max(bounds[1], canvas.canvasy(0))
            right = min(bounds[2], canvas.canvasx(canvas.winfo_width()))
            bottom = min(bounds[3], canvas.canvasy(canvas.winfo_height()))
            if right <= left or bottom <= top:
                canvas.delete("all")
                self.photos[index] = None
                return
            size = (max(1, math.ceil(right - left)), max(1, math.ceil(bottom - top)))
            if self.limit_preview.get() and size[0] * size[1] > 40_000_000:
                canvas.delete("all")
                canvas.create_text(15, 25, text="Предпросмотр больше 40 Мп. Уменьшите размер окна.",
                                   anchor="nw", width=max(1, canvas.winfo_width() - 30))
                self.photos[index] = None
                return
            scale_x = image.width / (bounds[2] - bounds[0])
            scale_y = image.height / (bounds[3] - bounds[1])
            box = ((left - bounds[0]) * scale_x, (top - bounds[1]) * scale_y,
                   (right - bounds[0]) * scale_x, (bottom - bounds[1]) * scale_y)
            rendered = image.resize(size, Image.Resampling.LANCZOS, box=box)
            photo = ImageTk.PhotoImage(rendered)
            canvas.delete("all")
            canvas.create_image(left, top, image=photo, anchor="nw", tags="preview_image")
            self.photos[index] = photo

        def commit(self):
            if self.busy:
                return
            approved = sum(p.approved for p in self.pictures)
            if not approved:
                messagebox.showinfo("Одобрение", "Сначала отметьте подходящие результаты сжатия.")
                return
            filename = filedialog.asksaveasfilename(title=f"Сохранить DOCX: одобрено {approved} изображений", defaultextension=".docx",
                        initialdir=str(self.source.parent), initialfile=self.source.stem + "_compressed.docx", filetypes=[("Word DOCX", "*.docx")])
            if not filename:
                return
            output = Path(filename)
            self.status.set("Сохранение одобренных изменений и проверка DOCX…")
            self.emit(f"Применение изменений: одобрено {approved}; результат: {output}")
            def done(count):
                before, after = self.backup.stat().st_size, output.stat().st_size
                summary = f"Заменено изображений: {count}. Файл: {size_text(before)} → {size_text(after)}."
                self.status.set(summary + " " + str(output))
                self.emit(summary)
                self.dirty = False
                messagebox.showinfo("Сохранено", summary + f"\n\nРезультат: {output}\n\nРезервная копия: {self.backup}")
            self.run(lambda: commit_document(self.backup, output, self.pictures, self.source, self.emit), done)

        def close(self):
            if self.busy:
                messagebox.showinfo("Подождите", "Дождитесь завершения текущей операции.")
                return
            if self.dirty and any(p.result is not None for p in self.pictures):
                if not messagebox.askyesno("Закрыть программу?", "Закрыть результаты сравнения? Уже сохранённые файлы останутся на диске."):
                    return
            self.emit("Программа закрыта.")
            for handler in self.logger.handlers:
                handler.close()
            self.root.destroy()

    return App


def main():
    import customtkinter as ctk
    ctk.set_appearance_mode("light")
    root = ctk.CTk()
    get_app_class()(root)
    root.mainloop()


if __name__ == "__main__":
    main()
