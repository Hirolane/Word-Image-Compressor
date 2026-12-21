#!/usr/bin/env python3
"""Word Image Compressor: GUI and experimental PNG→JPEG with OPC link updates."""
from __future__ import annotations

import copy
import io
import logging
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


def main():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    from PIL import ImageTk

    class App:
        def __init__(self, root):
            self.root = root
            self.pictures = []
            self.source = self.backup = None
            self.busy = False
            self.events = queue.Queue()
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
            self.photos = []
            root.title("Сжатие изображений в Word")
            root.geometry("1240x920")
            root.minsize(1050, 780)
            root.protocol("WM_DELETE_WINDOW", self.close)
            self.path = tk.StringVar(value="Выберите документ Word (.docx)")
            self.status = tk.StringVar(value="Исходник не перезаписывается. Каждый результат нужно одобрить.")
            self.query = tk.StringVar()
            self.kind = tk.StringVar(value="Все форматы")
            self.state = tk.StringVar(value="Все")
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
            self.preview_info = [tk.StringVar(value="До: —"), tk.StringVar(value="После: —")]
            self.zoom_job = None
            self.preview_title = tk.StringVar(value="Выберите строку для сравнения")
            outer = ttk.Frame(root, padding=12)
            outer.pack(fill="both", expand=True)
            bar = ttk.Frame(outer)
            bar.pack(fill="x")
            self.open_button = ttk.Button(bar, text="Выбрать Word-файл…", command=self.open_file)
            self.open_button.pack(side="left")
            ttk.Label(bar, textvariable=self.path, wraplength=850).pack(side="left", padx=12)
            filters = ttk.Frame(outer)
            filters.pack(fill="x", pady=(12, 6))
            ttk.Label(filters, text="Имя:").pack(side="left")
            ttk.Entry(filters, textvariable=self.query, width=22).pack(side="left", padx=5)
            for var, values, width in [(self.kind, ["Все форматы", "JPEG", "PNG"], 13),
                                       (self.state, ["Все", "Одобрены", "Не одобрены", "Сжаты", "Без результата"], 16)]:
                ttk.Combobox(filters, textvariable=var, values=values, state="readonly", width=width).pack(side="left", padx=5)
            ttk.Label(filters, text="От КБ:").pack(side="left", padx=(8, 2))
            ttk.Entry(filters, textvariable=self.minimum, width=8).pack(side="left")
            for var in (self.query, self.kind, self.state, self.minimum):
                var.trace_add("write", lambda *_: self.refresh())
            ttk.Label(outer, text="Нажмите заголовок для сортировки; Ctrl/Shift — выбор нескольких строк; ✓ — принять результат.").pack(anchor="w")
            table = ttk.Frame(outer)
            table.pack(fill="both", expand=True, pady=6)
            columns = ("approved", "name", "format", "dimensions", "original", "result", "saving", "note")
            self.tree = ttk.Treeview(table, columns=columns, show="headings", selectmode="extended", height=8)
            for key, label, width in zip(columns, ["✓", "Изображение", "Формат", "Пиксели", "До", "После", "Экономия", "Статус"], [40, 180, 105, 100, 90, 90, 80, 180]):
                self.tree.heading(key, text=label, command=lambda k=key: self.sort(k))
                self.tree.column(key, width=width, minwidth=35, stretch=key in {"name", "note"})
            self.tree.pack(side="left", fill="both", expand=True)
            scroll = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
            scroll.pack(side="right", fill="y")
            self.tree.configure(yscrollcommand=scroll.set)
            self.tree.bind("<<TreeviewSelect>>", lambda _: self.preview())
            self.tree.bind("<Button-1>", self.click_check)
            self.tree.bind("<space>", lambda _: self.approve(True))
            settings = ttk.Frame(outer)
            settings.pack(fill="x", pady=5)
            ttk.Label(settings, text="Качество JPG:").pack(side="left")
            ttk.Scale(settings, variable=self.quality, from_=1, to=95, length=180,
                      command=lambda value: self.quality_label.set(f"{round(float(value))} / 95")).pack(side="left", padx=5)
            ttk.Label(settings, textvariable=self.quality_label, width=8).pack(side="left")
            preset = ttk.Combobox(settings, textvariable=self.profile, values=list(PROFILES), width=12, state="readonly")
            preset.pack(side="left", padx=5)
            preset.bind("<<ComboboxSelected>>", lambda _: self.use_preset())
            ttk.Label(settings, text="Макс. сторона:").pack(side="left", padx=(12, 0))
            ttk.Combobox(settings, textvariable=self.edge, values=["Не уменьшать", "2560", "1920", "1280", "960"], width=14, state="readonly").pack(side="left", padx=5)
            self.compress_button = ttk.Button(settings, text="Сжать выбранные", command=self.compress)
            self.compress_button.pack(side="left", padx=10)
            png_settings = ttk.Frame(outer)
            png_settings.pack(fill="x", pady=3)
            ttk.Label(png_settings, text="PNG, уровень 0–9:").pack(side="left")
            ttk.Combobox(png_settings, textvariable=self.png_level, values=list(range(10)), width=3, state="readonly").pack(side="left", padx=5)
            ttk.Label(png_settings, text="Режим:").pack(side="left", padx=(12, 0))
            ttk.Combobox(png_settings, textvariable=self.png_mode, values=list(PNG_MODES), width=27, state="readonly").pack(side="left", padx=5)
            ttk.Label(png_settings, text="JPG: выше качество → обычно больше файл").pack(side="left", padx=10)
            ttk.Label(outer, text=PNG_NOTE + " Уменьшение пикселей — отдельная настройка для обоих форматов.").pack(anchor="w")
            experimental = ttk.Frame(outer)
            experimental.pack(fill="x", pady=4)
            ttk.Checkbutton(experimental, text="Эксперимент: PNG → JPG (с потерями)", variable=self.convert_png).pack(side="left")
            ttk.Button(experimental, text="Фон прозрачности…", command=self.choose_background).pack(side="left", padx=6)
            ttk.Label(experimental, textvariable=self.jpeg_background).pack(side="left")
            ttk.Label(experimental, text="Применяется к выбранным PNG; качество — слайдер JPG.").pack(side="left", padx=10)
            approval = ttk.Frame(outer)
            approval.pack(fill="x", pady=6)
            self.yes_button = ttk.Button(approval, text="Одобрить выбранные", command=lambda: self.approve(True))
            self.yes_button.pack(side="left")
            self.no_button = ttk.Button(approval, text="Снять одобрение", command=lambda: self.approve(False))
            self.no_button.pack(side="left", padx=6)
            ttk.Button(approval, text="Выбрать все видимые", command=lambda: self.tree.selection_set(self.tree.get_children())).pack(side="left")
            self.commit_button = ttk.Button(approval, text="Применить → новый DOCX…", command=self.commit)
            self.commit_button.pack(side="right")
            compare = ttk.Frame(outer)
            compare.pack(fill="x", pady=(4, 2))
            ttk.Label(compare, textvariable=self.preview_title).pack(side="left")
            ttk.Checkbutton(compare, text="Синхронизировать масштаб и прокрутку", variable=self.sync, command=self.sync_changed).pack(side="right")
            self.notebook = ttk.Notebook(outer)
            self.notebook.pack(fill="both", expand=True)
            previews = ttk.Frame(self.notebook)
            self.notebook.add(previews, text="Сравнение до / после")
            self.canvases = []
            for col, title in enumerate(["До", "После"]):
                frame = ttk.LabelFrame(previews, text=title, padding=3)
                frame.grid(row=0, column=col, sticky="nsew", padx=3)
                previews.columnconfigure(col, weight=1)
                controls = ttk.Frame(frame)
                controls.grid(row=0, column=0, columnspan=2, sticky="ew", pady=3)
                ttk.Button(controls, text="−", width=3, command=lambda i=col: self.step_zoom(i, -1)).pack(side="left")
                zoom = ttk.Combobox(controls, textvariable=self.zooms[col], values=ZOOMS, width=10, state="readonly")
                zoom.pack(side="left", padx=3)
                zoom.bind("<<ComboboxSelected>>", lambda _, i=col: self.change_zoom(i))
                ttk.Button(controls, text="+", width=3, command=lambda i=col: self.step_zoom(i, 1)).pack(side="left")
                ttk.Label(frame, textvariable=self.preview_info[col]).grid(row=1, column=0, columnspan=2, sticky="w", pady=3)
                canvas = tk.Canvas(frame, background="#e5e7eb", height=230, highlightthickness=0)
                canvas.grid(row=2, column=0, sticky="nsew")
                sx = ttk.Scrollbar(frame, orient="horizontal", command=lambda *a, i=col: self.pan(i, "x", *a))
                sy = ttk.Scrollbar(frame, orient="vertical", command=lambda *a, i=col: self.pan(i, "y", *a))
                sx.grid(row=3, column=0, sticky="ew")
                sy.grid(row=2, column=1, sticky="ns")
                canvas.bind("<Control-MouseWheel>", lambda e, i=col: self.wheel_zoom(e, i))
                canvas.bind("<Control-Button-4>", lambda e, i=col: self.wheel_zoom(e, i, 1))
                canvas.bind("<Control-Button-5>", lambda e, i=col: self.wheel_zoom(e, i, -1))
                canvas.bind("<Configure>", self.resize_preview)
                canvas.configure(xscrollcommand=sx.set, yscrollcommand=sy.set)
                frame.columnconfigure(0, weight=1)
                frame.rowconfigure(2, weight=1)
                self.canvases.append(canvas)
            previews.rowconfigure(0, weight=1)
            logs = ttk.Frame(self.notebook, padding=5)
            self.notebook.add(logs, text="Журнал операций")
            ttk.Label(logs, text=f"Автоматический журнал: {self.log_path}", wraplength=1050).pack(anchor="w")
            ttk.Button(logs, text="Сохранить журнал как…", command=self.save_log).pack(anchor="w", pady=4)
            from tkinter.scrolledtext import ScrolledText
            self.log_text = ScrolledText(logs, height=12, wrap="word", state="disabled")
            self.log_text.pack(fill="both", expand=True)
            self.progress = ttk.Progressbar(outer, mode="indeterminate")
            self.progress.pack(fill="x", pady=(8, 4))
            ttk.Label(outer, textvariable=self.status, wraplength=1100).pack(anchor="w")
            self.emit("Программа запущена. Версия 2.1 experimental. Журнал: " + str(self.log_path))
            root.report_callback_exception = self.callback_error
            root.after(100, self.poll)

        def use_preset(self):
            value = PROFILES[self.profile.get()]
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

        def sync_changed(self):
            if self.sync.get():
                self.zooms[1].set(self.zooms[0].get())
            self.preview(preserve=True)

        def change_zoom(self, index):
            if self.sync.get():
                self.zooms[1-index].set(self.zooms[index].get())
            self.preview(preserve=True)

        def step_zoom(self, index, direction):
            value = self.zooms[index].get()
            if value == "Вписать":
                canvas = self.canvases[index]
                value = f"{getattr(canvas, 'scale_percent', 100):.0f}%"
            current = float(value.rstrip("%"))
            levels = [10, 25, 50, 75, 100, 150, 200, 400, 800]
            choices = [v for v in levels if (v > current + 0.5 if direction > 0 else v < current - 0.5)]
            new = (min(choices) if direction > 0 else max(choices)) if choices else (800 if direction > 0 else 10)
            self.zooms[index].set(f"{new}%")
            self.change_zoom(index)

        def wheel_zoom(self, event, index, direction=None):
            self.step_zoom(index, direction if direction is not None else (1 if event.delta > 0 else -1))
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
            for button in (self.open_button, self.compress_button, self.commit_button, self.yes_button, self.no_button):
                button.configure(state="disabled")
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
                for button in (self.open_button, self.compress_button, self.commit_button, self.yes_button, self.no_button):
                    button.configure(state="normal")
                if error:
                    self.status.set("Операция не выполнена. Исходный файл не изменён.")
                    messagebox.showerror("Ошибка", error)
                else:
                    done(result)
            self.root.after(100, self.poll)

        def open_file(self):
            if self.busy:
                return
            if self.pictures and any(p.result is not None for p in self.pictures):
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
                self.path.set(str(source))
                self.query.set("")
                self.minimum.set("0")
                self.kind.set("Все форматы")
                self.state.set("Все")
                self.refresh()
                self.preview()
                self.status.set(f"Изображений JPG/PNG: {len(self.pictures)}. Резервная копия: {self.backup}")
                self.emit(f"Документ загружен. Доступных изображений: {len(self.pictures)}")
                if not self.pictures:
                    messagebox.showinfo("Изображения", "Доступных JPG/PNG нет. Другие форматы, анимация и повреждённые картинки пропускаются.")
            self.run(work, done)

        def visible(self, p):
            try:
                minimum = max(0, float(self.minimum.get().replace(",", "."))) * 1024
            except ValueError:
                minimum = 0
            return (self.query.get().lower() in p.name.lower()
                    and (self.kind.get() == "Все форматы" or p.format == self.kind.get())
                    and len(p.original) >= minimum
                    and (self.state.get() == "Все"
                         or self.state.get() == "Одобрены" and p.approved
                         or self.state.get() == "Не одобрены" and not p.approved
                         or self.state.get() == "Сжаты" and p.result is not None
                         or self.state.get() == "Без результата" and p.result is None))

        def sort(self, key):
            self.descending = not self.descending if key == self.sort_key else key in {"original", "result", "saving"}
            self.sort_key = key
            self.refresh()

        def refresh(self):
            selected = set(self.tree.selection())
            focus = self.tree.focus()
            def sort_value(index):
                p = self.pictures[index]
                return {"approved": p.approved, "name": p.name, "format": p.format,
                        "dimensions": p.width * p.height, "original": len(p.original),
                        "result": len(p.result) if p.result is not None else -1,
                        "saving": (1 - len(p.result) / len(p.original)) if p.result else -1,
                        "note": p.note}[self.sort_key]
            indices = sorted((i for i, p in enumerate(self.pictures) if self.visible(p)), key=sort_value, reverse=self.descending)
            self.tree.delete(*self.tree.get_children())
            for i in indices:
                p = self.pictures[i]
                saving = f"{100 * (1 - len(p.result) / len(p.original)):.1f}%" if p.result else "—"
                display_format = f"{p.format}→{p.output_format}" if p.output_format != p.format else p.format
                self.tree.insert("", "end", iid=str(i), values=("✓" if p.approved else "□", Path(p.name).name, display_format,
                                 f"{p.width}×{p.height}", size_text(len(p.original)), size_text(len(p.result)) if p.result else "—", saving, p.note))
            remaining = [str(i) for i in indices if str(i) in selected]
            self.tree.selection_set(remaining)
            if focus in remaining:
                self.tree.focus(focus)

        def selected(self):
            return [int(i) for i in self.tree.selection()]

        def click_check(self, event):
            if self.busy or self.tree.identify_region(event.x, event.y) != "cell":
                return
            row = self.tree.identify_row(event.y)
            if row and self.tree.identify_column(event.x) == "#1":
                p = self.pictures[int(row)]
                self.tree.selection_set(row)
                self.tree.focus(row)
                self.set_approved(p, not p.approved)
                self.refresh()
                self.preview()
                return "break"

        def set_approved(self, p, value):
            old = p.approved
            if not value:
                p.approved = False
            elif p.result is not None and len(p.result) < len(p.original):
                p.approved = True
            if old != p.approved:
                self.emit(f"{'Одобрено' if p.approved else 'Одобрение снято'}: {p.name}")

        def approve(self, value):
            if self.busy:
                return
            for i in self.selected():
                self.set_approved(self.pictures[i], value)
            self.refresh()
            count = sum(p.approved for p in self.pictures)
            self.status.set(f"Одобрено: {count}. Одобрить можно только результаты, которые меньше оригинала.")

        def compress(self):
            indices = self.selected()
            if not indices:
                messagebox.showinfo("Выбор", "Выберите одну или несколько строк в списке.")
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
            for i in indices:
                p = self.pictures[i]
                if p.approved:
                    self.emit(f"Сброшено одобрение перед повторной обработкой: {p.name}")
                p.approved = False
                p.result = None
                p.note = "В очереди"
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

        def preview(self, preserve=False):
            centers = []
            for canvas in self.canvases:
                bounds = canvas.bbox("all")
                width, height = (bounds[2] + 6, bounds[3] + 6) if bounds else (1, 1)
                centers.append((canvas.canvasx(canvas.winfo_width()/2)/max(1, width),
                                canvas.canvasy(canvas.winfo_height()/2)/max(1, height)))
            self.photos.clear()
            for canvas in self.canvases:
                canvas.delete("all")
                canvas.configure(scrollregion=(0, 0, 1, 1))
            indices = self.selected()
            if not indices:
                self.preview_title.set("Выберите строку для сравнения")
                for title, var in zip(["До", "После"], self.preview_info):
                    var.set(f"{title}: —")
                return
            focus = self.tree.focus()
            p = self.pictures[int(focus)] if focus and int(focus) in indices else self.pictures[indices[0]]
            self.preview_title.set(f"{Path(p.name).name} • до: {size_text(len(p.original))} • после: {size_text(len(p.result)) if p.result else 'не обработано'}")
            self.root.update_idletasks()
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
                shared_fit = min([1.0] + [min(fit_box[0]/im.width, fit_box[1]/im.height) for im in self.preview_cache if im is not None])
                for index, (canvas, data) in enumerate(zip(self.canvases, [p.original, p.result])):
                    if data is None:
                        self.preview_info[index].set("После: ещё не обработано")
                        canvas.create_text(20, 25, text="Сначала нажмите «Сжать выбранные»", anchor="nw")
                        continue
                    with Image.open(io.BytesIO(data)) as original:
                        resolution = f"{original.format} • {original.width}×{original.height} пикс."
                    image = self.preview_cache[index]
                    if self.zooms[index].get() == "Вписать":
                        factor = shared_fit if self.sync.get() else min(1, (canvas.winfo_width()-12)/image.width, (canvas.winfo_height()-12)/image.height)
                        factor = max(0.001, factor)
                    else:
                        factor = int(self.zooms[index].get().rstrip("%")) / 100
                    canvas.scale_percent = factor * 100
                    self.preview_info[index].set(f"{'До' if index == 0 else 'После'}: {resolution} • {size_text(len(data))} • масштаб {factor*100:.1f}%")
                    target = (max(1, round(image.width * factor)), max(1, round(image.height * factor)))
                    if target[0] * target[1] > 40_000_000:
                        canvas.create_text(15, 25, text="Слишком большой предпросмотр. Уменьшите масштаб.", anchor="nw")
                        continue
                    image = image.resize(target, Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(image)
                    self.photos.append(photo)
                    canvas.create_image(6, 6, image=photo, anchor="nw")
                    canvas.configure(scrollregion=(0, 0, image.width + 12, image.height + 12))
                    center = centers[0 if self.sync.get() else index]
                    canvas.xview_moveto(max(0, center[0] - canvas.winfo_width() / (2 * (image.width + 12))) if preserve else 0)
                    canvas.yview_moveto(max(0, center[1] - canvas.winfo_height() / (2 * (image.height + 12))) if preserve else 0)
            except Exception as exc:
                self.preview_title.set(f"Предпросмотр недоступен: {exc}")
                self.emit("Ошибка предпросмотра:\n" + traceback.format_exc(), logging.ERROR)

        def commit(self):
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
                messagebox.showinfo("Сохранено", summary + f"\n\nРезультат: {output}\n\nРезервная копия: {self.backup}")
            self.run(lambda: commit_document(self.backup, output, self.pictures, self.source, self.emit), done)

        def close(self):
            if self.busy:
                messagebox.showinfo("Подождите", "Дождитесь завершения текущей операции.")
                return
            if any(p.result is not None for p in self.pictures):
                if not messagebox.askyesno("Закрыть программу?", "Закрыть результаты сравнения? Уже сохранённые файлы останутся на диске."):
                    return
            self.emit("Программа закрыта.")
            for handler in self.logger.handlers:
                handler.close()
            self.root.destroy()

    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
