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
from dataclasses import dataclass, field
from datetime import datetime
from uuid import uuid4
from urllib.parse import quote, unquote, urlsplit, urlunsplit
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from PIL import Image, ImageOps

import localization
from localization import save_language, translate


@dataclass
class Picture:
	name: str
	original: bytes
	format: str
	width: int
	height: int
	result: bytes | None = None
	approved: bool = False
	note: str = field(default_factory=lambda: translate("not_processed"))

	@property
	def output_format(self):
		if self.result is not None:
			with Image.open(io.BytesIO(self.result)) as image:
				return image.format

		return self.format


PROFILES = {translate("gentle"): 90, translate("medium"): 75, translate("strong"): 50}
PNG_NOTE = translate("png_levels_0_9_are")
PNG_MODES = {
	translate("lossless"): 0,
	translate("256_colors_lossy"): 256,
	translate("128_colors_lossy"): 128,
	translate("64_colors_lossy"): 64,
}
ZOOMS = [
	translate("fit"),
	"10%",
	"25%",
	"50%",
	"75%",
	"100%",
	"150%",
	"200%",
	"400%",
	"800%",
]


def inspect_document(path: Path, on_log=None) -> list[Picture]:
	log = on_log or (lambda message: None)
	pictures = []

	with ZipFile(path) as archive:
		names = archive.namelist()

		if len(set(names)) != len(names):
			raise ValueError(translate("the_document_contains_duplicate_zip"))

		if "word/document.xml" not in names or "[Content_Types].xml" not in names:
			raise ValueError(translate("this_is_not_a_word"))

		if any(n.lower().startswith("_xmlsignatures/") for n in names):
			raise ValueError(translate("the_document_is_digitally_signed"))

		total_size = 0

		for info in archive.infolist():
			name = info.filename

			if not name.startswith("word/media/") or Path(name).suffix.lower() not in {
				".jpg",
				".jpeg",
				".png",
			}:
				if name.startswith("word/media/"):
					log(translate("skipped_unsupported_format_0").format(name))

				continue

			total_size += info.file_size

			if info.file_size > 128 * 1024 ** 2 or total_size > 512 * 1024 ** 2:
				raise ValueError(translate("images_are_too_large_for"))

			data = archive.read(info)

			try:
				with Image.open(io.BytesIO(data)) as image:
					if image.format not in {"JPEG", "PNG"}:
						log(
							translate("skipped_unsupported_content_format_0").format(
								name
							)
						)
						continue

					if getattr(image, "n_frames", 1) > 1:
						log(translate("skipped_animated_image_0").format(name))
						continue

					image.verify()

				with Image.open(io.BytesIO(data)) as image:
					pictures.append(
						Picture(name, data, image.format, image.width, image.height)
					)
					log(
						translate("found_0_1_2_3").format(
							name,
							image.format,
							image.width,
							image.height,
							size_text(len(data)),
						)
					)
			except (OSError, SyntaxError, Image.DecompressionBombError) as exc:
				log(translate("skipped_damaged_oversized_image_0").format(name, exc))
				# Unsupported or damaged images stay byte-for-byte unchanged.
				continue

	return pictures


def make_backup(source: Path) -> Path:
	folder = source.parent / "backups"

	folder.mkdir(exist_ok=True)
	backup = (
		folder / f"{source.stem}_{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex[:8]}.docx"
	)

	try:
		with source.open("rb") as source_file, backup.open("xb") as backup_file:
			shutil.copyfileobj(source_file, backup_file)
	except Exception:
		backup.unlink(missing_ok=True)
		raise

	return backup


def compress_picture(
	picture: Picture,
	quality: int,
	max_edge: int = 0,
	png_level: int = 9,
	png_colors: int = 0,
	png_to_jpeg: bool = False,
	background: str = "#ffffff",
) -> bytes:
	"""Always start from original bytes, retain image format and common metadata."""

	if (
		not 1 <= quality <= 95
		or not 0 <= png_level <= 9
		or png_colors not in {0, 64, 128, 256}
		or max_edge < 0
	):
		raise ValueError(translate("invalid_compression_settings"))

	with Image.open(io.BytesIO(picture.original)) as image:
		image.load()
		metadata = image.info.copy()
		text_metadata = getattr(image, "text", {}).copy()

		if max_edge:
			image.thumbnail((max_edge, max_edge), Image.Resampling.LANCZOS)

		options = {
			key: metadata[key]
			for key in ("icc_profile", "exif", "dpi")
			if key in metadata
		}
		output_format = (
			"JPEG" if png_to_jpeg and picture.format == "PNG" else picture.format
		)

		if output_format == "JPEG":
			if picture.format == "PNG":
				rgba = image.convert("RGBA")
				canvas = Image.new("RGB", rgba.size, background)

				canvas.paste(rgba, mask=rgba.getchannel("A"))
				image = canvas

			options.update(quality=quality, optimize=True)

			if image.mode not in {"RGB", "L", "CMYK"}:
				image = image.convert("RGB")
		else:
			# optimize=True would override the user's compress_level with 9.
			options.update(optimize=False, compress_level=png_level)

			if png_colors:
				# Convert first so palette transparency is not treated as an old index.
				has_alpha = "A" in image.getbands() or "transparency" in metadata
				image = image.convert("RGBA" if has_alpha else "RGB")
				quantize_method = (
					Image.Quantize.FASTOCTREE if has_alpha else Image.Quantize.MEDIANCUT
				)
				image = image.quantize(colors=png_colors, method=quantize_method)
			elif "transparency" in metadata:
				options["transparency"] = metadata["transparency"]

			from PIL.PngImagePlugin import PngInfo

			png_info = PngInfo()

			for key, value in text_metadata.items():
				png_info.add_text(key, value)

			options["pnginfo"] = png_info

		output = io.BytesIO()

		image.save(output, format=output_format, **options)

		return output.getvalue()


def xml_bytes(root):
	if root.tag.startswith("{"):
		ET.register_namespace("", root.tag[1:].split("}")[0])

	return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def conversion_parts(
	archive: ZipFile, renames: dict[str, str], log
) -> dict[str, bytes]:
	"""Update OPC relationships and content types, never perform text replacement."""
	patches = {}
	references = dict.fromkeys(renames, 0)

	for name in archive.namelist():
		if not name.endswith(".rels"):
			continue

		root = ET.fromstring(archive.read(name))
		changed = False
		base = (
			posixpath.dirname(posixpath.dirname(name)) if name != "_rels/.rels" else ""
		)

		for relation in root:
			if (
				relation.tag.split("}")[-1] != "Relationship"
				or relation.get("TargetMode", "").lower() == "external"
			):
				continue

			target = urlsplit(relation.get("Target", ""))

			if target.scheme or target.netloc:
				continue

			absolute = target.path.startswith("/")
			resolved = posixpath.normpath(
				unquote(target.path).lstrip("/")
				if absolute
				else posixpath.join(base, unquote(target.path))
			)

			if resolved not in renames:
				continue

			replacement = (
				"/" + renames[resolved]
				if absolute
				else posixpath.relpath(renames[resolved], base or ".")
			)
			replacement = quote(replacement, safe="/!$&'()*+,;=:@-._~")

			relation.set(
				"Target",
				urlunsplit(("", "", replacement, target.query, target.fragment)),
			)
			references[resolved] += 1
			changed = True

			log(
				translate("updated_relationship_0_1_2").format(
					name, relation.get("Id"), relation.get("Target")
				)
			)

		if changed:
			patches[name] = xml_bytes(root)

	missing = [name for name, count in references.items() if not count]

	if missing:
		raise ValueError(
			translate("no_internal_relationships_found_for") + ", ".join(missing)
		)

	root = ET.fromstring(archive.read("[Content_Types].xml"))
	ns = root.tag[1:].split("}")[0] if root.tag.startswith("{") else ""
	tag = f"{{{ns}}}Override" if ns else "Override"

	for child in list(root):
		if (
			child.tag.split("}")[-1] == "Override"
			and unquote(child.get("PartName", "")).lstrip("/") in renames
		):
			root.remove(child)
	# Per-part overrides also work when the package's jpg default is unusual.

	for old, new in renames.items():
		ET.SubElement(
			root,
			tag,
			{"PartName": "/" + quote(new, safe="/"), "ContentType": "image/jpeg"},
		)
		log(translate("png_jpeg_part_0_1").format(old, new, references[old]))

	patches["[Content_Types].xml"] = xml_bytes(root)

	return patches


def commit_document(
	backup: Path, output: Path, pictures: list[Picture], source: Path, on_log=None
) -> int:
	log = on_log or (lambda message: None)
	output = output.resolve()

	if output.suffix.lower() != ".docx":
		raise ValueError(translate("the_output_must_have_a"))

	if output in {source.resolve(), backup.resolve()} or output.exists():
		raise ValueError(translate("choose_a_new_name_existing"))

	replacements = {
		picture.name: picture.result
		for picture in pictures
		if picture.approved
		and picture.result is not None
		and len(picture.result) < len(picture.original)
	}

	if not replacements:
		raise ValueError(translate("no_approved_images_with_a"))

	handle, filename = tempfile.mkstemp(suffix=".docx", dir=output.parent)

	os.close(handle)
	temporary = Path(filename)
	created = False

	try:
		with (
			ZipFile(backup) as source_archive,
			ZipFile(temporary, "w") as output_archive,
		):
			occupied = {name.casefold() for name in source_archive.namelist()}
			renames = {}

			for picture in pictures:
				if (
					picture.name not in replacements
					or picture.output_format == picture.format
				):
					continue

				if picture.format != "PNG" or picture.output_format != "JPEG":
					raise ValueError(
						translate("experimental_conversion_supports_png_jpg")
					)

				stem = posixpath.splitext(picture.name)[0] + "_converted"
				candidate, counter = stem + ".jpg", 2

				while candidate.casefold() in occupied:
					candidate = f"{stem}_{counter}.jpg"
					counter += 1

				occupied.add(candidate.casefold())
				renames[picture.name] = candidate

			patches = conversion_parts(source_archive, renames, log) if renames else {}
			output_archive.comment = source_archive.comment

			for info in source_archive.infolist():
				target_info = copy.copy(info)

				if info.filename in renames:
					target_info.filename = renames[info.filename]

				if info.filename in replacements:
					output_archive.writestr(target_info, replacements[info.filename])
					log(translate("replaced_approved_image_0").format(info.filename))
				elif info.filename in patches:
					output_archive.writestr(target_info, patches[info.filename])
					log(
						translate("updated_conversion_metadata_0").format(info.filename)
					)
				else:
					with (
						source_archive.open(info) as reader,
						output_archive.open(target_info, "w") as writer,
					):
						shutil.copyfileobj(reader, writer)

					log(translate("unchanged_0").format(info.filename))

		log(translate("checking_crc_of_all_parts"))

		with ZipFile(temporary) as check:
			damaged_entry = check.testzip()

			if damaged_entry:
				raise ValueError(
					translate("result_verification_failed_0").format(damaged_entry)
				)

		with temporary.open("rb") as reader, output.open("xb") as writer:
			created = True

			shutil.copyfileobj(reader, writer)

		log(translate("docx_verified_and_saved_0").format(output))
	except Exception:
		if created:
			output.unlink(missing_ok=True)

		raise
	finally:
		temporary.unlink(missing_ok=True)

	return len(replacements)


def size_text(size: int) -> str:
	return (
		translate("0_1f_kb").format(size / 1024)
		if size < 1024 ** 2
		else translate("0_2f_mb").format(size / 1024 ** 2)
	)


def get_app_class():
	import tkinter as tk
	import customtkinter as ctk
	import psutil
	from tkinter import ttk, filedialog, messagebox
	from tkinter import font as tkfont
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
			self.changing_language = False
			self.png_controls = []

			try:
				log_folder = Path(__file__).resolve().parent / "logs"

				log_folder.mkdir(exist_ok=True)
				self.log_path = (
					log_folder
					/ f"session_{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex[:6]}.log"
				)
				handler = logging.FileHandler(self.log_path, encoding="utf-8")
			except OSError:
				self.log_path = (
					Path(tempfile.mkdtemp(prefix="word_compressor_logs_"))
					/ "session.log"
				)
				handler = logging.FileHandler(self.log_path, encoding="utf-8")

			handler.setFormatter(
				logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
			)
			self.logger = logging.Logger("word_compressor", logging.DEBUG)

			self.logger.addHandler(handler)
			self.sort_key = "original"
			self.descending = True
			self.photos = [None, None]
			self.zoom_job = None

			root.title(translate("word_image_compressor_2_2"))
			root.geometry("1200x900")
			root.minsize(1000, 740)
			root.protocol("WM_DELETE_WINDOW", self.close)
			self.path = tk.StringVar(value=translate("choose_a_word_document_docx"))
			self.backup_status = tk.StringVar(
				value=translate("a_backup_will_be_created")
			)
			self.status = tk.StringVar(value=translate("choose_a_file_then_check"))
			self.query = tk.StringVar()
			self.kind = tk.StringVar(value=translate("all_formats"))
			self.state = tk.StringVar(value=translate("all_results"))
			self.minimum = tk.StringVar(value="0")
			self.profile = tk.StringVar(value=translate("medium"))
			self.quality = tk.DoubleVar(value=75)
			self.quality_label = tk.StringVar(value="75 / 95")
			self.png_level = tk.IntVar(value=9)
			self.png_mode = tk.StringVar(value=translate("lossless"))
			self.convert_png = tk.BooleanVar(value=False)
			self.jpeg_background = tk.StringVar(value="#ffffff")
			self.edge = tk.StringVar(value=translate("do_not_resize"))
			self.zooms = [
				tk.StringVar(value=translate("fit")),
				tk.StringVar(value=translate("fit")),
			]
			self.sync = tk.BooleanVar(value=True)
			self.compensate_zoom = tk.BooleanVar(value=False)
			self.regular_zoom_step = tk.BooleanVar(value=False)
			self.limit_preview = tk.BooleanVar(value=True)
			self.memory_info = tk.StringVar(value=translate("memory"))
			self.process = psutil.Process()
			self.preview_info = [tk.StringVar(value="—"), tk.StringVar(value="—")]
			self.preview_title = tk.StringVar(
				value=translate("choose_an_image_to_compare")
			)
			self.decision = tk.StringVar(value=translate("the_result_can_be_approved"))
			self.selection_info = tk.StringVar(
				value=translate("selected_for_processing_0")
			)
			self.summary = tk.StringVar(value=translate("approved_0_of_0"))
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
				var.trace_add("write", self.filter_changed)

			self.emit(translate("program_started_version_2_2") + str(self.log_path))
			root.report_callback_exception = self.callback_error

			root.bind("<Configure>", self.resize_labels, add="+")
			root.after(100, self.poll)
			root.after(120, self.initial_split)
			self.update_memory()
			self.refresh()

		def _build_document_controls(self, outer):
			bar = ttk.Frame(outer, padding=(0, 0, 0, 4))

			bar.grid(row=0, column=0, sticky="ew")
			bar.columnconfigure(0, weight=1, uniform="header")
			bar.columnconfigure(2, weight=1, uniform="header")
			document_info = ttk.Frame(bar)

			document_info.grid(row=0, column=0, sticky="ew")
			document_info.columnconfigure(0, weight=1)
			self.file_label = ttk.Label(document_info, textvariable=self.path, width=1)

			self.file_label.grid(row=0, column=0, sticky="ew")
			self.backup_label = ttk.Label(document_info, textvariable=self.backup_status)

			self.backup_label.grid(row=0, column=1, sticky="e", padx=(8, 0))
			ttk.Label(bar, textvariable=self.memory_info).grid(
				row=0, column=1, padx=8
			)
			header_actions = ttk.Frame(bar)

			header_actions.grid(row=0, column=2, sticky="e")
			self.open_button = ctk.CTkButton(
				header_actions,
				text=translate("choose_word_file"),
				command=self.open_file,
			)

			self.open_button.grid(row=0, column=0, sticky="e")
			self.language_choice = tk.StringVar(value=localization.LANGUAGE.upper())
			language_selector = self.control(
				ttk.Combobox(
					header_actions,
					textvariable=self.language_choice,
					values=("RU", "EN"),
					state="readonly",
					width=3,
				),
				"readonly",
			)

			language_selector.grid(row=0, column=1, padx=(6, 0))
			language_selector.bind(
				"<<ComboboxSelected>>",
				lambda _: self.change_language(self.language_choice.get().lower()),
			)

			filters = self.filters = ttk.Frame(outer, padding=(0, 0, 0, 4))

			filters.grid(row=1, column=0, sticky="ew")
			filters.columnconfigure(1, weight=1)
			ttk.Label(filters, text=translate("find")).grid(
				row=0, column=0, padx=(0, 6)
			)
			self.search_entry = ctk.CTkEntry(
				filters, textvariable=self.query, width=160
			)

			self.search_entry.grid(row=0, column=1, sticky="ew", padx=(0, 10))
			self.kind_combo = ttk.Combobox(
				filters,
				textvariable=self.kind,
				values=[translate("all_formats"), "JPG", "PNG"],
				state="readonly",
				width=12,
			)

			self.kind_combo.grid(row=0, column=2, padx=(0, 8))
			ttk.Combobox(
				filters,
				textvariable=self.state,
				values=[
					translate("all_results"),
					translate("needs_review"),
					translate("approved_2"),
					translate("original_kept"),
					translate("no_result"),
					translate("errors"),
				],
				state="readonly",
				width=20,
			).grid(row=0, column=3, padx=(0, 10))
			ttk.Label(filters, text=translate("from_kb")).grid(
				row=0, column=4, padx=(0, 5)
			)
			ctk.CTkEntry(filters, textvariable=self.minimum, width=65).grid(
				row=0, column=5
			)

		def _build_workspace(self, outer, style, root):
			self.main_split = ttk.Panedwindow(outer, orient="vertical")

			self.main_split.grid(row=2, column=0, sticky="nsew")
			table = self.table = ttk.Frame(self.main_split)
			self.table_sash = None

			table.rowconfigure(0, weight=1)
			table.columnconfigure(0, weight=1)
			self.main_split.add(table, weight=1)
			columns = ("checked", "name", "original", "result", "saving", "decision")
			self.tree = ttk.Treeview(
				table, columns=columns, show="headings", selectmode="browse", height=7
			)
			self.headings = dict(
				zip(
					columns,
					[
						"☐",
						translate("image"),
						translate("before"),
						translate("after"),
						translate("savings"),
						translate("decision"),
					],
				)
			)

			for key, width in zip(columns, [48, 280, 100, 100, 95, 190]):
				self.tree.heading(
					key,
					text=self.headings[key],
					command=(
						self.toggle_visible
						if key == "checked"
						else lambda k=key: self.sort(k)
					),
				)
				self.tree.column(
					key,
					width=width,
					minwidth=40,
					stretch=key in {"name", "decision"},
					anchor=(
						"center"
						if key == "checked"
						else "e" if key in {"original", "result", "saving"} else "w"
					),
				)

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
			self.preview_label = ttk.Label(
				compare_bar, textvariable=self.preview_title, width=1
			)

			self.preview_label.grid(row=0, column=0, sticky="ew")
			ctk.CTkCheckBox(
				compare_bar,
				text=translate("linked"),
				variable=self.sync,
				width=70,
				command=self.sync_changed,
			).grid(row=0, column=1, padx=(4, 0))
			ctk.CTkCheckBox(
				compare_bar,
				text=translate("compensate"),
				variable=self.compensate_zoom,
				width=105,
				command=lambda: self.preview(preserve=True),
			).grid(row=0, column=2, padx=(4, 0))
			options_button = ttk.Menubutton(
				compare_bar, text=translate("view"), width=9
			)

			options_button.grid(row=0, column=4, padx=(6, 0))
			options_menu = tk.Menu(options_button, tearoff=False)

			options_menu.add_checkbutton(
				label=translate("wheel_step_1_2"), variable=self.regular_zoom_step
			)
			options_menu.add_checkbutton(
				label=translate("40_mp_limit"),
				variable=self.limit_preview,
				command=lambda: self.preview(preserve=True),
			)
			options_menu.add_separator()
			options_menu.add_command(
				label=translate("selection_help"),
				command=lambda: messagebox.showinfo(
					translate("selecting_images"),
					translate("checkboxes_select_images_for_compression"),
				),
			)
			options_button.configure(menu=options_menu)
			self.table_button = ctk.CTkButton(
				compare_bar, text=translate("list"), width=70, command=self.toggle_table
			)

			self.table_button.grid(row=0, column=5, padx=(6, 0))
			self.settings_button = ctk.CTkButton(
				compare_bar,
				text=translate("settings"),
				width=90,
				command=self.toggle_settings,
			)

			self.settings_button.grid(row=0, column=6, padx=(6, 0))
			previews = ttk.Frame(comparison)

			previews.grid(row=1, column=0, sticky="nsew")
			previews.rowconfigure(0, weight=1)
			self.canvases = []

			for col, title in enumerate([translate("original"), translate("result")]):
				frame = ttk.Frame(previews, padding=3, relief="groove", borderwidth=1)

				frame.grid(
					row=0,
					column=col,
					sticky="nsew",
					padx=(0, 5) if col == 0 else (5, 0),
				)
				previews.columnconfigure(col, weight=1, uniform="preview")
				frame.columnconfigure(0, weight=1)
				frame.rowconfigure(2, weight=1)
				header = ttk.Frame(frame)

				header.grid(row=0, column=0, columnspan=2, sticky="ew")
				ttk.Label(header, text=title).pack(side="left")
				controls = ttk.Frame(header)

				controls.pack(side="right")
				ctk.CTkButton(
					controls,
					text="−",
					width=32,
					height=24,
					command=lambda i=col: self.step_zoom(i, -1),
				).pack(side="left")
				zoom = ttk.Combobox(
					controls,
					textvariable=self.zooms[col],
					values=ZOOMS,
					width=9,
					state="readonly",
				)

				zoom.pack(side="left", padx=4)
				zoom.bind("<<ComboboxSelected>>", lambda _, i=col: self.change_zoom(i))
				ctk.CTkButton(
					controls,
					text="+",
					width=32,
					height=24,
					command=lambda i=col: self.step_zoom(i, 1),
				).pack(side="left")
				ttk.Label(
					frame, textvariable=self.preview_info[col], wraplength=320
				).grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 2))
				canvas = tk.Canvas(
					frame,
					background=canvas_bg,
					height=230,
					width=220,
					highlightthickness=0,
				)

				canvas.grid(row=2, column=0, sticky="nsew")
				sy = ttk.Scrollbar(
					frame,
					orient="vertical",
					command=lambda *a, i=col: self.pan(i, "y", *a),
				)

				sy.grid(row=2, column=1, sticky="ns")
				sx = ttk.Scrollbar(
					frame,
					orient="horizontal",
					command=lambda *a, i=col: self.pan(i, "x", *a),
				)

				sx.grid(row=3, column=0, sticky="ew")
				canvas.configure(xscrollcommand=sx.set, yscrollcommand=sy.set)
				canvas.bind(
					"<Control-MouseWheel>", lambda e, i=col: self.wheel_zoom(e, i)
				)
				canvas.bind(
					"<Control-Button-4>", lambda e, i=col: self.wheel_zoom(e, i, 1)
				)
				canvas.bind(
					"<Control-Button-5>", lambda e, i=col: self.wheel_zoom(e, i, -1)
				)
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
			line_height = tkfont.nametofont("TkDefaultFont").metrics("linespace")
			decision_space = ttk.Frame(decisions, height=2 * line_height + 2)

			decision_space.pack(fill="x", pady=(0, 2))
			decision_space.pack_propagate(False)
			self.decision_label = ttk.Label(
				decision_space, textvariable=self.decision, wraplength=700
			)

			self.decision_label.pack(anchor="w")
			decision_buttons = ttk.Frame(decisions)

			decision_buttons.pack(fill="x")
			self.yes_button = ctk.CTkButton(
				decision_buttons,
				text=translate("approve_result"),
				width=170,
				command=lambda: self.approve(True),
			)

			self.yes_button.pack(side="left")
			self.no_button = ctk.CTkButton(
				decision_buttons,
				text=translate("keep_original"),
				width=160,
				command=lambda: self.approve(False),
			)

			self.no_button.pack(side="left", padx=6)
			self.bulk_button = ttk.Menubutton(
				decision_buttons, text=translate("for_checked")
			)

			self.bulk_button.pack(side="right")
			self.bulk_menu = tk.Menu(self.bulk_button, tearoff=False)

			self.bulk_menu.add_command(
				label=translate("approve_suitable_results"),
				command=lambda: self.approve_checked(True),
			)
			self.bulk_menu.add_command(
				label=translate("keep_originals"),
				command=lambda: self.approve_checked(False),
			)
			self.bulk_button.configure(menu=self.bulk_menu)

		def _build_settings(self, body, canvas_bg):
			sidebar = self.sidebar = ttk.Frame(body, width=280)

			sidebar.grid(row=0, column=1, sticky="ns")
			sidebar.grid_propagate(False)
			sidebar.rowconfigure(0, weight=1)
			sidebar.columnconfigure(0, weight=1)
			self.settings_canvas = tk.Canvas(
				sidebar, highlightthickness=0, width=260, background=canvas_bg
			)

			self.settings_canvas.grid(row=0, column=0, sticky="nsew")
			settings_scroll = ttk.Scrollbar(
				sidebar, orient="vertical", command=self.settings_canvas.yview
			)

			settings_scroll.grid(row=0, column=1, sticky="ns")
			self.settings_canvas.configure(yscrollcommand=settings_scroll.set)
			settings = ttk.Frame(self.settings_canvas, padding=(3, 0, 5, 3))
			settings_window = self.settings_canvas.create_window(
				0, 0, window=settings, anchor="nw"
			)

			settings.bind("<Configure>", self.update_settings_scrollregion)

			def resize_settings(event):
				self.settings_canvas.itemconfigure(settings_window, width=event.width)
				self.update_settings_scrollregion()

			self.settings_canvas.bind("<Configure>", resize_settings)
			ttk.Label(settings, text=translate("compression_settings")).pack(
				anchor="w", pady=(0, 5)
			)
			quality_bar = ttk.Frame(settings)

			quality_bar.pack(fill="x")
			ttk.Label(quality_bar, text=translate("jpg_quality")).pack(side="left")
			ttk.Label(quality_bar, textvariable=self.quality_label).pack(side="right")
			self.control(
				ctk.CTkSlider(
					settings,
					variable=self.quality,
					from_=1,
					to=95,
					command=self.quality_changed,
				)
			).pack(fill="x", pady=(4, 0))
			ttk.Label(settings, text=translate("smaller_file_higher_quality")).pack(
				anchor="w", pady=(0, 6)
			)
			preset = self.control(
				ttk.Combobox(
					settings,
					textvariable=self.profile,
					values=list(PROFILES),
					state="readonly",
				),
				"readonly",
			)

			preset.pack(fill="x", pady=(0, 5))
			preset.bind("<<ComboboxSelected>>", lambda _: self.use_preset())
			ttk.Label(settings, text=translate("maximum_edge")).pack(
				anchor="w", pady=(0, 5)
			)
			self.control(
				ttk.Combobox(
					settings,
					textvariable=self.edge,
					values=[translate("do_not_resize"), "2560", "1920", "1280", "960"],
					state="readonly",
				),
				"readonly",
			).pack(fill="x", pady=(0, 4))
			png = self.collapsible(settings, "png_settings")

			ttk.Label(png, text=translate("lossless_level_0_9")).pack(
				anchor="w", pady=(0, 4)
			)
			level = self.control(
				ttk.Combobox(
					png,
					textvariable=self.png_level,
					values=list(range(10)),
					state="readonly",
				),
				"readonly",
			)

			level.pack(fill="x", pady=(0, 4))
			self.png_controls.append(level)
			ttk.Label(png, text=translate("colors")).pack(anchor="w", pady=(0, 4))
			mode = self.control(
				ttk.Combobox(
					png,
					textvariable=self.png_mode,
					values=list(PNG_MODES),
					state="readonly",
				),
				"readonly",
			)

			mode.pack(fill="x")
			self.png_controls.append(mode)
			ttk.Label(
				png,
				text=translate("palette_reduction_changes_colors_with"),
				wraplength=235,
			).pack(anchor="w", pady=(6, 0))
			experimental = self.collapsible(settings, "experimental")

			self.control(
				ctk.CTkCheckBox(
					experimental,
					text=translate("png_jpg_lossy"),
					variable=self.convert_png,
					command=self.update_actions,
				)
			).pack(anchor="w")
			self.background_button = self.control(
				ctk.CTkButton(
					experimental,
					text=translate("transparency_background"),
					command=self.choose_background,
				)
			)

			self.background_button.pack(fill="x", pady=(7, 3))
			ttk.Label(experimental, textvariable=self.jpeg_background).pack(anchor="w")
			ttk.Label(
				experimental,
				text=translate("quality_uses_the_jpg_slider"),
				wraplength=235,
			).pack(anchor="w", pady=(6, 0))
			ttk.Label(
				settings,
				text=translate("settings_apply_on_the_next"),
				wraplength=235,
			).pack(anchor="w", pady=(8, 0))
			self.bind_settings_wheel(self.settings_canvas)
			processing = ttk.Frame(sidebar, padding=(3, 5, 5, 0))

			processing.grid(row=1, column=0, columnspan=2, sticky="ew")
			line_height = tkfont.nametofont("TkDefaultFont").metrics("linespace")
			selection_space = ttk.Frame(processing, height=2 * line_height)

			selection_space.pack(fill="x", pady=(0, 6))
			selection_space.pack_propagate(False)
			ttk.Label(
				selection_space, textvariable=self.selection_info, wraplength=255
			).pack(anchor="w")
			self.compress_button = ctk.CTkButton(
				processing, text=translate("compress_selected_0"), command=self.compress
			)

			self.compress_button.pack(fill="x")
			ttk.Label(
				processing,
				text=translate("recompression_will_reset_their_approval"),
				wraplength=255,
			).pack(anchor="w", pady=(5, 0))

		def _build_status_bar(self, outer):
			status_bar = ttk.Frame(outer, padding=(0, 4, 0, 0))

			status_bar.grid(row=3, column=0, sticky="ew")
			status_bar.columnconfigure(0, weight=1)
			progress_space = ttk.Frame(status_bar, height=20)

			progress_space.grid(row=0, column=0, columnspan=4, sticky="ew", pady=(0, 3))
			progress_space.grid_propagate(False)
			progress_space.columnconfigure(0, weight=1)
			self.progress = ttk.Progressbar(progress_space, mode="indeterminate")

			self.progress.grid(row=0, column=0, sticky="ew")
			self.progress.grid_remove()
			self.status_label = ttk.Label(status_bar, textvariable=self.status, width=1)

			self.status_label.grid(row=1, column=0, sticky="ew")
			ttk.Label(status_bar, textvariable=self.summary, width=38).grid(
				row=1, column=1, padx=(8, 0)
			)
			self.log_button = ctk.CTkButton(
				status_bar, text=translate("log_3"), width=90, command=self.toggle_log
			)

			self.log_button.grid(row=1, column=2, padx=(8, 0))
			self.commit_button = ctk.CTkButton(
				status_bar,
				text=translate("save_copy_0_changes"),
				width=240,
				command=self.commit,
			)

			self.commit_button.grid(row=1, column=3, padx=(8, 0))
			self.logs_frame = ttk.Frame(outer, padding=(0, 8, 0, 0))

			self.logs_frame.columnconfigure(0, weight=1)
			ttk.Label(
				self.logs_frame,
				text=translate("automatic_log_0").format(self.log_path),
				wraplength=900,
			).grid(row=0, column=0, sticky="w")
			ctk.CTkButton(
				self.logs_frame, text=translate("save_log_as"), command=self.save_log
			).grid(row=0, column=1, sticky="e", padx=(8, 0))
			from tkinter.scrolledtext import ScrolledText

			self.log_text = ScrolledText(
				self.logs_frame, height=6, wrap="word", state="disabled"
			)

			self.log_text.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))

		def control(self, widget, normal_state="normal"):
			self.input_controls.append((widget, normal_state))

			return widget

		def filter_changed(self, *_):
			if not self.changing_language:
				self.refresh()

		def change_language(self, language):
			old_language = localization.LANGUAGE

			if self.busy or language == old_language:
				self.language_choice.set(old_language.upper())

				return

			try:
				new_catalogue = localization.load_catalog(language)
				localization.validate_catalogue(new_catalogue)
				save_language(language)
			except (OSError, ValueError, KeyError) as exc:
				self.language_choice.set(old_language.upper())
				messagebox.showerror(
					translate("language_settings"),
					translate("language_save_error").format(exc),
				)

				return

			old_catalogue = localization.MESSAGES
			self.changing_language = True

			try:
				self.translate_interface(old_catalogue, new_catalogue)
				localization.activate_language(language, new_catalogue)
				self.update_localized_options()
			finally:
				self.changing_language = False

			self.language_choice.set(language.upper())
			self.root.title(translate("word_image_compressor_2_2"))
			self.refresh_memory_info()
			self.refresh()

		def translate_interface(self, old_catalogue, new_catalogue):
			option_keys = {
				str(self.kind): ("all_formats",),
				str(self.state): (
					"all_results", "needs_review", "approved_2", "original_kept",
					"no_result", "errors",
				),
				str(self.profile): ("gentle", "medium", "strong", "custom"),
				str(self.png_mode): (
					"lossless", "256_colors_lossy", "128_colors_lossy",
					"64_colors_lossy",
				),
				str(self.edge): ("do_not_resize",),
				str(self.zooms[0]): ("fit",),
				str(self.zooms[1]): ("fit",),
			}
			variables = (
				self.kind, self.state, self.profile, self.png_mode, self.edge,
				*self.zooms,
			)

			for variable in variables:
				value = localization.translate_value(
					variable.get(), old_catalogue, new_catalogue,
					option_keys[str(variable)],
				)
				variable.set(value)

			for variable in (self.path, self.backup_status, self.status, self.memory_info):
				variable.set(localization.translate_message(
					variable.get(), old_catalogue, new_catalogue
				))

			for picture in self.pictures:
				if picture.note.startswith(old_catalogue["error_3"]):
					detail = picture.note[len(old_catalogue["error_3"]):]
					picture.note = (
						new_catalogue["error_3"]
						+ localization.translate_message(
							detail, old_catalogue, new_catalogue
						)
					)
				else:
					picture.note = localization.translate_value(
						picture.note, old_catalogue, new_catalogue
					)

			self.headings = {
				key: localization.translate_value(value, old_catalogue, new_catalogue)
				for key, value in self.headings.items()
			}
			self.translate_widgets(self.root, old_catalogue, new_catalogue, option_keys)

		def translate_widgets(self, widget, old_catalogue, new_catalogue, option_keys):
			if isinstance(widget, tk.Menu):
				last = widget.index("end")

				if last is not None:
					for index in range(last + 1):
						if widget.type(index) in {"separator", "tearoff"}:
							continue

						label = widget.entrycget(index, "label")
						widget.entryconfigure(index, label=localization.translate_message(
							label, old_catalogue, new_catalogue
						))

			elif isinstance(widget, ttk.Combobox):
				keys = option_keys.get(str(widget.cget("textvariable")))

				if keys:
					values = [
						localization.translate_value(str(value), old_catalogue,
							new_catalogue, keys)
						for value in widget.cget("values")
					]
					widget.configure(values=values)

			elif not isinstance(getattr(widget, "master", None), ctk.CTkBaseClass):
				try:
					text_variable = widget.cget("textvariable")
				except (AttributeError, tk.TclError, ValueError):
					text_variable = None

				if not text_variable:
					try:
						text = widget.cget("text")
					except (AttributeError, tk.TclError, ValueError):
						text = None

					if isinstance(text, str) and text:
						prefix = text[:2] if text.startswith(("▸ ", "▾ ")) else ""
						translated = localization.translate_message(
							text[len(prefix):], old_catalogue, new_catalogue
						)

						if translated != text[len(prefix):]:
							widget.configure(text=prefix + translated)

			for child in widget.winfo_children():
				self.translate_widgets(child, old_catalogue, new_catalogue, option_keys)

		def update_localized_options(self):
			global PNG_NOTE

			PROFILES.clear()
			PROFILES.update({
				translate("gentle"): 90,
				translate("medium"): 75,
				translate("strong"): 50,
			})
			PNG_MODES.clear()
			PNG_MODES.update({
				translate("lossless"): 0,
				translate("256_colors_lossy"): 256,
				translate("128_colors_lossy"): 128,
				translate("64_colors_lossy"): 64,
			})
			ZOOMS[0] = translate("fit")
			PNG_NOTE = translate("png_levels_0_9_are")

		def update_memory(self):
			self.refresh_memory_info()
			self.root.after(2000, self.update_memory)

		def refresh_memory_info(self):
			try:
				self.memory_info.set(
					translate("memory_0").format(
						size_text(self.process.memory_info().rss)
					)
				)
			except (psutil.Error, OSError):
				self.memory_info.set(translate("memory"))

		def toggle_settings(self):
			if self.sidebar.winfo_manager():
				self.sidebar.grid_remove()
				self.settings_button.configure(text=translate("settings_2"))
			else:
				self.sidebar.grid()
				self.settings_button.configure(text=translate("settings"))

		def toggle_table(self):
			if str(self.table) in self.main_split.panes():
				self.table_sash = self.main_split.sashpos(0)

				self.main_split.forget(self.table)
				self.filters.grid_remove()
				self.table_button.configure(text=translate("list_2"))
				self.canvases[0].focus_set()
			else:
				self.filters.grid()
				self.main_split.insert(0, self.table, weight=1)
				self.table_button.configure(text=translate("list"))
				self.root.after_idle(self.restore_table_sash)

		def restore_table_sash(self):
			if (
				self.table_sash is not None
				and str(self.table) in self.main_split.panes()
			):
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
				steps = -(1 if event.delta > 0 else -1) * max(
					1, abs(event.delta) // 120
				)
			else:
				return "break"

			self.settings_canvas.yview_scroll(steps, "units")

			return "break"

		def collapsible(self, parent, title_key):
			container = ttk.Frame(parent)

			container.pack(fill="x", pady=(1, 2))
			body = ttk.Frame(container, padding=(3, 3, 0, 3))

			def toggle():
				if body.winfo_manager():
					body.pack_forget()
					button.configure(text="▸ " + translate(title_key))
				else:
					body.pack(fill="x")
					button.configure(text="▾ " + translate(title_key))

			button = ctk.CTkButton(
				container, text="▸ " + translate(title_key), command=toggle
			)

			button.pack(fill="x")

			return body

		def initial_split(self):
			if (
				len(self.main_split.panes()) > 1
				and self.main_split.winfo_height() > 200
			):
				self.main_split.sashpos(
					0, min(235, round(self.main_split.winfo_height() * 0.29))
				)

		def resize_labels(self, event):
			if event.widget is not self.root:
				return

			self.decision_label.configure(wraplength=max(300, event.width - 350))

		def quality_changed(self, value):
			quality = round(float(value))

			self.quality_label.set(f"{quality} / 95")
			self.profile.set(
				next(
					(name for name, q in PROFILES.items() if q == quality),
					translate("custom"),
				)
			)

		def toggle_log(self):
			if self.logs_frame.winfo_manager():
				self.logs_frame.grid_remove()
				self.log_button.configure(text=translate("log_3"))
			else:
				self.logs_frame.grid(row=4, column=0, sticky="ew")
				self.log_button.configure(text=translate("log_2"))

		def current_picture(self):
			if self.current is not None and 0 <= self.current < len(self.pictures):
				return self.pictures[self.current]

			return None

		def can_approve(self, picture):
			return (
				picture is not None
				and picture.result is not None
				and len(picture.result) < len(picture.original)
			)

		def decision_text(self, index):
			picture = self.pictures[index]

			if picture.approved:
				return translate("approved_3")

			if index in self.kept:
				return translate("original_kept")

			if picture.note.startswith(translate("error_2")):
				return translate("compression_error")

			if picture.result is not None:
				return (
					translate("review")
					if self.can_approve(picture)
					else translate("size_did_not_decrease")
				)

			return picture.note

		def update_actions(self):
			checked = self.checked.intersection(range(len(self.pictures)))
			visible = {int(row) for row in self.tree.get_children()}
			hidden_count = len(checked - visible)
			hidden_text = (
				translate("hidden_by_filter_0").format(hidden_count)
				if hidden_count
				else ""
			)

			self.selection_info.set(
				translate("selected_for_processing_0_2").format(len(checked))
				+ hidden_text
			)
			self.compress_button.configure(
				text=translate("compress_selected_0_2").format(len(checked)),
				state="normal" if checked and not self.busy else "disabled",
			)

			approved = [
				picture
				for picture in self.pictures
				if picture.approved and self.can_approve(picture)
			]
			savings = sum(
				len(picture.original) - len(picture.result) for picture in approved
			)

			self.summary.set(
				translate("approved_0_of_1_saved").format(
					len(approved), len(self.pictures), size_text(savings)
				)
			)
			count = len(approved)

			if localization.LANGUAGE == "en":
				noun = translate("change") if count == 1 else translate("changes")
			elif count % 10 == 1 and count % 100 != 11:
				noun = translate("change")
			elif count % 10 in {2, 3, 4} and count % 100 not in {12, 13, 14}:
				noun = translate("changes_2")
			else:
				noun = translate("changes")

			self.commit_button.configure(
				text=translate("save_copy_0_1").format(count, noun),
				state="normal" if count and not self.busy else "disabled",
			)

			picture = self.current_picture()
			can_approve = (
				self.can_approve(picture) and not picture.approved and not self.busy
			)
			can_keep_original = (
				picture is not None
				and picture.result is not None
				and self.current not in self.kept
				and not self.busy
			)

			self.yes_button.configure(state="normal" if can_approve else "disabled")
			self.no_button.configure(
				state="normal" if can_keep_original else "disabled"
			)
			self.bulk_button.configure(
				state="normal" if checked and not self.busy else "disabled"
			)
			self.open_button.configure(state="disabled" if self.busy else "normal")

			if picture is None:
				decision = translate("select_a_row_to_compare")
			elif picture.approved:
				decision = translate("approved_the_separate_docx_will")
			elif self.current in self.kept:
				decision = translate("original_kept_the_result_will")
			elif picture.note.startswith(translate("error_2")):
				decision = picture.note
			elif picture.result is None:
				decision = translate("no_result_yet_check_an")
			elif not self.can_approve(picture):
				decision = translate("size_did_not_decrease_the")
			else:
				decision = translate("result_not_yet_approved_the")

			self.decision.set(decision)

			for widget, normal_state in self.input_controls:
				widget.configure(state="disabled" if self.busy else normal_state)

			for widget in self.png_controls:
				widget.configure(
					state=(
						"disabled"
						if self.busy or self.convert_png.get()
						else "readonly"
					)
				)

			self.background_button.configure(
				state=(
					"normal" if self.convert_png.get() and not self.busy else "disabled"
				)
			)

			for key, label in self.headings.items():
				if key == "checked":
					all_checked = bool(visible) and visible.issubset(checked)

					self.tree.heading(key, text="☑" if all_checked else "☐")
				else:
					self.tree.heading(
						key,
						text=label
						+ (
							(" ↓" if self.descending else " ↑")
							if key == self.sort_key
							else ""
						),
					)

		def on_tree_select(self, _event=None):
			if self.refreshing:
				return

			rows = self.tree.selection()

			if rows:
				if int(rows[0]) == self.current:
					return

				self.current = int(rows[0])

			self.update_actions()
			self.preview()

		def arrow_key(self, event):
			if (
				event.widget not in (self.root, self.tree, *self.canvases)
				or event.state & 0xD
			):
				return

			rows = list(self.tree.get_children())

			if event.keysym in ("Up", "Down"):
				if rows:
					position = (
						rows.index(str(self.current))
						if str(self.current) in rows
						else 0
					)
					position = max(
						0,
						min(
							len(rows) - 1,
							position + (-1 if event.keysym == "Up" else 1),
						),
					)
					row = rows[position]

					if str(self.current) != row:
						self.tree.selection_set(row)
						self.tree.focus(row)
						self.tree.see(row)
						self.on_tree_select()
			elif not self.busy:
				picture = self.current_picture()

				if (
					event.keysym == "Left"
					and self.can_approve(picture)
					and not picture.approved
				):
					self.approve(True)
				elif (
					event.keysym == "Right"
					and picture is not None
					and picture.result is not None
					and self.current not in self.kept
				):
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
			self.status.set(translate("decision_applied_to_checked_images"))

		def use_preset(self):
			value = PROFILES.get(self.profile.get(), round(self.quality.get()))

			self.quality.set(value)
			self.quality_label.set(f"{value} / 95")

		def choose_background(self):
			from tkinter import colorchooser

			color = colorchooser.askcolor(
				color=self.jpeg_background.get(),
				title=translate("background_for_transparent_png_jpg"),
			)[1]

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
			self.drag_canvases = [
				self.canvases[i] for i in ([0, 1] if self.sync.get() else [index])
			]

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
				self.zooms[1 - index].set(self.zooms[index].get())

			self.preview(preserve=True, anchor=anchor)

		def step_zoom(self, index, direction, anchor=None, regular=False):
			value = self.zooms[index].get()

			if value == translate("fit"):
				canvas = self.canvases[index]
				value = f"{getattr(canvas, 'scale_percent', 100):.0f}%"

			current = float(value.rstrip("%"))

			if regular:
				new = min(
					800, max(10, round(current * (1.2 if direction > 0 else 1 / 1.2)))
				)
			else:
				levels = [10, 25, 50, 75, 100, 150, 200, 400, 800]
				choices = [
					v
					for v in levels
					if (v > current + 0.5 if direction > 0 else v < current - 0.5)
				]
				new = (
					(min(choices) if direction > 0 else max(choices))
					if choices
					else (800 if direction > 0 else 10)
				)

			self.zooms[index].set(f"{new}%")
			self.change_zoom(index, anchor=anchor)

		def wheel_zoom(self, event, index, direction=None):
			if direction is not None or event.delta:
				self.step_zoom(
					index,
					(
						direction
						if direction is not None
						else (1 if event.delta > 0 else -1)
					),
					anchor=(index, event.x, event.y),
					regular=self.regular_zoom_step.get(),
				)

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
			self.events.put(
				(
					"log",
					f"{datetime.now():%H:%M:%S} [{logging.getLevelName(level)}] {message}",
					None,
				)
			)

		def callback_error(self, kind, value, tb):
			self.emit(
				translate("interface_error_2")
				+ "".join(traceback.format_exception(kind, value, tb)),
				logging.ERROR,
			)
			messagebox.showerror(
				translate("interface_error"),
				translate("0_see_the_operation_log").format(value),
			)

		def save_log(self):
			filename = filedialog.asksaveasfilename(
				title=translate("save_log"),
				defaultextension=".log",
				filetypes=[(translate("log"), "*.log"), (translate("text"), "*.txt")],
			)

			if not filename:
				return

			try:
				output = Path(filename)

				if output.suffix.lower() not in {".log", ".txt"}:
					raise ValueError(translate("use_the_log_or_txt"))

				for handler in self.logger.handlers:
					handler.flush()

				with (
					self.log_path.open("rb") as log_file,
					output.open("xb") as output_file,
				):
					shutil.copyfileobj(log_file, output_file)

				self.emit(translate("log_copy_saved_0").format(output))
			except Exception as exc:
				messagebox.showerror(translate("log"), str(exc))

		def run(self, work, done, total=None, before_work=None):
			if self.busy:
				return

			self.busy = True

			self.update_actions()
			self.progress.grid()
			self.progress.configure(
				mode="determinate" if total is not None else "indeterminate",
				value=0,
				maximum=total or 100,
			)

			if total is None:
				self.progress.start(15)

			def worker():
				try:
					self.events.put((done, work(), None))
				except Exception as exc:
					self.emit(traceback.format_exc(), logging.ERROR)
					self.events.put((done, None, str(exc)))

			def start_worker():
				try:
					if before_work is not None:
						before_work()

					threading.Thread(target=worker, daemon=True).start()
				except Exception as exc:
					self.emit(traceback.format_exc(), logging.ERROR)
					self.events.put((done, None, str(exc)))

			if before_work is None:
				start_worker()
			else:
				self.root.after(25, start_worker)

		def poll(self):
			self.root.after(100, self.poll)
			changed_indices = set()
			log_messages = []

			def flush_updates():
				if log_messages:
					self.log_text.configure(state="normal")
					self.log_text.insert("end", "\n".join(log_messages) + "\n")
					self.log_text.see("end")
					self.log_text.configure(state="disabled")
					log_messages.clear()

				if changed_indices:
					update_preview = self.current in changed_indices

					self.refresh(update_preview=update_preview)
					changed_indices.clear()

			for _ in range(200):
				try:
					done, result, error = self.events.get_nowait()
				except queue.Empty:
					break

				if done == "log":
					log_messages.append(result)
					continue

				if done == "item":
					i, data, error, completed, total = result
					picture = self.pictures[i]
					picture.approved = False
					picture.result = data
					picture.note = (
						(translate("error_3") + error)
						if error
						else (
							translate("done_review")
							if len(data) < len(picture.original)
							else translate("size_did_not_decrease")
						)
					)

					self.progress.configure(value=completed)
					self.status.set(
						translate("processed_0_1_2").format(
							completed, total, Path(picture.name).name
						)
					)
					changed_indices.add(i)
					continue

				flush_updates()
				self.busy = False

				self.progress.stop()
				self.progress.grid_remove()

				if error:
					self.status.set(translate("operation_failed_the_original_file"))
					messagebox.showerror(translate("error"), error)
				else:
					done(result)

				self.update_actions()

			flush_updates()

		def open_file(self):
			if self.busy:
				return

			if self.dirty and any(
				picture.result is not None for picture in self.pictures
			):
				if not messagebox.askyesno(
					translate("open_another_file"),
					translate("unsaved_compression_results_will_be"),
				):
					return

			filename = filedialog.askopenfilename(filetypes=[("Word DOCX", "*.docx")])

			if not filename:
				return

			source = Path(filename).resolve()

			if source.suffix.lower() != ".docx":
				messagebox.showerror(
					translate("format"),
					translate("only_docx_is_supported_first"),
				)

				return

			self.status.set(translate("creating_a_separate_backup_and"))
			self.emit(translate("opening_document_0").format(source))

			def work():
				backup = make_backup(source)

				self.emit(translate("backup_created_0").format(backup))

				return backup, inspect_document(backup, self.emit)

			def done(result):
				self.source, self.backup, self.pictures = source, result[0], result[1]

				self.checked.clear()
				self.check_anchor = None

				self.kept.clear()
				self.current = None
				self.dirty = False
				self.preview_cache_key = None

				self.path.set(
					f"{source.name} · {size_text(self.backup.stat().st_size)}"
				)
				self.backup_status.set(translate("backup_created_in_the_backups"))
				self.open_button.configure(text=translate("choose_another_file"))
				self.query.set("")
				self.minimum.set("0")
				self.kind.set(translate("all_formats"))
				self.state.set(translate("all_results"))
				self.refresh()
				self.preview()
				self.status.set(
					translate("jpg_png_images_0_backup").format(
						len(self.pictures), self.backup
					)
				)
				self.emit(
					translate("document_loaded_available_images_0").format(
						len(self.pictures)
					)
				)

				if not self.pictures:
					messagebox.showinfo(
						translate("images"),
						translate("no_jpg_png_images_found"),
					)

			self.run(work, done)

		def visible(self, picture, index=None):
			try:
				minimum = max(0, float(self.minimum.get().replace(",", "."))) * 1024
			except ValueError:
				minimum = 0

			if index is None:
				index = next(
					(i for i, item in enumerate(self.pictures) if item is picture), None
				)

			return (
				self.query.get().lower() in picture.name.lower()
				and (
					self.kind.get() == translate("all_formats")
					or picture.format
					== ("JPEG" if self.kind.get() == "JPG" else self.kind.get())
				)
				and len(picture.original) >= minimum
				and (
					self.state.get() == translate("all_results")
					or (
						self.state.get() == translate("approved_2") and picture.approved
					)
					or (
						self.state.get() == translate("needs_review")
						and picture.result is not None
						and not picture.approved
						and index not in self.kept
					)
					or (
						self.state.get() == translate("original_kept")
						and index in self.kept
					)
					or (
						self.state.get() == translate("no_result")
						and picture.result is None
					)
					or (
						self.state.get() == translate("errors")
						and picture.note.startswith(translate("error_2"))
					)
				)
			)

		def sort(self, key):
			self.descending = (
				not self.descending
				if key == self.sort_key
				else key in {"original", "result", "saving"}
			)
			self.sort_key = key

			self.refresh()

		def refresh(self, update_preview=True):
			old_current = self.current
			previous_scroll = self.tree.yview()

			def sort_value(index):
				picture = self.pictures[index]
				values = {
					"checked": index in self.checked,
					"name": picture.name,
					"original": len(picture.original),
					"result": len(picture.result) if picture.result is not None else -1,
					"saving": (
						(1 - len(picture.result) / len(picture.original))
						if picture.result
						else -1
					),
					"decision": self.decision_text(index),
				}

				return values[self.sort_key]

			indices = sorted(
				(
					index
					for index, picture in enumerate(self.pictures)
					if self.visible(picture, index)
				),
				key=sort_value,
				reverse=self.descending,
			)
			self.refreshing = True

			self.tree.delete(*self.tree.get_children())

			for index in indices:
				picture = self.pictures[index]
				saving = (
					f"{100 * (1 - len(picture.result) / len(picture.original)):.1f}%"
					if picture.result
					else "—"
				)
				display_format = (
					f"{picture.format}→{picture.output_format}"
					if picture.output_format != picture.format
					else picture.format
				)

				self.tree.insert(
					"",
					"end",
					iid=str(index),
					values=(
						"☑" if index in self.checked else "☐",
						f"{Path(picture.name).name} · {display_format}",
						size_text(len(picture.original)),
						size_text(len(picture.result)) if picture.result else "—",
						saving,
						self.decision_text(index),
					),
				)

			if self.current not in indices:
				self.current = indices[0] if indices else None

			if self.current is not None:
				self.tree.selection_set(str(self.current))
				self.tree.focus(str(self.current))

			if previous_scroll:
				self.tree.yview_moveto(previous_scroll[0])

			self.refreshing = False

			self.update_actions()

			if update_preview or old_current != self.current:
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
					indices = {int(item) for item in rows[start : end + 1]}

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
			picture = self.pictures[index]
			old = picture.approved

			if not value:
				picture.approved = False

				if picture.result is not None:
					self.kept.add(index)
					self.dirty = True

					self.emit(translate("kept_original_0").format(picture.name))
			elif self.can_approve(picture):
				picture.approved = True

				self.kept.discard(index)

			if old != picture.approved:
				self.dirty = True
				action = (
					translate("approved")
					if picture.approved
					else translate("approval_removed")
				)

				self.emit(f"{action}: {picture.name}")

		def approve(self, value):
			if self.busy:
				return

			rows = list(self.tree.get_children())
			current = self.current
			position = rows.index(str(current)) if str(current) in rows else -1

			for i in self.selected():
				self.set_approved(i, value)

			if (
				position >= 0
				and self.pictures[current].result is not None
				and (not value or self.pictures[current].approved)
			):
				self.current = next(
					(
						int(row)
						for row in rows[position + 1 :]
						if self.visible(self.pictures[int(row)], int(row))
					),
					current,
				)

			self.refresh()

			if self.current is not None:
				self.tree.see(str(self.current))

			count = sum(picture.approved for picture in self.pictures)

			self.status.set(translate("approved_0_only_results_smaller").format(count))

		def compress(self):
			if self.busy:
				return

			indices = sorted(self.checked.intersection(range(len(self.pictures))))

			if not indices:
				messagebox.showinfo(
					translate("selection"),
					translate("check_images_for_processing_click"),
				)

				return

			quality = round(self.quality.get())
			png_level = self.png_level.get()
			png_colors = PNG_MODES[self.png_mode.get()]
			convert_png = self.convert_png.get()
			background = self.jpeg_background.get()
			edge = (
				0
				if self.edge.get() == translate("do_not_resize")
				else int(self.edge.get())
			)

			self.status.set(
				translate("compressing_selected_images_0").format(len(indices))
			)
			self.emit(
				translate("starting_compression_0_images_jpg").format(
					len(indices),
					quality,
					png_level,
					png_colors or translate("unlimited"),
					edge or translate("no_resizing"),
				)
			)
			self.emit(
				translate("png_jpg_experiment_0_background").format(
					translate("enabled") if convert_png else translate("disabled"),
					background,
				)
			)
			self.dirty = True

			for i in indices:
				picture = self.pictures[i]

				if picture.approved:
					self.emit(
						translate("approval_reset_before_recompression_0").format(
							picture.name
						)
					)

				picture.approved = False
				picture.result = None
				picture.note = translate("queued")

				self.kept.discard(i)

			def work():
				errors = 0
				started = time.perf_counter()

				for completed, i in enumerate(indices, 1):
					picture = self.pictures[i]

					self.emit(
						translate("0_1_compressing_2_3").format(
							completed,
							len(indices),
							picture.name,
							picture.format,
							picture.width,
							picture.height,
							size_text(len(picture.original)),
						)
					)
					began = time.perf_counter()

					try:
						data = compress_picture(
							picture,
							quality,
							edge,
							png_level,
							png_colors,
							convert_png,
							background,
						)

						with Image.open(io.BytesIO(data)) as image:
							dimensions = f"{image.format}; {image.width}×{image.height}"

						error = None

						self.emit(
							translate("0_1_done_2_3").format(
								completed,
								len(indices),
								picture.name,
								size_text(len(picture.original)),
								size_text(len(data)),
								dimensions,
								100 * (1 - len(data) / len(picture.original)),
								time.perf_counter() - began,
							)
						)
					except Exception as exc:
						errors += 1
						data, error = None, str(exc)

						self.emit(
							translate("compression_error_0_1").format(
								picture.name, traceback.format_exc()
							),
							logging.ERROR,
						)

					self.events.put(
						("item", (i, data, error, completed, len(indices)), None)
					)

				self.emit(
					translate("compression_complete_images_0_errors").format(
						len(indices), errors, time.perf_counter() - started
					)
				)

				return errors

			def done(errors):
				self.status.set(
					translate("processed_0_errors_1_compare").format(
						len(indices), errors
					)
				)

			self.run(work, done, total=len(indices), before_work=self.refresh)

		def preview(self, preserve=False, anchor=None):
			centers = []

			for canvas in self.canvases:
				bounds = getattr(canvas, "preview_bounds", None)

				if bounds:
					centers.append(
						(
							(canvas.canvasx(canvas.winfo_width() / 2) - bounds[0])
							/ max(1, bounds[2] - bounds[0]),
							(canvas.canvasy(canvas.winfo_height() / 2) - bounds[1])
							/ max(1, bounds[3] - bounds[1]),
						)
					)
				else:
					centers.append((0.5, 0.5))

			pointer = None

			if anchor is not None:
				source_index, pointer_x, pointer_y = anchor
				canvas = self.canvases[source_index]
				bounds = getattr(canvas, "preview_bounds", None)

				if bounds:
					pointer = (
						(canvas.canvasx(pointer_x) - bounds[0])
						/ max(1, bounds[2] - bounds[0]),
						(canvas.canvasy(pointer_y) - bounds[1])
						/ max(1, bounds[3] - bounds[1]),
						pointer_x / max(1, canvas.winfo_width()),
						pointer_y / max(1, canvas.winfo_height()),
					)

			indices = self.selected()

			if not indices:
				for canvas in self.canvases:
					canvas.delete("all")
					canvas.configure(scrollregion=(0, 0, 1, 1))
					canvas.preview_bounds = None
					canvas.preview_source = None

				self.photos = [None, None]

				self.preview_title.set(
					translate("no_images_match_the_current")
					if self.pictures
					else translate("choose_an_image_to_compare")
				)

				for title, var in zip(
					[translate("before"), translate("after")], self.preview_info
				):
					var.set(f"{title}: —")

				self.preview_cache_key = None
				self.preview_cache = []

				return

			picture = self.pictures[indices[0]]

			self.preview_title.set(Path(picture.name).name)

			try:
				cache_key = (id(picture.original), id(picture.result))

				if getattr(self, "preview_cache_key", None) != cache_key:
					self.preview_cache_key = None
					self.preview_cache = []

					for data in (picture.original, picture.result):
						if data is None:
							self.preview_cache.append(None)
						else:
							with Image.open(io.BytesIO(data)) as original:
								self.preview_cache.append(
									ImageOps.exif_transpose(original).convert("RGBA")
								)

					self.preview_cache_key = cache_key

				fit_box = (
					max(1, min(canvas.winfo_width() for canvas in self.canvases) - 12),
					max(1, min(canvas.winfo_height() for canvas in self.canvases) - 12),
				)
				reference = self.preview_cache[0]
				compensation = (
					reference.width / self.preview_cache[1].width
					if self.compensate_zoom.get() and self.preview_cache[1] is not None
					else 1.0
				)
				factors = (1.0, compensation)
				shared_fit = min(
					[1.0]
					+ [
						min(
							fit_box[0] / (image.width * factor),
							fit_box[1] / (image.height * factor),
						)
						for image, factor in zip(self.preview_cache, factors)
						if image is not None
					]
				)

				for index, (canvas, data) in enumerate(
					zip(self.canvases, [picture.original, picture.result])
				):
					if data is None:
						self.preview_info[index].set(
							translate("after_not_processed_yet")
						)
						canvas.delete("all")
						canvas.configure(
							scrollregion=(
								0,
								0,
								canvas.winfo_width(),
								canvas.winfo_height(),
							)
						)
						canvas.xview_moveto(0)
						canvas.yview_moveto(0)
						canvas.preview_bounds = None
						canvas.preview_source = None
						self.photos[index] = None

						canvas.create_text(
							canvas.winfo_width() / 2,
							canvas.winfo_height() / 2,
							text=translate("first_click_compress_selected"),
							width=max(1, canvas.winfo_width() - 20),
						)
						continue

					with Image.open(io.BytesIO(data)) as original:
						resolution = translate("0_1_2_px").format(
							original.format, original.width, original.height
						)

					image = self.preview_cache[index]

					if self.zooms[index].get() == translate("fit"):
						factor = (
							shared_fit
							if self.sync.get()
							else min(
								1,
								(canvas.winfo_width() - 12)
								/ (image.width * factors[index]),
								(canvas.winfo_height() - 12)
								/ (image.height * factors[index]),
							)
						)
						factor = max(0.001, factor)
					else:
						factor = int(self.zooms[index].get().rstrip("%")) / 100

					canvas.scale_percent = factor * 100
					factor *= factors[index]

					self.preview_info[index].set(
						translate("0_1_2_zoom_3").format(
							translate("before") if index == 0 else translate("after"),
							resolution,
							size_text(len(data)),
							factor * 100,
						)
					)
					scaled_size = (
						max(1, round(image.width * factor)),
						max(1, round(image.height * factor)),
					)
					region_width = max(canvas.winfo_width(), scaled_size[0] + 12)
					region_height = max(canvas.winfo_height(), scaled_size[1] + 12)
					image_x = (region_width - scaled_size[0]) / 2
					image_y = (region_height - scaled_size[1]) / 2
					canvas.preview_bounds = (
						image_x,
						image_y,
						image_x + scaled_size[0],
						image_y + scaled_size[1],
					)
					canvas.preview_source = image

					canvas.configure(scrollregion=(0, 0, region_width, region_height))

					if pointer is not None and (
						index == source_index or self.sync.get()
					):
						point_x, point_y, view_x, view_y = pointer
					else:
						point_x, point_y = (
							centers[0 if self.sync.get() else index]
							if preserve
							else (0.5, 0.5)
						)
						view_x = view_y = 0.5

					canvas.xview_moveto(
						max(
							0,
							(
								image_x
								+ point_x * scaled_size[0]
								- canvas.winfo_width() * view_x
							)
							/ region_width,
						)
					)
					canvas.yview_moveto(
						max(
							0,
							(
								image_y
								+ point_y * scaled_size[1]
								- canvas.winfo_height() * view_y
							)
							/ region_height,
						)
					)
					self.render_preview_canvas(index)
			except Exception as exc:
				self.preview_title.set(translate("preview_unavailable_0").format(exc))
				self.emit(
					translate("preview_error") + traceback.format_exc(), logging.ERROR
				)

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

			visible_size = (
				max(1, math.ceil(right - left)),
				max(1, math.ceil(bottom - top)),
			)

			if (
				self.limit_preview.get()
				and visible_size[0] * visible_size[1] > 40_000_000
			):
				canvas.delete("all")
				canvas.create_text(
					15,
					25,
					text=translate("preview_exceeds_40_mp_reduce"),
					anchor="nw",
					width=max(1, canvas.winfo_width() - 30),
				)
				self.photos[index] = None

				return

			scale_x = image.width / (bounds[2] - bounds[0])
			scale_y = image.height / (bounds[3] - bounds[1])
			source_box = (
				(left - bounds[0]) * scale_x,
				(top - bounds[1]) * scale_y,
				(right - bounds[0]) * scale_x,
				(bottom - bounds[1]) * scale_y,
			)
			rendered_image = image.resize(
				visible_size, Image.Resampling.LANCZOS, box=source_box
			)
			photo = ImageTk.PhotoImage(rendered_image)

			canvas.delete("all")
			canvas.create_image(
				left, top, image=photo, anchor="nw", tags="preview_image"
			)
			self.photos[index] = photo

		def commit(self):
			if self.busy:
				return

			approved = sum(picture.approved for picture in self.pictures)

			if not approved:
				messagebox.showinfo(
					translate("approval"),
					translate("first_approve_suitable_compression_results"),
				)

				return

			filename = filedialog.asksaveasfilename(
				title=translate("save_docx_0_images_approved").format(approved),
				defaultextension=".docx",
				initialdir=str(self.source.parent),
				initialfile=self.source.stem + "_compressed.docx",
				filetypes=[("Word DOCX", "*.docx")],
			)

			if not filename:
				return

			output = Path(filename)

			self.status.set(translate("saving_approved_changes_and_checking"))
			self.emit(
				translate("applying_changes_0_approved_output").format(approved, output)
			)

			def done(count):
				before, after = self.backup.stat().st_size, output.stat().st_size
				summary = translate("images_replaced_0_file_1").format(
					count, size_text(before), size_text(after)
				)

				self.status.set(summary + " " + str(output))
				self.emit(summary)
				self.dirty = False

				messagebox.showinfo(
					translate("saved"),
					summary
					+ translate("output_0_backup_1").format(output, self.backup),
				)

			self.run(
				lambda: commit_document(
					self.backup, output, self.pictures, self.source, self.emit
				),
				done,
			)

		def close(self):
			if self.busy:
				messagebox.showinfo(
					translate("please_wait"), translate("please_wait_for_the_current")
				)

				return

			if self.dirty and any(
				picture.result is not None for picture in self.pictures
			):
				if not messagebox.askyesno(
					translate("close_the_program"),
					translate("close_the_comparison_results_already"),
				):
					return

			self.emit(translate("program_closed"))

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
