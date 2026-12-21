"""Checks for language preferences and TOML message catalogues."""

import ast
import os
from pathlib import Path
import string
import subprocess
import sys
import tempfile
import textwrap
import tkinter as tk
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import localization


class LocalizationTests(unittest.TestCase):
	def test_catalogues_cover_messages_and_format_fields(self):
		russian = localization.load_catalog("ru")
		english = localization.load_catalog("en")
		formatter = string.Formatter()
		self.assertEqual(russian.keys(), english.keys())

		def fields(message):
			return sorted(
				(name, spec, conversion)
				for _, name, spec, conversion in formatter.parse(message)
				if name is not None
			)

		for key in russian:
			with self.subTest(key=key):
				self.assertEqual(fields(russian[key]), fields(english[key]))

		source = Path(__file__).resolve().parent.parent / "word_image_compressor.py"
		tree = ast.parse(source.read_text(encoding="utf-8"))
		used_keys = {
			node.args[0].value
			for node in ast.walk(tree)
			if isinstance(node, ast.Call)
			and isinstance(node.func, ast.Name)
			and node.func.id == "translate"
			and node.args
			and isinstance(node.args[0], ast.Constant)
		}
		self.assertFalse(used_keys - russian.keys())

	def test_invalid_catalogue_is_rejected(self):
		english = localization.load_catalog("en")
		del english["fit"]

		with self.assertRaises(ValueError):
			localization.validate_catalogue(english)

		english = localization.load_catalog("en")
		english["processed_0_1_2"] = "Processed: {0}"

		with self.assertRaises(ValueError):
			localization.validate_catalogue(english)

	def test_language_setting_round_trip_and_invalid_file(self):
		with tempfile.TemporaryDirectory() as folder:
			path = Path(folder) / "settings.toml"

			with patch("localization.settings_path", return_value=path):
				self.assertEqual(localization.load_language(), "ru")
				localization.save_language("en")
				self.assertEqual(localization.load_language(), "en")
				path.write_text("invalid = [", encoding="utf-8")
				self.assertEqual(localization.load_language(), "ru")

	def test_english_configuration_loads_english_options(self):
		with tempfile.TemporaryDirectory() as folder:
			settings = Path(folder) / "WordImageCompressor" / "settings.toml"
			settings.parent.mkdir()
			settings.write_text('language = "en"\n', encoding="utf-8")
			environment = os.environ.copy()
			environment["APPDATA"] = folder
			code = textwrap.dedent("""\
				import tkinter as tk
				from word_image_compressor import PROFILES, PNG_MODES, ZOOMS
				from word_image_compressor import Picture, get_app_class
				assert 'Medium' in PROFILES
				assert 'Lossless' in PNG_MODES
				assert ZOOMS[0] == 'Fit'
				picture = Picture('x', b'', 'PNG', 1, 1)
				assert picture.note == 'Not processed'
				app_class = get_app_class()
				app = app_class.__new__(app_class)
				interp = tk.Tcl()
				app.pictures = [picture]
				app.kept = set()
				app.query = tk.StringVar(master=interp)
				app.kind = tk.StringVar(master=interp, value='All formats')
				app.minimum = tk.StringVar(master=interp, value='0')
				app.state = tk.StringVar(master=interp, value='Errors')
				picture.note = 'Error: broken'
				assert app.visible(picture, 0)
				app.state.set('Needs review')
				assert not app.visible(picture, 0)
			""")

			subprocess.run([sys.executable, "-c", code], env=environment, check=True)

	def test_language_save_failure_restores_current_selection(self):
		from word_image_compressor import get_app_class

		app_class = get_app_class()
		app = app_class.__new__(app_class)
		app.language_choice = Mock()
		app.busy = False

		with patch("word_image_compressor.save_language", side_effect=OSError("x")):
			with patch("tkinter.messagebox.showerror") as show_error:
				app.change_language("en")

		app.language_choice.set.assert_called_once_with(localization.LANGUAGE.upper())
		show_error.assert_called_once()

	def test_formatted_message_translation_preserves_values(self):
		russian = localization.load_catalog("ru")
		english = localization.load_catalog("en")
		message = russian["processed_0_1_2"].format(1, 3, "picture.png")
		translated = localization.translate_message(message, russian, english)

		self.assertEqual(translated, "Processed 1/3: picture.png")
		self.assertEqual(
			localization.translate_message(translated, english, russian), message
		)

	def test_new_picture_uses_active_language(self):
		from word_image_compressor import Picture

		previous_language = localization.LANGUAGE
		previous_messages = localization.MESSAGES

		try:
			localization.activate_language("en")
			picture = Picture("image.png", b"", "PNG", 1, 1)

			self.assertEqual(picture.note, "Not processed")
		finally:
			localization.activate_language(previous_language, previous_messages)

	def test_language_change_translates_selection_and_keeps_results(self):
		from word_image_compressor import Picture, get_app_class

		app_class = get_app_class()
		app = app_class.__new__(app_class)
		interp = tk.Tcl()
		app.kind = tk.StringVar(master=interp, value="PNG")
		app.state = tk.StringVar(master=interp, value="Нужна проверка")
		app.profile = tk.StringVar(master=interp, value="Бережное")
		app.png_mode = tk.StringVar(master=interp, value="128 цветов (с потерями)")
		app.edge = tk.StringVar(master=interp, value="Не уменьшать")
		app.zooms = [
			tk.StringVar(master=interp, value="Вписать"),
			tk.StringVar(master=interp, value="150%"),
		]
		app.path = tk.StringVar(master=interp, value="file.docx")
		app.backup_status = tk.StringVar(master=interp, value="")
		app.status = tk.StringVar(master=interp, value="Обработано 1/3: image.png")
		app.memory_info = tk.StringVar(master=interp, value="Память: —")
		picture = Picture("image.png", b"original", "PNG", 1, 1, result=b"result")
		picture.note = "Готово; проверьте"
		app.pictures = [picture]
		app.headings = {"name": "Изображение"}
		app.root = SimpleNamespace()
		app.translate_widgets = Mock()
		russian = localization.load_catalog("ru")
		english = localization.load_catalog("en")

		app.translate_interface(russian, english)
		self.assertEqual(app.state.get(), "Needs review")
		self.assertEqual(app.profile.get(), "Gentle")
		self.assertEqual(app.png_mode.get(), "128 colors (lossy)")
		self.assertEqual(app.zooms[0].get(), "Fit")
		self.assertEqual(app.zooms[1].get(), "150%")
		self.assertEqual(app.status.get(), "Processed 1/3: image.png")
		self.assertEqual(picture.note, "Done; review")
		self.assertEqual(picture.result, b"result")

		app.translate_interface(english, russian)
		self.assertEqual(app.state.get(), "Нужна проверка")
		self.assertEqual(app.png_mode.get(), "128 цветов (с потерями)")
		self.assertEqual(picture.note, "Готово; проверьте")
		self.assertEqual(picture.result, b"result")

	def test_language_change_is_blocked_while_busy(self):
		from word_image_compressor import get_app_class

		app_class = get_app_class()
		app = app_class.__new__(app_class)
		app.language_choice = Mock()
		app.busy = True

		with patch("word_image_compressor.save_language") as save:
			app.change_language("en")

		save.assert_not_called()
		app.language_choice.set.assert_called_once_with(localization.LANGUAGE.upper())


if __name__ == "__main__":
	unittest.main()
