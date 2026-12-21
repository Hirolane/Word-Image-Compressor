"""Checks for language preferences and TOML message catalogues."""

import ast
import os
from pathlib import Path
import string
import subprocess
import sys
import tempfile
import textwrap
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

		source = Path(__file__).with_name("word_image_compressor.py")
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
		from word_image_compressor import LANGUAGE, get_app_class

		app_class = get_app_class()
		app = app_class.__new__(app_class)
		app.language_choice = Mock()

		with patch("word_image_compressor.save_language", side_effect=OSError("x")):
			with patch("tkinter.messagebox.showerror") as show_error:
				app.change_language("en")

		app.language_choice.set.assert_called_once_with(LANGUAGE)
		show_error.assert_called_once()


if __name__ == "__main__":
	unittest.main()
