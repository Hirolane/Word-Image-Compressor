"""Load the selected interface language and its TOML message catalogue."""

import os
from pathlib import Path
import re
import string

try:
	import tomllib
except ModuleNotFoundError:
	import tomli as tomllib


def settings_path():
	base = os.environ.get("APPDATA") or os.environ.get("XDG_CONFIG_HOME")

	if not base:
		base = Path.home() / ".config"

	return Path(base) / "WordImageCompressor" / "settings.toml"


def load_language():
	try:
		with settings_path().open("rb") as settings_file:
			language = tomllib.load(settings_file).get("language", "ru")
	except (OSError, ValueError):
		return "ru"

	return language if language in {"ru", "en"} else "ru"


def save_language(language):
	if language not in {"ru", "en"}:
		raise ValueError("Unsupported language")

	path = settings_path()
	path.parent.mkdir(parents=True, exist_ok=True)
	path.write_text(f'language = "{language}"\n', encoding="utf-8")


def load_catalog(language):
	path = Path(__file__).resolve().parent / "locales" / f"{language}.toml"

	with path.open("rb") as catalogue_file:
		return tomllib.load(catalogue_file)["messages"]


LANGUAGE = load_language()
RUSSIAN = load_catalog("ru")
MESSAGES = (
	{**RUSSIAN, **load_catalog(LANGUAGE)} if LANGUAGE != "ru" else RUSSIAN
)


def translate(key):
	return MESSAGES.get(key, RUSSIAN[key])


def activate_language(language, catalogue=None):
	global LANGUAGE, MESSAGES

	if language not in {"ru", "en"}:
		raise ValueError("Unsupported language")

	selected = catalogue if catalogue is not None else load_catalog(language)
	LANGUAGE = language
	MESSAGES = {**RUSSIAN, **selected}


def validate_catalogue(catalogue):
	if RUSSIAN.keys() - catalogue.keys():
		raise ValueError("Incomplete language catalogue")

	formatter = string.Formatter()

	def fields(message):
		return sorted(
			(name, spec, conversion)
			for _, name, spec, conversion in formatter.parse(message)
			if name is not None
		)

	for key, original in RUSSIAN.items():

		if not isinstance(catalogue[key], str):
			raise ValueError(f"Invalid translation for {key}")

		if fields(original) != fields(catalogue[key]):
			raise ValueError(f"Invalid placeholders for {key}")


def translate_value(value, old_catalogue, new_catalogue, keys=None):
	for key in keys if keys is not None else old_catalogue:
		if old_catalogue[key] == value:
			return new_catalogue[key]

	return value


def translate_message(message, old_catalogue, new_catalogue):
	formatter = string.Formatter()
	keys = sorted(
		old_catalogue,
		key=lambda key: len(old_catalogue[key]),
		reverse=True,
	)

	for key in keys:
		template = old_catalogue[key]

		if message == template:
			return new_catalogue[key]

		parts = list(formatter.parse(template))

		if not any(field is not None for _, field, _, _ in parts):
			continue

		pattern = ""
		fields = []

		for literal, field, _, _ in parts:
			pattern += re.escape(literal)

			if field is not None:
				pattern += "(.*?)"
				fields.append(field)

		match = re.fullmatch(pattern, message, flags=re.DOTALL)

		if match is None:
			continue

		values = dict(zip(fields, match.groups()))
		translated = ""

		for literal, field, _, _ in formatter.parse(new_catalogue[key]):
			translated += literal

			if field is not None:
				translated += values[field]

		return translated

	return message
