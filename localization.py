"""Load the selected interface language and its TOML message catalogue."""

import os
from pathlib import Path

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
MESSAGES = load_catalog(LANGUAGE) if LANGUAGE != "ru" else RUSSIAN


def translate(key):
	return MESSAGES.get(key, RUSSIAN[key])
