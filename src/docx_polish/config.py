"""Read the default look, then the project's docx-polish.toml on top of it."""
import tomllib
from importlib.resources import files
from pathlib import Path

NAME = "docx-polish.toml"


def _merge(base, extra, where=""):
    for key, value in extra.items():
        if key not in base:
            raise ValueError(f"unknown setting: {where}{key}")
        if isinstance(base[key], dict):
            if not isinstance(value, dict):
                raise ValueError(f"{where}{key} must be a section")
            _merge(base[key], value, f"{where}{key}.")
        elif where == "italic." and key == "words":
            base[key] = base[key] + value
        else:
            base[key] = value


def load(path=None):
    """The settings. Without a path, use docx-polish.toml in the current folder when there is one."""
    cfg = tomllib.loads(files(__package__).joinpath("default.toml").read_text(encoding="utf-8"))
    if path is None and Path(NAME).is_file():
        path = NAME
    if path is not None:
        with open(path, "rb") as f:
            _merge(cfg, tomllib.load(f))
    return cfg
