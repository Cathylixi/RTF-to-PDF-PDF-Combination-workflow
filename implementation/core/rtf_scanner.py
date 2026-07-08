"""Scan RTF files in a selected folder."""

import os
import re


def natural_sort_key(path_or_name: str) -> list[object]:
    """Sort key that orders numbers by value, so t-2 comes before t-10.

    Splits the name into digit / non-digit runs and compares digit runs as
    ints, giving human-friendly ("natural") ordering instead of plain string
    ordering (where "10" would sort before "2").
    """
    name = os.path.basename(path_or_name).lower()
    parts = re.split(r"(\d+)", name)
    return [int(part) if part.isdigit() else part for part in parts]


def scan_rtf_files(folder_path: str, recursive: bool = False) -> list[str]:
    """Return the .rtf files in a folder, naturally sorted.

    ``recursive`` also walks subfolders. Word lock files (``~$*.rtf``) are
    skipped.
    """
    if not folder_path:
        raise ValueError("Please select an RTF folder first.")
    if not os.path.isdir(folder_path):
        raise FileNotFoundError(f"Folder does not exist: {folder_path}")

    rtf_files: list[str] = []
    if recursive:
        for root, _, files in os.walk(folder_path):
            for name in files:
                if _is_rtf_file(name):
                    rtf_files.append(os.path.join(root, name))
    else:
        for entry in os.scandir(folder_path):
            if entry.is_file() and _is_rtf_file(entry.name):
                rtf_files.append(entry.path)

    rtf_files.sort(key=natural_sort_key)
    return rtf_files


def _is_rtf_file(name: str) -> bool:
    lower_name = name.lower()
    return lower_name.endswith(".rtf") and not lower_name.startswith("~$")
