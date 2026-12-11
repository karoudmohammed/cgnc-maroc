#!/usr/bin/env python3
"""Vérifie ce dont le plugin a besoin sur ce poste. N'utilise que la bibliothèque standard.

  python verifier.py      -> JSON : python, openpyxl, excel, pret, a_installer
"""
import importlib.util
import json
import platform
import sys

MIN = (3, 10)


def excel_disponible():
    """Excel n'est utile que pour remplir la liasse ; il faut Windows et Excel installé."""
    if platform.system() != "Windows":
        return False, "Excel par automatisation n'est disponible que sous Windows."
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"))
        return True, ""
    except OSError:
        return False, "Excel n'est pas installé sur ce poste."


def main():
    ok_py = sys.version_info[:2] >= MIN
    openpyxl = importlib.util.find_spec("openpyxl") is not None
    excel, note_excel = excel_disponible()
    a_installer = []
    if not ok_py:
        a_installer.append(f"Python {MIN[0]}.{MIN[1]} ou plus récent")
    if not openpyxl:
        a_installer.append("openpyxl")
    print(json.dumps({
        "python": {"version": platform.python_version(), "executable": sys.executable, "suffisant": ok_py},
        "openpyxl": openpyxl,
        "excel": {"disponible": excel, "note": note_excel, "utile_pour": "remplissage de la liasse seulement"},
        "systeme": platform.system(),
        "pret": ok_py and openpyxl,
        "a_installer": a_installer,
    }, ensure_ascii=False, indent=1))
    return 0 if ok_py and openpyxl else 1


if __name__ == "__main__":
    sys.exit(main())
