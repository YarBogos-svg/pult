# -*- coding: utf-8 -*-
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RESERVED = ("Args", "Input", "Error", "Host")
PARAM = re.compile(
    r"(?:function\s+\S+\s*\(|\[.*?\]\s*\$|param\s*\()([^)]*)\)",
    re.IGNORECASE,
)


def test_powershell_functions_avoid_reserved_parameter_names():
    scripts = list(ROOT.glob("*.ps1")) + list((ROOT / "scripts").glob("*.ps1"))
    assert scripts
    for path in scripts:
        text = path.read_text(encoding="utf-8")
        for match in PARAM.finditer(text):
            names = re.findall(r"\$([A-Za-z_][A-Za-z0-9_]*)", match.group(1))
            for name in names:
                assert name not in RESERVED, f"{path.name}: параметр ${name} пересекается с автоматической переменной PowerShell"


def test_smoke_script_passes_pult_args():
    text = (ROOT / "scripts" / "smoke_windows.ps1").read_text(encoding="utf-8")
    assert "[string[]]$PultArgs" in text
    assert "-ArgumentList $PultArgs" in text
    assert "[string[]]$Args" not in text
    assert "PultArgs.Count -eq 0" in text
