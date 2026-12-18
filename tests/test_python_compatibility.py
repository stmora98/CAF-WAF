"""Python 3.9 syntax checks plus offline import smoke tests.

Run with the oldest supported interpreter for runtime assurance:
    python -m unittest discover -s tests
"""

import ast
import importlib.util
import io
from pathlib import Path
import shutil
import subprocess
import sys
import tokenize
import unittest


ROOT = Path(__file__).resolve().parents[1]
PYTHON_FILES = (
    [ROOT / "generate-dashboard.py"]
    + sorted((ROOT / "python").rglob("*.py"))
    + sorted((ROOT / "tests").rglob("*.py"))
)


def legacy_fstring_errors(source, tree):
    """Catch PEP 701 syntax newer ast feature_version parsers still accept."""
    errors = []
    lines = [line.encode("utf-8") for line in source.splitlines(keepends=True)]
    for node in ast.walk(tree):
        if isinstance(node, ast.FormattedValue):
            value = node.value
            if value.lineno == value.end_lineno:
                expression = lines[value.lineno - 1][value.col_offset:value.end_col_offset]
            else:
                expression = b"".join(
                    [lines[value.lineno - 1][value.col_offset:]]
                    + lines[value.lineno:value.end_lineno - 1]
                    + [lines[value.end_lineno - 1][:value.end_col_offset]]
                )
            if b"\\" in expression:
                errors.append((value.lineno, "backslash in f-string expression"))

    delimiters = []
    for token in tokenize.generate_tokens(io.StringIO(source).readline):
        name = tokenize.tok_name[token.type]
        if name == "FSTRING_START":
            if any(delimiter in token.string for delimiter in delimiters):
                errors.append((token.start[0], "reused enclosing f-string quote"))
            delimiters.append(token.string.lstrip("fFrR"))
        elif name == "FSTRING_END":
            delimiters.pop()
        elif delimiters:
            if name == "STRING" and any(d in token.string for d in delimiters):
                errors.append((token.start[0], "reused enclosing f-string quote"))
            elif name == "COMMENT":
                errors.append((token.start[0], "comment in f-string expression"))
            elif name in ("NL", "NEWLINE") and any(len(d) == 1 for d in delimiters):
                errors.append((token.start[0], "newline in single-quoted f-string"))
    return errors


class PythonCompatibilityTests(unittest.TestCase):
    def test_all_python_files_support_python39_syntax(self):
        for path in PYTHON_FILES:
            with self.subTest(path=str(path.relative_to(ROOT))):
                source = path.read_text(encoding="utf-8-sig")
                tree = ast.parse(source, filename=str(path), feature_version=(3, 9))
                self.assertEqual(legacy_fstring_errors(source, tree), [])

    def test_legacy_fstring_check_rejects_unicode_escape_in_expression(self):
        source = 'f"""{str("\\u00e1")}"""'
        try:
            tree = ast.parse(source)
        except SyntaxError:
            # Python 3.9-3.11 already enforce this restriction themselves.
            return
        self.assertIn(
            (1, "backslash in f-string expression"),
            legacy_fstring_errors(source, tree),
        )

    def test_legacy_fstring_check_rejects_reused_quotes(self):
        source = 'f"{mapping["name"]}"'
        try:
            tree = ast.parse(source)
        except SyntaxError:
            return
        self.assertIn(
            (1, "reused enclosing f-string quote"),
            legacy_fstring_errors(source, tree),
        )

    def test_legacy_fstring_check_accepts_literal_unicode_and_literal_escapes(self):
        source = 'f"""\\n{str("á")}"""'
        self.assertEqual(legacy_fstring_errors(source, ast.parse(source)), [])

    @unittest.skipUnless(shutil.which("pwsh"), "PowerShell 7 not installed")
    def test_powershell_python_resolver_enforces_minimum_and_falls_back(self):
        script = r"""
$ErrorActionPreference = "Stop"
$tokens = $null
$errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile(
    (Join-Path (Get-Location) "powershell\Workshop.Preflight.ps1"),
    [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw "Launcher does not parse: $errors" }
$resolver = $ast.Find({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
    $node.Name -eq "Resolve-PythonCommand"
}, $true)
if (-not $resolver) { throw "Python resolver missing" }
Invoke-Expression $resolver.Extent.Text

function Get-Command {
    param([string]$Name)
    if ($script:available -contains $Name) { [pscustomobject]@{ Name = $Name } }
}
function py {
    $script:observed += "py:$($args -join '|')"
    $global:LASTEXITCODE = $script:exitCodes.py
}
function python3 {
    $script:observed += "python3:$($args -join '|')"
    $global:LASTEXITCODE = $script:exitCodes.python3
}
function python {
    $script:observed += "python:$($args -join '|')"
    $global:LASTEXITCODE = $script:exitCodes.python
}
$script:available = @("py", "python3", "python")
$script:exitCodes = @{ py = 0; python3 = 0; python = 0 }
$script:observed = @()
$result = Resolve-PythonCommand
if ($result.Cmd -ne "py" -or $result.Args[0] -ne "-3") {
    throw "Working Python launcher should be preferred"
}
if ($script:observed[0] -notlike '*-c|*sys.version_info >= (3, 9)*') {
    throw "Probe must execute Python and enforce version 3.9+"
}
$script:exitCodes.py = 1
$result = Resolve-PythonCommand
if ($result.Cmd -ne "python3") { throw "Old Python must fall back to python3" }
$script:exitCodes.python3 = 9009
$result = Resolve-PythonCommand
if ($result.Cmd -ne "python") { throw "Store alias must fall back to python" }
$script:exitCodes.python = 1
if ($null -ne (Resolve-PythonCommand)) { throw "All failed probes must return null" }
$script:available = @()
if ($null -ne (Resolve-PythonCommand)) { throw "Missing commands must return null" }
"""
        result = subprocess.run(
            [shutil.which("pwsh"), "-NoProfile", "-NonInteractive", "-Command", script],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=30,
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    @unittest.skipUnless(importlib.util.find_spec("azure"), "Azure SDKs not installed")
    def test_runtime_modules_import_without_authentication_or_installation(self):
        script = """
import importlib
from pathlib import Path
import runpy
import subprocess
import sys
from unittest.mock import patch

root = Path.cwd()
sys.path.insert(0, str(root / "python"))
import bootstrap

with patch.object(bootstrap, "ensure_dependencies"), \\
     patch.object(subprocess, "check_call",
                  side_effect=AssertionError("Import must not install packages")), \\
     patch("os.system",
                  side_effect=AssertionError("Import must not install packages")):
    for path in sorted((root / "python").glob("*.py")):
        importlib.import_module(path.stem)
    for path in sorted((root / "python" / "common").glob("*.py")):
        importlib.import_module("common." + path.stem)
    runpy.run_path(str(root / "generate-dashboard.py"), run_name="compatibility_smoke")
"""
        result = subprocess.run(
            [sys.executable, "-c", script],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=120,
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)


if __name__ == "__main__":
    unittest.main()
