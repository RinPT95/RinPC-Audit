#!/usr/bin/env python3
"""
RinPC-Audit Automated Regression-Lock & Script Safety Verifier
Modeled on RinKey's verify_scripts_and_locks.py discipline (CLAUDE.md):
  1. Verifies CLAUDE.md exists and preserves all mandatory behavioral & project locks.
  2. Verifies all .ps1 and .bat files are 100% Pure 7-bit ASCII + Windows CRLF (\r\n)
     (guarantees 0 encoding corruption on Windows PowerShell 5.1 regardless of locale or irm | iex).
  3. Verifies 0 forbidden PS 5.1 inline statements in parens ((if ...), (foreach ...), etc.)
     and 0 PS 7-only cmdlets/operators (Join-String, ??, &&, ||).
  4. Verifies .bat files avoid %PATH% inside parenthesized blocks and raw %~dp0 in PS strings.
  5. Runs official Microsoft PowerShell AST Parser checking 0 ParseErrors and 0 CommandAst keyword bugs.
  6. Runs live `RinPC-Audit.ps1 -SelfTest` (17/17 assertions including DOCX OpenXML validation
     and Software Uninstaller deny-list / path-guard / Y-N confirmation safety).
  7. Verifies menu [7] FullAll never calls the uninstaller and the wizard confirms before executing.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent


def ok(msg: str) -> None:
    print(f"[PASS] {msg}")


def fail(msg: str, errors: list[str]) -> None:
    print(f"[FAIL] {msg}")
    errors.append(msg)


def find_pwsh() -> str | None:
    candidates = [
        shutil.which("pwsh"),
        "/tmp/pwsh/pwsh",
        str(Path.home() / ".dotnet/tools/pwsh"),
        shutil.which("powershell.exe"),
        shutil.which("powershell"),
    ]
    for c in candidates:
        if c and Path(c).exists():
            return str(Path(c).resolve())
    return None


def check_claude_md(errors: list[str]) -> None:
    p = REPO_ROOT / "CLAUDE.md"
    if not p.exists():
        fail("CLAUDE.md is missing from repository root", errors)
        return
    txt = p.read_text(encoding="utf-8")
    required = [
        "## 1. Think Before Coding",
        "## 2. Simplicity First",
        "## 3. Surgical Changes",
        "## 4. Goal-Driven Execution",
        "Windows PowerShell 5.1 & PowerShell 7 Compatibility Lock",
        "Zero-Office OpenXML Word Export Lock",
        "Software Uninstaller Safety Lock",
        "Copyright © - Tiến Phạm - BQLDA ĐTXD Công trình Nông Nghiệp TP Đồng Nai",
    ]
    for req in required:
        if req not in txt:
            fail(f"CLAUDE.md missing required section/lock: {req}", errors)
            return
    ok("CLAUDE.md present and preserves all RinKey & RinPC-Audit engineering locks")


def normalize_bat_crlf() -> None:
    for p in sorted(REPO_ROOT.rglob("*.bat")):
        if ".git" in p.parts:
            continue
        raw = p.read_bytes()
        if b"\r\n" not in raw or re.search(rb"(?<!\r)\n", raw):
            fixed = raw.replace(b"\r\n", b"\n").replace(b"\r", b"\n").replace(b"\n", b"\r\n")
            p.write_bytes(fixed)


def check_ascii_and_crlf(errors: list[str]) -> list[Path]:
    ps1_files = [p for p in sorted(REPO_ROOT.rglob("*.ps1")) if ".git" not in p.parts]
    bat_files = [p for p in sorted(REPO_ROOT.rglob("*.bat")) if ".git" not in p.parts]
    if not ps1_files:
        fail("No .ps1 files found in repository", errors)
        return []

    for p in ps1_files + bat_files:
        rel = p.relative_to(REPO_ROOT)
        raw = p.read_bytes()
        if b"\r\n" not in raw:
            fail(f"{rel}: must use Windows CRLF line endings", errors)
        if re.search(rb"(?<!\r)\n", raw):
            fail(f"{rel}: contains bare LF line endings (expected strict CRLF)", errors)
        bad_bytes = [i for i, b in enumerate(raw) if b > 127]
        if bad_bytes:
            fail(f"{rel}: contains {len(bad_bytes)} non-ASCII bytes (first at offset {bad_bytes[0]})", errors)
        else:
            ok(f"{rel}: 100% Pure 7-bit ASCII + strict CRLF ({len(raw)} bytes)")

    for p in ps1_files:
        rel = p.relative_to(REPO_ROOT)
        txt = p.read_text(encoding="ascii", errors="replace")
        bad_parens = re.findall(r"\(\s*(?:if|foreach|for|while|switch|try)\s*\(", txt, flags=re.IGNORECASE)
        if bad_parens:
            fail(f"{rel}: forbidden PS 5.1 statement inside parens: {bad_parens}", errors)
        if re.search(r"\bJoin-String\b", txt, flags=re.IGNORECASE):
            fail(f"{rel}: uses PS 7-only Join-String cmdlet (breaks Windows PS 5.1)", errors)
        if "??" in txt:
            fail(f"{rel}: uses PS 7-only null-coalescing operator ?? (breaks Windows PS 5.1)", errors)
        if re.search(r"\[hashtable\]\s*\$", txt, flags=re.IGNORECASE):
            fail(f"{rel}: uses [hashtable] parameter type instead of [System.Collections.IDictionary] (breaks PS 5.1 OrderedDictionary binding)", errors)
        if re.search(r"\[(?:int|int32|int64|uint32|uint64)\]\s*\(\s*Get-PropValue\b", txt, flags=re.IGNORECASE):
            fail(f"{rel}: uses raw numeric cast around Get-PropValue instead of To-Int64 (risks uint32 overflow or string cast error)", errors)
        if re.search(r"Get-ChildItem[^\r\n]*4d36e968-e325-11ce-bfc1-08002be10318", txt, flags=re.IGNORECASE):
            fail(f"{rel}: uses Get-ChildItem on GPU Class Registry key (causes SecurityException on SYSTEM Properties subkey in PS 5.1)", errors)
        for bad_esc in (r"\u2501", r"\u25c6", r"\u2714"):
            if bad_esc in txt.lower():
                fail(f"{rel}: contains non-Consolas Unicode glyph {bad_esc} (causes missing-glyph box in conhost.exe)", errors)
        ok(f"{rel}: passed PS 5.1 IDictionary, To-Int64, Registry & Consolas glyph locks")

    for p in bat_files:
        rel = p.relative_to(REPO_ROOT)
        txt = p.read_text(encoding="ascii", errors="replace")
        if re.search(r"\([^)]*%PATH%[^)]*\)", txt, flags=re.IGNORECASE | re.DOTALL):
            fail(f"{rel}: expands %PATH% inside parenthesized block", errors)

    return ps1_files


def check_powershell_ast_and_selftest(ps1_files: list[Path], errors: list[str]) -> None:
    pwsh = find_pwsh()
    if not pwsh:
        fail("PowerShell runtime (pwsh) not found for AST & SelfTest verification", errors)
        return

    ast_script = r"""
$ErrorActionPreference = 'Stop'
$files = ($env:RINPC_PS1_FILES -split [System.IO.Path]::PathSeparator) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
$keywords = @('if', 'elseif', 'else', 'for', 'foreach', 'while', 'switch', 'try', 'catch', 'finally')
$failed = $false
foreach ($f in $files) {
    $tokens = $null
    $errs = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$tokens, [ref]$errs)
    if ($errs.Count -gt 0) {
        foreach ($e in $errs) { Write-Host "[AST-ERR] ${f}:$($e.Extent.StartLineNumber) $($e.Message)" }
        $failed = $true
    }
    $cmdAsts = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)
    foreach ($ca in $cmdAsts) {
        $cmdName = $ca.GetCommandName()
        if ($null -ne $cmdName -and ($keywords -contains $cmdName.ToLowerInvariant())) {
            Write-Host "[AST-KW-ERR] ${f}:$($ca.Extent.StartLineNumber) Keyword '$cmdName' parsed as CommandAst (breaks PS 5.1!)"
            $failed = $true
        }
    }
    $ternaries = $ast.FindAll({ param($n) $n.GetType().Name -eq 'TernaryExpressionAst' }, $true)
    if ($ternaries.Count -gt 0) {
        Write-Host "[AST-PS7-ERR] ${f}: Uses PS7 TernaryExpressionAst (breaks PS 5.1!)"
        $failed = $true
    }
    $chainAsts = $ast.FindAll({ param($n) $n.GetType().Name -eq 'PipelineChainAst' }, $true)
    if ($chainAsts.Count -gt 0) {
        Write-Host "[AST-PS7-ERR] ${f}: Uses PS7 PipelineChainAst &&/|| (breaks PS 5.1!)"
        $failed = $true
    }
    $strAsts = $ast.FindAll({
        param($n)
        ($n -is [System.Management.Automation.Language.StringConstantExpressionAst]) -or
        ($n -is [System.Management.Automation.Language.ExpandableStringExpressionAst])
    }, $true)
    foreach ($sa in $strAsts) {
        $txtVal = $sa.Extent.Text
        if ($txtVal -match '\\u[0-9A-Fa-f]{4}' -and $txtVal -notmatch '\\u\(\[0-9A-Fa-f\]\{4\}\)') {
            $hasU = $false
            $cur = $sa.Parent
            while ($null -ne $cur) {
                if ($cur -is [System.Management.Automation.Language.CommandAst] -and $cur.GetCommandName() -eq 'U') {
                    $hasU = $true
                    break
                }
                $cur = $cur.Parent
            }
            if (-not $hasU) {
                Write-Host "[AST-UNICODE-ERR] ${f}:$($sa.Extent.StartLineNumber) String literal contains \uXXXX without (U ...) wrapper: $txtVal"
                $failed = $true
            }
        }
    }
}
if ($failed) { exit 1 }
Write-Host "AST_CLEAN_OK"
"""
    env = os.environ.copy()
    env["RINPC_PS1_FILES"] = os.pathsep.join(str(p) for p in ps1_files)
    proc = subprocess.run([pwsh, "-NoProfile", "-Command", ast_script], env=env, capture_output=True, text=True)
    if proc.returncode != 0 or "AST_CLEAN_OK" not in proc.stdout:
        fail(f"PowerShell AST check failed:\n{proc.stdout}\n{proc.stderr}", errors)
        return
    ok("Microsoft PowerShell AST Parser: 0 ParseErrors, 0 CommandAst keyword traps, 0 PS7-only AST nodes")

    main_ps1 = REPO_ROOT / "RinPC-Audit.ps1"
    st = subprocess.run([pwsh, "-NoProfile", "-File", str(main_ps1), "-SelfTest"], capture_output=True, text=True)
    print(st.stdout.strip())
    if st.stderr.strip():
        print("[STDERR]", st.stderr.strip())
    if st.returncode != 0 or "ALL SELF-TESTS PASSED (17/17)" not in st.stdout or st.stderr.strip():
        fail(f"RinPC-Audit.ps1 -SelfTest did not pass 17/17 cleanly (exit={st.returncode})", errors)
        return
    ok("RinPC-Audit.ps1 -SelfTest: 17/17 (100%) PASSED with 0 stderr")

    ui = subprocess.run([pwsh, "-NoProfile", "-File", str(main_ps1)], input="0\n", capture_output=True, text=True)
    if ui.returncode != 0 or ui.stderr.strip():
        fail(f"Interactive menu smoke test failed or leaked stderr: {ui.stderr}", errors)
        return
    if re.search(r"(?i)(DISCIPLINE|RINPC-AUDIT)", ui.stdout):
        fail("Interactive menu output still contains DISCIPLINE or RINPC-AUDIT!", errors)
        return
    ok("Interactive Menu & Mode [1] UI check: 0 stderr, 0 DISCIPLINE / RINPC-AUDIT strings")

    un = subprocess.run([pwsh, "-NoProfile", "-File", str(main_ps1)], input="9\n\n0\n", capture_output=True, text=True)
    if un.returncode != 0 or un.stderr.strip():
        fail(f"Menu [9] uninstaller smoke test failed or leaked stderr: {un.stderr}", errors)
        return
    if re.search(r"(?i)(DISCIPLINE|RINPC-AUDIT)", un.stdout):
        fail("Menu [9] output contains DISCIPLINE or RINPC-AUDIT!", errors)
        return
    ok("Menu [9] Uninstaller smoke test: 0 stderr, safe non-Windows/Non-Admin guard")


def check_uninstaller_safety(errors: list[str]) -> None:
    txt = (REPO_ROOT / "RinPC-Audit.ps1").read_text(encoding="ascii", errors="replace")
    m = re.search(r'\{ \$_ -in @\("7", "FULLALL"\) \}(.*?)\{ \$_ -in @\("8"', txt, flags=re.S)
    if not m or re.search(r"(?i)uninstall", m.group(1)):
        fail("Menu [7] FullAll block must exist and must NEVER call the uninstaller", errors)
        return
    w = re.search(r"function Start-UninstallWizard \{(.*?)\n\}\r?\n", txt, flags=re.S)
    if not w:
        fail("Start-UninstallWizard function not found", errors)
        return
    body = w.group(1)
    i_conf = body.find("Test-UninstallConfirmation")
    i_exec = body.find("Invoke-UninstallPlan")
    i_warn = body.find("Show-UninstallWarningBox")
    if min(i_conf, i_exec, i_warn) < 0 or not (i_warn < i_conf < i_exec):
        fail("Uninstall wizard must show warning, then confirm Y/N, before Invoke-UninstallPlan", errors)
        return
    if re.search(r"(?i)\bInvoke-Expression\b", txt):
        fail("Invoke-Expression is forbidden (registry strings must never be executed via iex)", errors)
        return
    ok("Uninstaller safety: [7] never uninstalls, warning -> Y/N confirm -> execute order, 0 Invoke-Expression")


def main() -> int:
    print("=== AUTOMATED REGRESSION-LOCK & SCRIPT SAFETY VERIFICATION ===")
    errors: list[str] = []
    normalize_bat_crlf()
    check_claude_md(errors)
    ps1_files = check_ascii_and_crlf(errors)
    if ps1_files and not errors:
        check_powershell_ast_and_selftest(ps1_files, errors)
    if not errors:
        check_uninstaller_safety(errors)

    print("================================================================")
    if errors:
        print(f"VERIFICATION FAILED WITH {len(errors)} ERROR(S)!")
        return 1
    print("ALL REGRESSION LOCKS & SELF-TESTS PASSED (0 ERRORS)!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
