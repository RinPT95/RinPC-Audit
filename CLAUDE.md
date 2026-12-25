# CLAUDE.md

Behavioral guidelines to reduce common LLM coding mistakes. Merge with project-specific instructions as needed.

**Tradeoff:** These guidelines bias toward caution over speed. For trivial tasks, use judgment.

## 1. Think Before Coding

**Don't assume. Don't hide confusion. Surface tradeoffs.**

Before implementing:
- State your assumptions explicitly. If uncertain, ask.
- If multiple interpretations exist, present them - don't pick silently.
- If a simpler approach exists, say so. Push back when warranted.
- If something is unclear, stop. Name what's confusing. Ask.

## 2. Simplicity First

**Minimum code that solves the problem. Nothing speculative.**

- No features beyond what was asked.
- No abstractions for single-use code.
- No "flexibility" or "configurability" that wasn't requested.
- No error handling for impossible scenarios.
- If you write 200 lines and it could be 50, rewrite it.

Ask yourself: "Would a senior engineer say this is overcomplicated?" If yes, simplify.

## 3. Surgical Changes

**Touch only what you must. Clean up only your own mess.**

When editing existing code:
- Don't "improve" adjacent code, comments, or formatting.
- Don't refactor things that aren't broken.
- Match existing style, even if you'd do it differently.
- If you notice unrelated dead code, mention it - don't delete it.

When your changes create orphans:
- Remove imports/variables/functions that YOUR changes made unused.
- Don't remove pre-existing dead code unless asked.

The test: Every changed line should trace directly to the user's request.

## 4. Goal-Driven Execution

**Define success criteria. Loop until verified.**

Transform tasks into verifiable goals:
- "Add validation" → "Write tests for invalid inputs, then make them pass"
- "Fix the bug" → "Write a test that reproduces it, then make it pass"
- "Refactor X" -> "Ensure tests pass before and after"

For multi-step tasks, state a brief plan:
```
1. [Step] → verify: [check]
2. [Step] → verify: [check]
3. [Step] → verify: [check]
```

Strong success criteria let you loop independently. Weak criteria ("make it work") require constant clarification.

---

## 5. Project-Specific Engineering Locks (RinPC-Audit — Inherited from RinKey)

1. **Windows PowerShell 5.1 & PowerShell 7 Compatibility Lock:**
   - All `.ps1` and `.bat` files MUST be **100% Pure ASCII + CRLF (`\r\n`)** so Windows PowerShell 5.1 parses them cleanly regardless of BOM, ANSI locale, or `irm | iex` network streaming.
   - Vietnamese diacritics and `©` (`\u00A9`) MUST be decoded at runtime via `\uXXXX` Unicode escape helper with UTF-8 console encoding enforced.
   - **NEVER** place `(if ...)`, `(for ...)`, `(foreach ...)`, `(while ...)`, `(switch ...)`, or `(try ...)` inside parenthesized expressions or array literals (causes `CommandAst` crash on Windows PowerShell 5.1).
2. **Honest Hardware & Forensic License Reporting Lock:**
   - Separate direct SMBIOS/WMI/Registry readings from Chipset/Socket reference lookups.
   - Read 64-bit GPU VRAM via `HardwareInformation.qwMemorySize` (`QWORD`) to prevent the 4 GB `uint32` `AdapterRAM` cap.
   - Security scanner MUST NEVER silently delete user files; only report exact file paths, `explorer.exe /select` jump commands, and explicit CMD/PowerShell cleanup commands for administrator review.
3. **Zero-Office OpenXML Word Export Lock:**
   - Word reports (`.docx`) MUST be generated via native .NET `System.IO.Compression.ZipArchive` + Office Open XML (`word/document.xml`, `styles.xml`, `footer1.xml`) with zero dependency on installed Microsoft Office COM objects.
4. **Copyright Integrity Lock:**
   - Preserve exact copyright attribution across Console TUI and `.docx` report headers/footers:
     `Copyright © - Tiến Phạm - BQLDA ĐTXD Công trình Nông Nghiệp TP Đồng Nai`
5. **Software Uninstaller Safety Lock (Menu `[9]`):**
   - Uninstall runs ONLY from menu `[9]` / `-Mode Uninstall`, ONLY as Administrator, and NEVER from `[7] FullAll`.
   - Every run MUST show the exact preview list, a red data-backup warning and require `Y`; Windows.old and Windows components (Edge, Copilot, OneDrive) additionally require typing `XOA`.
   - The global deny-list (Visual C++, .NET, WebView2, Windows Defender/Security, DirectX, SDK, Microsoft Store, PowerShell, all hardware drivers/chipset/ME/RST, hotkey utilities, runtimes) ALWAYS overrides category matching.
   - Windows.old deletion accepts ONLY the exact path `%SystemDrive%\Windows.old` (never `%SystemRoot%`, never a reparse point).
   - Leftover cleanup deletes only folders under Program Files / ProgramData (and AppData only after a separate `Y`), never vendor-root folders, never Desktop/Documents/Downloads/Pictures/OneDrive, never `Common Files` / `WindowsApps` / `*\Microsoft`.
   - Use only official vendor uninstallers (MSI, Office C2R, Autodesk ODIS, Adobe HDBox, Inno, NSIS); never `Invoke-Expression` on registry strings.

---

**These guidelines are working if:** fewer unnecessary changes in diffs, fewer rewrites due to overcomplication, and clarifying questions come before implementation rather than after mistakes.
