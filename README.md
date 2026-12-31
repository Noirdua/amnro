# amnro

A digital-root arithmetic display board and math-model toolkit for Excel. Each digit lives
in its own square, and anything you select is broken down into its number, unsigned digit
sum, signed sum, digital root (with negative origin preserved), opposite (nines-complement)
pairs, Gauss pairings, and editable alphabet letter values.

- **Workbook:** `amnro.xlsm`
- **Sheets:** `Menu`, `Board 1`, `Board 2`, `Board 3`, `Board 4`, `Alphabets` (plus a very hidden `_IntelliSense_` sheet)
- **Platform:** Windows desktop Excel (64-bit or 32-bit)

---

## Setup

1. **Open `amnro.xlsm` in desktop Excel.** It is macro-enabled (`.xlsm`).
2. **Enable macros.** On the yellow bar click **Enable Content**, or set
   *File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings ->
   Enable VBA macros*.
3. **Trust the folder (recommended).** *Trust Center -> Trusted Locations -> Add new
   location* and point it at the folder holding `amnro.xlsm`. Tick *Subfolders* if you
   keep add-ins below it. A trusted location stops the macro and add-in prompts each time.
4. **Formula autocomplete (optional, recommended).** The workbook fills in argument help
   for all of its worksheet UDFs (`AddSteps`, `TimesSteps`, `DRoot`, `DRootSigned`,
   `DRootSignedText`, `Opposite`, `ReduceFrontKeepOnes`, `DoublingSeq`, `HalvingSeq`,
   `CheckTriadBalance`, `Reset90`, `StepBy9Family`, `DecimalLoop`, `MidyCheck`,
   `WordValue`, and the invariant checks). That help is drawn by the free Excel-DNA
   IntelliSense add-in:
   - The 64-bit file `ExcelDna.IntelliSense64.xll` is included. Use the 32-bit build
     instead (from https://github.com/Excel-DNA/IntelliSense/releases) if your Excel is 32-bit.
   - Put the matching `.xll` in this folder. On open the workbook registers it, so it
     loads automatically; you do not need to add it by hand each session.
   - The hints themselves live in the hidden `_IntelliSense_` sheet and in
     `amnro.intellisense.xml`, which sits next to the workbook.
5. **Reopen the workbook once** after adding the add-in so the hints are registered.

---

## Display boards and Menu

The four boards (`Board 1` through `Board 4`) are generic 99 x 99 display boards
(`C3:CW101` plus operator column `B`) for formulas and digit experiments — they are not
dedicated to specific operations.

The board size is defined by `BOARD_SIZE` in `DigitBoard`. All four boards are already
formatted as 99 x 99 in this workbook. If an older copy still shows the previous size,
run `ExpandGrid`: it formats the larger area and extends enabled Colors rules while
keeping existing contents. `SetupBoards` also creates the larger boards but clears them.

The leftmost square of the visible grid is operator column `B`, which looks like the digit squares. If Steps is written while a cell in `B3:B101` is selected, the sequence starts in column `C` of the same row and the operator cell is left unchanged. Selecting `C` or a later digit column starts writing in the selected cell.

Writing 14 and adding 14, for 14 steps, now fits: the 14 values from 14 to 196 use
35 cells (C3:AK3 when starting at C3), or 48 cells with gaps between the values.

On `Menu`, clicking `BOARD 1`..`BOARD 4` jumps to `C3` of that board, and clicking
`ALPHABETS` jumps to the editable `AlphabetTable` on `Alphabets`. The Menu also shows the size and range of each board.

- **Type a digit** into any square to fill it.
- **`###`** fills the row to the right with digit squares.
- A single digit stays in its cell. A multi-digit number is drawn as one outlined block.
- **Signs and decimals:** A leading `+`/`-` or a decimal point `.` can take its own cell
  (`- 1 2` reads as `-12`, `1 . 5` reads as `1.5`), or sit inside a cell. Leading zeros
  such as `02` are preserved.
- **Bounds & overwrite protection:** Expand, Steps, and Rotate check the 99 x 99 board
  bounds (`C3:CW101`) and ask before overwriting occupied cells. The first and last board rows and columns are included. Rotate anchors a selected
  board range at its top-left cell, regardless of which cell in the selection is active.
- **Delete** or **Backspace** clears the selected squares.

### Facts

Select any set of digit squares and the facts are computed for the selection:

- **number** - the tokenized numbers read by row, then column (preserving signs, decimals,
  leading zeros, and 30-digit integers)
- **sum** - unsigned digit sum (with reduction steps when > 9), plus signed sum when
  negative or multi-digit tokens are present
- **root** - the digital root on the 9-wheel. When a signed sum is negative, its root
  wraps onto the 9-wheel while keeping its negative origin visible:
  - `-6` displays as `+3 (from -6)`
  - `-1` displays as `+8 (from -1)`
  - `0` stays `0`
- **oppos** - the nines-complement pair of each digit (`0=9`, `1=8`, `2=7`, `3=6`, `4=5`)
- **gauss** - outside-in pairing (`1234` -> `1+4=5, 2+3=5`)
- **letters** - matching English / Greek / Hebrew letters from the `Alphabets` table.
  **Digit `0` shows the same letters as `9`** (`0` is part of `9`, `0 + 9 = 9`).
  The overlay caps at 8 columns for screen fit; **Copy > Letters** copies all selected tokens.

The facts show on the **status bar** by default. Turn the floating **Facts overlay** on
or off with **Ctrl+Shift+F** or the **Facts** item on the right-click menu.

---

## Actions

Everything is on the right-click **Arithmetic** menu (right-click any cell) and on the
**Actions** window.

| Action | What it does |
| --- | --- |
| **Facts  Ctrl+Shift+F** | Show or hide the floating facts overlay |
| **Invert +/-** | Flip the sign of selected numbers and standalone `+`/`-` sign cells |
| **Opposite** | Apply the nines-complement (preserving leading zeros and large integers) |
| **Reverse** | Reverse the digits of the selected signed number(s) in place |
| **Rotate** | Transpose the run around the selected cell (preserves live formulas and checks bounds/overwrite first) |
| **Join digits** | Make 2+ adjacent single-digit cells in one row read as one number across the same cells (e.g. `1` and `4` show as `14`) |
| **Split digits** | Undo **Join digits** for every joined group touched by the selection |
| **Add x** | Repeated addition (opens the Steps window) |
| **Times** | Step-by-step multiplication (opens the Steps window) |
| **Write sum below** | Write the sum of the selected whole numbers to free cells below the selection |
| **Write product below** | Write the product of the selected whole numbers to free cells below the selection |
| **Clear** | Empty the selected squares |
| **Drop digit** | Remove every selected cell equal to a chosen digit, keeping the rest |
| **Copy > Number / Sum / Gauss / Letters / All** | Copy the matching fact (Copy > Letters has no 8-value cap) |
| **Colors** | Toggle per-digit conditional formatting on `Board 1`..`Board 4` (`C3:CW101`) |
| **Root tint** | Colour the selection by its digital root |
| **Letter tint** | Display each cell's letter via custom number format without overwriting digits or formulas |
| **Letter level** | Cycle the letter tint level (1, 2, 3) |

### Join digits and Split digits

Each digit normally sits centred in its own square, so `1` and `4` in neighbouring
squares look like two separate digits. To show them as one number without squeezing
them into a single box:

1. Select 2 or more adjacent cells in one row on `Board 1`..`Board 4` (inside `C3:CW101`),
   each holding a single digit `0`-`9`.
2. Right-click and choose **Arithmetic > Join digits** (or run the macro `JoinSelectedDigits`).

The digits stay in their own cells, which keep their size. The cells lean toward each
other (the left cells are right-aligned, the right cells left-aligned) and the borders
between them are removed, with one outline around the group, so `1` and `4` read as `14`
across both squares. No cells are merged, so every digit stays in its own cell and
formulas are untouched.

- **Facts:** a number that comes from a joined group is marked `(joined)`, for example
  `number 14 (joined)`. A standalone `-` or `+` cell directly before the group applies to
  the whole number, so `-` then joined `1` `4` reads as `-14 (joined)`.
- **Arithmetic:** when the selection contains joined numbers, Facts shows the sum of the
  whole numbers first, for example `total 12 + 12 = 24`. With two or more numbers it also
  shows their product. The digit sum and digital root remain as secondary information.
  Separate joined groups are read as separate numbers even when they sit next to each
  other.
- **Automatic joining:** every multi-digit number written horizontally to a board by
  Times, Add x, Write sum below, Write product below, or PlaceNumber is automatically
  joined. Typing a multi-digit number into one cell also expands it into a joined group,
  and rotating a vertical column into a row joins the resulting numbers. A leading sign
  and a decimal point stay in their own cells; the digits on each side of a decimal point
  are joined. `###` placeholders are not joined. Vertical output keeps its existing
  outline. Use **Split digits** to return any joined group to separate digits.
- **Selecting part of a group:** selecting any one cell, or any subset, of a joined group
  reads the whole group. If `2` and `4` are joined, selecting either cell makes Facts,
  Copy, and the Steps (Add x / Times) defaults read `24`. A `+` or `-` directly before
  the group is included as well. Each group is counted once, even if several of its
  cells are selected. Reverse and Opposite also act on the whole group and keep its
  joined appearance. The visible selection itself stays as you made it.
- **Split digits:** select any cell of a joined group (or a range touching it) and run
  **Arithmetic > Split digits** (macro `SplitSelectedDigits`). The cells go back to
  centred digits with their normal thin borders.
- **Persistence:** groups are recorded on the very hidden sheet `_JoinGroups`
  (`Sheet`, `Row`, `StartCol`, `EndCol`), so they survive save and reopen.
- **Cleanup:** if a cell in a joined group is cleared or overwritten with something other
  than a single digit, the group is dropped and the remaining cells return to normal.
- Joining works with letter tint (which uses the number format) and with the board
  digit colours (conditional formatting), because it only changes alignment and borders.
- Two-cell groups read tightest. In groups of 3 or more, the end digits move inward and
  the inner borders disappear, but Excel's fixed left/centre/right alignment can leave
  some space between the inner digits.

### Root tint and Letter tint

- **Letter tint is non-destructive:** it renders each cell's letter using a custom Excel
  number format, leaving the underlying digit or formula untouched.
- Tint automatically restores before cell-changing actions, before saving
  (`Workbook_BeforeSave`), and before closing (`Workbook_BeforeClose`). User-edited cells
  are dropped from the tint snapshot automatically.
- **Digit `0` maps to `9`'s letters** (e.g., English level 1: `I`, level 2: `R`).

### Digit colours

`Colors` toggles Excel **Conditional Formatting** rules on `C3:CW101` across `Board 1`..`Board 4`
only. Turning colors off removes the conditional formatting rules without overwriting any
cell fill colors.

| Digit | Background | Text |
| --- | --- | --- |
| 0 | white | black |
| 9 | black | white |
| 1 | red | violet |
| 8 | violet | red |
| 2 | purple | orange |
| 7 | orange | purple |
| 3 | blue | yellow |
| 6 | yellow | blue |
| 4 | green | grey |
| 5 | grey | green |

---

## Editable `Alphabets` table

The `Alphabets` sheet holds an Excel Table named `AlphabetTable` with columns:
`Script`, `Ordinal`, `Letter`, `Root`, `StandardValue`, `Card`.

It comes pre-populated with:
- **Greek** (24 Ionic letters, ordinal 1–24, plus traditional isopsephy `StandardValue`)
- **English** (26 letters, ordinal 1–26)
- **Hebrew** (22 letters, ordinal 1–22, plus standard gematria `StandardValue`)

Add rows for extra scripts, value systems, or tarot card correspondences and `WordValue` /
letter lookups pick them up automatically.

---

## Worksheet Formulas (UDFs)

### Sequence formulas

```
=AddSteps(Start, Add, Times, [Gap], [Pad], [Down], [Split])
=TimesSteps(Number, Times, [Gap], [Pad], [Down], [Split])
```

- `Times` supports **1 to 1000** terms (covering 3-digit step-by-9 families with 111 terms).
- Values support up to 15 exact digits (`±999,999,999,999,999`). Non-integer inputs return `#VALUE!`.
- The Steps window's equivalent formula always emits all arguments (`Gap`, `Pad`, `Down`, `Split`).

### Math-model UDFs (`AmnroModel`)

| Formula | What it returns |
| --- | --- |
| `=DRoot(n)` | Digital root (`0->0`, else `1+MOD(|n|-1,9)`); accepts integers or 30-digit strings |
| `=DRootSigned(n)` | Signed root wrapped onto the 9-wheel (`-6->3`, `-1->8`, `-9->9`, `0->0`) |
| `=DRootSignedText(n)` | Annotated signed root (`-6` -> `"+3 (from -6)"`) |
| `=Opposite(d)` | Nines-complement (`9-d` for a single digit; digit string preserves leading zeros) |
| `=ReduceFrontKeepOnes(n)` | Reduces digits before the ones place and keeps the ones digit (`159->69`) |
| `=DoublingSeq(StartVal, Count, [RootsOnly])` | Spills doubling sequence (default roots `1,2,4,8,7,5`) |
| `=HalvingSeq(StartVal, Count)` | Spills mod-9 halving root sequence (`1,5,7,8,4,2`) |
| `=CheckTriadBalance(SeqText)` | Checks the triad/balance law across every 4-digit window |
| `=Reset90(n)` | Applies the 90-reset when tens pass 9 (`103->13`, `91->91`) |
| `=StepBy9Family(Residue, Digits)` | Spills padded step-by-9 family (`1..9`, width `1..4`) |
| `=DecimalLoop(Denom, [Numer])` | Repeating decimal cycle, period, and Midy complement check |
| `=MidyCheck(LoopDigits)` | `TRUE` if even-length cycle halves sum to all `9`s |
| `=WordValue(Text, [Script], [Mode])` | Sums letter values from `AlphabetTable` (default `"Greek"`, `"ordinal"`; also `"standard"`, `"root"`) |
| `=CheckDigitOppositeInvariant()` | Verifies `d + Opposite(d) = 9` and double-Opposite for `0..9` |
| `=CheckDoubleReverseInvariant(Text)` | Verifies double-Reverse restores the original digit string |
| `=CheckStepBy9Count(Digits)` | Verifies `StepBy9Family(1, Digits)` has `(10^Digits - 1)/9` terms |

---

## Development, exports, and tests

- `amnro.xlsm` is the source of truth for VBA (edited via XLIDE / `xlide-mcp`; see `AGENTS.md`).
- `vba-export/` contains plain-text exports of all VBA modules plus `alphabets.csv` for readable git diffs:
  - Regenerate: `uv run --with xlide-mcp --with openpyxl python3 scripts/export_vba.py`
  - Verify sync: `uv run --with xlide-mcp --with openpyxl python3 scripts/export_vba.py --check`
- **VBA unit tests:** `AmnroTests` contains `@xlide-test` procedures (run in Windows Excel via XLIDE Unit Tests or the `RunAllAmnroTests` macro).
- **Python reference suite:** `python3 tests/reference.py` recomputes the math-model functions and verifies `vba-export/alphabets.csv`.
  It also checks the board bounds; when `openpyxl` is available,
  it verifies the saved formatting of all four boards.

## Files

| File | Purpose |
| --- | --- |
| `amnro.xlsm` | the workbook, with all VBA, boards, and `Alphabets` table inside it |
| `ExcelDna.IntelliSense64.xll` | 64-bit formula autocomplete add-in (optional) |
| `amnro.intellisense.xml` | formula argument help read by the add-in |
| `AGENTS.md` | instructions for AI agents editing this workbook via XLIDE / `xlide-mcp` |
| `scripts/export_vba.py` | exports VBA modules and `Alphabets` CSV to `vba-export/` and verifies sync |
| `vba-export/` | git-friendly text export of VBA modules and `alphabets.csv` |
| `tests/reference.py` | Python reference test suite for the math model and alphabet table |
