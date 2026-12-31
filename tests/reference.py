#!/usr/bin/env python3
"""Python reference verifier for the amnro arithmetic math model and Alphabets table.

Recomputes DRoot, DRootSigned/Text, Opposite, ReduceFrontKeepOnes, Doubling/Halving,
Triad balance, 90-reset, Step-by-9 families, DecimalLoop/Midy, and alphabet root groups,
and compares against vba-export/alphabets.csv and /workspace/tarot-system/alphabet-index.md
(when present).
"""
import csv
import pathlib
import re
import sys

REPO_ROOT = pathlib.Path(__file__).resolve().parent.parent
ALPHA_CSV = REPO_ROOT / "vba-export" / "alphabets.csv"
TAROT_ALPHA_INDEX = pathlib.Path("/workspace/tarot-system/alphabet-index.md")


def droot(n: int) -> int:
    if n == 0:
        return 0
    return 1 + ((abs(n) - 1) % 9)


def droot_signed(n: int) -> int:
    if n == 0:
        return 0
    if n > 0:
        return droot(n)
    rem = abs(n) % 9
    return 9 if rem == 0 else 9 - rem


def droot_signed_text(n: int) -> str:
    if n == 0:
        return "0"
    if n > 0:
        return str(droot(n))
    return f"+{droot_signed(n)} (from {n})"


def opposite_str(s: str) -> str:
    return "".join(str(9 - int(c)) if c.isdigit() else c for c in s)


def reduce_front_keep_ones(n: int) -> int:
    s = str(abs(n))
    if len(s) <= 1:
        return n
    front = droot(int(s[:-1]))
    res = int(f"{front}{s[-1]}")
    return -res if n < 0 else res


def doubling_seq(start: int, count: int) -> list[int]:
    r = droot(start)
    out = []
    for _ in range(count):
        out.append(r)
        if r > 0:
            r = droot(r * 2)
    return out


def halving_seq(start: int, count: int) -> list[int]:
    r = droot(start)
    out = []
    for _ in range(count):
        out.append(r)
        if r > 0:
            r = droot(r * 5)
    return out


def check_triad_balance(seq: str) -> bool:
    digits = [int(c) for c in seq if c.isdigit()]
    assert len(digits) >= 4
    return all(
        droot(digits[i] + digits[i + 3]) == droot(digits[i + 1] + digits[i + 2])
        for i in range(len(digits) - 3)
    )


def reset90(n: int) -> int:
    while n >= 100:
        n -= 90
    return n


def step_by_9_family(residue: int, digits: int) -> list[str]:
    count = (10**digits - 1) // 9
    return [f"{residue + 9 * i:0{digits}d}" for i in range(count)]


def decimal_loop(denom: int, numer: int = 1) -> tuple[str, bool]:
    rem = numer % denom
    seen = {}
    digits = []
    while rem != 0 and rem not in seen:
        seen[rem] = len(digits)
        rem *= 10
        digits.append(str(rem // denom))
        rem %= denom
    if rem == 0:
        return "", False
    rep = "".join(digits[seen[rem]:])
    if len(rep) % 2 == 0:
        h = len(rep) // 2
        midy_ok = (int(rep[:h]) + int(rep[h:])) == int("9" * h)
    else:
        midy_ok = False
    return rep, midy_ok


def _is_digit(s: str) -> bool:
    return len(s) == 1 and s in "0123456789"


def tokenize_cells(cells, joins=None):
    """Reference model of AmnroModel.TokenizeCellsMarked.

    cells: list of (text, row, col). joins: optional list of join-group ids (0 = none).
    Returns list of (token, joined_flag).
    """
    joins = joins or [0] * len(cells)
    out = []
    run = ""
    run_joined = False
    run_row = run_col = 0

    def flush():
        nonlocal run, run_joined
        if run and _is_signed_number(run):
            out.append((run, run_joined))
        run = ""
        run_joined = False

    previous_digit_join = None
    previous_was_digit = False
    for (text, row, col), jid in zip(cells, joins):
        txt = text.strip()
        if not txt:
            flush()
            run_row = run_col = 0
        elif _is_digit(txt) or txt in "+-.":
            if run:
                if row != run_row or col != run_col + 1:
                    flush()
                elif txt in "+-":
                    flush()
                elif txt == "." and "." in run:
                    flush()
                elif _is_digit(txt) and previous_was_digit and previous_digit_join != jid:
                    flush()
            run += txt
            run_row, run_col = row, col
            if jid:
                run_joined = True
        else:
            flush()
            run_row = run_col = 0
            if _is_signed_number(txt):
                out.append((txt, False))
        previous_was_digit = _is_digit(txt)
        previous_digit_join = jid
    flush()
    return out


def _is_signed_number(s: str) -> bool:
    body = s[1:] if s[:1] in "+-" else s
    if not body or body.count(".") > 1:
        return False
    digits = body.replace(".", "")
    return bool(digits) and all(ch in "0123456789" for ch in digits) and not (body == ".")


def joined_number_text(tokens) -> str:
    return " ".join(t + (" (joined)" if j else "") for t, j in tokens)


def join_align_for(pos: int, n: int) -> str:
    if n < 2 or pos < 1 or pos > n:
        return "center"
    if pos == 1:
        return "right"
    if pos == n:
        return "left"
    if n % 2 == 1 and pos == (n + 1) // 2:
        return "center"
    if pos <= n // 2:
        return "right"
    return "left"


def expand_joined_coordinates(selected, groups):
    """Reference model of AmnroModel.ExpandJoinedCoordinates.

    groups: list of (row, start_col, end_col, has_preceding_sign).
    """
    touched = [
        g for g in groups
        if any(row == g[0] and g[1] <= col <= g[2] for row, col in selected)
    ]
    if not touched:
        return list(selected)
    out = set(selected)
    for row, start, end, has_sign in touched:
        if has_sign and start > 1:
            out.add((row, start - 1))
        out.update((row, col) for col in range(start, end + 1))
    return sorted(out)


def whole_arithmetic_line(tokens):
    from decimal import Decimal
    from functools import reduce

    values = [Decimal(t) for t in tokens]
    def fmt(v):
        return format(v.normalize(), "f") if v else "0"
    total = fmt(sum(values, Decimal(0)))
    if len(tokens) == 1:
        return f"total = {total}", ""
    expr = tokens[0]
    for t in tokens[1:]:
        if t.startswith("-"):
            expr += " - " + t[1:]
        else:
            expr += " + " + (t[1:] if t.startswith("+") else t)
    product = reduce(lambda x, y: x * y, values, Decimal(1))
    factors = " * ".join(f"({t})" if t[:1] in "+-" else t for t in tokens)
    return f"total {expr} = {total}", f"product {factors} = {fmt(product)}"


def main() -> int:
    # 1. Core DRoot & negative-origin tests
    assert droot(0) == 0
    assert droot(9) == 9
    assert droot(99) == 9
    assert droot(159) == 6
    assert droot(123456789012345678901234567890) == 9

    assert droot_signed(0) == 0
    assert droot_signed(6) == 6
    assert droot_signed(-6) == 3
    assert droot_signed(-1) == 8
    assert droot_signed(-9) == 9
    assert droot_signed_text(-6) == "+3 (from -6)"
    assert droot_signed_text(-1) == "+8 (from -1)"

    # 2. Opposite & invariants
    for d in range(10):
        opp = int(opposite_str(str(d)))
        assert d + opp == 9
        assert int(opposite_str(str(opp))) == d
    assert opposite_str("02") == "97"
    assert opposite_str("083") == "916"

    # 3. Reduce front, keep ones
    assert reduce_front_keep_ones(159) == 69
    assert reduce_front_keep_ones(9) == 9
    assert reduce_front_keep_ones(0) == 0

    # 4. Doubling / halving / triad / 90-reset / step-by-9
    assert doubling_seq(1, 6) == [1, 2, 4, 8, 7, 5]
    assert halving_seq(1, 6) == [1, 5, 7, 8, 4, 2]
    assert check_triad_balance("48372615") is True
    assert check_triad_balance("1239") is False
    assert reset90(103) == 13
    assert reset90(105) == 15
    assert reset90(112) == 22
    assert reset90(91) == 91
    assert reset90(99) == 99

    fam2 = step_by_9_family(1, 2)
    assert len(fam2) == 11 and fam2[0] == "01" and fam2[-1] == "91"
    fam3 = step_by_9_family(1, 3)
    assert len(fam3) == 111 and fam3[0] == "001" and fam3[-1] == "991"

    # 5. Decimal loops & Midy's theorem
    for p, expected_period in [(7, 6), (11, 2), (13, 6), (17, 16), (19, 18), (23, 22)]:
        rep, midy_ok = decimal_loop(p)
        assert len(rep) == expected_period, f"1/{p} period {len(rep)} != {expected_period}"
        assert midy_ok, f"1/{p} Midy failed on {rep}"

    # 6. Verify vba-export/alphabets.csv
    assert ALPHA_CSV.exists(), f"Missing {ALPHA_CSV}"
    groups: dict[tuple[str, int], list[str]] = {}
    with ALPHA_CSV.open("r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        rows = list(reader)
    assert len(rows) == 24 + 26 + 22, f"Expected 72 alphabet rows, got {len(rows)}"
    for r in rows:
        script = r["Script"]
        ord_v = int(r["Ordinal"])
        root_v = int(r["Root"])
        assert root_v == droot(ord_v), f"Bad root for {r}"
        groups.setdefault((script, root_v), []).append(r["Letter"])

    # Verify 0 -> 9 mapping expectation
    assert groups[("English", 9)] == ["I", "R"]
    assert groups[("Greek", 9)] == ["Ι", "Σ"]
    assert groups[("Hebrew", 9)] == ["ט", "צ"]

    # 7. Compare against /workspace/tarot-system/alphabet-index.md if present
    if TAROT_ALPHA_INDEX.exists():
        idx_text = TAROT_ALPHA_INDEX.read_text(encoding="utf-8")
        # Parse the Cross-alphabet +9 chains table
        for m in re.finditer(r"^\|\s*(\d)\s*\|\s*([^|]+)\|\s*([^|]+)\|\s*([^|]+)\|$", idx_text, re.M):
            res = int(m.group(1))
            gr_expected = [x.strip() for x in m.group(2).split("→")]
            en_expected = [x.strip() for x in m.group(3).split("→")]
            he_expected = [x.strip() for x in m.group(4).split("→")]
            assert groups[("Greek", res)] == gr_expected, f"Greek {res} mismatch: {groups[('Greek', res)]} vs {gr_expected}"
            assert groups[("English", res)] == en_expected, f"English {res} mismatch: {groups[('English', res)]} vs {en_expected}"
            assert groups[("Hebrew", res)] == he_expected, f"Hebrew {res} mismatch: {groups[('Hebrew', res)]} vs {he_expected}"
        print("Verified all 9 cross-alphabet +9 chains against /workspace/tarot-system/alphabet-index.md.")

    # 8. Join digits: groups, sign before a joined group, Facts "(joined)" marker, alignment
    cells = [("1", 3, 3), ("4", 3, 4), ("5", 3, 6), ("6", 3, 7), ("-", 3, 9), ("1", 3, 10), ("4", 3, 11), ("0", 4, 3), ("7", 4, 4)]
    plain = tokenize_cells(cells)
    assert plain == [("14", False), ("56", False), ("-14", False), ("07", False)], plain
    joined = tokenize_cells(cells, [1, 1, 0, 0, 0, 2, 2, 3, 3])
    assert [t for t, _ in joined] == [t for t, _ in plain], "join groups must not change token values"
    assert [j for _, j in joined] == [True, False, True, True], joined
    assert joined_number_text(joined) == "14 (joined) 56 -14 (joined) 07 (joined)"
    assert joined_number_text(plain) == "14 56 -14 07"
    assert [join_align_for(i, 2) for i in (1, 2)] == ["right", "left"]
    assert [join_align_for(i, 3) for i in (1, 2, 3)] == ["right", "center", "left"]
    assert [join_align_for(i, 4) for i in (1, 2, 3, 4)] == ["right", "right", "left", "left"]
    assert join_align_for(1, 1) == "center"
    print("Join digits reference checks passed.")

    # 9. Any digit of a joined group reads the whole group, once, plus its sign.
    def selected_join_facts(chosen, preceding=""):
        board = {
            (3, 4): (preceding, 0), (3, 5): ("2", 1), (3, 6): ("4", 1),
            (3, 8): ("8", 0),
            (4, 3): ("0", 2), (4, 4): ("7", 2), (4, 5): ("1", 2),
        }
        groups = [(3, 5, 6, preceding in ("+", "-")), (4, 3, 5, False)]
        coords = expand_joined_coordinates(chosen, groups)
        tokens = tokenize_cells(
            [(board[c][0], c[0], c[1]) for c in coords],
            [board[c][1] for c in coords],
        )
        return joined_number_text(tokens), sum(int(t) for t, _ in tokens)

    assert selected_join_facts([(3, 5)]) == ("24 (joined)", 24)
    assert selected_join_facts([(3, 6)]) == ("24 (joined)", 24)
    assert selected_join_facts([(3, 6), (3, 5)]) == ("24 (joined)", 24)
    for col in (3, 4, 5):
        assert selected_join_facts([(4, col)]) == ("071 (joined)", 71)
    assert selected_join_facts([(4, 5), (3, 6), (4, 4), (3, 8), (3, 5)]) == ("24 (joined) 8 071 (joined)", 103)
    assert selected_join_facts([(3, 6)], "-") == ("-24 (joined)", -24)
    assert droot_signed_text(-24) == "+3 (from -24)"
    assert selected_join_facts([(3, 4), (3, 5), (3, 6)], "-") == ("-24 (joined)", -24)
    assert selected_join_facts([(3, 5)], "+") == ("+24 (joined)", 24)
    assert selected_join_facts([(3, 6)], "9") == ("24 (joined)", 24)
    assert selected_join_facts([(3, 8)], "-") == ("8", 8)
    print("Joined partial-selection reference checks passed.")

    # 10. Generated joined results remain distinct; Facts totals whole numbers.
    adjacent = [(ch, 3, 3 + i) for i, ch in enumerate("1212")]
    toks = tokenize_cells(adjacent, [1, 1, 2, 2])
    assert toks == [("12", True), ("12", True)], toks
    assert whole_arithmetic_line([t for t, _ in toks]) == ("total 12 + 12 = 24", "product 12 * 12 = 144")
    mixed = [(ch, 3, 3 + i) for i, ch in enumerate("-12.5" + "112" + "7")]
    toks = tokenize_cells(mixed, [0, 1, 1, 0, 0, 2, 2, 2, 0])
    assert [t for t, _ in toks] == ["-12.5", "112", "7"], toks
    assert whole_arithmetic_line(["-12", "112"]) == ("total -12 + 112 = 100", "product (-12) * 112 = -1344")
    assert whole_arithmetic_line(["112", "-112"])[0] == "total 112 - 112 = 0"
    assert whole_arithmetic_line(["112"]) == ("total = 112", "")
    assert whole_arithmetic_line(["12345678901234567890", "100"])[1].endswith("= 1234567890123456789000")
    assert whole_arithmetic_line(["1.5", "2"]) == ("total 1.5 + 2 = 3.5", "product 1.5 * 2 = 3")
    print("Joined results and whole-number arithmetic reference checks passed.")

    print("ALL REFERENCE CHECKS PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
