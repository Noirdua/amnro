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

    print("ALL REFERENCE CHECKS PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
