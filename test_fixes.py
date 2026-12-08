"""Quick sanity checks for dataharvest fixes (formula injection, parse_price)."""
import dataharvest as d

cases = [
    ("$1,299.00", 1299.0),
    ("1,299", 1299.0),
    ("12,345", 12345.0),
    ("12,34", 12.34),
    ("1.299,50", 1299.5),
    ("1.299", 1299.0),
    ("12.34", 12.34),
    ("1.234.567", 1234567.0),
    ("50", 50.0),
    ("abc", None),
]
bad = 0
for inp, want in cases:
    got = d.parse_price(inp)
    status = "OK  " if got == want else "FAIL"
    if got != want:
        bad += 1
    print(f"{status} parse_price({inp!r}) = {got} (want {want})")

san = [
    ('=HYPERLINK("http://evil")', "'=HYPERLINK(\"http://evil\")"),
    ("+1+1", "'+1+1"),
    ("-5", "-5"),
    ("hello", "hello"),
    ("@SUM(1+1)", "'@SUM(1+1)"),
]
for inp, want in san:
    got = d.sanitize_cell(inp)
    status = "OK  " if got == want else "FAIL"
    if got != want:
        bad += 1
    print(f"{status} sanitize_cell({inp!r}) = {got!r}")

print()
print("FAILED:", bad)
raise SystemExit(1 if bad else 0)
