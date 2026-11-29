r"""
modSha256 must equal Python's hashlib on every edge-case length, on both the
64-bit path and the 32-bit-safe path.

    python tools\tests\test_sha256.py
"""
import hashlib, os, sys, tempfile, time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from vbatest import VbaSession                    # noqa: E402

# Lengths around the 55/56/64-byte padding boundaries, plus a real add-in's size
LENGTHS = [0, 1, 3, 55, 56, 57, 63, 64, 65, 119, 120, 128, 1000, 65537]
BIG = 1_300_000


def main():
    tmp = tempfile.mkdtemp()
    cases = []
    for n in LENGTHS + [BIG]:
        p = os.path.join(tmp, f"case{n}.bin")
        data = os.urandom(n)
        open(p, "wb").write(data)
        cases.append((n, p, hashlib.sha256(data).hexdigest()))
    fails = 0
    # Inside the built (test) add-in: modSha256 relies on modXLEdgeHelpers.FromCell.
    project = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
    xlam = os.path.join(os.environ.get("XLEDGE_TEST_DIST") or os.path.join(project, "dist-test"), "main", "XL Edge.xlam")
    with VbaSession(workbook=xlam) as s:
        print(f"  [{'PASS' if s.compiled else 'FAIL'}] modSha256 compiles")
        fails += not s.compiled
        for force32 in (False, True):
            label = "32-bit-safe path" if force32 else "64-bit path"
            for n, p, want in cases:
                if force32 and n == BIG:
                    continue                      # timed separately below
                got = s.run("modSha256.Sha256File", p, force32)
                ok = got == want
                fails += not ok
                if not ok:
                    print(f"  [FAIL] {label} length {n}: {got} != {want}")
            print(f"  [{'PASS' if not fails else 'FAIL'}] {label}: {len(cases) - force32} lengths match hashlib")
        for force32 in (False, True):
            t0 = time.time()
            got = s.run("modSha256.Sha256File", cases[-1][1], force32)
            secs = time.time() - t0
            ok = got == cases[-1][2]
            fails += not ok
            print(f"  [{'PASS' if ok else 'FAIL'}] {'32-bit-safe' if force32 else '64-bit'} path, "
                  f"{BIG:,} bytes in {secs:.1f}s")
    print("ALL PASSED" if not fails else f"{fails} FAILED")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
