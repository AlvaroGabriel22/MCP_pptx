"""Runs every test suite. Usage: python tests/run_all.py   (exit code 0 = all green)"""
import importlib
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE)); sys.path.insert(0, str(HERE.parent)); sys.path.insert(0, str(HERE.parent / "examples"))

failed = 0
for mod in ("test_tools", "test_design", "test_audit", "test_mcp_e2e"):
    m = importlib.import_module(mod)
    for name in [n for n in dir(m) if n.startswith("test_")]:
        t0 = time.time()
        try:
            getattr(m, name)()
            print(f"  ok   {mod}.{name} ({time.time() - t0:.1f}s)")
        except Exception as e:  # noqa: BLE001
            failed += 1
            print(f"  FAIL {mod}.{name}: {type(e).__name__}: {e}")
import test_fuzz  # noqa: E402
stats, bugs = test_fuzz.run(int(sys.argv[1]) if len(sys.argv) > 1 else 15)
print(f"  fuzz {dict(stats)}")
failed += len(bugs)
print("ALL GREEN" if not failed else f"{failed} FAILURE(S)")
sys.exit(1 if failed else 0)
