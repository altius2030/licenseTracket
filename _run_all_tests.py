import subprocess, sys, os

d = os.path.dirname(os.path.abspath(__file__))
tests = [
    "test_ui.py", "test_days.py", "test_dropdown.py", "test_copy.py",
    "test_category.py", "test_import.py", "test_renew.py", "test_dialog.py",
    "test_features.py", "test_fixes.py", "test_id_range.py",
]
failed = []
for t in tests:
    p = subprocess.run([sys.executable, os.path.join(d, t)],
                       capture_output=True, text=True, cwd=d)
    tail = (p.stdout or "").strip().splitlines()
    last = tail[-1] if tail else ""
    print(f"[{t}] rc={p.returncode} :: {last}")
    if p.returncode != 0:
        failed.append(t)
        print((p.stderr or "")[-1500:])

print("FAILED:", failed if failed else "none")
sys.exit(1 if failed else 0)
