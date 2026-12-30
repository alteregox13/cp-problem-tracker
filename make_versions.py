"""Keep running: press + on a new or old problem to get its .ai and .opt files."""
import hashlib, json, re, shutil, subprocess, time
from pathlib import Path

FOLDERS = [Path(__file__).resolve().parent]
EXTENSIONS = (".cpp", ".c", ".py", ".java")

def records():
    """Problem records that the CPH extension saves in each folder's .cph."""
    found = {}
    for folder in FOLDERS:
        for f in folder.glob(".cph/*.prob"):
            try:
                found[f] = f.stat().st_mtime_ns
            except OSError:
                pass
    return found

def ask(question, choices):
    while True:
        answer = input(f"{question} ").strip().lower()
        if answer in choices:
            return answer

def names(source, number):
    """Paths of the three files; number 0 is the first attempt."""
    tag = f".{number}" if number else ""
    return [source.with_name(f"{source.stem}{kind}{tag}{source.suffix}") for kind in ("", ".ai", ".opt")]

def copy_testcases(record, source, target):
    """Give a revisit file the same testcases, if CPH's naming is as expected."""
    def prob_name(path):
        return f".{path.name}_{hashlib.md5(str(path).encode()).hexdigest()}.prob"
    if record.name != prob_name(source):
        return None
    data = json.loads(record.read_text(encoding="utf-8"))
    data["srcPath"] = str(target)
    new = record.with_name(prob_name(target))
    if not new.exists():
        new.write_text(json.dumps(data), encoding="utf-8")
    return new

def open_versions(source, editor, record, seen):
    print(f"\n{source.name}")
    choice = ask("[o] open existing, [r] revisit, Enter to skip:", ("o", "r", ""))
    if not choice:
        return
    number = 0
    if choice == "r":
        pattern = re.escape(source.stem) + r"\.(\d+)" + re.escape(source.suffix)
        old = sorted(int(m.group(1)) for f in source.parent.iterdir()
                     if (m := re.fullmatch(pattern, f.name)))
        kind = ask("[e] existing revisit, [n] new revisit:", ("e", "n")) if old else "n"
        if kind == "n":
            number = old[-1] + 1 if old else 1
        else:
            labels = {str(n): n for n in old}
            number = labels[ask(f"Which revisit number {list(labels)}?", labels)]
    files = names(source, number)
    created = [f.name for f in files if not f.exists()]
    for f in files:
        f.touch(exist_ok=True)   # never overwrites contents
    if number:
        new = copy_testcases(record, source, files[0])
        if new:
            seen[new] = new.stat().st_mtime_ns
    if editor:
        subprocess.run([editor, "-r", *map(str, files)])
        subprocess.run([editor, "-r", str(files[0])])
    print(f"{sum(f.exists() for f in files)}/3 files ready, newly created: {', '.join(created) or 'none'}")

def check(seen, done, editor):
    current = records()
    for record, changed in current.items():
        if seen.get(record) == changed:
            continue
        try:
            source = Path(json.loads(record.read_text(encoding="utf-8"))["srcPath"])
        except (OSError, ValueError, KeyError):
            continue              # half-written record: try again next time
        seen[record] = changed
        # works every time; the 10 s pause only ignores repeated saves of one press
        if source.suffix.lower() in EXTENSIONS and source.exists() \
                and time.time() - done.get(source, 0) > 10 and not re.search(r"\.(ai|opt|\d+)$", source.stem, re.I):
            open_versions(source, editor, record, seen)
            done[source] = time.time()

def main():
    seen, done = records(), {}
    editor = shutil.which("code")
    print("Watching for problems. Press Ctrl+C to stop.")
    while True:
        try:
            check(seen, done, editor)
        except Exception as e:    # report the problem but keep watching
            print("Error:", e)
        time.sleep(2)

if __name__ == "__main__":
    main()
