"""Paste a problem URL into the 'Problem Name' column and run this."""
import datetime, json, os, re, shutil, subprocess, sys, threading, time, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink

HERE = Path(__file__).resolve().parent
BOOK = HERE / "codeforces_problem_tracker.xlsx"
CODE_FOLDER = HERE  # keep your solution files next to this script
LANGUAGES = {".cpp": "C++", ".c": "C", ".py": "Python", ".java": "Java"}
SOLUTIONS = (("My Solution", "My Time Complexity", ""),
             ("AI Version of My Solution", "AI Time Complexity", ".ai"),
             ("Optimal Solution", "Optimal Time Complexity", ".opt"))
WIDTHS = {"Serial No": 10, "Date": 13, "Problem Code": 14, "Problem Name": 34, "Initial/Revisit": 18,
          "Contest Name": 30, "Status": 12, "Difficulty": 12, "Tags": 30, "Language": 12, "Attempts": 12,
          "Time Spent (min)": 18, "Mistake Category": 20, "What Went Wrong / Right": 55,
          "Thought Process & Key Takeaway": 55, "Key Learnings": 36, "My Solution": 24, "My Time Complexity": 24,
          "AI Version of My Solution": 28, "AI Time Complexity": 24, "Optimal Solution": 24,
          "Optimal Time Complexity": 26, "Review": 14, "Platform": 14}
LINK_COLUMNS = {"Problem Name", "Initial/Revisit", "Contest Name", "Key Learnings",
                "My Solution", "AI Version of My Solution", "Optimal Solution"}
COLOURS = {"Status": {"Solved": "C6EFCE", "Unsolved": "FFC7CE", "Upsolved": "BDD7EE"},
           "Review": {"Revisit": "FFD966", "Reviewed": "A9D08E", "Not needed": "D9D9D9"}}

GEMINI_MODELS = ["gemini-helium", "gemini-3.8-flash", "gemini-3.5-flash-lite"]
GROQ_MODEL = "openai/gpt-oss-120b"  # backup when every Gemini model fails
TIME_LINE = re.compile(r"((?://|#)\s*(?:TC|Time(?: Complexity)?)\s*[:=]\s*)(O\(.*\))", re.I)
FIX_NOTE = "Fixed from a not-yet-accepted solution"
NOTATION = (" For Big-O you may use any letters, but if the code already has a Time: line, use exactly the same "
            "letter for the same quantity. Otherwise use the variable names from the code.")
TASKS = {
    ".ai": "Rewrite MY code so it is as simple to understand as possible. It was accepted, so keep exactly the "
           "same algorithm, data structures, time complexity, variable names and order of steps. Only tidy it, "
           "even if a better algorithm exists.",
    ".fix": "My code is NOT accepted yet. Tweak it just barely enough to get accepted: the fewest possible "
            "changes, keeping my algorithm, variable names and structure. Change the algorithm only if it cannot "
            "possibly pass otherwise. Comment each changed line saying why.",
    ".opt": "Write the most efficient algorithm for this problem, with code as easy to understand as possible, "
            "using only the simplest language features and data structures that achieve it.",
}

LOCK = threading.Lock()  # one thread edits at a time; only the waiting on AI happens in parallel
AI_LOG, COOLING, LAST_CALL = [], {}, [0.0]


# ---------- Codeforces ----------
def api(method):
    time.sleep(max(0, LAST_CALL[0] + 2 - time.time()))  # rate limit
    LAST_CALL[0] = time.time()
    with urllib.request.urlopen("https://codeforces.com/api/" + method, timeout=60) as r:
        return json.load(r)["result"]

def cached(method):
    """Reuse the big lists for an hour."""
    store = HERE / f".cache_{method.split('.')[0]}.json"
    if store.exists() and time.time() - store.stat().st_mtime < 3600:
        return json.loads(store.read_text(encoding="utf-8"))
    result = api(method)
    store.write_text(json.dumps(result), encoding="utf-8")
    return result

def url_of(cell):
    """The problem URL in a cell, whether typed as text or stored as its link."""
    text = str(cell.value or "").strip()
    return text if text.startswith("http") else cell.hyperlink.target if cell.hyperlink else None

def parse(url):
    m = re.search(r"(?:contest|gym)/(\d+)/problem/(\w+)|problemset/problem/(\d+)/(\w+)", url or "")
    if m:
        contest, index = [x for x in m.groups() if x]
        return int(contest), index.upper()

PLATFORMS = {"codeforces": "Codeforces", "leetcode": "LeetCode", "codechef": "CodeChef", "atcoder": "AtCoder",
             "hackerrank": "HackerRank", "cses": "CSES", "spoj": "SPOJ", "hackerearth": "HackerEarth"}

def platform_of(url):
    host = urllib.parse.urlparse(url).netloc.lower()
    return next((name for part, name in PLATFORMS.items() if part in host), host.removeprefix("www."))

def key_of(url):
    """What identifies a problem, so revisits can be recognised."""
    return parse(url) or url.split("?")[0].rstrip("/").removesuffix("/description") if url else None

def name_from_url(url):
    """A readable name from the last meaningful part of a link, for sites other than Codeforces."""
    parts = [x for x in urllib.parse.urlparse(url).path.split("/") if x not in ("", "problem", "description")]
    slug = parts[-1] if parts else platform_of(url)
    return slug.replace("-", " ").replace("_", " ").title() if slug.islower() else slug

def guess_rating(contest, index):
    """Rough rating for unrated problems, marked with '~'."""
    tables = {"Div. 4": [800, 800, 900, 1100, 1300, 1500, 1800], "Div. 3": [800, 900, 1100, 1400, 1600, 1900, 2200],
              "Div. 2": [800, 1100, 1400, 1800, 2200, 2600], "Div. 1": [1500, 1900, 2300, 2700, 3000, 3300]}
    for division, table in tables.items():
        if division in contest:
            return f"~{table[min(ord(index[0]) - ord('A'), len(table) - 1)]}"

def mistake(submissions):
    """Category guessed from the latest failed submission."""
    if not submissions:
        return "Wrong Approach"
    failed = [s for s in submissions if s.get("verdict") not in ("OK", "TESTING", "SKIPPED", None)]
    if failed:
        verdict = failed[-1]["verdict"]
        if verdict == "WRONG_ANSWER":
            return "Edge Case" if failed[-1].get("passedTestCount") else "Wrong Approach"
        return {"TIME_LIMIT_EXCEEDED": "TLE", "MEMORY_LIMIT_EXCEEDED": "MLE",
                "RUNTIME_ERROR": "Syntax/UB", "COMPILATION_ERROR": "Syntax/UB"}.get(verdict)


# ---------- AI ----------
def has_ai():
    return bool(os.environ.get("GEMINI_API_KEY") or os.environ.get("GROQ_API_KEY"))

def services(prompt):
    """(label, request, reply reader) for every model we have a key for."""
    found = []
    key = os.environ.get("GEMINI_API_KEY")
    if key:
        body = json.dumps({"contents": [{"role": "user", "parts": [{"text": prompt}]}]}).encode()
        for model in GEMINI_MODELS:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
            found.append((model, urllib.request.Request(url, body, {"x-goog-api-key": key, "Content-Type": "application/json"}),
                          lambda d: "".join(x.get("text", "") for x in d["candidates"][0]["content"]["parts"]
                                            if not x.get("thought"))))
    key = os.environ.get("GROQ_API_KEY")
    if key:
        body = json.dumps({"model": GROQ_MODEL, "messages": [{"role": "user", "content": prompt}]}).encode()
        headers = {"Authorization": f"Bearer {key}", "Content-Type": "application/json", "User-Agent": "cp-tracker"}
        found.append(("Groq", urllib.request.Request("https://api.groq.com/openai/v1/chat/completions", body, headers),
                      lambda d: d["choices"][0]["message"]["content"] or ""))
    return found

def ask(prompt, name, job):
    """Call the AI, falling back and retrying once. Releases the lock while waiting."""
    LOCK.release()
    try:
        for wait in (0, 5):
            time.sleep(wait)
            for label, request, read in sorted(services(prompt), key=lambda s: COOLING.get(s[0], 0) > time.time()):
                try:
                    with urllib.request.urlopen(request, timeout=60) as r:
                        text = re.sub(r"^```[\w+]*\n|\n?```$", "", read(json.load(r)).strip())
                    if text:
                        AI_LOG.append(("done", label, job))
                        return text
                except (OSError, KeyError, IndexError, ValueError) as e:
                    COOLING[label] = time.time() + 60
                    AI_LOG.append(("failed", f"{label} ({getattr(e, 'code', type(e).__name__)})", job))
        AI_LOG.append(("skipped", "", f"{job} for {name}"))
    finally:
        LOCK.acquire()

def read(path):
    return path.read_text(encoding="utf-8", errors="ignore")

def comment(path):
    return "#" if path.suffix.lower() == ".py" else "//"

def add_complexity(path):
    """Add a 'Time: O(...)' first line to a solution that has none."""
    raw = path.read_bytes()
    code = raw.decode("utf-8", errors="ignore")
    if not has_ai() or not code.strip() or TIME_LINE.search(code):
        return
    answer = ask("Reply with only the worst-case time complexity of this program in Big-O, like O(n log n)."
                 + NOTATION + "\n\n" + code, path.name, "time complexity")
    m = re.search(r"O\(.*\)", answer or "")
    if m:
        bom = b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b""
        newline = "\r\n" if b"\r\n" in raw else "\n"
        path.write_bytes(bom + f"{comment(path)} Time: {m.group(0)}{newline}".encode() + raw[len(bom):])

def write_version(solution, target, problem, kind, accepted):
    """Write an .ai or .opt file. Only fills empty files, or replaces an old fix once accepted."""
    old = read(target) if target.exists() else ""
    if not has_ai() or (old.strip() and not (accepted and FIX_NOTE in old)):
        return
    fixing = kind == ".ai" and not accepted
    code = ask(f"This is my solution to the Codeforces problem {problem}. {TASKS['.fix' if fixing else kind]} "
               f"Use the same language. Reply with code only. The first line must be '{comment(solution)} Time: O(...)'. "
               "Comments are mandatory: put a short comment starting with [AI] above every important step."
               + NOTATION + "\n\n" + read(solution), target.name, "wrote code")
    if code:
        note = f"\n{comment(solution)} {FIX_NOTE}" if fixing else ""
        target.write_text(code + note + "\n", encoding="utf-8")

def add_notes(path, problem, explain=False):
    """Insert '[AI]' comment lines. Only adds lines, never edits code."""
    try:
        text = path.read_bytes().decode("utf-8")
    except UnicodeDecodeError:
        return
    if not has_ai() or not text.strip() or "[AI]" in text:
        return
    lines = text.splitlines(keepends=True)
    request = (f"Explain the key steps of this solution to the Codeforces problem {problem}." if explain else
               f"Review my solution to the Codeforces problem {problem}: tricky things I got right or wrong and what "
               "I could have done better. Be hyper-specific: name exact variables and lines, any variable that can "
               "overflow and the type it needs, and the right algorithm if mine is wrong or slow. Only real problems.")
    answer = ask(request + " Give at most 5 short points, one per line as NUMBER|comment, where NUMBER is the code "
                 "line. Do not rewrite code.\n\n" + "".join(f"{i}: {x}" for i, x in enumerate(lines, 1)),
                 path.name, "comments")
    notes = {}
    for m in re.finditer(r"^\s*(\d+)\s*\|\s*(.+)$", answer or "", re.M):
        n = int(m.group(1))
        if n == 1 and len(lines) > 1 and TIME_LINE.search(lines[0]):
            n = 2  # keep the time complexity on the first line
        if 1 <= n <= len(lines) and not (n > 1 and lines[n - 2].rstrip().endswith("\\")):
            notes.setdefault(n, []).append(m.group(2).strip().rstrip("\\"))
    newline = "\r\n" if "\r\n" in text else "\n"
    for n in sorted(notes, reverse=True):
        line = lines[n - 1].lstrip("\ufeff")
        bom = lines[n - 1][:len(lines[n - 1]) - len(line)]
        indent = line[:len(line) - len(line.lstrip(" \t"))]
        lines[n - 1] = bom + "".join(f"{indent}{comment(path)} [AI] {x}{newline}" for x in notes[n]) + line
    if notes:
        path.write_bytes("".join(lines).encode("utf-8"))

def one_letter(files):
    """Make a row's Time: lines use one variable from my code. Returns {path: label}."""
    def names(bigo):
        return set(re.findall(r"[A-Za-z_]\w*", bigo[2:])) - {"log", "sqrt", "min", "max"}
    texts = [read(f) for f in files]
    found = [TIME_LINE.search(t) for t in texts]
    if not all(found):
        return {f: m.group(2) for f, m in zip(files, found) if m}
    labels = {f: m.group(2) for f, m in zip(files, found)}
    code = re.sub(r"(?m)(//|#).*$", "", texts[0])
    def usable(values):
        used = set().union(*map(names, values))
        return len(used) <= 1 and all(re.search(rf"\b{v}\b", code) for v in used)
    if usable(labels.values()) or not has_ai():
        return labels
    answer = ask("Pick the ONE variable name from Program 1 most responsible for its running time. Give each "
                 "program's time complexity using only that name, or O(1). Reply with exactly "
                 f"{len(files)} lines, one Big-O per program in order." +
                 "".join(f"\n\nProgram {i}:\n{t}" for i, t in enumerate(texts, 1)), files[0].name, "matched letters")
    new = re.findall(r"O\(.*\)", answer or "")
    if len(new) != len(files) or not usable(new):
        return labels
    for path, m, value in zip(files, found, new):
        path.write_bytes(path.read_bytes().replace(m.group(0).encode(), (m.group(1) + value).encode(), 1))
    return dict(zip(files, new))

def plain(text):
    """Strip Markdown/LaTeX so the note is readable in a cell."""
    for old, new in ((r"\cdot", "*"), (r"\times", "*"), (r"\leq", "<="), (r"\le", "<="), (r"\log", "log"),
                     ("$", ""), ("`", ""), ("**", ""), ("{", ""), ("}", ""), ("\\", "")):
        text = text.replace(old, new)
    return " ".join(text.split())

def verdict_note(path, problem, accepted):
    state = "accepted" if accepted else "not accepted"
    wanted = ("say which algorithm or check I got right that made it work." if accepted else
              "say exactly what failed (which variable overflows and the type it needs, or which condition is "
              "wrong). If my algorithm is wrong, name the one to use.")
    answer = ask(f"My code for the Codeforces problem {problem} was {state}. In at most 25 words of plain text, "
                 f"naming exact variables and lines, {wanted} Reply with the sentence only.\n\n" + read(path),
                 path.name, "wrong/right note")
    return f"AI, {state}: {plain(answer)}" if answer else None


# ---------- Spreadsheet ----------
def link_style(cell):
    cell.font = Font(name="Calibri", color="0563C1", underline="single")

def as_date(value):
    return value.date() if isinstance(value, datetime.datetime) else value if isinstance(value, datetime.date) else None

def find_file(problem_name, ending):
    """A file in CODE_FOLDER whose name is the problem name followed by ending + extension."""
    norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
    for ext in LANGUAGES:
        for f in CODE_FOLDER.glob("*" + ext):
            if f.name.lower().endswith(ending + ext) and norm(f.name[:-len(ending + ext)]) == norm(problem_name):
                return f

def fill_row(ws, col, row, data):
    url = url_of(ws.cell(row, col["Problem Name"]))
    if not url:
        return 0
    codeforces = parse(url)  # other sites: no automatic verdicts, so you set Status yourself
    key = key_of(url)
    contest, index = codeforces or (None, "")
    at = lambda header: ws.cell(row, col[header])

    def put(header, value, overwrite=False):
        if value not in (None, "") and (overwrite or at(header).value in (None, "")):
            at(header).value = value

    # which attempt at this problem is this row?
    same = [r for r in range(2, ws.max_row + 1) if key_of(url_of(ws.cell(r, col["Problem Name"]))) == key]
    attempt = same.index(row)
    tag = f".{attempt}" if attempt else ""
    mark = at("Initial/Revisit")
    mark.hyperlink, mark.font = None, Font(name="Calibri")
    if attempt:
        mark.value = CellRichText(
            TextBlock(InlineFont(rFont="Calibri", sz=11), f"Revisit No. {attempt}\n"),
            TextBlock(InlineFont(rFont="Calibri", sz=11, color="0563C1", u="single"),
                      f"Revisit No. {attempt - 1}" if attempt > 1 else "Initial"))
        mark.hyperlink = Hyperlink(ref=mark.coordinate, location=f"'Problem Log'!{mark.column_letter}{same[attempt - 1]}")
    else:
        mark.value = "Initial"

    # submissions that belong to this attempt
    day_of = lambda s: datetime.date.fromtimestamp(s["creationTimeSeconds"])
    mine = sorted((s for s in data["subs"] if (s["problem"].get("contestId"), s["problem"]["index"]) == key),
                  key=lambda s: s["creationTimeSeconds"])
    if len(same) > 1:
        start = None
        if attempt:
            put("Date", as_date(at("Date").value) or datetime.date.today(), True)
            start = as_date(at("Date").value)
        later = same[attempt + 1:]
        end = (as_date(ws.cell(later[0], col["Date"]).value) or datetime.date.today()) if later else None
        mine = [s for s in mine if (not start or day_of(s) >= start) and (not end or day_of(s) < end)]

    # problem details
    problem = data["problems"].get(key) or (mine[0]["problem"] if mine else {})
    title_cell = at("Problem Name")
    name = problem.get("name")
    if not codeforces:
        typed = str(title_cell.value or "")
        name = name_from_url(url) if typed.startswith("http") else typed
    put("Platform", platform_of(url))
    title_cell.hyperlink = url_of(title_cell)
    link_style(title_cell)
    if name and str(title_cell.value).startswith("http"):
        title_cell.value = f"{index}. {name}" if index else name
    if problem:
        put("Problem Code", f"{contest}{index}")
    info = data["contests"].get(contest, {})
    if info:
        label = info["name"].replace('"', '""')
        at("Contest Name").value = f'=HYPERLINK("https://codeforces.com/contest/{contest}","{label}")'
        link_style(at("Contest Name"))
    put("Difficulty", problem.get("rating") or guess_rating(info.get("name", ""), index),
        str(at("Difficulty").value).startswith("~"))
    put("Tags", ", ".join(problem.get("tags", [])))

    # status, attempts, category
    first_ok = next((i for i, s in enumerate(mine) if s.get("verdict") == "OK"), None)
    accepted = first_ok is not None
    status = "Solved" if accepted else "Unsolved"
    start, length = info.get("startTimeSeconds"), info.get("durationSeconds")
    if accepted and not attempt and start and length and mine[first_ok]["creationTimeSeconds"] > start + length:
        live = any(s["author"]["participantType"] in ("CONTESTANT", "OUT_OF_COMPETITION") for s in mine[:first_ok])
        own = find_file(index + (name or ""), "")
        if live or (own and start <= own.stat().st_ctime <= start + length):
            status = "Upsolved"
    put("Status", status, accepted or (at("Status").value == "Upsolved" and bool(mine)))
    solved = at("Status").value in ("Solved", "Upsolved")
    if codeforces or solved:
        put("Mistake Category", "None" if solved else mistake(mine),
            solved or at("Mistake Category").value in ("None", "Wrong Approach"))
    put("Date", day_of(mine[0]) if mine else datetime.date.today())
    at("Date").number_format = "dd/mm/yyyy"
    if mine:
        put("Language", mine[-1]["programmingLanguage"])
        wrong = sum(s.get("verdict") not in ("OK", "COMPILATION_ERROR", "TESTING", "SKIPPED")
                    for s in (mine[:first_ok] if accepted else mine))
        put("Attempts", wrong + accepted, True)

    # solution files and AI help
    title = f"{contest}{index} '{name}'" if codeforces else f"{platform_of(url)} '{name}'"
    if not codeforces:
        accepted = solved  # from the Status you chose
    failed = [s for s in mine if s.get("verdict") not in ("OK", "TESTING", None)]
    detail = "" if accepted or not failed else (
        f" (last verdict: {failed[-1]['verdict']} on test {failed[-1].get('passedTestCount', 0) + 1})")
    finished = info.get("phase") == "FINISHED" if codeforces else solved  # no AI help during live contests
    files = []
    for header, tc_header, suffix in SOLUTIONS if name else ():
        found = find_file(index + name, suffix + tag)
        cell = at(header)
        if found and header == "My Solution":
            at("Language").value = LANGUAGES[found.suffix.lower()]
            if finished and found.stat().st_size:
                add_complexity(found)
                base = found.name[:-len(tag + found.suffix)]

                def make(kind):
                    target = found.with_name(f"{base}{kind}{tag}{found.suffix}")
                    with LOCK:
                        write_version(found, target, title + detail, kind, accepted)
                        if target.exists():
                            add_notes(target, title, explain=True)

                LOCK.release()
                try:
                    with ThreadPoolExecutor(2) as pair:
                        list(pair.map(make, (".ai", ".opt")))
                finally:
                    LOCK.acquire()
                if mine or not codeforces:
                    add_notes(found, title + detail)
        if found:
            if finished:
                add_complexity(found)
                if header == "My Solution" or files:
                    files.append((tc_header, found))
            label = name.replace('"', '""')
            link = "vscode://file/" + found.as_posix().replace(" ", "%20")
            cell.hyperlink = None
            cell.value = f'=HYPERLINK("{link}","{label}")'
            link_style(cell)
            existing = TIME_LINE.search(read(found))
            if existing:
                at(tc_header).value = existing.group(2)
        else:
            old = re.match(r'=HYPERLINK\("vscode://file/([^"]+)"', str(cell.value))
            if old and not Path(old.group(1).replace("%20", " ")).exists():
                cell.value = None  # the linked file is gone
            elif cell.hyperlink:
                cell.value = name  # a link added by hand
    if files:
        labels = one_letter([f for _, f in files])
        for tc_header, f in files:
            if f in labels:
                at(tc_header).value = labels[f]

        note_cell = at("What Went Wrong / Right")
        old = str(note_cell.value or "")
        from_ai = old.startswith(("AI (", "AI,"))
        messy = "$" in old or len(old) > 220
        if from_ai and messy:
            note_cell.value = plain(old)
        state = f"AI, {'accepted' if accepted else 'not accepted'}:"
        if (mine or not codeforces) and has_ai() and (not old or (from_ai and (messy or not old.startswith(state)))):
            note_cell.value = verdict_note(files[0][1], title, accepted) or note_cell.value
    return 1

def key_learnings(ws, col, row):
    """'None' when empty; otherwise make the keywords a link that asks Gemini to explain them."""
    cell = ws.cell(row, col["Key Learnings"])
    words = [w for w in re.split(r"\s{2,}", str(cell.value or "").strip()) if w]
    if not words or words == ["None"]:
        cell.value, cell.hyperlink, cell.font = "None", None, Font(name="Calibri")
        return
    context = [str(ws.cell(row, col["Problem Code"]).value or "")]
    for header, _, _ in SOLUTIONS:
        m = re.match(r'=HYPERLINK\("vscode://file/([^"]+)"', str(ws.cell(row, col[header]).value))
        path = Path(m.group(1).replace("%20", " ")) if m else None
        if path and path.exists():
            context.append(f"[{header}]\n{read(path)[:600]}")
    prompt = ("Explain each keyword's syntax concisely with a short C++ example if needed:\n" + ", ".join(words)
              + "\n\nRow context:\n" + "\n".join(context))
    cell.value = "  ".join(words)
    cell.hyperlink = "https://gemini.google.com/app?q=" + urllib.parse.quote(prompt[:1800], safe="")
    link_style(cell)

def format_sheet(ws):
    middle = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cells in ws.iter_rows(max_row=max(ws.max_row, 300)):
        for cell in cells:
            cell.alignment = middle
    ws.conditional_formatting = ConditionalFormattingList()
    for column in ws.iter_cols():
        head, letter = column[0], column[0].column_letter
        if head.value in WIDTHS:
            ws.column_dimensions[letter].width = WIDTHS[head.value]
        head.font = Font(name="Calibri", bold=True, color="FFFFFF")
        head.fill = PatternFill("solid", fgColor="1F4E78")
        for value, colour in COLOURS.get(head.value, {}).items():
            ws.conditional_formatting.add(f"{letter}2:{letter}1000", FormulaRule(
                formula=[f'${letter}2="{value}"'], fill=PatternFill("solid", bgColor=colour)))
        if head.value not in LINK_COLUMNS:  # no stray links elsewhere
            for cell in column[1:]:
                cell.hyperlink = None
                if cell.font.underline:
                    cell.style, cell.font = "Normal", Font(name="Calibri")
                    cell.alignment = middle
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = None  # Excel fits it to the text
    ws.row_dimensions[1].height = 40

def main():
    saved = HERE / "handle.txt"
    handle = saved.read_text().strip() if saved.exists() else input("Codeforces handle: ").strip()
    subs = api(f"user.status?handle={handle}")
    saved.write_text(handle)
    data = {"subs": subs,
            "problems": {(p.get("contestId"), p["index"]): p for p in cached("problemset.problems")["problems"]},
            "contests": {c["id"]: c for c in cached("contest.list")}}
    wb = openpyxl.load_workbook(BOOK, rich_text=True)
    ws = wb["Problem Log"]
    col = {c.value: c.column for c in ws[1] if c.value}
    if "Platform" not in col:  # added once, at the far right
        cell = ws.cell(1, ws.max_column + 1, "Platform")
        cell._style = ws.cell(1, ws.max_column - 1)._style
        col["Platform"] = cell.column
        ws.auto_filter.ref = f"A1:{cell.column_letter}1000"
    missing = [h for h in WIDTHS if h not in col]
    if missing:
        sys.exit("These columns are missing or renamed: " + ", ".join(missing))

    rows = [r for r in range(2, ws.max_row + 1) if url_of(ws.cell(r, col["Problem Name"]))]
    for r in range(2, ws.max_row + 1):
        ws.cell(r, col["Serial No"]).value = rows.index(r) + 1 if r in rows else None
        ws.cell(r, col["Serial No"]).number_format = "0000"

    def locked(row):
        with LOCK:
            return fill_row(ws, col, row, data)

    with ThreadPoolExecutor(4) as pool:
        list(pool.map(locked, rows))
    for r in rows:
        key_learnings(ws, col, r)
    format_sheet(ws)
    shutil.copy(BOOK, BOOK.with_suffix(".backup.xlsx"))
    wb.save(BOOK)
    print(f"Updated {len(rows)} problem rows.")
    print(BOOK.as_uri())


# ---------- Excel and the terminal ----------
def excel(script):
    """Run a PowerShell snippet that talks to Excel (Windows only)."""
    if os.name != "nt":
        return ""
    return subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True).stdout

def report(seconds):
    print(f"\nTime: {seconds:.1f} s")
    for status, heading in (("done", "AI done"), ("failed", "AI failed")):
        counts = {}
        for kind, label, job in AI_LOG:
            if kind == status:
                jobs = counts.setdefault(label, {})
                jobs[job] = jobs.get(job, 0) + 1
        for label, jobs in counts.items():
            print(f"{heading} - {label}: " + ", ".join(f"{job} x{n}" for job, n in jobs.items()))
    skipped = [job for kind, _, job in AI_LOG if kind == "skipped"]
    if skipped:
        print("Not done (run again later): " + "; ".join(skipped))

if __name__ == "__main__":
    started = time.time()
    path = str(BOOK).replace("'", "''")
    was_open = "closed" in excel(
        "$x=[Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application');"
        f"foreach($w in @($x.Workbooks)){{if($w.FullName -eq '{path}'){{$w.Save(); $w.Close(); 'closed'}}}}")
    try:
        main()
        excel("$x=New-Object -ComObject Excel.Application; $x.DisplayAlerts=$false;"
              f"try{{$w=$x.Workbooks.Open('{path}'); $s=$w.Worksheets.Item('Problem Log');"
              "$last=$s.UsedRange.Row+$s.UsedRange.Rows.Count-1;"
              "$null=$s.Range('A2:A'+$last).EntireRow.AutoFit(); $w.Save(); $w.Close()}finally{$x.Quit()}")
        report(time.time() - started)
        was_open = False
        if hasattr(os, "startfile") and sys.stdin.isatty():
            if input("Press Enter to open it in Excel (n to skip): ").strip().lower() != "n":
                os.startfile(BOOK)
    except PermissionError:
        sys.exit("Couldn't save. Finish editing the cell in Excel, then run this again.")
    finally:
        if was_open:  # something went wrong: bring the tracker back
            os.startfile(BOOK)
