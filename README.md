# CP Problem Tracker

An Excel tracker for competitive programming that fills itself in. Paste a problem link, run one script, and get the problem details, your verdicts, links to your code and optional AI review.

## Features
- **Codeforces:** name, contest, difficulty, tags, status, attempts, language and mistake category, from the official API
- **Other sites** (LeetCode, CodeChef, AtCoder, HackerRank, CSES and more): name and platform from the link; you set the status
- Clickable links to your solutions, plus `.ai` (tidied) and `.opt` (efficient) versions
- Revisit tracking, time complexity, review notes and a summary sheet
- Optional AI help through Gemini, with Groq as a backup

## Requirements
- Python 3.9 or newer
- Windows with desktop Excel (for auto close, row resizing and reopening)

## Setup
1. Download this project and install the dependency: `pip install -r requirements.txt`
2. Copy `tracker_template.xlsx` and name the copy `codeforces_problem_tracker.xlsx`.
3. Optional, for AI features, set a key and then restart your terminal:
   ```
   setx GEMINI_API_KEY "your-key"
   setx GROQ_API_KEY "your-key"
   ```

## Usage
1. Paste a problem link into **Problem Name** and save.
2. Run `python fill_tracker.py`. The first run asks for your Codeforces handle.

Keep solution files next to the script, named after the problem:

| File | Meaning |
|---|---|
| `A_Problem_Name.cpp` | your solution |
| `A_Problem_Name.ai.cpp` | tidied version of yours |
| `A_Problem_Name.opt.cpp` | efficient version |
| `A_Problem_Name.1.cpp` | first revisit |

For other sites, leave out the letter (for example `Two_Sum.cpp`). `.c`, `.py` and `.java` also work.

### Optional: create the extra files automatically
`python make_versions.py` watches the problems saved by the VS Code extension Competitive Programming Helper and creates the matching files.

## Notes and limitations
- AI features send your solution code to Google or Groq. The script may add comment lines to your files.
- AI output can be wrong. It does not see the problem statement.
- On Codeforces, AI help waits until the contest has finished. On other sites, do not mark a problem solved during a live contest.
- Never commit API keys.

## How it was built
Built with AI assistance as a tool for my own practice.

## Licence
MIT
