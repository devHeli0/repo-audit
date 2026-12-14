# repo-audit

> **Status: alpha.** It works on my machine, which is the most honest thing an alpha can say. Expect rough edges, and open an issue when you find one.

## How this started

I was studying software architecture, which in practice meant a ton of repositories, a fleet of containers and more `docker compose up` than any one person should type.

Because every experiment followed the same recipe, the same files kept showing up everywhere: the same `Dockerfile`, the same `.gitignore`, the same workflow, the same README skeleton. Change one, and the question began: *did I update it in the other twenty-three?*

My process for answering that was:

1. Open a repository.
2. Look for the file.
3. Forget which repositories I had already opened.
4. Go back to step 1.

Plan B was asking Claude to go and read every repository, again, every time I wondered whether I had remembered to add, update or delete something. Claude was very patient about it. I was not.

There had to be a better way (?).

This is the better way, or at least its first draft: write the list of files once, run one command, and get a spreadsheet that says what is missing where, with columns to track what has been reviewed and fixed. Call it **alpha**.

## In a nutshell

Checks every repository of a GitHub organization or user against a checklist, on one branch (`main` unless you pick another), and writes the result to an Excel workbook with columns for tracking review and fixes.

- **Required** items must exist; **forbidden** items (lines starting with `!`) must not. A repository is *OK* when all required items are present and no forbidden one is found; otherwise it is *Pending*.
- Clones each repository into a folder you choose, checking out **only** the paths in your checklist. Run again on the same folder and it fetches the latest commit instead of cloning again.
- Checks existence only. File contents are never read.
- Drop-downs in the workbook (Status, Reviewed, Fixed, Fix applied) and a date-only Fixed at column, so nobody has to type.
- Keeps what you filled in when you run it again.
- Colored output with a live progress bar and a summary table, and a full log file of every run.
- Every sheet name, column, label, color, drop-down and default value is set in [`report.toml`](report.toml).

## Requirements

- Python 3.11 or later
- [Git](https://git-scm.com/) 2.27 or later
- [GitHub CLI](https://cli.github.com/) (`gh`), logged in to the host you audit

## Install

```sh
git clone https://github.com/devHeli0/repo-audit.git
cd repo-audit
python -m pip install -r requirements.txt
gh auth login                      # github.com
gh auth login --hostname <host>    # any other GitHub host
```

## Quick start

1. Copy `checklist.example.txt` to `checklist.txt` and list the paths you require (and, with `!`, the ones you forbid).
2. Run:

   ```sh
   python repo_audit.py --org <org> --checklist checklist.txt --dest /path/to/empty/dir
   ```

   This checks `main`. To check another branch, add `--branch <name>`, e.g. `--branch develop`.

3. Open `audit.xlsx`. The log of the run is next to it, in `audit-<date>-<time>.log`.

## Options

| Option | Required | Default | Description |
|---|---|---|---|
| `--org` | yes | | Organization or user whose repositories are audited. Written to the **Group** column. |
| `--checklist` | yes | | File listing the required and forbidden paths. See [Checklist](#checklist). |
| `--dest` | yes | | Folder for the clones, one per repository in `<dest>/<repo>`. An empty or new folder starts from fresh clones; the `--dest` of an earlier run is reused. See [Reusing clones](#reusing-clones). |
| `--branch` | no | `main` | Branch to check in every repository. |
| `--base-url` | no | `https://github.com` | Base URL of the GitHub host, e.g. `https://<host>`. |
| `--output` | no | `audit.xlsx` | Workbook to create or update. |
| `--overwrite` | no | off | Replace `--output` with a brand-new workbook: nothing from the old one is kept, manual columns included, and no `.bak` is made. See [Running again](#running-again). |
| `--report-config` | no | `report.toml` next to the script | Spreadsheet settings. See [Spreadsheet settings](#spreadsheet-settings). |
| `--repos-file` | no | all of `--org` | Audit only the repositories listed in this file. See [Choosing repositories](#choosing-repositories). |
| `--include-archived` | no | off | Also audit archived repositories. Repositories in `--repos-file` are always audited. |
| `--jobs` | no | `4` | Repositories processed in parallel. |
| `--verbose`, `-v` | no | off | Also print every step and git/gh command of each repository. The log file always has them. |
| `--color` | no | `auto` | `auto`, `always` or `never`: colors and the live progress bar. `auto` turns them on in a terminal (including Git Bash) and off when the output is redirected or `NO_COLOR` is set. |
| `--log-file` | no | next to `--output` | Where to save the run log. By default `<output name>-<date>-<time>.log` beside the workbook. |
| `--no-log-file` | no | off | Do not save a log file. |

Run `python repo_audit.py --help` for the same list.

## Full command examples

The same run with every option, in each shell. Only `--org`, `--checklist` and `--dest` are required; drop the rest to use their defaults. Use an empty `--dest`, or the `--dest` of an earlier run to reuse its clones (see [Reusing clones](#reusing-clones)).

### One line (any shell)

```sh
python repo_audit.py --base-url https://github.com --org <org> --repos-file repos.txt --branch main --checklist checklist.txt --dest ./clones-1 --output audit.xlsx --report-config report.toml --include-archived --jobs 4 --verbose
```

### Bash, Git Bash, zsh (Linux, macOS, Windows)

Continue a line with `\`. In Git Bash, write Windows paths with forward slashes (`C:/audit/clones-1`) or in quotes.

```bash
python repo_audit.py \
  --base-url https://github.com \
  --org <org> \
  --repos-file repos.txt \
  --branch main \
  --checklist checklist.txt \
  --dest "C:/audit/clones-1" \
  --output "C:/audit/audit.xlsx" \
  --report-config report.toml \
  --include-archived \
  --jobs 4 \
  --verbose
```

### PowerShell (Windows)

Continue a line with a backtick (`` ` ``), with nothing after it on the line, not even a space.

```powershell
python repo_audit.py `
  --base-url https://github.com `
  --org <org> `
  --repos-file repos.txt `
  --branch main `
  --checklist checklist.txt `
  --dest C:\audit\clones-1 `
  --output C:\audit\audit.xlsx `
  --report-config report.toml `
  --include-archived `
  --jobs 4 `
  --verbose
```

### Command Prompt, cmd.exe (Windows)

Continue a line with `^`, with nothing after it on the line.

```bat
python repo_audit.py ^
  --base-url https://github.com ^
  --org <org> ^
  --repos-file repos.txt ^
  --branch main ^
  --checklist checklist.txt ^
  --dest C:\audit\clones-1 ^
  --output C:\audit\audit.xlsx ^
  --report-config report.toml ^
  --include-archived ^
  --jobs 4 ^
  --verbose
```

### A fresh `--dest` on every run

To always start from fresh clones, put a timestamp in the folder name:

```bash
# Bash, Git Bash, zsh
python repo_audit.py --org <org> --checklist checklist.txt --dest "clones-$(date +%Y%m%d-%H%M%S)"
```

```powershell
# PowerShell
python repo_audit.py --org <org> --checklist checklist.txt --dest "clones-$(Get-Date -Format yyyyMMdd-HHmmss)"
```

```bat
:: cmd.exe
python repo_audit.py --org <org> --checklist checklist.txt --dest clones-%RANDOM%
```

Depending on the system, Python may be called `python3` or `py` instead of `python`.

## Choosing repositories

By default every repository of `--org` is audited. To audit only some, list them in a text file and pass `--repos-file`. Copy [`repos.example.txt`](repos.example.txt) to start.

```text
# repos.txt
api
<org>/web
https://<host>/<org>/worker
```

- One repository per line, as a name, `owner/name` or a clone URL (HTTPS or SSH). Blank lines and lines starting with `#` are ignored.
- Every entry must belong to `--org`; an entry of another owner stops the run.
- Each listed repository is looked up on its own (`gh repo view`), so the group is never listed in full. On a group with thousands of repositories, this is much faster than auditing everything.
- Names are matched case-insensitively. A name that does not exist in the group, or that your account cannot see, gets a row with status *Error* and a note.
- Listed repositories are audited even if archived.

```sh
python repo_audit.py --org <org> --repos-file repos.txt --checklist checklist.txt --dest /path/to/empty/dir
```

## Checklist

A text file with one path per line, relative to the repository root. Blank lines and lines starting with `#` are ignored.

| Entry | Kind | Passes when |
|---|---|---|
| `README.md` | file | the file exists at that path |
| `docs/` | folder | the folder exists (ends with `/`) |
| `.github/workflows/*.yml` | pattern | at least one file matches (`*`, `?` or `[...]`) |
| `**/Dockerfile` | pattern | `**` matches any number of folders, including none |
| `!.env` | forbidden file | the file does **not** exist |
| `!**/*.bak` | forbidden pattern | **no** file matches |

Any entry becomes forbidden with a leading `!`. The same path cannot be both required and forbidden.

- **OK**: every required item is present and no forbidden item is found.
- **Pending**: a required item is missing, or a forbidden item is found. The workbook lists which, in **Missing items** and **Forbidden found**.

Matching is case-sensitive, on every operating system. Use `[Aa]` to accept both cases of a letter.

```text
# checklist.txt
README.md
LICENSE
.github/workflows/
**/Dockerfile

# must not exist
!.env
!**/*.bak
```

## What it does

For each repository of `--org` (or of `--repos-file`; archived ones skipped unless `--include-archived` or listed), on the branch given by `--branch` (`main` below):

1. **Look up** the repository when it comes from `--repos-file`. Not found → status *Error*. No commits → status *main branch is empty*.
2. **Get the latest commit of `main`**:
   - **Fresh `--dest`**: clone with `gh repo clone ... -- --filter=blob:none --no-checkout --branch main`: history and folder listings only, no file contents.
   - **Reused `--dest`**: no clone; check that the folder is a clone of this repository and `git fetch` the latest `main` into it.
   - If `main` does not exist → status *Repo has no main branch*. There is no fallback to another branch.
3. **Empty `main`** (a commit with no files) → status *main branch is empty*.
4. **Check** each item against that commit: files and folders with `git ls-tree <commit> -- <path>`; patterns by listing names under the pattern's fixed folder prefix and matching them.
5. **Sparse checkout** of the checklist paths only (required and forbidden), and move the local `main` to the commit checked. Nothing else is written to `--dest`. If the checkout fails (for example, a path your operating system cannot store), the check result stands and **Notes** says so.
6. **Status**: *OK*, *Pending* or *Error* (the message goes to **Notes**). One failing repository never stops the run.

At the end the script writes the workbook, records what is in `--dest` (in `--dest/.repo-audit.json`) and prints a summary table.

Exit codes: `0` all repositories processed, `1` at least one repository has status *Error*, `2` the run could not start or the workbook could not be written.

## Reusing clones

Point `--dest` at the folder of an earlier run to skip cloning: each repository is fetched (`git fetch`) so the check uses the latest commit of the branch, which is much faster than cloning again.

- A folder that is not empty must hold **every** repository to audit: as a clone, or as an entry of that earlier run (repositories that had no `main` or did not exist leave no folder, and are tried again). If any is missing, the run stops before doing anything and lists them; use an empty `--dest` instead, or the same repository list as before.
- Each clone must belong to the repository of the same name in `--org`; a folder that is a clone of something else gets status *Error*.
- Other folders in `--dest` are ignored.
- The local branch in each clone is moved to the latest commit, and only the checklist paths are checked out. Do not keep work of your own in these folders.

```sh
# first run: clones
python repo_audit.py --org <org> --repos-file repos.txt --checklist checklist.txt --dest ./clones
# later runs: fetch only
python repo_audit.py --org <org> --repos-file repos.txt --checklist checklist.txt --dest ./clones
```

## Watching it work

Every run prints six stages: read settings, open the workbook, check the gh login, list the repositories, audit them, write the workbook. Then a summary table.

In a terminal, the output is colored and step 5 has a live progress bar with the time left. Each repository gets one line as it finishes, with its status, time, `↻` when its clone was reused, and what is missing or forbidden:

```text
━━ 5/6  Audit 4 repositories, 4 at a time ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
   • cloning into /path/to/clones

   [1/4] ✖ Error                    ghost     0.9s
   [2/4] ⊘ Repo has no main branch  web       4.7s
   [3/4] ● Pending                  api       8.5s  1 missing, 1 forbidden
   [4/4] ✔ OK                       worker   10.8s
   ████████████████████████████ 4/4 100%  00:11 elapsed
```

```text
━━ Summary ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
   Status                      Repository  Missing          Forbidden found    Time
   ─────────────────────────────────────────────────────────────────────────────
   ✖ Error                     ghost       Listed in --repos-file, but not f…  0.9s
   ● Pending                   api         LICENSE          .env               8.5s
   ⊘ Repo has no main branch   web         not checked                         4.7s
   ✔ OK                        worker      —                —                 10.8s
   ─────────────────────────────────────────────────────────────────────────────
   ✔ OK 1   ● Pending 1   ⊘ Repo has no main branch 1   ✖ Error 1
```

When the output is not a terminal (redirected, or `--color never`), there are no colors and no live bar; instead a line every 20 seconds says how many repositories are done, so a long run never looks stuck.

Add `--verbose` (or `-v`) to also see, under each repository, every step it went through and every `git` and `gh` command, with its duration and exit code:

```text
   [3/4] ● Pending                  api       8.5s  1 missing, 1 forbidden
   │ Clone branch main (history and folder listings only) into /path/to/clones/api
   │     $ gh repo clone <host>/<org>/api /path/to/clones/api -- --filter=blob:none --no-checkout --branch main  3.8s
   │ Latest commit on main: 15109309a22d
   │ Check README.md  (file)
   │     $ git ls-tree HEAD -- README.md  0.1s
   │     ✔ present
   │ Check LICENSE  (file)
   │     $ git ls-tree HEAD -- LICENSE  0.1s
   │     ✖ missing
   │ Check .env  (file, forbidden)
   │     $ git ls-tree HEAD -- .env  0.1s
   │     ✖ found, but it must not exist
   │ Check out only the checklist paths
   │     $ git sparse-checkout set --no-cone /README.md /LICENSE /.env  0.1s
   │     $ git checkout main  0.6s
```

Repositories are processed in parallel, but each one's steps are printed together when it finishes, so blocks never mix. Add `--jobs 1` to see them in list order.

### Log file

Every run also writes a plain-text log, without colors, next to the workbook: `audit-20261231-093000.log` for `--output audit.xlsx`. It always holds everything, including the `--verbose` steps of every repository, so you can look into a run afterwards without having used `--verbose`. Change its place with `--log-file`, or turn it off with `--no-log-file`.

## The workbook

### Audit sheet

One row per repository.

| Column | Filled by | Content |
|---|---|---|
| Group | script | `--org` |
| Repository | script | repository name |
| Branch | script | the `--branch` value, or *N/A* |
| Commit | script | short commit SHA of that branch |
| Checked at | script | date and time of the run |
| Status | script | *OK*, *Pending*, *Repo has no main branch*, *main branch is empty* or *Error* (with your `--branch` in place of `main`). Drop-down. |
| Missing items | script | required items not found |
| Forbidden found | script | forbidden items found |
| Present items | script | required items found |
| Reviewed | you | drop-down *Yes* / *No*, default *No* |
| Fixed | you | drop-down *Yes* / *No*, default *No* |
| Fix applied | you | drop-down: *N/A*, *Added missing items*, *Removed forbidden items*, *Added and removed items*, *Other (see Notes)*. Default *N/A*. |
| Fixed by | you | free text, default *N/A* |
| Fixed at | you | date only (Excel rejects anything else), default *N/A* |
| Notes | script | error message, or a note that the repository is gone |

Drop-down columns accept only the values in their list; Excel refuses anything typed by hand. Lists, defaults and which columns are drop-downs or dates are set in `report.toml`. **Status** has a drop-down so you can flag a row yourself, but the next run sets it again from the checklist.

### Details sheet

One row per repository and checklist item: Group, Repository, Item, Rule (*Required* / *Forbidden*), Type (*file*, *folder*, *pattern*) and Result: *Present* or *Missing* for required items, *Found* or *Absent* for forbidden ones. Repositories whose branch was not checked have no rows here.

### Running again

Point `--output` at the same workbook:

- Script columns are refreshed.
- **Reviewed**, **Fixed**, **Fix applied**, **Fixed by** and **Fixed at** keep what you filled in. Rows are matched by Group and Repository.
- A repository that is no longer in the group keeps its row, with a note in **Notes**.
- With `--repos-file`, only the listed rows are refreshed; the other rows of the group are kept as they were.
- Rows of other groups in the same workbook are kept, so one workbook can track several groups.
- The previous file is saved as `<output>.bak`.
- A hidden `_meta` sheet records which column is which, so renaming headers or sheets in `report.toml` never loses data.

To start over instead, add `--overwrite`: the workbook is replaced by a new one with only this run's repositories, every manual column back to its default, and no `.bak`.

Close the workbook in Excel before running: an open file cannot be replaced, and the script stops before cloning anything.

## Spreadsheet settings

Everything about the workbook is set in [`report.toml`](report.toml), which lists every setting with its default. Edit it, or pass another file with `--report-config`. Keys you leave out keep their default; unknown keys and wrong types stop the run with a message naming the key. Colors are 6-digit hex RGB without `#`.

| Section | Keys | Controls |
|---|---|---|
| `[sheets]` | `audit`, `details` | sheet names |
| `[audit]` | `columns` | visible Audit columns and their order. Columns left out are hidden, not deleted. `group` and `repository` are required. |
| `[audit.headers]` | one per column | header text |
| `[audit.widths]` | one per column | column width |
| `[status]` | `dropdown` | `true` for a drop-down of the status labels in the Status column |
| `[status.labels]` | `ok`, `pending`, `no_branch`, `empty_branch`, `error` | text of each status; `{branch}` becomes the `--branch` value |
| `[status.colors]` | same keys | fill color of each status |
| `[manual]` | `dates` | manual columns that accept only a date (default `["fixed_at"]`) |
| `[manual.defaults]` | `reviewed`, `fixed`, `fix_applied`, `fixed_by`, `fixed_at` | value of a new row |
| `[manual.dropdowns]` | same keys | drop-down options; `[]` for free text. No commas or double quotes; 255 characters per list at most. |
| `[details]` | `columns` | Details columns and their order. Columns left out are not written. |
| `[details.headers]`, `[details.widths]` | one per column | header text, column width |
| `[details.kinds]` | `file`, `dir`, `glob` | text of each item kind |
| `[details.rules]` | `required`, `forbidden` | text of each rule |
| `[details.results]` | `present`, `missing`, `found`, `absent` | text of each result |
| `[details.colors]` | same keys | fill color of each result |
| `[style]` | `header_fill`, `header_font_color`, `header_bold`, `freeze_header`, `autofilter`, `wrap_text`, `date_format`, `date_only_format`, `item_separator` | header look, frozen header row, filters, text wrap, Excel formats for Checked at and the date columns, separator between items |
| `[messages]` | `removed`, `not_applicable`, `not_found` | note for a repository that is gone, text for empty cells, note for a `--repos-file` name not in the group |

Column keys: `group`, `repository`, `branch`, `commit`, `checked_at`, `status`, `missing`, `forbidden`, `present`, `reviewed`, `fixed`, `fix_applied`, `fixed_by`, `fixed_at`, `notes` (Audit) and `group`, `repository`, `item`, `rule`, `kind`, `result` (Details).

Example: Portuguese labels, your own list of fixes, and no Commit column.

```toml
[sheets]
audit = "Auditoria"

[audit]
columns = ["group", "repository", "branch", "checked_at", "status", "missing", "forbidden",
           "present", "reviewed", "fixed", "fix_applied", "fixed_by", "fixed_at", "notes"]

[audit.headers]
group = "Grupo"
repository = "Repositório"
reviewed = "Revisado"

[status.labels]
pending = "Pendente"
no_branch = "Repo sem branch {branch}"
empty_branch = "branch {branch} vazia"

[manual.defaults]
reviewed = "Não"
fixed = "Não"

[manual.dropdowns]
reviewed = ["Sim", "Não"]
fixed = ["Sim", "Não"]
fix_applied = ["N/A", "Arquivo adicionado", "Arquivo removido", "Outro (ver Notas)"]
```

## Troubleshooting

| Message | Fix |
|---|---|
| `gh is not logged in to <host>` | `gh auth login --hostname <host>` |
| `--dest is not empty, but N of the M repositories to audit are not in it` | use an empty `--dest`, or the `--dest` of an earlier run with the same repositories |
| `--dest holds clones of ...` | that folder belongs to another group or host; use another `--dest` |
| `cannot write ...: close it in Excel` | close the workbook and run again |
| `report config: unknown key '...'` | fix the key name; see the table above |
| Status *Error*, Notes mention authentication | check that your `gh` account can read the repository |
| No repositories found | check `--org` and `--base-url`, and that your account can see the repositories |
| Step 4 takes minutes | the group is large; pass `--repos-file` with the repositories you need |
| `repos file line N: ... belongs to '...'` | that entry is from another owner; audit it in a separate run with its own `--org` |
| Strange characters instead of colors or icons | run with `--color never`, or use a terminal with UTF-8 (Windows Terminal, Git Bash, VS Code) |

## License

[MIT](LICENSE)
