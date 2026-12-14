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

Checks every repository of a GitHub organization or user for a list of required files and folders on one branch (`main` unless you pick another), and writes the result to an Excel workbook with columns for tracking review and fixes.

- Clones each repository into a directory you choose, checking out **only** the paths in your checklist.
- Checks existence only. File contents are never read.
- Keeps what you typed in the review columns when you run it again.
- Every sheet name, column, label, color and default value is set in [`report.toml`](report.toml).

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

1. Copy `checklist.example.txt` to `checklist.txt` and list the paths you require.
2. Run:

   ```sh
   python repo_audit.py --org <org> --checklist checklist.txt --dest /path/to/empty/dir
   ```

   This checks `main`. To check another branch, add `--branch <name>`, e.g. `--branch develop`.

3. Open `audit.xlsx`.

## Options

| Option | Required | Default | Description |
|---|---|---|---|
| `--org` | yes | | Organization or user whose repositories are audited. Written to the **Group** column. |
| `--checklist` | yes | | File listing the required paths. See [Checklist](#checklist). |
| `--dest` | yes | | Directory to clone into. Created if missing; must be empty if it exists. Each repository goes to `<dest>/<repo>`. |
| `--branch` | no | `main` | Branch to check in every repository. |
| `--base-url` | no | `https://github.com` | Base URL of the GitHub host, e.g. `https://<host>`. |
| `--output` | no | `audit.xlsx` | Workbook to create or update. |
| `--report-config` | no | `report.toml` next to the script | Spreadsheet settings. See [Spreadsheet settings](#spreadsheet-settings). |
| `--repos-file` | no | all of `--org` | Audit only the repositories listed in this file. See [Choosing repositories](#choosing-repositories). |
| `--include-archived` | no | off | Also audit archived repositories. Repositories in `--repos-file` are always audited. |
| `--jobs` | no | `4` | Repositories processed in parallel. |
| `--verbose`, `-v` | no | off | Print every step and git/gh command, per repository. See [Watching it work](#watching-it-work). |

Run `python repo_audit.py --help` for the same list.

## Full command examples

The same run with every option, in each shell. Only `--org`, `--checklist` and `--dest` are required; drop the rest to use their defaults. Use a new `--dest` on every run.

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

### A new `--dest` on every run

`--dest` must be empty, so a timestamp in its name saves picking one by hand:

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

Matching is case-sensitive, on every operating system.

```text
# checklist.txt
README.md
LICENSE
.github/workflows/
**/Dockerfile
```

## What it does

For each repository of `--org` (or of `--repos-file`; archived ones skipped unless `--include-archived` or listed), on the branch given by `--branch` (`main` below):

1. **No commits** → status *main branch is empty*.
2. **Clone** with `gh repo clone ... -- --filter=blob:none --no-checkout --branch main`: history and folder listings only, no file contents. If `main` does not exist → status *Repo has no main branch*. There is no fallback to another branch.
3. **Empty `main`** (a commit with no files) → status *main branch is empty*.
4. **Check** each item against the latest `main` commit: files and folders with `git ls-tree HEAD -- <path>`; patterns by listing names under the pattern's fixed folder prefix (`git ls-tree -r --name-only HEAD -- <prefix>/`) and matching them.
5. **Sparse checkout** of the checklist paths only, then `git checkout main`. Nothing else is written to `--dest`. If the checkout fails (for example, a path your operating system cannot store), the check result stands and **Notes** says so.
6. **Status**: *OK* when every item is present, *Pending* when any is missing, *Error* when cloning or git fails (the message goes to **Notes**). One failing repository never stops the run.

At the end the script prints a summary and writes the workbook.

## Watching it work

Every run prints its six stages: read settings, open the workbook, check the gh login, list the repositories, audit them, write the workbook. Each repository gets one line as it finishes, with its status and how long it took.

Slow stages never go quiet: while a whole group is being listed, a line every 10 seconds says it is still running, and while repositories are audited, a line every 20 seconds says how many are done. Listing a group with thousands of repositories can take minutes; use `--repos-file` when you only need some.

Add `--verbose` (or `-v`) to also see, under each repository, every step it went through and every `git` and `gh` command, with its duration and exit code:

```text
Step 5/6: Audit 2 repositories, 2 at a time, into /path/to/empty/dir
    [1/2] web: Repo has no main branch  [3.3s]
        - Clone branch main, history and folder listings only, into /path/to/empty/dir/web
            $ gh repo clone <host>/<org>/web /path/to/empty/dir/web -- --filter=blob:none --no-checkout --branch main  [3.3s, exit 1]
        - Branch main does not exist

    [2/2] api: Pending (1 missing)  [4.1s]
        - Clone branch main, history and folder listings only, into /path/to/empty/dir/api
            $ gh repo clone <host>/<org>/api /path/to/empty/dir/api -- --filter=blob:none --no-checkout --branch main  [3.3s]
            $ git rev-parse --short=12 HEAD  [0.0s]
            $ git rev-parse HEAD^{tree}  [0.0s]
        - Latest commit on main: 15109309a22d
        - Check README.md (file)
            $ git ls-tree HEAD -- README.md  [0.0s]
          present
        - Check LICENSE (file)
            $ git ls-tree HEAD -- LICENSE  [0.0s]
          MISSING
        - Check out only the checklist paths: /README.md /LICENSE
            $ git sparse-checkout set --no-cone /README.md /LICENSE  [0.1s]
            $ git checkout main  [0.6s]
```

Repositories are processed in parallel, but each one's steps are printed together when it finishes, so blocks never mix. Add `--jobs 1` to see them in list order. To keep a copy, redirect the output: `python repo_audit.py ... --verbose > audit.log`.

Exit codes: `0` all repositories processed, `1` at least one repository has status *Error*, `2` the run could not start or the workbook could not be written.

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
| Status | script | *OK*, *Pending*, *Repo has no main branch*, *main branch is empty* or *Error* (with your `--branch` in place of `main`) |
| Missing items | script | checklist entries not found |
| Present items | script | checklist entries found |
| Reviewed | you | default *No*, drop-down *Yes* / *No* |
| Fixed | you | default *No*, drop-down *Yes* / *No* |
| Fix applied | you | default *N/A* |
| Fixed by | you | default *N/A* |
| Fixed at | you | default *N/A* |
| Notes | script | error message, or a note that the repository is gone |

### Details sheet

One row per repository and checklist item: Group, Repository, Item, Type (*file*, *folder*, *pattern*) and Result (*Present* / *Missing*). Repositories whose branch was not checked have no rows here.

### Running again

Point `--output` at the same workbook and `--dest` at a new empty directory:

- Script columns are refreshed.
- **Reviewed**, **Fixed**, **Fix applied**, **Fixed by** and **Fixed at** keep what you typed. Rows are matched by Group and Repository.
- A repository that is no longer in the group keeps its row, with a note in **Notes**.
- With `--repos-file`, only the listed rows are refreshed; the other rows of the group are kept as they were.
- Rows of other groups in the same workbook are kept, so one workbook can track several groups.
- The previous file is saved as `<output>.bak`.
- A hidden `_meta` sheet records which column is which, so renaming headers or sheets in `report.toml` never loses data.

Close the workbook in Excel before running: an open file cannot be replaced, and the script stops before cloning anything.

## Spreadsheet settings

Everything about the workbook is set in [`report.toml`](report.toml), which lists every setting with its default. Edit it, or pass another file with `--report-config`. Keys you leave out keep their default; unknown keys and wrong types stop the run with a message naming the key. Colors are 6-digit hex RGB without `#`.

| Section | Keys | Controls |
|---|---|---|
| `[sheets]` | `audit`, `details` | sheet names |
| `[audit]` | `columns` | visible Audit columns and their order. Columns left out are hidden, not deleted. `group` and `repository` are required. |
| `[audit.headers]` | one per column | header text |
| `[audit.widths]` | one per column | column width |
| `[status.labels]` | `ok`, `pending`, `no_branch`, `empty_branch`, `error` | text of each status; `{branch}` becomes the `--branch` value |
| `[status.colors]` | same keys | fill color of each status |
| `[manual.defaults]` | `reviewed`, `fixed`, `fix_applied`, `fixed_by`, `fixed_at` | value of a new row |
| `[manual.dropdowns]` | same keys | drop-down options; `[]` for free text. No commas or double quotes. |
| `[details]` | `columns` | Details columns and their order. Columns left out are not written. |
| `[details.headers]`, `[details.widths]` | one per column | header text, column width |
| `[details.kinds]` | `file`, `dir`, `glob` | text of each item kind |
| `[details.results]` | `present`, `missing` | text of each result |
| `[details.colors]` | `present`, `missing` | fill color of each result |
| `[style]` | `header_fill`, `header_font_color`, `header_bold`, `freeze_header`, `autofilter`, `wrap_text`, `date_format`, `item_separator` | header look, frozen header row, filters, text wrap, Excel date format, separator between items |
| `[messages]` | `removed`, `not_applicable`, `not_found` | note for a repository that is gone, text for empty cells, note for a `--repos-file` name not in the group |

Column keys: `group`, `repository`, `branch`, `commit`, `checked_at`, `status`, `missing`, `present`, `reviewed`, `fixed`, `fix_applied`, `fixed_by`, `fixed_at`, `notes` (Audit) and `group`, `repository`, `item`, `kind`, `result` (Details).

Example: Portuguese labels and no Commit column.

```toml
[sheets]
audit = "Auditoria"

[audit]
columns = ["group", "repository", "branch", "checked_at", "status", "missing",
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
```

## Troubleshooting

| Message | Fix |
|---|---|
| `gh is not logged in to <host>` | `gh auth login --hostname <host>` |
| `--dest must be empty` | pass a new or empty directory |
| `cannot write ...: close it in Excel` | close the workbook and run again |
| `report config: unknown key '...'` | fix the key name; see the table above |
| Status *Error*, Notes mention authentication | check that your `gh` account can read the repository |
| No repositories found | check `--org` and `--base-url`, and that your account can see the repositories |
| Step 4 takes minutes | the group is large; pass `--repos-file` with the repositories you need |
| `repos file line N: ... belongs to '...'` | that entry is from another owner; audit it in a separate run with its own `--org` |

## License

[MIT](LICENSE)
