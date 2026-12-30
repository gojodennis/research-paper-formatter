# Research Paper Formatter

![Research Paper Formatter with a stack of illustrated manuscript pages](assets/research-paper-formatter.webp)

Convert a Markdown research paper or literature review into an editable **Word document (.docx)** and a matching **PDF** on Windows. Research Paper Formatter numbers sections, checks numeric citations and builds a table of contents with page numbers.

Write in plain text, choose a formatting profile and export both files with one command. The CLI runs locally and supports compact JSON responses for AI agents.

[Example manuscript](example/paper.md) · [Formatting profiles](#academic-formatting-profiles) · [Agent benchmark](benchmark/results.md)

## Convert Markdown to Word and PDF

The project was previously called PaperKit. The executable remains `paperkit.exe` so existing scripts keep working.

Build from source in PowerShell with Blood 0.0.28, LLVM and the Windows native build tools on your PATH. The [Blood Windows guide](https://github.com/anomalyco/blood/blob/main/docs/windows-bootstrap.md) covers toolchain setup.

```powershell
git clone https://github.com/gojodennis/research-paper-formatter.git
cd research-paper-formatter
blood build -o paperkit.exe
.\paperkit.exe check example --ai
```

For document export, install Python 3.13 with `python.exe` on PATH and desktop Microsoft Word. Run these commands from the repository root so the executable can find the renderer and profiles.

```powershell
python -m pip install -r requirements.txt
.\paperkit.exe build example review.json --ai
```

Open `example/output/paper.docx` or `example/output/paper.pdf`. Close the files before rebuilding. Each build replaces its generated outputs and local document plan. After setup, normal builds run locally without an API key.

## Format a research paper in Markdown

```powershell
.\paperkit.exe init my-review
.\paperkit.exe guide
# Replace the prompts in my-review/paper.md, then run
.\paperkit.exe build my-review review.json
```

Use the [example manuscript](example/paper.md) as a reference. Write UTF-8 text with one paragraph per line. Use a single `#` title, optional `Author:` and `Date:` lines, then `## Abstract` and optional `Keywords:`. Mark chapters with `##` and subsections with `###`. The formatter adds the section numbers.

Cite sources with `[1]` or `[1, 2–4]`. End with `## References` and one numbered entry per line in sequence. DOI links beginning with `https://doi.org/` become clickable.

### How do citation checks work?

If your paper cites `[7]` but the reference list ends at `[6]`, the check reports a missing reference. It also flags gaps in the numbered list. Review the sources yourself to confirm they support your claims.

## Command-line reference for AI agents

| Command | Purpose |
| --- | --- |
| `paperkit help --ai` | Show the command syntax |
| `paperkit init DIR` | Create a review scaffold without replacing an existing manuscript |
| `paperkit guide` | Print the input conventions |
| `paperkit check DIR --ai` | Check structure, unfinished prompts and numeric citation bounds |
| `paperkit build DIR review.json both --quiet` | Validate and export with no success message |

Use the exit code to detect failure. A successful `check --ai` returns `{"ok":true}`. A build accepts a profile followed by `both`, `docx` or `pdf`. Only export requires Python and Word.

## Academic formatting profiles

The default [personal.json](personal.json) starts each chapter on a new page. [review.json](review.json) lets chapters flow and reduces paragraph spacing. Both use A4 paper, Times New Roman and an automatic table of contents. Copy either JSON file to customize the margins, type sizes and spacing.

## AI agent benchmark

Two independent Codex sessions formatted the same manuscript. Research Paper Formatter used 28.3% fewer total tokens and took 40.9% less time in that single comparison. Both outputs preserved all 58 prose paragraphs and 24 references. [See the measurements and limitations](benchmark/results.md).

## Scope and testing

The Blood core parses a limited Markdown format and writes a JSON plan. The Python adapter builds the DOCX, then Word updates fields and exports the PDF. Version 0.1 does not verify scientific claims or handle general Markdown, embedded images, equations or BibTeX.

```powershell
blood check
blood test
blood lint
```
