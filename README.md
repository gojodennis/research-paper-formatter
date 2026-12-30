![PaperKit — a stack of manuscript pages with a line chart](assets/paperkit.webp)

# PaperKit

Turn a Markdown research manuscript into an editable Word document and a matching PDF. PaperKit handles chapter numbering, citation checks, typography and the table of contents. AI agents can run the same command as a human writer and get a compact reply.

**v0.1 · Windows x64 · Built with [Blood](https://github.com/anomalyco/blood)**

## Quick start

Build from source in PowerShell with Blood 0.0.28, LLVM and the Windows native build tools on your PATH. The [Blood Windows guide](https://github.com/anomalyco/blood/blob/main/docs/windows-bootstrap.md) covers toolchain setup.

```powershell
git clone https://github.com/gojodennis/PaperKit.git
cd PaperKit
blood build -o paperkit.exe
.\paperkit.exe check example --ai
```

For document export, install Python 3.13 with `python.exe` on PATH and desktop Microsoft Word. Run these commands from the repository root so the executable can find the renderer and profiles.

```powershell
python -m pip install -r requirements.txt
.\paperkit.exe build example review.json --ai
```

Open `example/output/paper.docx` or `example/output/paper.pdf`. Close the files before rebuilding. Each build replaces its generated outputs and local document plan. After setup, normal builds run locally without an API key.

## Write your own paper

```powershell
.\paperkit.exe init my-review
.\paperkit.exe guide
# Replace the prompts in my-review/paper.md, then run
.\paperkit.exe build my-review review.json
```

Use the [example manuscript](example/paper.md) as a reference. Write UTF-8 text with one paragraph per line. Use a single `#` title, optional `Author:` and `Date:` lines, then `## Abstract` and optional `Keywords:`. Mark chapters with `##` and subsections with `###`. PaperKit adds the numbers.

Cite sources with `[1]` or `[1, 2–4]`. End with `## References` and one numbered entry per line in sequence. DOI links beginning with `https://doi.org/` become clickable.

## CLI for agents

| Command | Purpose |
| --- | --- |
| `paperkit help --ai` | Show the command syntax |
| `paperkit init DIR` | Create a review scaffold without replacing an existing manuscript |
| `paperkit guide` | Print the input conventions |
| `paperkit check DIR --ai` | Check structure, unfinished prompts and numeric citation bounds |
| `paperkit build DIR review.json both --quiet` | Validate and export with no success message |

Use the exit code to detect failure. A successful `check --ai` returns `{"ok":true}`. A build accepts a profile followed by `both`, `docx` or `pdf`. Only export requires Python and Word.

## Formatting profiles

The default [personal.json](personal.json) starts each chapter on a new page. [review.json](review.json) lets chapters flow and reduces paragraph spacing. Both use A4 paper, Times New Roman and an automatic table of contents. Copy either JSON file to customize the margins, type sizes and spacing.

## Live benchmark

Two independent Codex sessions formatted the same manuscript. PaperKit used 28.3% fewer total tokens and took 40.9% less time in that single comparison. Both outputs preserved all 58 prose paragraphs and 24 references. [See the measurements and limitations](benchmark/results.md).

## Scope and testing

The Blood core parses a limited Markdown format and writes a JSON plan. The Python adapter builds the DOCX, then Word updates fields and exports the PDF. PaperKit does not verify scientific claims or handle general Markdown, embedded images, equations or BibTeX in v0.1.

```powershell
blood check
blood test
blood lint
```
