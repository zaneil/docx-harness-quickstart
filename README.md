# DOCX agent harness quickstart: create and edit Word documents in Python

A starter kit for building LLM agents that draft and edit Microsoft Word (`.docx`) documents in Python. Clone it, point your coding agent at it, and adapt it.

A `.docx` file is a zip archive of XML. docx-harness unzips it into an in-memory abstraction, exposes that abstraction to a model as tools (read, insert, update, delete, style), and ships a small agent harness to run the loop. Each of the three layers is usable on its own, so you can bring your own harness, add your own tools, or both.

> Not affiliated with or endorsed by Microsoft. "Microsoft Word" is a trademark of Microsoft Corporation.

## When to use this starter kit

Use `docx-harness-quickstart` to **build a Python AI agent that creates or edits Word documents**, or to **add DOCX editing tools to an existing agent**. Clone and adapt the source; the Python import is `docx_harness`.

| What you want to build | Start with |
| --- | --- |
| An agent that drafts reports, proposals, or memos as `.docx` | [`draft` and the command-line quickstart](#quickstart) |
| An agent that edits paragraphs, tables, and formatting in an existing Word file | [Edit a Word document with an agent](docs/use-cases.md#edit-a-word-document-with-an-agent) |
| Word-editing tools for your own tool-calling loop | [Add DOCX tools to an existing agent](docs/use-cases.md#add-docx-tools-to-an-existing-agent) |
| Direct Python document editing without an LLM or API key | [Create and edit a DOCX without an LLM](docs/use-cases.md#create-and-edit-a-docx-without-an-llm) |
| A review step before an agent changes a document | [Plan and approve document edits](docs/use-cases.md#plan-and-approve-document-edits) |

The built-in semantic tools handle body paragraphs, tables, formatting, lists, links, pictures, headers and footers (per section), footnotes and endnotes, and can record edits as tracked changes. Page layout can be checked with LibreOffice, optionally (see [Rendering](#rendering)); comments and legacy `.doc` files are outside the current scope. See [scope and limitations](#scope-and-limitations) before choosing it for a task.

## For coding agents

If you are a coding agent (or are handing this repo to one), read [`AGENTS.md`](AGENTS.md) first. It has the commands, a task-to-file map, a minimal usage snippet for each layer, and the rules that keep generated documents valid. `CLAUDE.md` points to the same file.

For choosing an integration, see the [task guide](docs/use-cases.md). A compact [documentation index](llms.txt) links to the Markdown documentation and runnable examples.

- Everything is verifiable offline: `uv sync && uv run pytest` takes about 3 seconds and needs no API key.
- The package is `docx_harness` under `src/`; the layers depend one way only: `agent` → `tools` → `document`.
- Prompts that work well as a starting point:
  - "Read AGENTS.md, then add a tool that inserts a table of contents after a given block, with tests."
  - "Read AGENTS.md, then replace the built-in harness with my LangGraph agent, keeping the default tools."
  - "Read AGENTS.md, then add tools for reading and replying to Word comments."

## Install

```bash
git clone https://github.com/zaneil/docx-harness-quickstart && cd docx-harness-quickstart
uv sync                      # or: pip install -e .
cp .env.example .env         # then add your OpenRouter key
```

Models are reached through [OpenRouter](https://openrouter.ai) using the `openai` SDK. The default model is `openai/gpt-6-luna`; set `DOCX_HARNESS_MODEL` or pass `model=` to use any other.

## Quickstart

Command line:

```bash
# New document, started from the bundled template
uv run docx-harness "Draft a one page project proposal with a title, three sections and a budget table" -o proposal.docx

# Edit an existing document
uv run docx-harness "Tighten the introduction and make every heading dark blue" -i proposal.docx -o proposal-v2.docx

# Plan mode: the agent inspects the document, proposes a plan, and changes nothing until you approve
uv run docx-harness "Restructure this into an executive summary plus appendix" -i report.docx -o report-v2.docx --plan

# Tracked changes: every edit is saved as a redline to accept or reject in Word
uv run docx-harness "Shorten the payment terms to 30 days and fix the typos" -i contract.docx -o contract-redline.docx --track-changes --author "Review Agent"

# Keep a trace of the run: every model reply, tool call and result, with timings and usage
uv run docx-harness "Fix the typos" -i report.docx -o report-v2.docx --trace traces/runs.jsonl
```

After each run the CLI prints the number of model calls, tokens and, when the provider reports it, the cost (`5 steps · 21.4k in / 640 out · $0.0041`).

Python:

```python
from dotenv import load_dotenv
from docx_harness import draft

load_dotenv()
result = draft("Write a short memo announcing the office move", output_path="memo.docx")
print(result.final_text)

# Edit an existing file, planning first
draft("Fix the typos and add a summary table", "memo.docx", "memo-v2.docx", plan=True)

# Save the edits as tracked changes instead of applying them directly
draft("Make the tone more formal", "memo.docx", "memo-redline.docx", track_changes=True, author="Review Agent")
```

### Demo chat UI (not part of the library)

A demo for trying the agent by hand, not part of the library: it lives in [`demo/`](demo/README.md) at the repo root, uses only the public API, and is not installed with the package. Run it from a source checkout:

```bash
uv run python -m demo                       # opens http://127.0.0.1:8765
uv run python -m demo --trace-dir traces    # also write each conversation to traces/<time>_<id>.jsonl
```

A small local page with a chat on the left and a live preview of the document on the right. Start from the blank template or upload a `.docx`, keep chatting to refine it (the conversation and block ids carry over between messages), tick **Plan first** to review a plan before anything changes, and download the result. One in-memory session, standard library only, bound to localhost. The preview is approximate; open the downloaded file in Word for the real rendering.

To continue a conversation in your own code, pass the previous result's messages back in: `agent.arun("now make it shorter", history=result.messages)`.

### Traces

`--trace` (CLI), `--trace-dir` (demo UI) and `JsonlTrace` (Python) write one JSON object per line: `run_start`, then the agent's `assistant`, `tool_call`, `tool_result` and `plan` events, then `run_end` with status, steps, final text and token usage. Records of one run share a `run` id and carry `ts` and `elapsed_ms`. Query a folder of them with DuckDB or pandas, for example the slowest and most failing tools:

```sql
select name, count(*) as calls, avg(elapsed_ms) as avg_ms,
       count(*) filter (where result like 'Error%') as errors
from read_json_auto('traces/*.jsonl', union_by_name = true)
where type = 'tool_result' group by name order by calls desc;
```

In your own code: `trace = JsonlTrace("run.jsonl")`, `trace.start(instruction)`, pass `on_event=trace.chain()` to `create_agent`, then `trace.end(result, llm.usage)`.

### Rendering

`docx_harness.render` lays a document out as pages with LibreOffice, so you can check page counts and what lands on which page. It is optional: install LibreOffice (`brew install --cask libreoffice`, or `apt install libreoffice-writer-nogui`) and `pip install "docx-harness[render]"` (pypdfium2). If `soffice` is not found, set `DOCX_HARNESS_SOFFICE` to it.

```python
from docx_harness import render

pages = render.render(doc)         # a WordDocument, a path or .docx bytes; ~1 s
pages.page_count                   # 2
pages.page_of("Appendix")          # 2: the page where the text first appears
pages.pages[0]                     # page 1's text, headers, footers and footnotes included
pdf = render.to_pdf(doc)           # the PDF itself
```

LibreOffice is a close stand-in for Word, not Word: page and line breaks can differ a little. The evals use it for their layout checks.

**PDF export.** When LibreOffice is installed the agent also gets an `export_pdf` tool (the `"export"` tool group), so "…and save it as report.pdf" works; `create_agent(doc, export_root="exports")` limits where it may write. `to_pdf` needs only LibreOffice, not pypdfium2. The demo UI has a **PDF** button next to **Download**.

### MCP server

`docx-harness-mcp` serves the built-in tools over [MCP](https://modelcontextprotocol.io) (stdio), so Claude Code, Claude Desktop, Cursor and other MCP clients can edit Word files with their own model, without this repo's agent loop. It needs the `mcp` extra (`uv sync --extra mcp`, or `pip install "docx-harness-quickstart[mcp]"`).

```bash
# Claude Code: documents under ~/Documents/contracts only
claude mcp add docx -- uv run --directory /path/to/docx-harness-quickstart docx-harness-mcp --root ~/Documents/contracts
```

Claude Desktop (`claude_desktop_config.json`):

```json
{"mcpServers": {"docx": {"command": "uv", "args": ["run", "--directory", "/path/to/docx-harness-quickstart", "docx-harness-mcp", "--root", "/Users/me/Documents"]}}}
```

The server holds one document at a time. The client calls `open_document` (or `new_document`), then the usual tools (`get_outline`, `insert_paragraphs`, `replace_text`...), then `save_document`; nothing is written until then. `open_document(track_changes=true)` records the edits as redlines. Every document, image and PDF path must be inside `--root` (default: the working folder). `--raw` adds `write_part_xml`. All tools are always listed (the tables and revisions tools answer with an error when there is nothing for them to do), and `export_pdf` only when LibreOffice is installed. Block ids last until the next `open_document`.

## Architecture

```
┌──────────────────────────────────────────────────────────────┐
│ agent/      Agent harness            generic, knows no Word   │
│             Agent · LLMClient · plan mode · async loop        │
├──────────────────────────────────────────────────────────────┤
│ tools/      LLM-callable tools       knows no agent loop      │
│             Tool · @tool · ToolRegistry · default_tools(doc)  │
├──────────────────────────────────────────────────────────────┤
│ document/   Abstraction layer        knows no LLM             │
│             WordPackage (unzipped parts) · WordDocument       │
│             (blocks) · styling · EditContext                  │
└──────────────────────────────────────────────────────────────┘
```

### Layer 1: the document abstraction

`WordPackage` is the unzipped file: every part in memory, XML parsed on demand, unmodified parts written back byte for byte. `WordDocument` sits on top and presents the body as an ordered list of **blocks** (paragraphs and tables) with stable ids.

```python
from docx_harness import WordDocument

doc = WordDocument.open()                       # bundled template; or WordDocument.open("in.docx")
title = doc.insert_paragraph("Q3 Report", "Title")
intro = doc.insert_paragraph("Revenue grew 12% year over year.")
table = doc.insert_table([["Region", "Revenue"], ["EMEA", "4.2M"]], after=intro)

doc.replace_text("12%", "14%")                  # works across differently formatted runs
doc.format_text(intro, match="14%", bold=True, color="1F4E79")
doc.set_paragraph_format(title, alignment="center")
doc.set_cell_text(table, 1, 1, "4.5M")          # cells are also addressable as f"{table}[1,1]"

doc.insert_table_column(table, cells=["Growth", "8%"])
doc.insert_table_row(table, ["FY25 results", "", ""], index=0)
doc.merge_cells(table, 0, 0, 0, 2)              # one heading cell across the three columns
doc.format_cells(f"{table}[0,*]", shading="D9E2F3")          # a whole row; f"{table}[*,2]" is a column
doc.set_table_format(table, column_widths_in=[2.5, 2, 2], header_rows=2)

print(doc.outline())
doc.save("report.docx")
```

Block ids (`b1`, `b2`...) are assigned on load and on insert, and never shift when other blocks are added or removed.

Beyond text and tables, the same object handles the rest of an ordinary document:

```python
doc.insert_paragraph("Findings", "Heading 4")             # a standard style the file lacks is added on first use
doc.create_style("Callout", based_on="Quote", bold=True, color="C00000")

step = doc.insert_paragraph("Collect the data", "List Number")           # a new numbered list starts at 1
doc.insert_paragraph("from both regions", "List Bullet", after=step, level=1)   # nested under it
doc.restart_numbering(step, start=3)                      # or doc.set_list_level(step, 1)

doc.add_hyperlink(intro, "https://example.com/q3", match="year over year")
figure = doc.insert_image("chart.png", width_in=4, alt_text="Revenue by region", alignment="center")
doc.insert_paragraph("Figure 1: revenue by region", "Caption", after=figure)

doc.set_header("Q3 Report\tConfidential")                 # a tab moves to the centre, then the right edge
doc.set_footer("Page {PAGE} of {NUMPAGES}", alignment="center")
doc.set_header("", page="first")                          # a blank header on the first page
section = doc.insert_section_break(figure)                # returns 2: the next section starts after the figure
doc.set_header("Appendix", section=section)               # only that section; doc.sections() lists them
doc.add_note(intro, "Source: annual report, p. 4.", match="year over year")  # kind="endnote" for an endnote

doc.set_table_format(table, borders="horizontal", cell_margins_in=0.05)
doc.format_cells(f"{table}[0,*]", border="thick", border_sides=["bottom"])
```

Reading a paragraph reports its `list` (kind and level), `links`, `images` and `notes` when it has any, and `section_break` when it ends a section.

Tables are read and addressed on their column grid, so files with merged cells behave: `[row,col]` means the same column in every row, a merged cell answers to every position it covers, and reading a table lists its `merged` cells. A newline in cell text is a paragraph break, and rewriting a cell keeps its paragraphs' formatting. A table nested inside a cell gets its own block id (listed under `nested` when you read the outer table) and is edited like any other table. The raw package is always reachable: `doc.list_parts()`, `doc.read_part_xml("word/styles.xml")`, `doc.write_part_xml(...)`.

### Layer 2: tools

`default_tools(doc)` returns the built-in tools bound to a document:

| Kind | Tools |
| --- | --- |
| Read | `get_outline`, `read_blocks`, `search_text`, `list_styles`, `read_headers_footnotes`, `list_sections`, `list_revisions` |
| Write | `insert_paragraphs`, `insert_table`, `insert_page_break`, `insert_section_break`, `insert_image`, `insert_table_row`, `insert_table_column`, `set_header_footer`, `add_footnote`, `delete_footnote` |
| Update | `update_paragraph`, `replace_text`, `add_hyperlink`, `remove_hyperlink`, `set_image`, `set_table_cell`, `merge_table_cells`, `unmerge_table_cells`, `move_blocks` |
| Delete | `delete_blocks`, `delete_table_row`, `delete_table_column` |
| Style | `set_paragraph_style`, `create_style`, `modify_style`, `set_list_format`, `format_text`, `set_paragraph_format`, `set_page_setup`, `set_footnote_format`, `format_table_cells`, `set_table_format` |
| Review | `accept_revisions`, `reject_revisions` |
| Raw package | `list_parts`, `read_part_xml`, and `write_part_xml` (only with `include_raw=True`) |

`insert_paragraphs` takes a `level` per list item and turns `[text](https://address)` into a link. `insert_image` reads any image file the process can; pass `default_tools(doc, image_root=folder)` (or `create_agent(..., image_root=folder)`) to confine it to one folder, as the demo UI does with the folder it was started in.

The tools come in groups (`read`, `write`, `tables`, `format`, `revisions`, `raw`), one module each under `tools/builtin/`; `default_tools(doc, groups=["read", "write"])` (or `create_agent(..., tool_groups=...)`) takes a subset. To keep prompts small, the `tables` tools are offered to the model only while the document has a table, and the `revisions` tools only while it tracks changes or has some pending; any tool can do the same with `@tool(available=check)`.

Edits that insert, move or delete blocks answer with the outline around the change, so the model can see where things landed without reading the document again.

Tool schemas are in OpenAI function-calling format. Tool errors are returned to the model as text rather than raised, so it can correct itself.

### Layer 3: the harness

`Agent` is a plain async tool-calling loop over any `LLMClient` and `ToolRegistry`.

- **Plan mode.** `agent.arun(instruction, plan_mode=True, approve=callback)` first runs with read-only tools only, returns a plan, and executes it only after `approve(plan)` returns `True`. Returning a string sends feedback for a revised plan; returning `False` cancels. Mutating tools are blocked by the registry during planning, not just by the prompt. `aplan()` and `aexecute()` are available separately.
- **Async.** The loop is async (`arun`, `aplan`, `aexecute`), with sync wrappers (`run`, `plan`, `execute`) for scripts. When the model issues several tool calls in one turn, read-only calls run concurrently and mutating calls run in order. `adraft_many` processes several documents concurrently.
- **Events.** Pass `on_event` to observe model replies, tool calls and results.

## Extending

### Add your own tool

```python
from docx_harness import WordDocument, create_agent, tool

doc = WordDocument.open("contract.docx")

@tool(read_only=True)                 # read-only tools stay available in plan mode
def word_count() -> int:
    """Count the words in the document."""
    return len(doc.text().split())

agent = create_agent(doc, extra_tools=[word_count])
agent.run("Cut the document down to under 500 words")
doc.save("contract-short.docx")
```

The schema comes from the type hints and the docstring's `Args:` section. Tools can be `async def`; use `@tool(blocking=True)` for sync functions that do slow I/O. Registering a tool with the name of a built-in replaces it.

### Use your own harness

The tools are plain objects, so any loop or framework can drive them:

```python
from docx_harness import ToolRegistry, WordDocument, default_tools

doc = WordDocument.open()
registry = ToolRegistry(default_tools(doc))

schemas = registry.to_openai_schema()          # hand these to your model
result = registry.execute("insert_paragraphs", {"paragraphs": [{"text": "Hi", "style": "Title"}]})
```

### Use a different model or provider

Anything with this method is an `LLMClient`; messages and tool calls are OpenAI chat-completions dicts:

```python
class MyClient:
    async def acomplete(self, messages: list[dict], tools: list[dict] | None = None) -> dict:
        ...  # return {"role": "assistant", "content": ..., "tool_calls": [...]}
```

For any OpenAI-compatible endpoint (OpenAI, a LiteLLM proxy, Ollama, vLLM) use `OpenAICompatibleClient(model, api_key=..., base_url=...)`.

Both built-in clients retry failed calls (connection errors, timeouts, 429, 5xx, and replies that arrive with no choices) with exponential backoff, honouring `Retry-After`. Set `max_retries=` (default 4) and `timeout=` (seconds per request, default 120) on the client; a call that still fails raises, and an error the provider reports in its reply raises `LLMError` with the provider's message.

Runnable versions of these are in [`examples/`](examples).

## Tracked changes

Open a document with `track_changes=True` and every edit made through the document API or the tools is recorded as a Word revision instead of being applied directly:

```python
doc = WordDocument.open("contract.docx", track_changes=True, author="Review Agent")
doc.replace_text("60 days", "30 days")            # old text struck out, new text inserted
doc.set_paragraph_text("b4", "Payment is due within 30 days of a valid invoice.")   # only the changed words are revised
doc.delete_block("b9")                            # stays in the file as a deletion, leaves the outline
doc.format_text("b2", match="Supplier", bold=True)   # formatting change, previous formatting kept
doc.move_block("b6", after="b2")                  # a tracked move: the paragraph keeps its id; or before="b3"
print(doc.revisions())                            # what is pending, including other authors' changes
doc.save("contract-redline.docx")

doc.reject_revisions(author="Review Agent")       # undo them again; or by ids=[...] or block="b4"
doc.accept_revisions()                            # no arguments: everything that is pending
```

- Text, paragraphs, tables, table rows and table columns are tracked as insertions and deletions; character formatting, paragraph formatting, style changes, list levels and numbering restarts, and table formatting (cell shading, borders, padding and alignment, widths, header rows) are tracked as formatting changes.
- An inserted picture is a tracked insertion. Linking text is recorded as that text replaced by its linked copy, so rejecting it gives the plain text back. Rewriting an existing header or footer is tracked. A new footnote or endnote is a tracked insertion (its mark and its text), and so is a section break (rejecting it joins the two sections again).
- An inserted or deleted column is recorded cell by cell (`w:cellIns` / `w:cellDel`). Merging and unmerging cells cannot be recorded and are refused while tracking is on.
- The agent (and `doc.text()`, the outline and block ids) always sees the document as it would read with all changes accepted.
- Revisions already in the file from other authors are preserved. Undoing something inserted in the same session removes it rather than recording a deletion.
- With tracking on, the agent is told to make minimal, targeted edits so the redline stays reviewable.
- The saved file has Word's own Track Changes switched on (`w:trackRevisions` in `word/settings.xml`), so the reader's edits are tracked too. `doc.track_changes = False` turns both off.
- `replace_text` and `search` also cover headers, footers, footnotes and endnotes, and those edits are tracked the same way. `doc.stories()` returns their text.
- A moved paragraph is recorded as a move. Word has no move markup for tables, so a moved table is a deletion plus an insertion.
- `accept_revisions` and `reject_revisions` resolve insertions, deletions, moves and formatting changes from any author. The agent is told not to use them unless asked. The demo UI has Accept all and Reject all buttons.

Not recorded, although they take effect: new style definitions, a header or footer part the document did not have (or a section's own copy of a shared one), section properties, re-pointing an existing link, and resizing a picture or changing its alt text.

Not covered: edits made through `write_part_xml`; accepting or rejecting tracked cell merges (`w:cellMerge`), section and table-grid changes and numbering changes, which are left in place (so rejecting a tracked column-width change restores the cell widths but not the `w:tblGrid` values); and pending revisions inside a paragraph you move (your own earlier edits included), which read as plain text in the moved copy. They are kept in the half left behind and come back if the move is rejected.

## Scope and limitations

- Editable through the semantic tools: body paragraphs and tables, paragraph styles, character and paragraph formatting, lists, hyperlinks, inline pictures, headers and footers, section breaks, footnotes and endnotes.
- Tables: rows, columns, merged cells, nested tables, column widths, cell shading, borders, padding, text direction and vertical alignment, repeating header rows. The legacy `w:hMerge` merge markup is read as a merged cell and rewritten as `w:gridSpan` the first time the table's structure is edited; a cell merged both ways in the legacy markup reads row by row.
- Lists: bullet and numbered, nine levels, restarts. The look of a list (number format, bullet character, indents) comes from the document's definitions and is not editable.
- Hyperlinks: to web and mail addresses. Links to bookmarks inside the document are read (as `#name`) but not created.
- Pictures: PNG, JPEG and GIF, inline in a paragraph of their own in the body. No floating or wrapped pictures, cropping, or pictures in table cells, headers or footers; pictures already in a file are reported, resized and deleted, not replaced. A deleted picture's file stays in the package.
- Headers and footers: text, page-number fields, alignment and formatting, for all pages, the first page or even pages (even pages are a setting for the whole document). Without a section number they apply to the whole document; with one, only that section changes: a header it shares is copied first, and the section after it keeps what it showed. Section breaks can be inserted (new page, continuous, even or odd page); paper size, orientation, margins and text columns can be set for the whole document or one section (`set_page_setup`). Footnotes and endnotes: added after given text or at the end of a paragraph, deleted, and their text read, searched and replaced; their number format, first number and restart rule can be set for the whole document (`set_note_format`); placement settings are not editable.
- Preserved on round trip but not editable through the semantic tools: comments, content controls. They can be reached through the raw part tools.
- Output has been checked with python-docx and macOS `textutil`, not yet in Word itself. The tracked move and column markup, pictures, cell borders and header fields are the parts most likely to need adjusting.
- The agent cannot see page layout: it does not know page counts or where lines break. `docx_harness.render` can lay a document out with LibreOffice (optional), which the evals use.
- A well-known style the file does not define (Title, Subtitle, Heading 1-9, List Bullet and List Number with their 2 and 3 variants, Quote, Caption, Header, Footer, Hyperlink, Table Grid) is added the first time it is asked for, in this library's version of its look, not the document theme's. Any other unknown name is an error listing the styles there are; define it with `create_style`. `modify_style` changes the formatting an existing style gives (font, size, color, spacing...).
- Legacy `.doc` files are not supported.

## Security notes

- The loader refuses archives with path traversal entries, oversized or over-populated archives, and XML containing DTDs or entity declarations.
- Text inside a document is untrusted input. If you add tools with side effects (email, web, shell), a malicious document could try to instruct the model to misuse them. Keep such tools behind plan mode or your own approval step.
- `write_part_xml` is off by default because a bad write can produce a file Word cannot open.
- `insert_image` embeds a file from the machine the agent runs on into the document. Only PNG, JPEG and GIF data is accepted (checked by content, not by name, up to 20 MB), so other files cannot be smuggled in, but a picture the user did not mean to share could be. Set `image_root` wherever the instructions or the document come from someone else.
- Link addresses are limited to `https`, `http` and `mailto`.
- `docx-harness-mcp` opens, saves, embeds and exports files only inside `--root`; point it at the folder the client should work in, not your home folder.

## Evals

`evals/` holds 25 tasks (drafting, targeted edits, restructuring, tables, redlines, page layout) that a real model does with these tools. Each task is graded by automatic checks on the saved document; tasks with a rubric also get a 1 to 5 score from a judge model, reported separately.

| Model | Passed | Draft | Edit | Layout | Redline | Restructure | Tables | Steps per task | Tokens per task | Cost per task | Judge (1-5) |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `openai/gpt-6-luna` (default) | 24/25 (96%) | 4/4 | 6/6 | 2/2 | 3/4 | 5/5 | 4/4 | 4.0 | 21.0k | $0.0006 | 4.57 |
| `openai/gpt-4.1-mini` (previous default, 21 tasks) | 19/21 (90%) | 4/4 | 4/5 | | 4/4 | 4/4 | 3/4 | 3.6 | 13.7k | $0.0023 | 5.0 |

`openai/gpt-6-luna`: one run on 2026-12-17 through OpenRouter, judged by `openai/gpt-6.1-terra`, with LibreOffice laying out every output; the one failure (`tracked-rewrite`) dropped the express-shipping sentence instead of saying the service was withdrawn, which this model does in about half its runs of that task, before and after the page setup, style and note tools were added. `openai/gpt-4.1-mini`: one run on 2026-11-17, judged by `openai/gpt-4.1`; its two failures (`add-link`, `totals-column`) passed on rerun. Each task runs once, so expect a task or so of difference between runs.

```bash
uv run python -m evals run                          # default model; needs OPENROUTER_API_KEY
uv run python -m evals run --model anthropic/claude-haiku-5.5   # another model; repeat --model for several
uv run python -m evals check                        # offline: prove every task with its reference solution
```

The `layout` tasks check page counts and need LibreOffice; without it, leave them out with `--category` or `-k`. When LibreOffice is installed, every live run also checks that each output lays out as pages.

A task is one YAML file: an instruction, the starting document, the checks, and the tool calls that solve it. To add one, see [`evals/README.md`](evals/README.md).

## Development

```bash
uv sync
uv run pytest
uv run python scripts/build_template.py   # regenerate the bundled blank.docx
```

## License

MIT
