# Real-Office tests

Runs the built add-in against real Excel, Word and PowerPoint. The add-in is loaded into its own
`AssemblyLoadContext` exactly like Office's .NET COM host does, so problems that only appear inside Office
(for example a script failing with `MissingMethodException`) show up here, unlike in the unit tests.

Each app is started as a new instance with a temporary document, which is closed without saving.
Word and PowerPoint are skipped while the user already has them open (they would attach to the user's
documents). Excel always starts a separate instance.

## Run

```powershell
dotnet build src\OfficeAiChat.AddIn -c Release
dotnet run -c Release --project tests\OfficeAiChat.RealOfficeTests
```

Options:

| Option | Meaning |
|---|---|
| `<folder>` | Add-in build folder to test (default `src\OfficeAiChat.AddIn\bin\Release\net10.0-windows`; the installed folder `%LOCALAPPDATA%\Programs\OfficeAiChat` also works) |
| `--app=excel` / `--app=word` / `--app=powerpoint` | Only these apps (repeatable); `--app=none` runs no app scenarios |
| `--e2e` | Full chat turns with the real agy CLI and Excel (uses the agy login and quota; the temporary sessions and their agy conversations are deleted afterwards). Runs in agent mode (`agy acp` + the add-in's Office MCP tools, one turn per request) and prints time, agy starts and token usage per request |
| `--legacy` | With `--e2e`: use the older tag flow instead of agent mode (for comparison) |
| `--acf-folder=PATH` | With `--e2e`: copies the `.acf` files of PATH to a temp folder and asks the AI to import one sheet per file |

Exit code 0 means every scenario passed.

## Scenarios

| ID | What it checks |
|---|---|
| E01–E02, W01, P01 | Document context and a simple query |
| E03, W02, P02 | Query with loops (runtime guard inside the isolated load context) |
| E04–E07, W03–W04, P03–P04 | Script edits and Undo, incl. new sheet/table and new slide |
| E08, W07, P06 | A failing script leaves the document unchanged |
| E09, W08 | Dangerous formula/field (WEBSERVICE, INCLUDETEXT) is blocked |
| E10 | A query cannot write |
| E11 | `xl.QuerySql` |
| E12, W05–W06, P05 | Pin → replace/insert → Undo |
| E13 | Infinite loop is stopped by the time budget |
| E14, W09, P07 | Two documents open: the pane bound to A edits and undoes only A, while the user looks at B |
| E15 | The hidden undo workbook never becomes active nor shows in the context |
| E16–E17 | Web data connections (`URL;`) are blocked, local `TEXT;` import is allowed |
| E18 | `ReadLinkedFile` imports a file of the linked folder; files outside it are refused |
| X01–X02 | End-to-end with the real AI (`--e2e`): new sheet with values; one sheet per `.acf` file |
| A01 | Low-level ACP + MCP: the agent reads, edits and verifies A1 in one turn with one agy start |
| X03–X04 | Deleting the test sessions deletes their agy conversations, and no other agy conversation of the user disappears |
