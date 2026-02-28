# VisioAutomation2 (Clipboard Flow Script  Visio Flowchart)

A small C# (.NET Framework) console tool that reads a simple "flow script" from your **Windows clipboard** and draws a flowchart in **Microsoft Visio**. It supports **forks/merges** by re-using nodes with the same label across multiple lines.

## What it does

- Attaches to an existing Visio instance if one is running, otherwise starts Visio.
- Uses the **currently open Visio document** if one exists.
- If no document is open, it **creates a new document only if you pass a title argument**.
- Reads the flow definition from the **clipboard**.
- Draws shapes and connectors on the active page.
- Leaves Visio open so you can save the diagram manually.

## Flow script format

The program reads **plain text** from the clipboard.

- Each non-empty line is a chain of nodes separated by `->`
- Re-using the same node label across lines creates **forks** and **merges**

### Example (fork)

Copy this into your clipboard:


```
Start -> Receive request -> Validate request
Validate request -> Approved -> Create work item -> Assign owner -> Do work -> QA review -> Deploy -> End
Validate request -> Rejected -> Notify requester -> End
QA review -> Needs changes -> Do work
```

## Build requirements

- Windows
- Microsoft Visio installed (tested with Visio 16.x)
- Visual Studio Build Tools / MSBuild
- .NET Framework 4.7.2 (project targets v4.7.2)
- COM reference: `Microsoft.Office.Interop.Visio`
- Reference: `System.Windows.Forms` (for clipboard access)

## Build

From the project folder:

```bat
msbuild /t:Rebuild VisioAutomation.csproj
```

Output will be in:

```
bin\Debug\VisioAutomation.exe
```

## Run

### If a Visio document is already open

```bat
bin\Debug\VisioAutomation.exe
```

### If no Visio document is open (create new document requires a title)

```bat
bin\Debug\VisioAutomation.exe "My Diagram Title"
```

## Notes / troubleshooting

### “Clipboard is empty”
Copy a flow script (plain text) to the clipboard and run again.

### “Could not open a Basic Flowchart stencil”
Your Visio install may not have the stencil under the name the tool tries to open (language/edition differences).
The program tries several common stencil names. If it still fails, you may need to adjust the candidate stencil names in code or implement a “draw rectangle” fallback.

### Layout
Current layout is simple:
- each input line is started in its own “column”
- nodes are placed vertically in that column
- re-used node names are not re-positioned (so forks/merges may overlap depending on your script)

## License
MIT
