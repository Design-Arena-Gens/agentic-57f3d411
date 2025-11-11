export type Chapter = {
  slug: string;
  title: string;
  summary: string;
  content: string;
};

export const chapters: Chapter[] = [
  {
    slug: "introduction",
    title: "Introduction to VBA",
    summary:
      "What VBA is, where it runs, and how to set up your environment.",
    content: `
VBA (Visual Basic for Applications) is a programming language embedded in Microsoft Office apps like Excel, Word, PowerPoint, and Outlook. It lets you automate tasks, build custom tools, and extend Office.

- Why VBA: Automate repetitive work, build custom workflows, enforce consistency
- Where it runs: Inside Office apps via the Visual Basic Editor (VBE)
- What you need: Any desktop Office edition with the Developer tab enabled

Getting started:

1. Enable the Developer tab in Excel: File ? Options ? Customize Ribbon ? check *Developer*.
2. Open the VBE: Press Alt+F11.
3. Insert a Module: Right-click your workbook in the Project pane ? Insert ? Module.

Your first macro:

```vb
Sub HelloWorld()
    MsgBox "Hello from VBA!"
End Sub
```

Run it via the VBE (F5) or assign it to a button in Excel.
`
  },
  {
    slug: "syntax-basics",
    title: "Syntax and Basics",
    summary: "Statements, variables, types, and scope in VBA.",
    content: `
VBA syntax is line-oriented. Statements end at line breaks. Use `_` for explicit line continuation.

Comments start with an apostrophe:

```vb
' This is a comment
```

Variables and types:

```vb
Dim count As Long
Dim price As Double
Dim name As String
Dim whenRun As Date
```

Scope:

- Module-level: `Private` vs `Public`
- Procedure-level: `Dim` inside `Sub` or `Function`

Constants:

```vb
Public Const MaxRows As Long = 1048576
```

Strings and concatenation:

```vb
Dim message As String
message = "Hello, " & name
```
`
  },
  {
    slug: "control-flow",
    title: "Control Flow",
    summary: "If, Select Case, For, Do Loops, and early exit.",
    content: `
Conditional logic:

```vb
If score >= 90 Then
    grade = "A"
ElseIf score >= 80 Then
    grade = "B"
Else
    grade = "C"
End If
```

`Select Case` is cleaner for many branches:

```vb
Select Case UCase$(region)
    Case "NA", "US": rate = 0.07
    Case "EU": rate = 0.20
    Case Else: rate = 0
End Select
```

Loops:

```vb
Dim i As Long
For i = 1 To 10
    Debug.Print i
Next i

Dim cell As Range
For Each cell In Selection
    cell.Value = Trim$(cell.Value)
Next cell
```

Do loops:

```vb
Do While Not IsEmpty(ActiveCell)
    ActiveCell.Offset(1, 0).Select
Loop
```
`
  },
  {
    slug: "procedures-functions",
    title: "Procedures and Functions",
    summary: "Writing reusable Subs and Functions, with arguments and returns.",
    content: `
Use ` + "`Sub`" + ` for actions and ` + "`Function`" + ` for calculations.

```vb
Public Sub ClearSelection()
    Selection.ClearContents
End Sub

Public Function AddTax(amount As Double, rate As Double) As Double
    AddTax = amount * (1 + rate)
End Function
```

Optional and ByRef/ByVal:

```vb
Public Sub Increment(ByRef n As Long, Optional ByVal stepSize As Long = 1)
    n = n + stepSize
End Sub
```
`
  },
  {
    slug: "objects-excel",
    title: "Excel Object Model Essentials",
    summary: "Workbook, Worksheet, Range ? the core Excel objects.",
    content: `
Excel exposes a rich object model. The most common objects are ` + "`Workbook`" + `, ` + "`Worksheet`" + `, and ` + "`Range`" + `.

```vb
Sub WriteValue()
    ThisWorkbook.Worksheets("Sheet1").Range("A1").Value = "Hello"
End Sub
```

Avoid `Select` and `Activate` for speed and reliability:

```vb
Sub FastCopy()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Sheet1")
    ws.Range("B1:B100").Value = ws.Range("A1:A100").Value
End Sub
```

Finding last row:

```vb
Dim lastRow As Long
lastRow = Cells(Rows.Count, "A").End(xlUp).Row
```
`
  },
  {
    slug: "ranges-tables",
    title: "Ranges, Tables, and Finding Data",
    summary: "Working with structured ranges and quick lookups.",
    content: `
Use ` + "`Range`" + ` with addresses or named ranges. Structured Tables (ListObjects) are powerful.

```vb
Sub UseTable()
    Dim lo As ListObject
    Set lo = Sheet1.ListObjects("SalesTable")
    lo.ListColumns("Total").DataBodyRange.Formula = "=[@Qty]*[@Price]"
End Sub
```

Lookup with WorksheetFunction:

```vb
Function PriceFor(sku As String) As Double
    On Error GoTo NotFound
    PriceFor = WorksheetFunction.VLookup(sku, Sheet1.Range("A:B"), 2, False)
    Exit Function
NotFound:
    PriceFor = 0
End Function
```
`
  },
  {
    slug: "userforms",
    title: "UserForms and Interaction",
    summary: "Designing simple forms and capturing user input.",
    content: `
Create a UserForm in the VBE (Insert ? UserForm), add controls, and write event handlers.

```vb
Private Sub btnOk_Click()
    If Len(Trim$(txtName.Text)) = 0 Then
        MsgBox "Please enter a name", vbExclamation
        Exit Sub
    End If
    Sheet1.Range("A1").Value = txtName.Text
    Unload Me
End Sub
```

Simple inputs without forms:

```vb
Sub AskUser()
    Dim name As String
    name = InputBox("What's your name?")
    If name <> "" Then MsgBox "Hi, " & name
End Sub
```
`
  },
  {
    slug: "error-handling",
    title: "Error Handling and Debugging",
    summary: "On Error, Err object, Debug.Print, breakpoints.",
    content: `
Add robust error handling around risky code paths.

```vb
Sub ImportCsv(path As String)
    On Error GoTo HandleErr
    Application.ScreenUpdating = False

    ' ... import flow ...

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
HandleErr:
    Debug.Print "Error " & Err.Number & ": " & Err.Description
    MsgBox "Import failed: " & Err.Description, vbCritical
    Resume CleanExit
End Sub
```

Debugging tools:

- Breakpoints (F9)
- Immediate Window: `? variable`
- `Debug.Print` for trace logs
`
  },
  {
    slug: "best-practices",
    title: "Best Practices",
    summary: "Readable code, performance tips, and avoiding pitfalls.",
    content: `
- Prefer explicit object references over ` + "`Select`" + ` / ` + "`Activate`" + `
- Turn off screen updating and automatic calculation during bulk operations
- Use early exit and guard clauses to reduce nesting
- Split large procedures into focused functions
- Validate inputs; fail fast with helpful messages

Performance template:

```vb
Sub BulkUpdate()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    ' ... operations ...
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub
```
`
  },
  {
    slug: "automation-excel",
    title: "Automating Excel Tasks",
    summary: "Real-world examples: cleanup, reporting, and formatting.",
    content: `
Text cleanup:

```vb
Sub CleanupColumn()
    Dim rng As Range
    Set rng = Sheet1.Range("A1", Sheet1.Cells(Sheet1.Rows.Count, "A").End(xlUp))
    Dim c As Range
    For Each c In rng
        c.Value = Application.WorksheetFunction.Proper(Trim$(c.Value))
    Next c
End Sub
```

Quick report:

```vb
Sub BuildReport()
    With Sheet1
        .Range("A1").Value = "Sales Report"
        .Range("A1").Font.Bold = True
        .Columns("A:D").AutoFit
        .ListObjects.Add(xlSrcRange, .Range("A3:D50"), , xlYes).Name = "ReportTable"
    End With
End Sub
```
`
  },
  {
    slug: "interop-outlook-word",
    title: "Automating Outlook and Word",
    summary: "Send emails from Excel, generate Word docs.",
    content: `
Send an email via Outlook (requires Outlook desktop):

```vb
Sub SendMail()
    Dim ol As Object, mail As Object
    Set ol = CreateObject("Outlook.Application")
    Set mail = ol.CreateItem(0)

    With mail
        .To = "someone@example.com"
        .Subject = "Status Report"
        .Body = "See attached."
        '.Attachments.Add ThisWorkbook.FullName
        .Display ' or .Send
    End With
End Sub
```

Generate a Word document:

```vb
Sub CreateWordDoc()
    Dim wd As Object, doc As Object
    Set wd = CreateObject("Word.Application")
    Set doc = wd.Documents.Add
    doc.Content.Text = "Hello from Excel VBA!"
    wd.Visible = True
End Sub
```
`
  },
  {
    slug: "advanced-topics",
    title: "Advanced Topics",
    summary: "Arrays, dictionaries, early binding, and class modules.",
    content: `
Arrays and Dictionary:

```vb
Sub UseDictionary()
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict("A") = 1
    dict("B") = 2
    Dim k As Variant
    For Each k In dict.Keys
        Debug.Print k, dict(k)
    Next k
End Sub
```

Class modules model real-world entities:

```vb
' Class Module: Customer
Public Name As String
Public Credit As Double
Public Sub AddCredit(amount As Double)
    Credit = Credit + amount
End Sub
```

Early binding (references) improves IntelliSense and performance, but requires setting references in Tools ? References. Late binding (`CreateObject`) trades IntelliSense for portability.
`
  }
];
