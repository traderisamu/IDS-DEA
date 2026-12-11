' Convert-DocxToPdf.vbs
' Exports a .docx to .pdf using the local copy of Microsoft Word.
'
' Usage (from a command prompt or cscript):
'   cscript //nologo "Convert-DocxToPdf.vbs" "C:\path\in.docx" "C:\path\out.pdf"
'
' Exit codes: 0 ok, 1 Word not available, 2 bad arguments, 3 export failed.
Option Explicit

Dim args, inPath, outPath, word, doc, fso, rc

Set fso = CreateObject("Scripting.FileSystemObject")
Set args = WScript.Arguments
If args.Count < 2 Then
    WScript.Echo "usage: cscript //nologo Convert-DocxToPdf.vbs <in.docx> <out.pdf>"
    WScript.Quit 2
End If

inPath = args(0)
outPath = args(1)

If Not fso.FileExists(inPath) Then
    WScript.Echo "input not found: " & inPath
    WScript.Quit 2
End If

On Error Resume Next
Set word = CreateObject("Word.Application")
If Err.Number <> 0 Then
    WScript.Echo "Microsoft Word is not available on this machine (" & Err.Description & ")"
    WScript.Quit 1
End If
Err.Clear

word.Visible = False
word.DisplayAlerts = 0

Set doc = word.Documents.Open(inPath, False, True)
If Err.Number <> 0 Then
    WScript.Echo "could not open document: " & Err.Description
    word.Quit
    WScript.Quit 3
End If

doc.ExportAsFixedFormat outPath, 17

rc = 0
If Err.Number <> 0 Then
    WScript.Echo "export failed: " & Err.Description
    rc = 3
End If
Err.Clear

doc.Close False
word.Quit
Set doc = Nothing
Set word = Nothing
WScript.Quit rc
