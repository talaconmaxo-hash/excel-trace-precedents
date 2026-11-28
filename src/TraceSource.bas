Attribute VB_Name = "TraceSource"
'==============================================================
' Trace Source - jump from a formula cell to the exact cell it reads
'
'   Click a formula cell -> status bar shows the source cell + value
'   Ctrl+Shift+D         -> go to that source cell
'   Ctrl+Shift+V         -> go back (remembers up to 50 jumps)
'   Ctrl+Shift+N         -> reverse: which formulas take their value
'                           from the selected cell (same workbook)
'   Ctrl+Shift+E         -> edit the source cell in a small box,
'                           without leaving the sheet you are on
'   Ctrl+Shift+Z         -> undo the last Ctrl+Shift+E edit
'
' Understands HLOOKUP / VLOOKUP / XLOOKUP / INDEX / OFFSET / INDIRECT
' (finds the exact cell the lookup returns) and plain references
' such as ='Data'!B12 or SUM(C5:C9).
' Read-only, except Ctrl+Shift+E/Z: they change only the cell you confirm.
'
'   TraceOn  = turn on  (runs automatically when Excel starts)
'   TraceOff = turn off
'==============================================================
Option Explicit

Public gTraceEvents As CTraceEvents
Private mBack As Collection
Private mUndo As Collection
Private mHdr As Range          ' header cell matched by the last H/VLOOKUP
Private mLastInputs As Collection

Private Const LOOKUP_FUNCS As String = "|HLOOKUP|VLOOKUP|XLOOKUP|INDEX|OFFSET|INDIRECT|"
Private Const KEY_GO As String = "^+d"
Private Const KEY_BACK As String = "^+v"
Private Const KEY_USERS As String = "^+n"
Private Const KEY_EDIT As String = "^+e"
Private Const KEY_UNDO As String = "^+z"
Private Const HINT As String = "      [Ctrl+Shift+D] go   [Ctrl+Shift+E] edit   [Ctrl+Shift+V] back"
Private Const BOX_MAX As Long = 240        ' longest text one input box may hold

'------------------------------------------------------------
' On / Off
'------------------------------------------------------------
Public Sub Auto_Open()
    TraceOn
End Sub

Public Sub TraceOn()
    Set gTraceEvents = New CTraceEvents
    Set gTraceEvents.App = Application
    Application.OnKey KEY_GO, "'" & ThisWorkbook.Name & "'!GoToSource"
    Application.OnKey KEY_BACK, "'" & ThisWorkbook.Name & "'!GoBack"
    Application.OnKey KEY_USERS, "'" & ThisWorkbook.Name & "'!FindDependents"
    Application.OnKey KEY_EDIT, "'" & ThisWorkbook.Name & "'!EditSource"
    Application.OnKey KEY_UNDO, "'" & ThisWorkbook.Name & "'!UndoSourceEdit"
    Application.StatusBar = "Trace Source is ON." & HINT & "   [Ctrl+Shift+N] used by"
End Sub

Public Sub TraceOff()
    Set gTraceEvents = Nothing
    Application.OnKey KEY_GO
    Application.OnKey KEY_BACK
    Application.OnKey KEY_USERS
    Application.OnKey KEY_EDIT
    Application.OnKey KEY_UNDO
    Application.StatusBar = False
End Sub

'------------------------------------------------------------
' Called by CTraceEvents every time the selection changes
'------------------------------------------------------------
Public Sub ShowPreview(ByVal Target As Range)
    Dim srcs As Collection, s As String
    On Error GoTo Quiet

    If Target.Cells.CountLarge = 1 Then
        If Target.HasFormula Then
            Set srcs = FindSources(Target)
            If srcs.Count > 0 Then
                s = "Source: " & Describe(srcs(1), Target)
                If srcs.Count > 1 Then s = s & "   (+" & (srcs.Count - 1) & " more)"
                Application.StatusBar = s & HINT
                Exit Sub
            End If
        End If
    End If

    If Not mBack Is Nothing Then
        If mBack.Count > 0 Then
            Application.StatusBar = "[Ctrl+Shift+V] back to " & Describe(mBack(mBack.Count), Target)
            Exit Sub
        End If
    End If

Quiet:
    Application.StatusBar = False
End Sub

'------------------------------------------------------------
' Ctrl+Shift+D : go to the source of the active cell
'------------------------------------------------------------
Public Sub GoToSource()
    Dim c As Range, t As Range, srcs As Collection
    Dim msg As String, k As Long, pick As Long, ans As Variant

    On Error GoTo EH
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set c = ActiveCell
    If Not c.HasFormula Then
        Application.StatusBar = "This cell has no formula."
        Exit Sub
    End If

    Set srcs = FindSources(c)
    If srcs.Count = 0 Then
        MsgBox NoSourceText(c), vbInformation, "Trace Source"
        Exit Sub
    End If

    pick = ChooseSource(c, srcs, "Go to which source?")
    If pick = 0 Then Exit Sub

    PushBack c
    Set t = srcs(pick)
    Application.Goto t, False
    Exit Sub
EH:
    MsgBox "Cannot jump: " & Err.Description, vbExclamation, "Trace Source"
End Sub

'------------------------------------------------------------
' Ctrl+Shift+V : go back to where you jumped from
'------------------------------------------------------------
Public Sub GoBack()
    Dim r As Range
    If mBack Is Nothing Then Exit Sub
    Do While mBack.Count > 0
        Set r = mBack(mBack.Count)
        mBack.Remove mBack.Count
        On Error Resume Next
        Application.Goto r, False
        If Err.Number = 0 Then Exit Sub
        Err.Clear
        On Error GoTo 0
    Loop
    Application.StatusBar = "Nothing to go back to."
End Sub

' 1 source -> 1; several -> ask; 0 = cancelled
Private Function ChooseSource(ByVal c As Range, ByVal srcs As Collection, ByVal title As String) As Long
    Dim items As New Collection, k As Long, pick As Long
    If srcs.Count = 1 Then
        ChooseSource = 1
        Exit Function
    End If
    For k = 1 To srcs.Count
        items.Add ShortDesc(srcs(k), c)
    Next k
    pick = PickFromList(title, "", items, "", "1")
    If pick > 0 Then ChooseSource = pick                ' 0 = cancelled
End Function

' Excel for Mac silently skips an input box whose text is longer than about
' 255 characters, so every box is kept under BOX_MAX and long lists are
' paged: "+" shows the next page.
' Returns the item number, 0 for the extra option (only if zeroText <> ""),
' or -1 for Cancel.
Private Function PickFromList(ByVal title As String, ByVal head As String, ByVal items As Collection, _
                              ByVal zeroText As String, ByVal defaultAns As String) As Long
    Const FOOT As Long = 24                             ' room for the "more" line and "Number:"
    Dim first As Long, last As Long, k As Long, n As Long
    Dim msg As String, ln As String, ans As String
    first = 1
    Do
        msg = head
        If Len(zeroText) > 0 Then msg = msg & "0) " & zeroText & vbNewLine
        last = first - 1
        For k = first To items.Count                    ' as many lines as fit in one box
            ln = k & ") " & items(k) & vbNewLine
            If k > first And Len(msg) + Len(ln) + FOOT > BOX_MAX Then Exit For
            msg = msg & ln
            last = k
        Next k
        If last < items.Count Or first > 1 Then msg = msg & "+ = more (" & items.Count & " in all)" & vbNewLine
        msg = msg & "Number:"
        ans = Trim$(VBA.InputBox(Fit(msg), Left$(title, 60), defaultAns))
        If Len(ans) = 0 Then
            PickFromList = -1                           ' Cancel
            Exit Function
        End If
        If ans = "+" Then
            first = last + 1
            If first > items.Count Then first = 1
            defaultAns = CStr(first)
        ElseIf IsNumeric(ans) Then
            n = CLng(ans)
            If n = 0 And Len(zeroText) > 0 Then
                PickFromList = 0
                Exit Function
            End If
            If n >= 1 And n <= items.Count Then
                PickFromList = n
                Exit Function
            End If
        End If
    Loop
End Function

Private Function Fit(ByVal s As String) As String
    If Len(s) > BOX_MAX Then s = Left$(s, BOX_MAX - 3) & "..."
    Fit = s
End Function

' Short "Sheet!A1 = 123" for list lines (no file name, max 32 characters)
Private Function ShortDesc(ByVal r As Range, ByVal fromCell As Range) As String
    Dim a As String
    a = r.Address(False, False)
    If r.Worksheet.Name <> fromCell.Worksheet.Name Or _
       r.Worksheet.Parent.Name <> fromCell.Worksheet.Parent.Name Then a = r.Worksheet.Name & "!" & a
    If r.Cells.CountLarge = 1 Then
        a = a & " = " & r.Text
    Else
        a = a & " (" & r.Cells.CountLarge & " cells)"
    End If
    If Len(a) > 32 Then a = Left$(a, 30) & ".."
    ShortDesc = a
End Function

' Message when no source was found: say so if the source file is closed
Private Function NoSourceText(ByVal c As Range) As String
    If InStr(c.Formula, "[") > 0 Then
        NoSourceText = "The file this formula reads from is closed." & vbNewLine & _
                       "Open that file first, then try again."
    Else
        NoSourceText = "No source cell found for " & c.Address(False, False) & "."
    End If
End Function

'------------------------------------------------------------
' Ctrl+Shift+E : edit the source cell in a small box
'   You stay on the sheet you are on; the formula updates at once.
'   Note: like every macro edit, this clears Excel's normal Undo list,
'   so Ctrl+Shift+Z undoes these edits (last 30).
'------------------------------------------------------------
Public Sub EditSource()
    Dim c As Range, t As Range, srcs As Collection, hdr As Range
    Dim pick As Long, depth As Long, msg As String, oldF As String, newF As String, lbl As String
    Dim prevT As Range, path As String, otherFile As Boolean

    On Error GoTo EH
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set c = ActiveCell
    If Not c.HasFormula Then
        Application.StatusBar = "This cell has no formula - you can type in it directly."
        Exit Sub
    End If

    Set mHdr = Nothing
    Set srcs = FindSources(c)
    If srcs.Count = 0 Then
        MsgBox NoSourceText(c), vbInformation, "Edit source"
        Exit Sub
    End If
    If srcs.Count = 1 Then Set hdr = mHdr
    pick = ChooseSource(c, srcs, "Edit which source?")
    If pick = 0 Then Exit Sub
    Set t = srcs(pick)

    ' The source is itself a formula (e.g. =C12+D14): offer to go one
    ' level deeper to the cell that is really typed in, instead of the formula.
    path = c.Address(False, False) & " > " & t.Worksheet.Name & "!" & t.Address(False, False)
    Do While t.HasFormula And t.Cells.CountLarge = 1 And depth < 12
        Application.StatusBar = "Path: " & path
        pick = ChooseInput(t)
        If pick < 0 Then Exit Sub                    ' Cancel
        If pick = 0 Then Exit Do                     ' edit this formula itself
        Set prevT = t
        Set t = mLastInputs(pick)
        If t.Worksheet.Name = prevT.Worksheet.Name Then
            path = path & " > " & t.Address(False, False)
        Else
            path = path & " > " & t.Worksheet.Name & "!" & t.Address(False, False)
        End If
        Set hdr = Nothing
        depth = depth + 1
    Loop

    If t.Cells.CountLarge > 1 Then
        MsgBox "The source is a range of " & t.Cells.CountLarge & " cells." & vbNewLine & _
               "Use Ctrl+Shift+D to go there instead.", vbInformation, "Edit source"
        Exit Sub
    End If
    If t.Worksheet.ProtectContents And t.Locked Then
        MsgBox "Sheet " & t.Worksheet.Name & " is protected, so " & t.Address(False, False) & " cannot be edited.", _
               vbExclamation, "Edit source"
        Exit Sub
    End If

    ' the small "window" - kept short, see PickFromList
    otherFile = (t.Worksheet.Parent.Name <> c.Worksheet.Parent.Name)
    oldF = t.Formula
    msg = ""
    If otherFile Then msg = msg & "File: " & Left$(t.Worksheet.Parent.Name, 30) & vbNewLine
    lbl = RowLabel(t)
    If Len(lbl) > 0 Then msg = msg & "Row: " & Left$(lbl, 30) & vbNewLine
    If Not hdr Is Nothing Then msg = msg & "Column: " & Left$(hdr.Text, 20) & vbNewLine
    msg = msg & "Left: " & Left$(NeighborText(t, -1), 12) & "   Right: " & Left$(NeighborText(t, 1), 12) & vbNewLine
    msg = msg & "Now: " & Left$(t.Text, 16) & "   (" & c.Address(False, False) & ": " & Left$(c.Text, 16) & ")" & vbNewLine
    If t.HasFormula Then msg = msg & "This cell is a formula." & vbNewLine
    msg = msg & "New value:"

    ' VBA.InputBox returns exactly what was typed. (Application.InputBox
    ' would calculate anything that starts with "=" - that caused "Error 2015".)
    newF = VBA.InputBox(Fit(msg), Left$("Edit " & t.Worksheet.Name & "!" & t.Address(False, False), 80), oldF)
    If Len(newF) = 0 Then Exit Sub                     ' Cancel (or emptied)
    If newF = oldF Then Exit Sub                       ' nothing changed
    If t.HasFormula And Left$(newF, 1) <> "=" Then
        If MsgBox(Fit(t.Address(False, False) & " is a formula:" & vbNewLine & Left$(oldF, 80) & vbNewLine & vbNewLine & _
                  "Replace it with the fixed value " & Left$(newF, 30) & "?"), vbYesNo + vbQuestion, "Edit source") <> vbYes Then Exit Sub
    End If

    t.Formula = newF
    If mUndo Is Nothing Then Set mUndo = New Collection
    mUndo.Add Array(t, oldF)
    If mUndo.Count > 30 Then mUndo.Remove 1

    msg = "Saved " & t.Worksheet.Name & "!" & t.Address(False, False) & ":  " & oldF & "  ->  " & _
          t.Formula & "      " & c.Address(False, False) & " now shows " & c.Text & "      [Ctrl+Shift+Z] undo"
    If otherFile Then msg = msg & "      Remember to save " & t.Worksheet.Parent.Name
    Application.StatusBar = msg
    Exit Sub
EH:
    MsgBox Fit("Cannot edit: " & Err.Description), vbExclamation, "Edit source"
End Sub

'------------------------------------------------------------
' Ctrl+Shift+Z : undo the last Ctrl+Shift+E edit
'------------------------------------------------------------
Public Sub UndoSourceEdit()
    Dim e As Variant, r As Range, before As String
    On Error GoTo EH
    If mUndo Is Nothing Then GoTo NoEdit
    If mUndo.Count = 0 Then GoTo NoEdit
    e = mUndo(mUndo.Count)
    mUndo.Remove mUndo.Count
    Set r = e(0)
    before = r.Formula
    r.Formula = e(1)
    Application.StatusBar = "Undone " & r.Worksheet.Name & "!" & r.Address(False, False) & ":  " & _
                            before & "  ->  " & r.Formula
    Exit Sub
NoEdit:
    Application.StatusBar = "No Ctrl+Shift+E edit to undo."
    Exit Sub
EH:
    MsgBox "Cannot undo: " & Err.Description, vbExclamation, "Edit source"
End Sub

' t is a formula: list its single-cell inputs so you can edit the typed
' number instead of the formula. Returns -1 = cancel, 0 = the formula itself,
' n = input n (kept in mLastInputs). Suggests the first typed value.
Private Function ChooseInput(ByVal t As Range) As Long
    Dim srcs As Collection, x As Variant, items As New Collection
    Dim k As Long, defPick As Long, head As String, s As String

    Set mLastInputs = New Collection
    Set srcs = FindSources(t)
    For Each x In srcs
        If x.Cells.CountLarge = 1 Then mLastInputs.Add x
    Next x
    If mLastInputs.Count = 0 Then
        ChooseInput = 0
        Exit Function
    End If

    For k = 1 To mLastInputs.Count
        s = ShortDesc(mLastInputs(k), t)
        If mLastInputs(k).HasFormula Then
            s = s & " [f]"
        Else
            s = s & " [typed]"
            If defPick = 0 Then defPick = k
        End If
        items.Add s
    Next k
    head = t.Address(False, False) & " " & Left$(t.Formula, 40) & vbNewLine
    ChooseInput = PickFromList("Pick the [typed] cell, not yesterday's total", _
                               head, items, "edit this formula", CStr(defPick))
End Function

' First 1-2 text labels at the left of the row (e.g. process name)
Private Function RowLabel(ByVal t As Range) As String
    Dim k As Long, lastCol As Long, v As Variant, found As Long, s As String
    lastCol = t.Column - 1
    If lastCol > 6 Then lastCol = 6
    For k = 1 To lastCol
        v = t.Worksheet.Cells(t.Row, k).Value
        If Not IsError(v) Then
            If VarType(v) = vbString Then
                If Len(Trim$(v)) > 0 Then
                    If found > 0 Then s = s & " / "
                    s = s & Trim$(v)
                    found = found + 1
                    If found = 2 Then Exit For
                End If
            End If
        End If
    Next k
    RowLabel = s
End Function

Private Function NeighborText(ByVal t As Range, ByVal dx As Long) As String
    Dim col As Long
    col = t.Column + dx
    If col < 1 Or col > t.Worksheet.Columns.Count Then
        NeighborText = "-"
    Else
        NeighborText = t.Worksheet.Cells(t.Row, col).Text
    End If
End Function

Private Sub PushBack(ByVal r As Range)
    If mBack Is Nothing Then Set mBack = New Collection
    mBack.Add r
    If mBack.Count > 50 Then mBack.Remove 1
End Sub

'------------------------------------------------------------
' Ctrl+Shift+N : which formulas take their value from this cell?
'   Same sheet  : Excel's own direct-dependents list, then checked
'   Other sheets: formulas that mention this sheet's name, then checked
'   "Checked" = the lookup really lands on this cell, so an HLOOKUP over
'   rows 10:300 only counts for the one cell it actually returns.
'------------------------------------------------------------
Public Sub FindDependents()
    Dim S As Range, wb As Workbook, ws As Worksheet
    Dim cand As Range, c As Range, deps As Collection, u As Range
    Dim nm1 As String, nm2 As String, f As String, msg As String
    Dim scanned As Long, k As Long, shown As Long, pick As Long
    Dim oneSheet As Boolean, items As Collection, zeroText As String

    On Error GoTo EH
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set S = Selection.Areas(1)
    If S.Cells.CountLarge > 5000 Then Set S = ActiveCell
    Set wb = S.Worksheet.Parent
    Set deps = New Collection
    nm1 = S.Worksheet.Name
    nm2 = Replace(nm1, "'", "''")
    Application.StatusBar = "Searching for cells that use " & nm1 & "!" & S.Address(False, False) & " ..."

    ' 1) same sheet
    Set cand = Nothing
    On Error Resume Next
    Set cand = S.DirectDependents
    On Error GoTo EH
    If Not cand Is Nothing Then
        For Each c In cand.Cells
            If FeedsFrom(c, S) Then deps.Add c
        Next c
    End If

    ' 2) other sheets of the same workbook
    For Each ws In wb.Worksheets
        If ws.Name <> nm1 Then
            Set cand = Nothing
            On Error Resume Next
            Set cand = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo EH
            If Not cand Is Nothing Then
                For Each c In cand.Cells
                    f = c.Formula
                    If InStr(1, f, nm1, vbTextCompare) > 0 Or InStr(1, f, nm2, vbTextCompare) > 0 Then
                        If FeedsFrom(c, S) Then deps.Add c
                    End If
                    scanned = scanned + 1
                    If scanned Mod 500 = 0 Then
                        Application.StatusBar = "Searching " & ws.Name & " ... " & scanned & " formulas checked"
                        DoEvents
                    End If
                Next c
            End If
        End If
    Next ws
    Application.StatusBar = False

    If deps.Count = 0 Then
        MsgBox "No formula in this workbook takes its value from " & nm1 & "!" & S.Address(False, False) & ".", _
               vbInformation, "Used by"
        Exit Sub
    End If

    ' 3) show the list (paged, short boxes), let the user jump
    oneSheet = True
    For k = 2 To deps.Count
        If deps(k).Worksheet.Name <> deps(1).Worksheet.Name Then
            oneSheet = False
            Exit For
        End If
    Next k
    Set items = New Collection
    For k = 1 To deps.Count
        items.Add ShortDesc(deps(k), S)
    Next k
    If oneSheet And deps.Count > 1 Then zeroText = "select all " & deps.Count

    pick = PickFromList(nm1 & "!" & S.Address(False, False) & " is used by " & deps.Count & " cell(s)", _
                        "", items, zeroText, "1")
    If pick < 0 Then Exit Sub                         ' Cancel

    If pick = 0 Then
        Set u = deps(1)
        For k = 2 To deps.Count
            Set u = Union(u, deps(k))
        Next k
        PushBack ActiveCell
        Application.Goto u, False
    Else
        PushBack ActiveCell
        Application.Goto deps(pick), False
    End If
    Exit Sub
EH:
    Application.StatusBar = False
    MsgBox "Search stopped: " & Err.Description, vbExclamation, "Used by"
End Sub

Private Function FeedsFrom(ByVal c As Range, ByVal S As Range) As Boolean
    Dim srcs As Collection, x As Variant
    On Error GoTo Done
    Set srcs = FindSources(c, True)
    For Each x In srcs
        If x.Worksheet.Parent.Name = S.Worksheet.Parent.Name And x.Worksheet.Name = S.Worksheet.Name Then
            If Not Application.Intersect(x, S) Is Nothing Then
                FeedsFrom = True
                Exit Function
            End If
        End If
    Next x
Done:
End Function

'------------------------------------------------------------
' Core: list the source ranges of a formula cell
'------------------------------------------------------------
' forDeps = True (used by FindDependents): also count single cells used as
' lookup keys / indexes (e.g. $B$2 and $A5 in an HLOOKUP), because changing
' them changes the result too.
Public Function FindSources(ByVal c As Range, Optional ByVal forDeps As Boolean = False) As Collection
    Dim res As Collection, ws As Worksheet, t As Range, args As Collection
    Dim f As String, rest As String, nm As String, ch As String
    Dim i As Long, j As Long, q As Long, n As Long, nextPos As Long

    Set res = New Collection
    Set ws = c.Worksheet
    f = c.Formula
    f = Replace(f, "_xlfn.", "")
    f = Replace(f, "_xlws.", "")
    If Left$(f, 1) = "=" Then f = Mid$(f, 2)
    rest = f
    n = Len(f)

    ' 1) lookup functions -> exact cell
    i = 1
    Do While i <= n
        ch = Mid$(f, i, 1)
        If ch = """" Or ch = "'" Then
            i = SkipQuoted(f, i, ch)
        ElseIf ch = "[" Then
            i = SkipBracket(f, i)
        ElseIf IsIdentStart(ch) And PrevIsBoundary(f, i) Then
            j = i
            Do While j <= n
                If Not IsIdentChar(Mid$(f, j, 1)) Then Exit Do
                j = j + 1
            Loop
            nextPos = j
            nm = UCase$(Mid$(f, i, j - i))
            If Mid$(f, j, 1) = "(" Then
                If InStr(LOOKUP_FUNCS, "|" & nm & "|") > 0 Then
                    q = MatchParen(f, j)
                    If q > 0 Then
                        Set args = SplitArgs(Mid$(f, j + 1, q - j - 1))
                        Set t = ResolveCall(ws, nm, Mid$(f, i, q - i + 1), args)
                        If Not t Is Nothing Then
                            AddUnique res, t
                            If forDeps Then AddArgRefs ws, nm, args, res
                            Mid$(rest, i, q - i + 1) = Space$(q - i + 1)   ' already handled
                            nextPos = q + 1
                        End If
                    End If
                End If
            End If
            i = nextPos
        Else
            i = i + 1
        End If
    Loop

    ' 2) plain references outside those lookups
    AddDirectRefs ws, rest, res
    Set FindSources = res
End Function

Private Function ResolveCall(ByVal ws As Worksheet, ByVal nm As String, ByVal callText As String, ByVal args As Collection) As Range
    Dim r As Range, tbl As Range, lk As Range, rt As Range
    Dim v As Variant, k As Variant, pos As Variant, m As Long

    On Error GoTo Fail
    Select Case nm
        Case "INDEX", "OFFSET", "INDIRECT"
            Set r = EvalRange(ws, callText)

        Case "HLOOKUP", "VLOOKUP"
            If args.Count < 3 Then GoTo Fail
            Set tbl = EvalRange(ws, args(2))
            If tbl Is Nothing Then GoTo Fail
            v = EvalValue(ws, args(1))
            k = EvalValue(ws, args(3))
            If IsError(v) Or Not IsNumeric(k) Then GoTo Fail
            If CLng(k) < 1 Then GoTo Fail
            m = 1                                   ' omitted / TRUE = approximate
            If args.Count >= 4 Then
                If IsExactFlag(ws, args(4)) Then m = 0
            End If
            If nm = "HLOOKUP" Then
                pos = Application.Match(v, tbl.Rows(1), m)
                If IsError(pos) Then GoTo Fail
                Set r = tbl.Cells(CLng(k), CLng(pos))
                Set mHdr = tbl.Rows(1).Cells(1, CLng(pos))
            Else
                pos = Application.Match(v, tbl.Columns(1), m)
                If IsError(pos) Then GoTo Fail
                Set r = tbl.Cells(CLng(pos), CLng(k))
                Set mHdr = tbl.Columns(1).Cells(CLng(pos), 1)
            End If

        Case "XLOOKUP"
            Set r = EvalRange(ws, callText)
            If r Is Nothing And args.Count >= 3 Then
                Set lk = EvalRange(ws, args(2))
                Set rt = EvalRange(ws, args(3))
                If lk Is Nothing Or rt Is Nothing Then GoTo Fail
                v = EvalValue(ws, args(1))
                pos = Application.Match(v, lk, 0)
                If IsError(pos) Then GoTo Fail
                If lk.Columns.Count = 1 Then
                    Set r = rt.Rows(CLng(pos))
                Else
                    Set r = rt.Columns(CLng(pos))
                End If
            End If
    End Select

    Set ResolveCall = r
    Exit Function
Fail:
    Set ResolveCall = Nothing
End Function

Private Function IsExactFlag(ByVal ws As Worksheet, ByVal a As String) As Boolean
    Dim v As Variant
    If Len(Trim$(a)) = 0 Then
        IsExactFlag = True
        Exit Function
    End If
    v = EvalValue(ws, a)
    If IsError(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        IsExactFlag = (v = False)
    ElseIf IsNumeric(v) Then
        IsExactFlag = (CDbl(v) = 0)
    End If
End Function

' Single-cell references inside the non-table arguments of a lookup
Private Sub AddArgRefs(ByVal ws As Worksheet, ByVal nm As String, ByVal args As Collection, ByVal res As Collection)
    Dim k As Long, skip As String
    Select Case nm
        Case "HLOOKUP", "VLOOKUP": skip = "|2|"
        Case "XLOOKUP": skip = "|2|3|"
        Case "INDEX", "OFFSET": skip = "|1|"
        Case Else: skip = "|"
    End Select
    For k = 1 To args.Count
        If InStr(skip, "|" & k & "|") = 0 Then AddDirectRefs ws, args(k), res, True
    Next k
End Sub

Private Sub AddDirectRefs(ByVal ws As Worksheet, ByVal f As String, ByVal res As Collection, Optional ByVal singleOnly As Boolean = False)
    Const DELIMS As String = " ()+-*/^&=<>,%{};"
    Dim n As Long, p As Long, q As Long
    Dim ch As String, tok As String

    n = Len(f)
    p = 1
    Do While p <= n
        ch = Mid$(f, p, 1)
        If ch = """" Then
            FlushToken ws, tok, res, False, singleOnly
            p = SkipQuoted(f, p, ch)
        ElseIf ch = "'" Then
            q = SkipQuoted(f, p, ch)
            tok = tok & Mid$(f, p, q - p)
            p = q
        ElseIf ch = "[" Then
            q = SkipBracket(f, p)
            tok = tok & Mid$(f, p, q - p)
            p = q
        ElseIf InStr(DELIMS, ch) > 0 Or ch = vbLf Or ch = vbCr Then
            FlushToken ws, tok, res, (ch = "("), singleOnly
            p = p + 1
        Else
            tok = tok & ch
            p = p + 1
        End If
    Loop
    FlushToken ws, tok, res, False, singleOnly
End Sub

Private Sub FlushToken(ByVal ws As Worksheet, ByRef tok As String, ByVal res As Collection, ByVal isFunc As Boolean, ByVal singleOnly As Boolean)
    Dim r As Range
    If Len(tok) > 0 And Not isFunc Then
        If Not IsNumeric(tok) Then
            Set r = EvalRange(ws, tok)
            If Not r Is Nothing Then
                If Not singleOnly Or r.Cells.CountLarge = 1 Then AddUnique res, r
            End If
        End If
    End If
    tok = ""
End Sub

'------------------------------------------------------------
' Helpers
'------------------------------------------------------------
Private Function EvalRange(ByVal ws As Worksheet, ByVal expr As String) As Range
    Dim o As Variant
    If Len(expr) = 0 Or Len(expr) > 255 Then Exit Function
    On Error Resume Next
    Set o = ws.Evaluate(expr)          ' fails if the result is not a range
    If Err.Number = 0 Then
        If TypeName(o) = "Range" Then Set EvalRange = o
    End If
    Err.Clear
End Function

Private Function EvalValue(ByVal ws As Worksheet, ByVal expr As String) As Variant
    Dim r As Range
    Set r = EvalRange(ws, expr)
    If Not r Is Nothing Then
        EvalValue = r.Cells(1, 1).Value2    ' Value2: dates as numbers, so MATCH works
    Else
        On Error Resume Next
        EvalValue = ws.Evaluate(expr)
        If Err.Number <> 0 Then EvalValue = CVErr(xlErrValue)
        Err.Clear
    End If
End Function

Private Sub AddUnique(ByVal res As Collection, ByVal r As Range)
    Dim x As Variant, key As String
    key = r.Worksheet.Parent.Name & "|" & r.Worksheet.Name & "|" & r.Address
    For Each x In res
        If x.Worksheet.Parent.Name & "|" & x.Worksheet.Name & "|" & x.Address = key Then Exit Sub
    Next x
    res.Add r
End Sub

Private Function Describe(ByVal r As Range, ByVal fromCell As Range) As String
    Dim a As String, txt As String
    a = r.Address(False, False)
    If r.Worksheet.Parent.Name <> fromCell.Worksheet.Parent.Name Then
        a = "[" & r.Worksheet.Parent.Name & "]" & r.Worksheet.Name & "!" & a
    ElseIf r.Worksheet.Name <> fromCell.Worksheet.Name Then
        a = r.Worksheet.Name & "!" & a
    End If
    If r.Cells.CountLarge = 1 Then
        txt = r.Text
        If InStr(txt, "##") > 0 Then
            If Not IsError(r.Value) Then txt = CStr(r.Value)
        End If
        a = a & "  =  " & txt
    Else
        a = a & "  (" & r.Rows.Count & " rows x " & r.Columns.Count & " cols)"
    End If
    Describe = a
End Function

Private Function SkipQuoted(ByVal f As String, ByVal i As Long, ByVal q As String) As Long
    Dim n As Long
    n = Len(f)
    i = i + 1
    Do While i <= n
        If Mid$(f, i, 1) = q Then
            If Mid$(f, i + 1, 1) = q Then
                i = i + 2                       ' doubled quote = literal quote
            Else
                SkipQuoted = i + 1
                Exit Function
            End If
        Else
            i = i + 1
        End If
    Loop
    SkipQuoted = n + 1
End Function

Private Function SkipBracket(ByVal f As String, ByVal p As Long) As Long
    Dim depth As Long, n As Long, ch As String
    n = Len(f)
    Do While p <= n
        ch = Mid$(f, p, 1)
        If ch = "[" Then depth = depth + 1
        If ch = "]" Then
            depth = depth - 1
            If depth = 0 Then
                SkipBracket = p + 1
                Exit Function
            End If
        End If
        p = p + 1
    Loop
    SkipBracket = n + 1
End Function

Private Function MatchParen(ByVal f As String, ByVal p As Long) As Long
    Dim depth As Long, n As Long, ch As String
    n = Len(f)
    Do While p <= n
        ch = Mid$(f, p, 1)
        If ch = """" Or ch = "'" Then
            p = SkipQuoted(f, p, ch)
        ElseIf ch = "[" Then
            p = SkipBracket(f, p)
        Else
            If ch = "(" Then
                depth = depth + 1
            ElseIf ch = ")" Then
                depth = depth - 1
                If depth = 0 Then
                    MatchParen = p
                    Exit Function
                End If
            End If
            p = p + 1
        End If
    Loop
    MatchParen = 0
End Function

Private Function SplitArgs(ByVal s As String) As Collection
    Dim res As Collection
    Dim depth As Long, p As Long, n As Long, start As Long, ch As String
    Set res = New Collection
    n = Len(s)
    start = 1
    p = 1
    Do While p <= n
        ch = Mid$(s, p, 1)
        If ch = """" Or ch = "'" Then
            p = SkipQuoted(s, p, ch)
        Else
            Select Case ch
                Case "(", "{", "["
                    depth = depth + 1
                Case ")", "}", "]"
                    depth = depth - 1
                Case ","
                    If depth = 0 Then
                        res.Add Trim$(Mid$(s, start, p - start))
                        start = p + 1
                    End If
            End Select
            p = p + 1
        End If
    Loop
    res.Add Trim$(Mid$(s, start))
    Set SplitArgs = res
End Function

Private Function IsIdentStart(ByVal ch As String) As Boolean
    IsIdentStart = (ch Like "[A-Za-z_]")
End Function

Private Function IsIdentChar(ByVal ch As String) As Boolean
    IsIdentChar = (ch Like "[A-Za-z0-9_.]")
End Function

Private Function PrevIsBoundary(ByVal f As String, ByVal i As Long) As Boolean
    If i = 1 Then
        PrevIsBoundary = True
    Else
        PrevIsBoundary = Not IsIdentChar(Mid$(f, i - 1, 1))
    End If
End Function
