' ============================================================
' Sashitate Menko maker - paste-in VBA edition
' Paste ALL of this code into a standard module, then run
' MenkoSetup. See the instructions text file for details.
' QR: byte mode, EC level M, Shift_JIS bytes (offline).
' CreateOne: vertical preview on the print sheet; PrintOneRotated
' prints it rotated 90 deg filling A4 landscape (no new number).
' ============================================================
Option Explicit
' Pallet menko label maker (offline). QR: byte mode, EC level M, Shift_JIS bytes.
Private mSilent As Boolean
Private mStage As String
Private mQrSize As Long
Private mQrMod(0 To 56, 0 To 56) As Long
Private mQrFn(0 To 56, 0 To 56) As Boolean
Private mExp(0 To 511) As Long
Private mLog(0 To 255) As Long
' Rotated single-label transform (label-local -> page), set by DrawLabelRotated.
Private mRotX0 As Double
Private mRotY0 As Double
Private mRotS As Double
Private mRotH0 As Double

Public Sub CreateAndPreview()
    CreateLabels True
End Sub

Public Sub CreateOnly()
    CreateLabels False
End Sub

Public Sub CreateOne()
    Dim ws As Object
    Dim dests(0 To 0) As String, pris(0 To 0) As String, qtys(0 To 0) As Long
    Set ws = WsOp
    mSilent = (Trim$(CStr(ws.Range("Z1").Value)) = "1")
    dests(0) = Trim$(CStr(ws.Range("B4").Value))
    pris(0) = ""
    qtys(0) = 1
    If dests(0) = "" Then Notify U("533A52063092907830933067304F3060305530443002"), True: Exit Sub
    ' Vertical preview; printing is rotated full-page (web version).
    CreateJobs dests, pris, qtys, 1, True, True
End Sub

Public Sub PrintOneRotated()
    ' Print the label made by CreateOne, rotated 90 deg to fill A4
    ' landscape. The preview sheet stays vertical; no number is issued.
    Dim ws As Object, wsPrint As Object, wsTmp As Object
    Dim pri As String, catText As String, rangeText As String
    Dim postal As String, printName As String, num As String, payload As String
    Dim bmpPath As String, errMsg As String
    On Error GoTo EH
    Set ws = WsOp
    mSilent = (Trim$(CStr(ws.Range("Z1").Value)) = "1")
    pri = Trim$(CStr(ws.Range("Z2").Value))
    catText = Trim$(CStr(ws.Range("Z3").Value))
    rangeText = Trim$(CStr(ws.Range("Z4").Value))
    postal = Trim$(CStr(ws.Range("Z5").Value))
    printName = Trim$(CStr(ws.Range("Z6").Value))
    num = Trim$(CStr(ws.Range("Z7").Value))
    payload = Trim$(CStr(ws.Range("Z8").Value))
    If num = "" Or payload = "" Then
        Notify U("5148306B300C4E00679A4F5C6210300D306730E930D930EB30924F5C621030573066304F3060305530443002"), True
        Exit Sub
    End If
    Application.ScreenUpdating = False
    bmpPath = MakeQrBmp(payload, num, errMsg)
    Set wsTmp = EnsureSheet(U("537052377528"), False)
    ClearSheet wsTmp
    SetupLabelGrid wsTmp, 1, True
    DrawLabelRotated wsTmp, pri, catText, rangeText, postal, printName, _
        num, bmpPath, payload
    Application.ScreenUpdating = True
    wsTmp.Activate
    ' Print dialog for the rotated sheet; cancel leaves everything as-is.
    Application.Dialogs(8).Show
    Application.DisplayAlerts = False
    wsTmp.Delete
    Application.DisplayAlerts = True
    If bmpPath <> "" Then
        On Error Resume Next: Kill bmpPath: On Error GoTo EH
    End If
    Set wsPrint = ThisWorkbook.Worksheets(U("53705237"))
    wsPrint.Activate
    Exit Sub
EH:
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Notify U("30A830E930FC304C767A751F3057307E3057305F300253F05E3330686B21756A53F7309278BA8A8D30573066304F3060305530443002") & vbCrLf & mStage & " / " & Err.Number & " / " & Error(Err.Number), True
End Sub

Public Sub CreateTwo()
    Dim ws As Object
    Dim dests(0 To 1) As String, pris(0 To 1) As String, qtys(0 To 1) As Long
    Set ws = WsOp
    mSilent = (Trim$(CStr(ws.Range("Z1").Value)) = "1")
    dests(0) = Trim$(CStr(ws.Range("B4").Value))
    dests(1) = Trim$(CStr(ws.Range("B5").Value))
    pris(0) = "": pris(1) = ""
    qtys(0) = 1: qtys(1) = 1
    If dests(0) = "" Or dests(1) = "" Then Notify U("533A52063092907830933067304F3060305530443002"), True: Exit Sub
    CreateJobs dests, pris, qtys, 2, True
End Sub

Public Sub CreatePreset()
    Dim ws As Object, r As Long, n As Long, total As Long
    Dim dests() As String, pris() As String, qtys() As Long
    Dim d As String, p As String, qText As String
    Set ws = WsOp
    mSilent = (Trim$(CStr(ws.Range("Z1").Value)) = "1")
    ReDim dests(0 To 11): ReDim pris(0 To 11): ReDim qtys(0 To 11)
    n = 0: total = 0
    For r = 21 To 32
        d = Trim$(CStr(ws.Cells(r, 1).Value))
        p = ""
        qText = Trim$(CStr(ws.Cells(r, 3).Value))
        If d <> "" And qText <> "" And Val(qText) > 0 Then
            dests(n) = d: pris(n) = p: qtys(n) = CLng(Val(qText))
            total = total + qtys(n): n = n + 1
        End If
    Next r
    If n = 0 Or total < 1 Then
        Notify U("30D730EA30BB30C330C88868306B4F5C62103059308B884C304C3042308A307E305B30933002"), True: Exit Sub
    End If
    If total > 50 Then
        Notify U("54088A08679A6570306F00350030679A307E3067306B30573066304F3060305530443002"), True: Exit Sub
    End If
    CreateJobs dests, pris, qtys, n, True
End Sub

Private Function U(ByVal hexCodes As String) As String
    Dim i As Long, s As String
    For i = 1 To Len(hexCodes) Step 4
        s = s & ChrW(CLng("&H" & Mid$(hexCodes, i, 4)))
    Next i
    U = s
End Function

Private Function WsOp() As Object
    Set WsOp = ThisWorkbook.Worksheets(U("64CD4F5C"))
End Function

Private Sub SetStatus(ByVal msg As String)
    On Error Resume Next
    WsOp.Range("B9").Value = msg
    On Error GoTo 0
End Sub

Private Sub Notify(ByVal msg As String, ByVal isError As Boolean)
    SetStatus msg
    If Not mSilent Then
        If isError Then
            MsgBox msg, vbExclamation, U("30E130F330B34F5C6210")
        Else
            MsgBox msg, vbInformation, U("30E130F330B34F5C6210")
        End If
    End If
End Sub

Private Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long, c As String
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c < "0" Or c > "9" Then Exit Function
    Next i
    IsDigits = True
End Function

Private Sub CreateLabels(ByVal doPreview As Boolean)
    Dim ws As Object
    Dim dests(0 To 0) As String, pris(0 To 0) As String, qtys(0 To 0) As Long
    Dim qtyText As String
    Set ws = WsOp
    mSilent = (Trim$(CStr(ws.Range("Z1").Value)) = "1")
    dests(0) = Trim$(CStr(ws.Range("B4").Value))
    pris(0) = ""
    qtyText = Trim$(CStr(ws.Range("B6").Value))
    If dests(0) = "" Then Notify U("533A52063092907830933067304F3060305530443002"), True: Exit Sub
    If Not IsNumeric(qtyText) Or Val(qtyText) <> CLng(Val(qtyText)) Then
        Notify U("679A6570306F0031301C00350030306E6574657030675165308C3066304F3060305530443002"), True: Exit Sub
    End If
    qtys(0) = CLng(Val(qtyText))
    If qtys(0) < 1 Or qtys(0) > 50 Then
        Notify U("679A6570306F0031301C00350030306E6574657030675165308C3066304F3060305530443002"), True: Exit Sub
    End If
    CreateJobs dests, pris, qtys, 1, doPreview
End Sub

Private Sub CreateJobs(ByRef dests() As String, ByRef pris() As String, _
    ByRef qtys() As Long, ByVal jobCount As Long, ByVal doPreview As Boolean, _
    Optional ByVal singleRotated As Boolean = False)
    Dim ws As Object, wsPrint As Object
    Dim nextPri As String, nextNon As String
    Dim total As Long, i As Long, j As Long, idx As Long
    Dim found As Boolean, usable As Boolean
    Dim jobPri() As String, codes() As String, tmpls() As String
    Dim cats() As String, ranges() As String
    Dim postals() As String, names() As String
    Dim priVal As Double, nonVal As Double, curVal As Double
    Dim priCount As Long, nonCount As Long
    Dim nums() As String, payloads() As String, bmpPaths() As String
    Dim lblPri() As String, lblCat() As String, lblRange() As String
    Dim lblPostal() As String, lblName() As String
    Dim lblDest() As String, errMsg As String, summary As String
    On Error GoTo EH
    Set ws = WsOp
    nextPri = Trim$(CStr(ws.Range("B7").Value))
    nextNon = Trim$(CStr(ws.Range("B8").Value))
    If Len(nextPri) <> 11 Or Not IsDigits(nextPri) Or Left$(nextPri, 4) <> "2605" Then
        Notify U("512A5148306E6B21306B4F7F3046756A53F7306F0032003600300035306759CB307E308B003100316841306E65705B5730675165308C3066304F306030553044300263A1756A305730663044307E305B30933002"), True: Exit Sub
    End If
    If Len(nextNon) <> 11 Or Not IsDigits(nextNon) Or Left$(nextNon, 4) <> "2610" Then
        Notify U("975E512A5148306E6B21306B4F7F3046756A53F7306F0032003600310030306759CB307E308B003100316841306E65705B5730675165308C3066304F306030553044300263A1756A305730663044307E305B30933002"), True: Exit Sub
    End If
    ReDim jobPri(0 To jobCount - 1): ReDim codes(0 To jobCount - 1)
    ReDim tmpls(0 To jobCount - 1): ReDim cats(0 To jobCount - 1)
    ReDim ranges(0 To jobCount - 1)
    ReDim postals(0 To jobCount - 1): ReDim names(0 To jobCount - 1)
    mStage = "lookup"
    total = 0
    For i = 0 To jobCount - 1
        If qtys(i) < 1 Or qtys(i) > 50 Then
            Notify U("679A6570306F0031301C00350030306E6574657030675165308C3066304F306030553044300263A1756A305730663044307E305B30933002"), True
            Exit Sub
        End If
        LookupDest dests(i), found, usable, jobPri(i), codes(i), tmpls(i), _
            cats(i), ranges(i), postals(i), names(i)
        If Not found Then
            Notify U("533A5206304C533A520630DE30B930BF306B3042308A307E305B3093003A0020") & dests(i) & U("300263A1756A305730663044307E305B30933002"), True
            Exit Sub
        End If
        If Not usable Or tmpls(i) = "" Or codes(i) = "" Or cats(i) = "" _
            Or ranges(i) = "" Or postals(i) = "" Or names(i) = "" Then
            Notify dests(i) & U("0020306E533A520630DE30B930BF8A2D5B9A304C4E0D8DB3305730663044307E3059300263A1756A305730663044307E305B30933002"), True
            Exit Sub
        End If
        total = total + qtys(i)
    Next i
    If total > 50 Then Notify U("54088A08679A6570306F00350030679A307E3067306B30573066304F3060305530443002"), True: Exit Sub
    priVal = CDbl(nextPri): nonVal = CDbl(nextNon)
    priCount = 0: nonCount = 0
    ReDim nums(0 To total - 1): ReDim payloads(0 To total - 1)
    ReDim bmpPaths(0 To total - 1): ReDim lblPri(0 To total - 1)
    ReDim lblCat(0 To total - 1): ReDim lblRange(0 To total - 1)
    ReDim lblPostal(0 To total - 1): ReDim lblName(0 To total - 1)
    ReDim lblDest(0 To total - 1)
    idx = 0
    For i = 0 To jobCount - 1
        For j = 1 To qtys(i)
            If jobPri(i) = U("512A5148") Then
                curVal = priVal + priCount: priCount = priCount + 1
                If curVal > 26059999999# Then
                    Notify U("512A5148306E756A53F7304C0032003600300035306E7BC456F230928D853048307E30593002"), True: Exit Sub
                End If
            Else
                curVal = nonVal + nonCount: nonCount = nonCount + 1
                If curVal > 26109999999# Then
                    Notify U("975E512A5148306E756A53F7304C0032003600310030306E7BC456F230928D853048307E30593002"), True: Exit Sub
                End If
            End If
            nums(idx) = Format$(curVal, "0")
            Do While Len(nums(idx)) < 11: nums(idx) = "0" & nums(idx): Loop
            payloads(idx) = Replace(Replace(tmpls(i), "{CODE}", codes(i)), "{NUMBER}", nums(idx))
            lblPri(idx) = jobPri(i): lblCat(idx) = cats(i): lblRange(idx) = ranges(i)
            lblPostal(idx) = postals(i): lblName(idx) = names(i): lblDest(idx) = dests(i)
            idx = idx + 1
        Next j
    Next i
    mStage = "duplicate"
    If HasDuplicate(nums, total, errMsg) Then Notify errMsg, True: Exit Sub
    Application.ScreenUpdating = False
    mStage = "bmp"
    For i = 0 To total - 1
        bmpPaths(i) = MakeQrBmp(payloads(i), nums(i), errMsg)
        ' If the BMP file cannot be written, DrawLabel falls back to shapes.
    Next i
    mStage = "draw"
    Set wsPrint = ThisWorkbook.Worksheets(U("53705237"))
    DrawPrintSheet wsPrint, lblPri, lblCat, lblRange, lblPostal, lblName, _
        nums, bmpPaths, payloads, total, singleRotated
    mStage = "ledger"
    AppendLedgerMulti lblDest, lblPri, nums, payloads, total
    ' Remember the single label for rotated printing (no re-issue).
    If singleRotated And total = 1 Then
        ws.Range("Z2").Value = lblPri(0)
        ws.Range("Z3").Value = lblCat(0)
        ws.Range("Z4").Value = lblRange(0)
        ws.Range("Z5").Value = lblPostal(0)
        ws.Range("Z6").Value = lblName(0)
        ws.Range("Z7").NumberFormat = "@"
        ws.Range("Z7").Value = nums(0)
        ws.Range("Z8").Value = payloads(0)
    Else
        ws.Range("Z2:Z8").ClearContents
    End If
    ws.Range("B7").NumberFormat = "@"
    ws.Range("B7").Value = Format$(priVal + priCount, "0")
    ws.Range("B8").NumberFormat = "@"
    ws.Range("B8").Value = Format$(nonVal + nonCount, "0")
    summary = U("4F5C62103057307E3057305F003A002054088A08") & total & U("679AFF08512A5148") & priCount & _
        U("679A30FB975E512A5148") & nonCount & U("679AFF09")
    SetStatus summary
    mStage = "save"
    If ThisWorkbook.Path <> "" Then ThisWorkbook.Save
    Application.ScreenUpdating = True
    For i = 0 To total - 1
        If bmpPaths(i) <> "" Then
            On Error Resume Next: Kill bmpPaths(i): On Error GoTo EH
        End If
    Next i
    If doPreview And singleRotated Then
        ' Vertical preview only; print via the PrintOneRotated button.
        wsPrint.Activate
        wsPrint.Range("A1").Select
    ElseIf doPreview Then
        wsPrint.Activate
        On Error Resume Next
        wsPrint.PrintPreview
        On Error GoTo 0
    ElseIf Not mSilent Then
        MsgBox summary & vbCrLf & U("5370523730B730FC30C8309278BA8A8D30573066304F3060305530443002"), _
            vbInformation, U("30E130F330B34F5C6210")
    End If
    Exit Sub
EH:
    On Error Resume Next
    Application.ScreenUpdating = True
    Notify U("30A830E930FC304C767A751F3057307E3057305F300253F05E3330686B21756A53F7309278BA8A8D30573066304F3060305530443002") & vbCrLf & mStage & " / " & Err.Number & " / " & Error(Err.Number), True
End Sub
Private Sub LookupDest(ByVal dest As String, _
    ByRef found As Boolean, ByRef usable As Boolean, ByRef pri As String, _
    ByRef code As String, ByRef tmpl As String, ByRef catText As String, _
    ByRef rangeText As String, ByRef postal As String, ByRef printName As String)
    Dim ws As Object, r As Long, lastRow As Long
    Set ws = ThisWorkbook.Worksheets(U("533A520630DE30B930BF"))
    lastRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    found = False: usable = False
    For r = 2 To lastRow
        If Trim$(CStr(ws.Cells(r, 1).Value)) = dest Then
            found = True
            usable = (Trim$(CStr(ws.Cells(r, 2).Value)) = U("4F7F752853EF"))
            pri = Trim$(CStr(ws.Cells(r, 3).Value))
            code = Trim$(CStr(ws.Cells(r, 4).Value))
            tmpl = Trim$(CStr(ws.Cells(r, 5).Value))
            catText = Trim$(CStr(ws.Cells(r, 6).Value))
            rangeText = Trim$(CStr(ws.Cells(r, 7).Value))
            postal = Trim$(CStr(ws.Cells(r, 8).Value))
            printName = Trim$(CStr(ws.Cells(r, 9).Value))
            Exit Sub
        End If
    Next r
End Sub

Private Function HasDuplicate(ByRef nums() As String, ByVal qty As Long, _
    ByRef errMsg As String) As Boolean
    Dim ws As Object, lastRow As Long, r As Long, i As Long, v As String
    Set ws = ThisWorkbook.Worksheets(U("767A756A53F05E33"))
    lastRow = ws.Cells(ws.Rows.Count, 2).End(-4162).Row
    For r = 2 To lastRow
        v = Trim$(CStr(ws.Cells(r, 2).Value))
        For i = 0 To qty - 1
            If v = nums(i) Then
                errMsg = U("756A53F70020") & " " & nums(i) & U("0020306F767A756A53F05E33306B65E2306B3042308A307E30593002518D767A884C309296323050305F3081505C6B623057307E3057305F30026B21306B4F7F3046756A53F7309278BA8A8D30573066304F3060305530443002")
                HasDuplicate = True
                Exit Function
            End If
        Next i
    Next r
End Function

Private Sub AppendLedgerMulti(ByRef dests() As String, ByRef pris() As String, _
    ByRef nums() As String, ByRef payloads() As String, ByVal qty As Long)
    Dim ws As Object, r As Long, i As Long
    Set ws = ThisWorkbook.Worksheets(U("767A756A53F05E33"))
    r = ws.Cells(ws.Rows.Count, 2).End(-4162).Row + 1
    If r < 2 Then r = 2
    For i = 0 To qty - 1
        ws.Cells(r, 1).Value = Now
        ws.Cells(r, 1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
        ws.Cells(r, 2).NumberFormat = "@"
        ws.Cells(r, 2).Value = nums(i)
        ws.Cells(r, 3).Value = dests(i)
        ws.Cells(r, 4).Value = pris(i)
        ws.Cells(r, 5).Value = payloads(i)
        ws.Cells(r, 6).Value = U("30DE30AF30ED4F5C6210")
        r = r + 1
    Next i
End Sub

Private Function TempFolder() As String
    Dim p As String
    p = Environ$("TEMP")
    If p = "" Then p = Environ$("TMP")
    If p = "" Then p = ThisWorkbook.Path
    If p = "" Then p = "/tmp"
    If Right$(p, 1) <> "\" And Right$(p, 1) <> "/" Then
        If InStr(p, "\") > 0 Then p = p & "\" Else p = p & "/"
    End If
    TempFolder = p
End Function

Private Sub StyleCell(ByVal rng As Object, ByVal fontName As String, _
    ByVal fontSize As Double, ByVal bold As Boolean, ByVal hAlign As Long)
    rng.Font.Name = fontName
    On Error Resume Next
    rng.Font.NameFarEast = fontName
    On Error GoTo 0
    rng.Font.Size = fontSize
    rng.Font.Bold = bold
    rng.HorizontalAlignment = hAlign
    rng.VerticalAlignment = -4108
End Sub

Private Sub SetupLabelGrid(ByVal ws As Object, ByVal pages As Long, _
    Optional ByVal wide As Boolean = False)
    Dim p As Long, i As Long, heights As Variant
    mStage = "draw:cols"
    For i = 1 To 13
        If i = 7 Then
            ws.Columns(i).ColumnWidth = 3.5
        ElseIf wide Then
            ' Wider grid so the rotated label fills the A4 landscape page.
            ws.Columns(i).ColumnWidth = 12.7
        Else
            ws.Columns(i).ColumnWidth = 11.5
        End If
    Next i
    mStage = "draw:rows"
    heights = Array(32, 56, 56, 80, 62, 110, 110, 24, 8, 38, 1)
    For p = 0 To pages - 1
        For i = 0 To 10
            ws.Rows(p * 11 + i + 1).RowHeight = heights(i)
        Next i
    Next p
    mStage = "draw:pagesetup"
    On Error Resume Next
    With ws.PageSetup
        .Orientation = 2
        .PaperSize = 9
        .FitToPage = True
        .FitToWidth = 1
        .FitToHeight = pages
        .LeftMargin = 0.15: .RightMargin = 0.15
        .TopMargin = 0.15: .BottomMargin = 0.15
        .HeaderMargin = 0: .FooterMargin = 0
        .CenterHorizontally = True
        .PrintArea = "A1:M" & (pages * 11)
    End With
    On Error GoTo 0
    mStage = "draw:breaks"
    On Error Resume Next
    ws.HPageBreaks.ResetAll
    For p = 1 To pages - 1
        ws.HPageBreaks.Add ws.Rows(p * 11 + 1)
    Next p
    On Error GoTo 0
End Sub

Private Sub DrawPrintSheet(ByVal ws As Object, ByRef pris() As String, _
    ByRef cats() As String, ByRef ranges() As String, ByRef postals() As String, _
    ByRef printNames() As String, ByRef nums() As String, _
    ByRef bmpPaths() As String, ByRef payloads() As String, ByVal qty As Long, _
    Optional ByVal singleRotated As Boolean = False)
    Dim pages As Long, p As Long, idx As Long, i As Long
    Dim heights As Variant
    pages = (qty + 1) \ 2
    mStage = "draw:clear"
    On Error Resume Next
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    ws.Cells.UnMerge
    ws.Cells.Clear
    On Error GoTo 0
    SetupLabelGrid ws, pages
    mStage = "draw:labels"
    If singleRotated And qty = 1 Then
        ' Vertical preview (centred). Printing is rotated full-page via
        ' PrintOneRotated; no cut line here.
        DrawLabel ws, 1, 4, pris(0), cats(0), ranges(0), postals(0), _
            printNames(0), nums(0), bmpPaths(0), payloads(0)
        ws.Rows(12).RowHeight = 40
        AddButton ws, "D12", U("4E00679A53705237FF086A2A5411304D75287D193044306330713044FF09"), _
            "PrintOneRotated", RGB(44, 160, 44)
        PutMerged ws, "A13:M13", U("30D730EC30D330E530FC306F7E268868793A30673059300253705237306F4E0B306E300C4E00679A53705237300D30DC30BF30F3306730016A2A5411304D75287D193044306330713044306B56DE8EE23057306651FA307E3059FF08756A53F7306F9032307F307E305B3093FF093002"), 11, False
        Exit Sub
    End If
    For idx = 0 To qty - 1
        DrawLabel ws, (idx \ 2) * 11 + 1, IIf(idx Mod 2 = 0, 1, 8), _
            pris(idx), cats(idx), ranges(idx), postals(idx), printNames(idx), _
            nums(idx), bmpPaths(idx), payloads(idx)
    Next idx
    mStage = "draw:cutline"
    For p = 0 To pages - 1
        DrawCutLine ws, p * 11 + 1
    Next p
End Sub

Private Sub DrawCutLine(ByVal ws As Object, ByVal baseRow As Long)
    Dim i As Long, rng As Object, s As String
    For i = 0 To 10
        Set rng = ws.Cells(baseRow + i, 7)
        If i = 0 Then s = U("2702") & vbLf & U("2506") & vbLf & U("2506") & vbLf & U("2506") _
            Else s = U("2506") & vbLf & U("2506") & vbLf & U("2506")
        rng.Value = s
        StyleCell rng, "Yu Gothic", 12, False, -4108
        rng.Font.Color = RGB(102, 102, 102)
        rng.WrapText = True
        rng.VerticalAlignment = -4160
    Next i
End Sub

Private Sub DrawLabel(ByVal ws As Object, ByVal baseRow As Long, _
    ByVal baseCol As Long, ByVal pri As String, ByVal catText As String, _
    ByVal rangeText As String, ByVal postal As String, _
    ByVal printName As String, ByVal num As String, _
    ByVal bmpPath As String, ByVal payload As String)
    Dim rng As Object, shp As Object
    Dim lblLeft As Double, lblTop As Double, lblW As Double, hdrH As Double
    Dim qrSize As Double, qrLeft As Double, qrTop As Double
    Dim fontMain As String, catSize As Double, rangeSize As Double
    fontMain = "BIZ UDPGothic"
    mStage = "label:geom"
    lblLeft = ws.Cells(baseRow, baseCol).Left
    lblTop = ws.Cells(baseRow, baseCol).Top
    lblW = ws.Range(ws.Cells(baseRow, baseCol), ws.Cells(baseRow, baseCol + 5)).Width
    ' black band: origin (left) / destination (right)
    mStage = "label:band"
    Set shp = ws.Shapes.AddShape(1, lblLeft, lblTop, lblW, ws.Rows(baseRow).RowHeight)
    shp.Fill.ForeColor.RGB = RGB(0, 0, 0)
    shp.Line.Visible = 0
    AddTextShape ws, lblLeft + 10, lblTop, lblW * 0.6, ws.Rows(baseRow).RowHeight, _
        U("3064304F30704F5C696D6240"), fontMain, 20, True, RGB(255, 255, 255), 1
    AddTextShape ws, lblLeft + lblW * 0.7, lblTop, lblW * 0.3 - 10, _
        ws.Rows(baseRow).RowHeight, U("884C5148"), fontMain, 20, True, RGB(255, 255, 255), 3
    ' category name
    mStage = "label:category"
    If Len(catText) >= 6 Then catSize = 44 Else catSize = 52
    AddTextShape ws, lblLeft, ws.Cells(baseRow + 1, baseCol).Top, lblW, _
        ws.Rows(baseRow + 1).RowHeight, catText, fontMain, catSize, True, RGB(0, 0, 0), 2
    ' postal range: white on black
    mStage = "label:range"
    Set shp = ws.Shapes.AddShape(1, lblLeft, ws.Cells(baseRow + 2, baseCol).Top, _
        lblW, ws.Rows(baseRow + 2).RowHeight)
    shp.Fill.ForeColor.RGB = RGB(0, 0, 0)
    shp.Line.Visible = 0
    If Len(rangeText) > 12 Then
        rangeSize = 27
    ElseIf Len(rangeText) > 7 Then
        rangeSize = 36
    Else
        rangeSize = 44
    End If
    AddTextShape ws, lblLeft, ws.Cells(baseRow + 2, baseCol).Top, lblW, _
        ws.Rows(baseRow + 2).RowHeight, rangeText, fontMain, rangeSize, _
        True, RGB(255, 255, 255), 2
    ' circled mushou (left, white inside) + big cross (center)
    hdrH = ws.Rows(baseRow + 3).RowHeight
    mStage = "label:cross"
    Set shp = ws.Shapes.AddShape(1, lblLeft + lblW * 0.02, _
        ws.Cells(baseRow + 3, baseCol).Top + hdrH * 0.42 - 11, lblW * 0.96, 22)
    shp.Fill.ForeColor.RGB = RGB(0, 0, 0)
    shp.Line.Visible = 0
    mStage = "label:oval"
    Set shp = ws.Shapes.AddShape(9, lblLeft + lblW * 0.035, _
        ws.Cells(baseRow + 3, baseCol).Top + 8, lblW * 0.16, hdrH - 16)
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Line.ForeColor.RGB = RGB(0, 0, 0)
    shp.Line.Weight = 6
    Set shp = ws.Shapes.AddShape(1, lblLeft + lblW * 0.035, _
        ws.Cells(baseRow + 3, baseCol).Top + 12, lblW * 0.16, hdrH - 24)
    shp.Fill.Visible = 0
    shp.Line.Visible = 0
    With shp.TextFrame
        .Characters.Text = U("7121") & vbLf & U("8A3C")
        .Characters.Font.Name = fontMain
        .Characters.Font.Size = 24
        .Characters.Font.Bold = True
        On Error Resume Next
        .Characters.ParagraphFormat.Alignment = 2
        .HorizontalAlignment = -4108
        .VerticalAlignment = -4108
        On Error GoTo 0
    End With
    Set shp = ws.Shapes.AddShape(1, lblLeft + lblW * 0.455, _
        ws.Cells(baseRow + 3, baseCol).Top + 6, lblW * 0.09, hdrH - 12)
    shp.Fill.ForeColor.RGB = RGB(0, 0, 0)
    shp.Line.Visible = 0
    ' priority
    mStage = "label:priority"
    AddTextShape ws, lblLeft, ws.Cells(baseRow + 4, baseCol).Top, lblW, _
        ws.Rows(baseRow + 4).RowHeight, pri, fontMain, _
        IIf(pri = U("512A5148"), 66, 58), True, RGB(0, 0, 0), 2
    ' QR picture
    qrSize = lblW * 0.30
    qrLeft = lblLeft + (lblW - qrSize) / 2
    qrTop = ws.Cells(baseRow + 5, baseCol).Top + _
        (ws.Rows(baseRow + 5).RowHeight + ws.Rows(baseRow + 6).RowHeight - qrSize) / 2
    mStage = "label:qrpic"
    Set shp = Nothing
    On Error Resume Next
    If bmpPath <> "" Then Set shp = ws.Shapes.AddPicture(bmpPath, False, True, qrLeft, qrTop, qrSize, qrSize)
    If shp Is Nothing And bmpPath <> "" Then Set shp = ws.Shapes.AddPicture(bmpPath)
    If shp Is Nothing And bmpPath <> "" Then Set shp = ws.Shapes.AddPicture("file://" & bmpPath)
    If shp Is Nothing And bmpPath <> "" Then Set shp = ws.Pictures.Insert(bmpPath)
    On Error GoTo 0
    If shp Is Nothing Then
        DrawQrRuns ws, qrLeft, qrTop, qrSize, payload
    Else
        shp.Left = qrLeft
        shp.Top = qrTop
        shp.Width = qrSize
        shp.Height = qrSize
    End If
    ' number
    mStage = "label:number"
    Set rng = ws.Range(ws.Cells(baseRow + 7, baseCol), ws.Cells(baseRow + 7, baseCol + 5))
    rng.Merge: rng.NumberFormat = "@": rng.Value = num & "    "
    StyleCell rng, "Consolas", 16, False, -4152
    ' thick line
    Set rng = ws.Range(ws.Cells(baseRow + 8, baseCol), ws.Cells(baseRow + 8, baseCol + 5))
    rng.Interior.Color = RGB(0, 0, 0)
    ' pallet + postal code + destination
    mStage = "label:bottom"
    Set rng = ws.Range(ws.Cells(baseRow + 9, baseCol), ws.Cells(baseRow + 9, baseCol + 1))
    rng.Merge
    rng.Interior.Color = RGB(0, 0, 0)
    AddTextShape ws, lblLeft, ws.Cells(baseRow + 9, baseCol).Top, _
        ws.Range(ws.Cells(baseRow + 9, baseCol), ws.Cells(baseRow + 9, baseCol + 1)).Width, _
        ws.Rows(baseRow + 9).RowHeight, U("30D130EC30C330C8"), fontMain, 18, True, RGB(255, 255, 255), 2
    AddTextShape ws, ws.Cells(baseRow + 9, baseCol + 2).Left, _
        ws.Cells(baseRow + 9, baseCol).Top, _
        ws.Range(ws.Cells(baseRow + 9, baseCol + 2), ws.Cells(baseRow + 9, baseCol + 4)).Width, _
        ws.Rows(baseRow + 9).RowHeight, postal, fontMain, 26, True, RGB(0, 0, 0), 2
    AddTextShape ws, ws.Cells(baseRow + 9, baseCol + 5).Left, _
        ws.Cells(baseRow + 9, baseCol).Top, _
        ws.Cells(baseRow + 9, baseCol + 5).Width, _
        ws.Rows(baseRow + 9).RowHeight, printName, fontMain, 20, True, RGB(0, 0, 0), 2
    ' outer border
    Set rng = ws.Range(ws.Cells(baseRow, baseCol), ws.Cells(baseRow + 10, baseCol + 5))
    On Error Resume Next
    rng.Borders(7).LineStyle = 1: rng.Borders(7).Weight = -4138
    rng.Borders(8).LineStyle = 1: rng.Borders(8).Weight = -4138
    rng.Borders(9).LineStyle = 1: rng.Borders(9).Weight = -4138
    rng.Borders(10).LineStyle = 1: rng.Borders(10).Weight = -4138
    On Error GoTo 0
End Sub

Private Sub RotRect(ByVal lx As Double, ByVal ly As Double, _
    ByVal w As Double, ByVal h As Double, _
    ByRef px As Double, ByRef py As Double, _
    ByRef pw As Double, ByRef ph As Double)
    ' Label-local rect (lx, ly, w, h) -> page rect, rotated 90 degrees
    ' clockwise so the label top points right (same as the web version).
    px = mRotX0 + (mRotH0 - (ly + h)) * mRotS
    py = mRotY0 + lx * mRotS
    pw = h * mRotS
    ph = w * mRotS
End Sub

Private Sub AddShapeRotated(ByVal ws As Object, ByVal shapeType As Long, _
    ByVal lx As Double, ByVal ly As Double, _
    ByVal w As Double, ByVal h As Double, _
    ByVal fillRgb As Long, ByVal lineRgb As Long, _
    ByVal lineWeight As Double)
    ' fillRgb = -1: no fill. lineWeight = 0: no outline.
    Dim shp As Object
    Dim px As Double, py As Double, pw As Double, ph As Double
    RotRect lx, ly, w, h, px, py, pw, ph
    Set shp = ws.Shapes.AddShape(shapeType, px, py, pw, ph)
    If fillRgb < 0 Then shp.Fill.Visible = 0 Else shp.Fill.ForeColor.RGB = fillRgb
    If lineWeight <= 0 Then
        shp.Line.Visible = 0
    Else
        shp.Line.ForeColor.RGB = lineRgb
        shp.Line.Weight = lineWeight
    End If
End Sub

Private Sub AddTextShapeRotated(ByVal ws As Object, ByVal lx As Double, _
    ByVal ly As Double, ByVal w As Double, ByVal h As Double, _
    ByVal text As String, ByVal fontName As String, _
    ByVal fontSize As Double, ByVal bold As Boolean, _
    ByVal colorRgb As Long, ByVal paraAlign As Long)
    Dim shp As Object
    Dim px As Double, py As Double, pw As Double, ph As Double
    Dim cx As Double, cy As Double
    RotRect lx, ly, w, h, px, py, pw, ph
    cx = px + pw / 2: cy = py + ph / 2
    Set shp = ws.Shapes.AddShape(1, px, py, w * mRotS, h * mRotS)
    shp.Fill.Visible = 0
    shp.Line.Visible = 0
    With shp.TextFrame
        .Characters.Text = text
        .Characters.Font.Name = fontName
        .Characters.Font.Size = fontSize
        .Characters.Font.Bold = bold
        .Characters.Font.Color = colorRgb
        On Error Resume Next
        .Characters.Font.NameFarEast = fontName
        .Characters.ParagraphFormat.Alignment = paraAlign
        .HorizontalAlignment = -4108
        .VerticalAlignment = -4108
        .MarginLeft = 0: .MarginRight = 0
        .MarginTop = 0: .MarginBottom = 0
        On Error GoTo 0
    End With
    shp.Rotation = 90
    ' Rotation is about the shape centre. Shift by the centre delta so the
    ' result does not depend on how Left/Top/Width/Height treat rotation.
    shp.Left = shp.Left + (cx - (shp.Left + shp.Width / 2))
    shp.Top = shp.Top + (cy - (shp.Top + shp.Height / 2))
End Sub

Private Sub DrawLabelRotated(ByVal ws As Object, ByVal pri As String, _
    ByVal catText As String, ByVal rangeText As String, _
    ByVal postal As String, ByVal printName As String, _
    ByVal num As String, ByVal bmpPath As String, ByVal payload As String)
    Dim shp As Object
    Dim lblW As Double, gridW As Double, gridH As Double, s As Double
    Dim fontMain As String, catSize As Double, rangeSize As Double
    Dim qrSize As Double, qrLx As Double, qrLy As Double
    Dim px As Double, py As Double, pw As Double, ph As Double
    fontMain = "BIZ UDPGothic"
    mStage = "single:geom"
    ' Same local geometry as one label of the two-up sheet (6 columns wide;
    ' row heights 32/56/56/80/62/110/110/24/8/38/1 = 577pt tall), scaled
    ' up and rotated 90 degrees clockwise to fill the A4 landscape page.
    ' Local y offsets: band 0, category 32, range 88, cross 144,
    ' priority 224, QR rows 286-506, number 506, thick line 530, bottom 538.
    lblW = ws.Range(ws.Cells(1, 1), ws.Cells(1, 6)).Width
    gridW = ws.Range(ws.Cells(1, 1), ws.Cells(1, 13)).Width
    gridH = ws.Range(ws.Cells(1, 1), ws.Cells(11, 1)).Height
    mRotH0 = 577
    s = gridW / mRotH0
    If lblW * s > gridH Then s = gridH / lblW
    s = s * 0.97  ' small margin so the border is not clipped when printed
    mRotS = s
    mRotX0 = ws.Cells(1, 1).Left + (gridW - mRotH0 * s) / 2
    mRotY0 = ws.Cells(1, 1).Top + (gridH - lblW * s) / 2
    ' black band: origin (left) / destination (right)
    mStage = "single:band"
    AddShapeRotated ws, 1, 0, 0, lblW, 32, RGB(0, 0, 0), 0, 0
    AddTextShapeRotated ws, 10, 0, lblW * 0.6, 32, _
        U("3064304F30704F5C696D6240"), fontMain, 20 * s, True, RGB(255, 255, 255), 1
    AddTextShapeRotated ws, lblW * 0.7, 0, lblW * 0.3 - 10, 32, _
        U("884C5148"), fontMain, 20 * s, True, RGB(255, 255, 255), 3
    ' category name
    mStage = "single:category"
    If Len(catText) >= 6 Then catSize = 44 Else catSize = 52
    AddTextShapeRotated ws, 0, 32, lblW, 56, catText, fontMain, _
        catSize * s, True, RGB(0, 0, 0), 2
    ' postal range: white on black
    mStage = "single:range"
    AddShapeRotated ws, 1, 0, 88, lblW, 56, RGB(0, 0, 0), 0, 0
    If Len(rangeText) > 12 Then
        rangeSize = 27
    ElseIf Len(rangeText) > 7 Then
        rangeSize = 36
    Else
        rangeSize = 44
    End If
    AddTextShapeRotated ws, 0, 88, lblW, 56, rangeText, fontMain, _
        rangeSize * s, True, RGB(255, 255, 255), 2
    ' circled mushou (left, white inside) + big cross (center)
    mStage = "single:cross"
    AddShapeRotated ws, 1, lblW * 0.02, 144 + 80 * 0.42 - 11, _
        lblW * 0.96, 22, RGB(0, 0, 0), 0, 0
    mStage = "single:oval"
    AddShapeRotated ws, 9, lblW * 0.035, 152, lblW * 0.16, 64, _
        RGB(255, 255, 255), RGB(0, 0, 0), 6 * s
    AddTextShapeRotated ws, lblW * 0.035, 156, lblW * 0.16, 56, _
        U("7121") & vbLf & U("8A3C"), fontMain, 24 * s, True, RGB(0, 0, 0), 2
    AddShapeRotated ws, 1, lblW * 0.455, 150, lblW * 0.09, 68, _
        RGB(0, 0, 0), 0, 0
    ' priority
    mStage = "single:priority"
    AddTextShapeRotated ws, 0, 224, lblW, 62, pri, fontMain, _
        IIf(pri = U("512A5148"), 66, 58) * s, True, RGB(0, 0, 0), 2
    ' QR picture (square, so rotation keeps its page rect)
    qrSize = lblW * 0.3
    qrLx = (lblW - qrSize) / 2
    qrLy = 286 + (220 - qrSize) / 2
    RotRect qrLx, qrLy, qrSize, qrSize, px, py, pw, ph
    mStage = "single:qrpic"
    Set shp = Nothing
    On Error Resume Next
    If bmpPath <> "" Then Set shp = ws.Shapes.AddPicture(bmpPath, False, True, px, py, pw, ph)
    If shp Is Nothing And bmpPath <> "" Then Set shp = ws.Shapes.AddPicture(bmpPath)
    If shp Is Nothing And bmpPath <> "" Then Set shp = ws.Shapes.AddPicture("file://" & bmpPath)
    If shp Is Nothing And bmpPath <> "" Then Set shp = ws.Pictures.Insert(bmpPath)
    On Error GoTo 0
    If shp Is Nothing Then
        DrawQrRunsRotated ws, qrLx, qrLy, qrSize, payload
    Else
        shp.Left = px
        shp.Top = py
        shp.Width = pw
        shp.Height = ph
        shp.Rotation = 90
    End If
    ' number, centred below the QR in label orientation
    mStage = "single:number"
    AddTextShapeRotated ws, 0, 506, lblW, 24, num, "Consolas", _
        16 * s, False, RGB(0, 0, 0), 2
    ' thick line
    AddShapeRotated ws, 1, 0, 530, lblW, 8, RGB(0, 0, 0), 0, 0
    ' bottom row: pallet + postal code + destination (fixed sender)
    mStage = "single:bottom"
    AddShapeRotated ws, 1, 0, 538, lblW / 3, 38, RGB(0, 0, 0), 0, 0
    AddTextShapeRotated ws, 0, 538, lblW / 3, 38, _
        U("30D130EC30C330C8"), fontMain, 18 * s, True, RGB(255, 255, 255), 2
    AddTextShapeRotated ws, lblW / 3, 538, lblW / 2, 38, postal, _
        fontMain, 26 * s, True, RGB(0, 0, 0), 2
    AddTextShapeRotated ws, lblW * 5 / 6, 538, lblW / 6, 38, printName, _
        fontMain, 20 * s, True, RGB(0, 0, 0), 2
    ' outer border
    AddShapeRotated ws, 1, 0, 0, lblW, 577, -1, RGB(0, 0, 0), 3
End Sub

Private Sub DrawQrRuns(ByVal ws As Object, ByVal leftPos As Double, _
    ByVal topPos As Double, ByVal qrSize As Double, ByVal payload As String)
    Dim data() As Long, n As Long, errMsg As String
    Dim moduleSize As Double, x As Long, y As Long, runStart As Long
    Dim shp As Object
    mStage = "label:qrruns"
    If Not SjisBytes(payload, data, n, errMsg) Then Err.Raise 514, , errMsg
    If Not QrEncode(data, n) Then Err.Raise 514, , "QR encode failed"
    moduleSize = qrSize / (mQrSize + 8)
    For y = 0 To mQrSize - 1
        x = 0
        Do While x < mQrSize
            If mQrMod(y, x) = 1 Then
                runStart = x
                Do While x < mQrSize And mQrMod(y, x) = 1
                    x = x + 1
                Loop
                Set shp = ws.Shapes.AddShape(1, _
                    leftPos + (runStart + 4) * moduleSize, _
                    topPos + (y + 4) * moduleSize, _
                    (x - runStart) * moduleSize + 0.6, moduleSize + 0.6)
                shp.Fill.ForeColor.RGB = RGB(0, 0, 0)
                shp.Line.Visible = 0
            Else
                x = x + 1
            End If
        Loop
    Next y
End Sub

Private Sub DrawQrRunsRotated(ByVal ws As Object, ByVal qrLx As Double, _
    ByVal qrLy As Double, ByVal qrSize As Double, ByVal payload As String)
    ' Shape fallback for the QR in rotated single-label mode; qrLx/qrLy/
    ' qrSize are label-local, each run rect is mapped to the page.
    Dim data() As Long, n As Long, errMsg As String
    Dim moduleSize As Double, x As Long, y As Long, runStart As Long
    Dim shp As Object
    Dim px As Double, py As Double, pw As Double, ph As Double
    mStage = "single:qrruns"
    If Not SjisBytes(payload, data, n, errMsg) Then Err.Raise 514, , errMsg
    If Not QrEncode(data, n) Then Err.Raise 514, , "QR encode failed"
    moduleSize = qrSize / (mQrSize + 8)
    For y = 0 To mQrSize - 1
        x = 0
        Do While x < mQrSize
            If mQrMod(y, x) = 1 Then
                runStart = x
                Do While x < mQrSize And mQrMod(y, x) = 1
                    x = x + 1
                Loop
                RotRect qrLx + (runStart + 4) * moduleSize, _
                    qrLy + (y + 4) * moduleSize, _
                    (x - runStart) * moduleSize + 0.6, moduleSize + 0.6, _
                    px, py, pw, ph
                Set shp = ws.Shapes.AddShape(1, px, py, pw, ph)
                shp.Fill.ForeColor.RGB = RGB(0, 0, 0)
                shp.Line.Visible = 0
            Else
                x = x + 1
            End If
        Loop
    Next y
End Sub

Private Sub AddTextShape(ByVal ws As Object, ByVal leftPos As Double, _
    ByVal topPos As Double, ByVal w As Double, ByVal h As Double, _
    ByVal text As String, ByVal fontName As String, ByVal fontSize As Double, _
    ByVal bold As Boolean, ByVal colorRgb As Long, ByVal paraAlign As Long)
    Dim shp As Object
    Set shp = ws.Shapes.AddShape(1, leftPos, topPos, w, h)
    shp.Fill.Visible = 0
    shp.Line.Visible = 0
    With shp.TextFrame
        .Characters.Text = text
        .Characters.Font.Name = fontName
        .Characters.Font.Size = fontSize
        .Characters.Font.Bold = bold
        .Characters.Font.Color = colorRgb
        On Error Resume Next
        .Characters.Font.NameFarEast = fontName
        .Characters.ParagraphFormat.Alignment = paraAlign
        .HorizontalAlignment = -4108
        .VerticalAlignment = -4108
        .MarginLeft = 0: .MarginRight = 0
        .MarginTop = 0: .MarginBottom = 0
        On Error GoTo 0
    End With
End Sub

Private Function SjisMap() As String
    SjisMap = "|3000=8140||3005=8158||3041=829F||3042=82A0||3043=82A1||3044=82A2||3045=82A3||3046=82A4||3047=82A5||3048=82A6||3049=82A7||304A=82A8||304B=82A9||304C=82AA||304D=82AB||304E=82AC||304" _
        & "F=82AD||3050=82AE||3051=82AF||3052=82B0||3053=82B1||3054=82B2||3055=82B3||3056=82B4||3057=82B5||3058=82B6||3059=82B7||305A=82B8||305B=82B9||305C=82BA||305D=82BB||305E=82BC||305F=82" _
        & "BD||3060=82BE||3061=82BF||3062=82C0||3063=82C1||3064=82C2||3065=82C3||3066=82C4||3067=82C5||3068=82C6||3069=82C7||306A=82C8||306B=82C9||306C=82CA||306D=82CB||306E=82CC||306F=82CD||" _
        & "3070=82CE||3071=82CF||3072=82D0||3073=82D1||3074=82D2||3075=82D3||3076=82D4||3077=82D5||3078=82D6||3079=82D7||307A=82D8||307B=82D9||307C=82DA||307D=82DB||307E=82DC||307F=82DD||3080" _
        & "=82DE||3081=82DF||3082=82E0||3083=82E1||3084=82E2||3085=82E3||3086=82E4||3087=82E5||3088=82E6||3089=82E7||308A=82E8||308B=82E9||308C=82EA||308D=82EB||308E=82EC||308F=82ED||3090=82E" _
        & "E||3091=82EF||3092=82F0||3093=82F1||30A1=8340||30A2=8341||30A3=8342||30A4=8343||30A5=8344||30A6=8345||30A7=8346||30A8=8347||30A9=8348||30AA=8349||30AB=834A||30AC=834B||30AD=834C||3" _
        & "0AE=834D||30AF=834E||30B0=834F||30B1=8350||30B2=8351||30B3=8352||30B4=8353||30B5=8354||30B6=8355||30B7=8356||30B8=8357||30B9=8358||30BA=8359||30BB=835A||30BC=835B||30BD=835C||30BE=" _
        & "835D||30BF=835E||30C0=835F||30C1=8360||30C2=8361||30C3=8362||30C4=8363||30C5=8364||30C6=8365||30C7=8366||30C8=8367||30C9=8368||30CA=8369||30CB=836A||30CC=836B||30CD=836C||30CE=836D" _
        & "||30CF=836E||30D0=836F||30D1=8370||30D2=8371||30D3=8372||30D4=8373||30D5=8374||30D6=8375||30D7=8376||30D8=8377||30D9=8378||30DA=8379||30DB=837A||30DC=837B||30DD=837C||30DE=837D||30" _
        & "DF=837E||30E0=8380||30E1=8381||30E2=8382||30E3=8383||30E4=8384||30E5=8385||30E6=8386||30E7=8387||30E8=8388||30E9=8389||30EA=838A||30EB=838B||30EC=838C||30ED=838D||30EE=838E||30EF=8" _
        & "38F||30F0=8390||30F1=8391||30F2=8392||30F3=8393||30F4=8394||30F5=8395||30F6=8396||30FB=8145||30FC=815B||4E0A=8FE3||4E0B=89BA||4E2D=9286||4E5D=8BE3||4E88=975C||4EAC=8B9E||4F4E=92E1|" _
        & "|4F5C=8DEC||4F7F=8E67||4FBF=95D6||512A=9744||5148=90E6||5185=93E0||5186=897E||5199=8ECA||5206=95AA||524D=914F||52A0=89C1||5317=966B||5357=93EC||5370=88F3||53E4=8CC3||53EF=89C2||53F" _
        & "3=8945||53F7=8D86||571F=9379||5730=926E||57DF=88E6||5834=8FEA||5916=8A4F||591A=91BD||5927=91E5||592E=899B||5B57=8E9A||5B9A=92E8||5B9B=88B6||5C0F=8FAC||5C11=8FAD||5C40=8BC7||5C71=8E" _
        & "52||5CF6=9387||5DDD=90EC||5DDE=8F42||5DE6=8DB6||5E38=8FED||5E74=944E||5F8C=8CE3||614B=91D4||6240=8F8A||642D=938B||65B0=9056||65E5=93FA||6642=8E9E||6708=8C8E||6771=938C||679A=9687||" _
        & "696D=8BC6||6C96=89AB||6CB3=89CD||6D66=8959||6D77=8A43||7121=96B3||72B6=8FF3||7528=9770||7530=9363||756A=94D4||771F=905E||77ED=925A||78BA=8A6D||79D2=9562||7A7A=8BF3||7E04=93EA||822A" _
        & "=8D71||897F=90BC||8A3C=8FD8||8A8D=9446||8F09=8DDA||8FFD=92C7||901A=92CA||9053=93B9||90E8=9594||90F5=9758||9577=92B7||95A2=8AD6||975E=94F1||9AD8=8D82|"
End Function

Private Function SjisBytes(ByVal s As String, ByRef outBytes() As Long, _
    ByRef outCount As Long, ByRef errMsg As String) As Boolean
    Dim i As Long, cp As Long, key As String, pos As Long, map As String
    map = SjisMap()
    ReDim outBytes(0 To Len(s) * 2 + 1)
    outCount = 0
    For i = 1 To Len(s)
        cp = AscW(Mid$(s, i, 1))
        If cp < 0 Then cp = cp + 65536
        If cp < 128 Then
            outBytes(outCount) = cp: outCount = outCount + 1
        Else
            key = "|" & Right$("0000" & Hex$(cp), 4) & "="
            pos = InStr(map, key)
            If pos = 0 Then
                If Not SjisViaStream(s, outBytes, outCount) Then
                    errMsg = U("00530068006900660074005F004A00490053306B590963DB3067304D306A304465875B57304C3042308A307E3059300263A1756A305730663044307E305B30933002")
                    Exit Function
                End If
                SjisBytes = True
                Exit Function
            End If
            outBytes(outCount) = CLng("&H" & Mid$(map, pos + 6, 2))
            outBytes(outCount + 1) = CLng("&H" & Mid$(map, pos + 8, 2))
            outCount = outCount + 2
        End If
    Next i
    SjisBytes = True
End Function

Private Function SjisViaStream(ByVal s As String, ByRef outBytes() As Long, _
    ByRef outCount As Long) As Boolean
    Dim stm As Object, arr As Variant, i As Long
    On Error GoTo Fail
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "shift_jis"
    stm.Open
    stm.WriteText s
    stm.Position = 0
    stm.Type = 1
    arr = stm.Read
    stm.Close
    outCount = UBound(arr) - LBound(arr) + 1
    ReDim outBytes(0 To outCount - 1)
    For i = 0 To outCount - 1
        outBytes(i) = arr(LBound(arr) + i)
    Next i
    SjisViaStream = True
    Exit Function
Fail:
    SjisViaStream = False
End Function

Private Function MakeQrBmp(ByVal payload As String, ByVal num As String, _
    ByRef errMsg As String) As String
    Dim data() As Long, n As Long, path As String
    mStage = "sjis"
    If Not SjisBytes(payload, data, n, errMsg) Then Exit Function
    mStage = "qrencode"
    If Not QrEncode(data, n) Then
        errMsg = U("0051005230B330FC30C930924F5C62103067304D307E305B309330673057305FFF0830C730FC30BF304C95773059304E307E3059FF09300263A1756A305730663044307E305B30933002")
        Exit Function
    End If
    mStage = "tempfolder"
    path = TempFolder() & "menko_qr_" & num & ".bmp"
    mStage = "writebmp:" & path
    If Not WriteBmp(path) Then
        errMsg = U("00510052753B50CF30D530A130A430EB30924F5C62103067304D307E305B309330673057305F300263A1756A305730663044307E305B30933002")
        Exit Function
    End If
    MakeQrBmp = path
End Function

Private Sub PutLongLE(ByRef buf() As Byte, ByVal pos As Long, ByVal v As Long)
    buf(pos) = v And 255
    buf(pos + 1) = (v \ 256) And 255
    buf(pos + 2) = (v \ 65536) And 255
    buf(pos + 3) = (v \ 16777216) And 255
End Sub

Private Function WriteBmp(ByVal path As String) As Boolean
    Dim scale As Long, px As Long, rowBytes As Long, imgBytes As Long
    Dim buf() As Byte, x As Long, y As Long, mx As Long, my As Long
    Dim f As Integer, pos As Long
    On Error GoTo Fail
    scale = 12
    px = (mQrSize + 8) * scale
    rowBytes = ((px + 31) \ 32) * 4
    imgBytes = rowBytes * px
    ReDim buf(0 To 62 + imgBytes - 1)
    buf(0) = 66: buf(1) = 77
    PutLongLE buf, 2, 62 + imgBytes
    PutLongLE buf, 10, 62
    PutLongLE buf, 14, 40
    PutLongLE buf, 18, px
    PutLongLE buf, 22, px
    buf(26) = 1: buf(28) = 1
    PutLongLE buf, 34, imgBytes
    PutLongLE buf, 46, 2
    buf(54) = 255: buf(55) = 255: buf(56) = 255
    For y = 0 To px - 1
        my = (px - 1 - y) \ scale - 4
        For x = 0 To px - 1
            mx = x \ scale - 4
            If mx >= 0 And mx < mQrSize And my >= 0 And my < mQrSize Then
                If mQrMod(my, mx) = 1 Then
                    pos = 62 + y * rowBytes + x \ 8
                    buf(pos) = buf(pos) Or (128 \ (2 ^ (x Mod 8)))
                End If
            End If
        Next x
    Next y
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , buf
    Close #f
    WriteBmp = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    WriteBmp = False
End Function

' ---- QR encoder: byte mode, EC level M, versions 1-10 ----
Private Sub QrTable(ByVal v As Long, ByRef ecPerBlock As Long, _
    ByRef blockLens() As Long, ByRef numBlocks As Long)
    Dim spec As String, parts As Variant, i As Long
    Select Case v
        Case 1: ecPerBlock = 10: spec = "16"
        Case 2: ecPerBlock = 16: spec = "28"
        Case 3: ecPerBlock = 26: spec = "44"
        Case 4: ecPerBlock = 18: spec = "32,32"
        Case 5: ecPerBlock = 24: spec = "43,43"
        Case 6: ecPerBlock = 16: spec = "27,27,27,27"
        Case 7: ecPerBlock = 18: spec = "31,31,31,31"
        Case 8: ecPerBlock = 22: spec = "38,38,39,39"
        Case 9: ecPerBlock = 22: spec = "36,36,36,37,37"
        Case Else: ecPerBlock = 26: spec = "43,43,43,43,44"
    End Select
    parts = Split(spec, ",")
    numBlocks = UBound(parts) - LBound(parts) + 1
    ReDim blockLens(0 To numBlocks - 1)
    For i = 0 To numBlocks - 1
        blockLens(i) = CLng(parts(LBound(parts) + i))
    Next i
End Sub

Private Function QrDataCwCount(ByVal v As Long) As Long
    Dim ec As Long, lens() As Long, nb As Long, i As Long, total As Long
    QrTable v, ec, lens, nb
    For i = 0 To nb - 1: total = total + lens(i): Next i
    QrDataCwCount = total
End Function

Private Sub GfInit()
    Dim i As Long, x As Long
    x = 1
    For i = 0 To 254
        mExp(i) = x: mLog(x) = i
        x = x * 2
        If x >= 256 Then x = x Xor 285
    Next i
    For i = 255 To 511: mExp(i) = mExp(i - 255): Next i
End Sub

Private Function GfMul(ByVal a As Long, ByVal b As Long) As Long
    If a = 0 Or b = 0 Then GfMul = 0 Else GfMul = mExp(mLog(a) + mLog(b))
End Function

Private Sub RsDivisor(ByVal deg As Long, ByRef divArr() As Long)
    Dim i As Long, j As Long, root As Long
    ReDim divArr(0 To deg - 1)
    divArr(deg - 1) = 1
    root = 1
    For i = 0 To deg - 1
        For j = 0 To deg - 1
            divArr(j) = GfMul(divArr(j), root)
            If j + 1 < deg Then divArr(j) = divArr(j) Xor divArr(j + 1)
        Next j
        root = GfMul(root, 2)
    Next i
End Sub

Private Sub RsRemainder(ByRef data() As Long, ByVal dataStart As Long, _
    ByVal dataLen As Long, ByRef divArr() As Long, ByVal deg As Long, _
    ByRef outEc() As Long)
    Dim i As Long, j As Long, factor As Long
    ReDim outEc(0 To deg - 1)
    For i = 0 To dataLen - 1
        factor = data(dataStart + i) Xor outEc(0)
        For j = 0 To deg - 2: outEc(j) = outEc(j + 1): Next j
        outEc(deg - 1) = 0
        For j = 0 To deg - 1
            outEc(j) = outEc(j) Xor GfMul(divArr(j), factor)
        Next j
    Next i
End Sub

Private Function QrEncode(ByRef data() As Long, ByVal n As Long) As Boolean
    Dim v As Long, countBits As Long, capBits As Long
    Dim bits() As Long, bitLen As Long, i As Long, j As Long
    Dim dataCw() As Long, allCw() As Long, allCount As Long
    Dim ec As Long, lens() As Long, nb As Long, divArr() As Long
    Dim blockEc() As Long, ecStore() As Long, pos As Long, maxLen As Long
    Dim mask As Long, bestMask As Long, bestPen As Long, pen As Long
    Dim bestMod(0 To 56, 0 To 56) As Long
    mStage = "qr:gf"
    GfInit
    mStage = "qr:version"
    v = 0
    For i = 1 To 10
        countBits = IIf(i <= 9, 8, 16)
        If 4 + countBits + n * 8 <= QrDataCwCount(i) * 8 Then v = i: Exit For
    Next i
    If v = 0 Then Exit Function
    mStage = "qr:bits"
    capBits = QrDataCwCount(v) * 8
    ReDim bits(0 To capBits - 1)
    bitLen = 0
    AppendBits bits, bitLen, 4, 4
    AppendBits bits, bitLen, n, IIf(v <= 9, 8, 16)
    For i = 0 To n - 1: AppendBits bits, bitLen, data(i), 8: Next i
    j = capBits - bitLen: If j > 4 Then j = 4
    AppendBits bits, bitLen, 0, j
    Do While bitLen Mod 8 <> 0: AppendBits bits, bitLen, 0, 1: Loop
    i = 0
    Do While bitLen < capBits
        AppendBits bits, bitLen, IIf(i Mod 2 = 0, 236, 17), 8
        i = i + 1
    Loop
    mStage = "qr:datacw"
    ReDim dataCw(0 To QrDataCwCount(v) - 1)
    For i = 0 To UBound(dataCw)
        For j = 0 To 7
            dataCw(i) = dataCw(i) * 2 + bits(i * 8 + j)
        Next j
    Next i
    mStage = "qr:rs"
    QrTable v, ec, lens, nb
    RsDivisor ec, divArr
    ReDim ecStore(0 To nb * ec - 1)
    pos = 0: maxLen = 0
    For i = 0 To nb - 1
        RsRemainder dataCw, pos, lens(i), divArr, ec, blockEc
        For j = 0 To ec - 1: ecStore(i * ec + j) = blockEc(j): Next j
        pos = pos + lens(i)
        If lens(i) > maxLen Then maxLen = lens(i)
    Next i
    mStage = "qr:interleave"
    ReDim allCw(0 To QrDataCwCount(v) + nb * ec - 1)
    allCount = 0
    For j = 0 To maxLen - 1
        pos = 0
        For i = 0 To nb - 1
            If j < lens(i) Then
                allCw(allCount) = dataCw(pos + j): allCount = allCount + 1
            End If
            pos = pos + lens(i)
        Next i
    Next j
    For j = 0 To ec - 1
        For i = 0 To nb - 1
            allCw(allCount) = ecStore(i * ec + j): allCount = allCount + 1
        Next i
    Next j
    mStage = "qr:matrix"
    bestPen = -1: bestMask = 0
    For mask = 0 To 7
        QrBuildMatrix v, allCw, allCount, mask
        pen = QrPenalty()
        If bestPen < 0 Or pen < bestPen Then
            bestPen = pen: bestMask = mask
            For i = 0 To mQrSize - 1
                For j = 0 To mQrSize - 1: bestMod(i, j) = mQrMod(i, j): Next j
            Next i
        End If
    Next mask
    For i = 0 To mQrSize - 1
        For j = 0 To mQrSize - 1: mQrMod(i, j) = bestMod(i, j): Next j
    Next i
    QrEncode = True
End Function

Private Sub AppendBits(ByRef bits() As Long, ByRef bitLen As Long, _
    ByVal value As Long, ByVal count As Long)
    Dim i As Long
    For i = count - 1 To 0 Step -1
        bits(bitLen) = (value \ (2 ^ i)) Mod 2
        bitLen = bitLen + 1
    Next i
End Sub

Private Sub QrSetFn(ByVal x As Long, ByVal y As Long, ByVal val As Long)
    If x >= 0 And x < mQrSize And y >= 0 And y < mQrSize Then
        mQrMod(y, x) = val
        mQrFn(y, x) = True
    End If
End Sub

Private Sub QrDrawFormat(ByVal mask As Long)
    Dim remVal As Long, bits As Long, i As Long
    remVal = mask
    For i = 0 To 9
        remVal = (remVal * 2) Xor (IIf((remVal \ 512) Mod 2 = 1, 1335, 0))
    Next i
    bits = ((mask * 1024) + remVal) Xor 21522
    For i = 0 To 5: QrSetFn 8, i, (bits \ (2 ^ i)) Mod 2: Next i
    QrSetFn 8, 7, (bits \ 64) Mod 2
    QrSetFn 8, 8, (bits \ 128) Mod 2
    QrSetFn 7, 8, (bits \ 256) Mod 2
    For i = 9 To 14: QrSetFn 14 - i, 8, (bits \ (2 ^ i)) Mod 2: Next i
    For i = 0 To 7: QrSetFn mQrSize - 1 - i, 8, (bits \ (2 ^ i)) Mod 2: Next i
    For i = 8 To 14: QrSetFn 8, mQrSize - 15 + i, (bits \ (2 ^ i)) Mod 2: Next i
    QrSetFn 8, mQrSize - 8, 1
End Sub

Private Sub QrBuildMatrix(ByVal v As Long, ByRef allCw() As Long, _
    ByVal allCount As Long, ByVal mask As Long)
    Dim x As Long, y As Long, i As Long, j As Long, dx As Long, dy As Long
    Dim centers As Variant, nc As Long, dist As Long, remVal As Long, bits As Long
    Dim bitPos As Long, totalBits As Long, rightCol As Long, vert As Long
    Dim upward As Boolean, invert As Boolean
    mQrSize = v * 4 + 17
    For y = 0 To 56
        For x = 0 To 56
            mQrMod(y, x) = 0: mQrFn(y, x) = False
        Next x
    Next y
    mStage = "mx:timing"
    For i = 0 To mQrSize - 1
        QrSetFn 6, i, IIf(i Mod 2 = 0, 1, 0)
        QrSetFn i, 6, IIf(i Mod 2 = 0, 1, 0)
    Next i
    mStage = "mx:finder"
    For i = 0 To 2
        If i = 0 Then dx = 3: dy = 3
        If i = 1 Then dx = mQrSize - 4: dy = 3
        If i = 2 Then dx = 3: dy = mQrSize - 4
        For y = -4 To 4
            For x = -4 To 4
                dist = Abs(x): If Abs(y) > dist Then dist = Abs(y)
                QrSetFn dx + x, dy + y, IIf(dist <> 2 And dist <> 4, 1, 0)
            Next x
        Next y
    Next i
    mStage = "mx:alignsel"
    Select Case v
        Case 1: centers = Array(): nc = 0
        Case 2: centers = Array(6, 18): nc = 2
        Case 3: centers = Array(6, 22): nc = 2
        Case 4: centers = Array(6, 26): nc = 2
        Case 5: centers = Array(6, 30): nc = 2
        Case 6: centers = Array(6, 34): nc = 2
        Case 7: centers = Array(6, 22, 38): nc = 3
        Case 8: centers = Array(6, 24, 42): nc = 3
        Case 9: centers = Array(6, 26, 46): nc = 3
        Case Else: centers = Array(6, 28, 50): nc = 3
    End Select
    mStage = "mx:align"
    For i = 0 To nc - 1
        For j = 0 To nc - 1
            If Not ((i = 0 And j = 0) Or (i = 0 And j = nc - 1) Or (i = nc - 1 And j = 0)) Then
                For y = -2 To 2
                    For x = -2 To 2
                        dist = Abs(x): If Abs(y) > dist Then dist = Abs(y)
                        QrSetFn centers(i) + x, centers(j) + y, IIf(dist <> 1, 1, 0)
                    Next x
                Next y
            End If
        Next j
    Next i
    mStage = "mx:format0"
    QrDrawFormat 0
    If v >= 7 Then
        remVal = v
        For i = 0 To 11
            remVal = (remVal * 2) Xor (IIf((remVal \ 2048) Mod 2 = 1, 7973, 0))
        Next i
        bits = v * 4096 + remVal
        For i = 0 To 17
            QrSetFn mQrSize - 11 + (i Mod 3), i \ 3, (bits \ (2 ^ i)) Mod 2
            QrSetFn i \ 3, mQrSize - 11 + (i Mod 3), (bits \ (2 ^ i)) Mod 2
        Next i
    End If
    mStage = "mx:data"
    totalBits = allCount * 8
    If v >= 2 And v <= 6 Then totalBits = totalBits + 7
    bitPos = 0
    rightCol = mQrSize - 1
    Do While rightCol >= 1
        If rightCol = 6 Then rightCol = 5
        upward = (((rightCol + 1) \ 2) Mod 2 = 0)
        For vert = 0 To mQrSize - 1
            For j = 0 To 1
                x = rightCol - j
                If upward Then y = mQrSize - 1 - vert Else y = vert
                If Not mQrFn(y, x) Then
                    If bitPos < allCount * 8 Then
                        mQrMod(y, x) = (allCw(bitPos \ 8) \ (2 ^ (7 - (bitPos Mod 8)))) Mod 2
                    Else
                        mQrMod(y, x) = 0
                    End If
                    bitPos = bitPos + 1
                End If
            Next j
        Next vert
        rightCol = rightCol - 2
    Loop
    mStage = "mx:mask"
    For y = 0 To mQrSize - 1
        For x = 0 To mQrSize - 1
            If Not mQrFn(y, x) Then
                Select Case mask
                    Case 0: invert = ((x + y) Mod 2 = 0)
                    Case 1: invert = (y Mod 2 = 0)
                    Case 2: invert = (x Mod 3 = 0)
                    Case 3: invert = ((x + y) Mod 3 = 0)
                    Case 4: invert = ((x \ 3 + y \ 2) Mod 2 = 0)
                    Case 5: invert = ((x * y) Mod 2 + (x * y) Mod 3 = 0)
                    Case 6: invert = (((x * y) Mod 2 + (x * y) Mod 3) Mod 2 = 0)
                    Case Else: invert = (((x + y) Mod 2 + (x * y) Mod 3) Mod 2 = 0)
                End Select
                If invert Then mQrMod(y, x) = 1 - mQrMod(y, x)
            End If
        Next x
    Next y
    mStage = "mx:format"
    QrDrawFormat mask
End Sub

Private Function QrPenalty() As Long
    Dim score As Long, x As Long, y As Long, run As Long, black As Long
    Dim total As Long, k As Long, seg As String
    mStage = "penalty"
    For y = 0 To mQrSize - 1
        run = 1
        For x = 1 To mQrSize - 1
            If mQrMod(y, x) = mQrMod(y, x - 1) Then
                run = run + 1
            Else
                If run >= 5 Then score = score + run - 2
                run = 1
            End If
        Next x
        If run >= 5 Then score = score + run - 2
    Next y
    For x = 0 To mQrSize - 1
        run = 1
        For y = 1 To mQrSize - 1
            If mQrMod(y, x) = mQrMod(y - 1, x) Then
                run = run + 1
            Else
                If run >= 5 Then score = score + run - 2
                run = 1
            End If
        Next y
        If run >= 5 Then score = score + run - 2
    Next x
    For y = 0 To mQrSize - 2
        For x = 0 To mQrSize - 2
            If mQrMod(y, x) = mQrMod(y, x + 1) And _
               mQrMod(y, x) = mQrMod(y + 1, x) And _
               mQrMod(y, x) = mQrMod(y + 1, x + 1) Then score = score + 3
        Next x
    Next y
    For y = 0 To mQrSize - 1
        seg = ""
        For x = 0 To mQrSize - 1: seg = seg & mQrMod(y, x): Next x
        score = score + 40 * CountPattern(seg)
    Next y
    For x = 0 To mQrSize - 1
        seg = ""
        For y = 0 To mQrSize - 1: seg = seg & mQrMod(y, x): Next y
        score = score + 40 * CountPattern(seg)
    Next x
    For y = 0 To mQrSize - 1
        For x = 0 To mQrSize - 1: black = black + mQrMod(y, x): Next x
    Next y
    total = mQrSize * mQrSize
    k = -Int(-Abs(black * 20 - total * 10) / total) - 1
    If k < 0 Then k = 0
    QrPenalty = score + k * 10
End Function

Private Function CountPattern(ByVal seg As String) As Long
    Dim i As Long, c As Long
    For i = 1 To Len(seg) - 10
        If Mid$(seg, i, 11) = "10111010000" Or _
           Mid$(seg, i, 11) = "00001011101" Then c = c + 1
    Next i
    CountPattern = c
End Function

' ============================================================
' SETUP: run MenkoSetup once to build all sheets by code only.
' Japanese text is hex-escaped via U() so this file stays
' plain ASCII and pastes cleanly in any environment.
' ============================================================

Public Sub MenkoSetup()
    Dim wsOp As Object, wsPrint As Object, wsLedger As Object
    Dim wsMaster As Object, wsHelp As Object
    Dim nextPri As String, nextNon As String, hadOp As Boolean
    On Error GoTo EH
    hadOp = SheetExists(U("64CD4F5C"))
    If hadOp Then
        If MsgBox(U("64CD4F5C30B730FC30C8304C65E2306B3042308A307E305930024F5C308A76F43057307E3059304BFF1F") & vbCrLf & U("FF08767A756A53F05E3330686B21306B4F7F3046756A53F7306F4FDD63013057307E3059FF09"), vbYesNo + vbQuestion, U("5DEE7ACB30E130F330B3")) <> vbYes Then Exit Sub
        nextPri = Trim$(CStr(ThisWorkbook.Worksheets(U("64CD4F5C")).Range("B7").Value))
        nextNon = Trim$(CStr(ThisWorkbook.Worksheets(U("64CD4F5C")).Range("B8").Value))
    End If
    If Len(nextPri) <> 11 Then nextPri = "26050010000"
    If Len(nextNon) <> 11 Then nextNon = "26100020000"
    Application.ScreenUpdating = False
    Set wsOp = EnsureSheet(U("64CD4F5C"), True)
    Set wsPrint = EnsureSheet(U("53705237"), False)
    Set wsLedger = EnsureSheet(U("767A756A53F05E33"), False)
    Set wsMaster = EnsureSheet(U("533A520630DE30B930BF"), False)
    Set wsHelp = EnsureSheet(U("4F7F30440465"), False)
    BuildMaster wsMaster
    BuildLedger wsLedger
    BuildOp wsOp, nextPri, nextNon
    BuildHelp wsHelp
    ClearSheet wsPrint
    PutText wsPrint, "A1", U("64CD4F5C30B730FC30C8306E30DC30BF30F330674F5C62103059308B3068300130533053306B004100346A2A30FB5DE653F30032679AFF0F30DA30FC30B830678868793A3055308C307E30593002"), 11, False
    SetupPrintPage wsPrint, 1
    wsOp.Activate
    wsOp.Range("B4").Select
    Application.ScreenUpdating = True
    MsgBox U("905351774E005F0F30924F5C62103057307E3057305F3002") & vbCrLf & U("300C30D530A130A430EB2192540D524D30924ED8305130664FDD5B58300D3067300C0045007800630065006C30DE30AF30ED670952B930D630C330AFFF08002E0078006C0073006DFF09300D30683057") & _
        U("30664FDD5B5830573066304F3060305530443002") & vbCrLf & U("6B2156DE304B3089306F4FDD5B583057305F30D530A130A430EB3092958B304F3060305130674F7F3048307E30593002"), vbInformation, U("5DEE7ACB30E130F330B3")
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox U("30BB30C330C830A230C330D7306730A830E930FC304C767A751F3057307E3057305F003A0020") & Err.Number & " / " & Error(Err.Number), vbExclamation, U("5DEE7ACB30E130F330B3")
End Sub

Private Function SheetExists(ByVal nm As String) As Boolean
    Dim ws As Object
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nm Then SheetExists = True: Exit Function
    Next ws
End Function

Private Function EnsureSheet(ByVal nm As String, ByVal reuseFirst As Boolean) As Object
    Dim ws As Object
    If SheetExists(nm) Then
        Set EnsureSheet = ThisWorkbook.Worksheets(nm)
        Exit Function
    End If
    If reuseFirst And ThisWorkbook.Worksheets.Count = 1 Then
        Set ws = ThisWorkbook.Worksheets(1)
        On Error Resume Next
        ws.Name = nm
        On Error GoTo 0
        If ws.Name = nm Then Set EnsureSheet = ws: Exit Function
    End If
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = nm
    Set EnsureSheet = ws
End Function

Private Sub ClearSheet(ByVal ws As Object)
    Dim i As Long
    On Error Resume Next
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    ws.Cells.UnMerge
    ws.Cells.Clear
    ws.Cells.Validation.Delete
    On Error GoTo 0
End Sub

Private Sub PutText(ByVal ws As Object, ByVal addr As String, _
    ByVal text As String, ByVal fontSize As Double, ByVal bold As Boolean)
    With ws.Range(addr)
        .Value = text
        .Font.Name = "Yu Gothic"
        .Font.Size = fontSize
        .Font.Bold = bold
        .VerticalAlignment = -4108
    End With
End Sub

Private Sub PutMerged(ByVal ws As Object, ByVal addr As String, _
    ByVal text As String, ByVal fontSize As Double, ByVal bold As Boolean)
    ws.Range(addr).Merge
    PutText ws, Split(addr, ":")(0), text, fontSize, bold
    ws.Range(Split(addr, ":")(0)).WrapText = True
    ws.Range(Split(addr, ":")(0)).VerticalAlignment = -4160
End Sub

Private Sub AddButton(ByVal ws As Object, ByVal cellAddr As String, _
    ByVal caption As String, ByVal actionName As String, ByVal fillRgb As Long)
    Dim shp As Object, rng As Object
    Set rng = ws.Range(cellAddr)
    Set shp = ws.Shapes.AddShape(5, rng.Left, rng.Top + 2, 300, 34)
    shp.Fill.ForeColor.RGB = fillRgb
    shp.Line.ForeColor.RGB = RGB(90, 90, 90)
    shp.OnAction = actionName
    With shp.TextFrame
        .Characters.Text = caption
        .Characters.Font.Name = "Yu Gothic"
        .Characters.Font.Size = 14
        .Characters.Font.Bold = True
        .Characters.Font.Color = RGB(255, 255, 255)
        On Error Resume Next
        .Characters.ParagraphFormat.Alignment = 2
        .HorizontalAlignment = -4108
        .VerticalAlignment = -4108
        On Error GoTo 0
    End With
End Sub

Private Sub SetupPrintPage(ByVal ws As Object, ByVal pages As Long)
    On Error Resume Next
    With ws.PageSetup
        .Orientation = 2
        .PaperSize = 9
        .FitToPage = True
        .FitToWidth = 1
        .FitToHeight = pages
        .LeftMargin = 0.15: .RightMargin = 0.15
        .TopMargin = 0.15: .BottomMargin = 0.15
        .HeaderMargin = 0: .FooterMargin = 0
        .CenterHorizontally = True
    End With
    On Error GoTo 0
End Sub

Private Sub BuildMaster(ByVal ws As Object)
    Dim widths As Variant, i As Long
    ClearSheet ws
    widths = Array(18, 10, 14, 10, 78, 16, 22, 16, 14, 44)
    For i = 1 To 10: ws.Columns(i).ColumnWidth = widths(i - 1): Next i
    PutText ws, "A1", U("533A52068868793A540D"), 11, True
    PutText ws, "B1", U("72B6614B"), 11, True
    PutText ws, "C1", U("512A5148533A5206FF0856FA5B9AFF09"), 11, True
    PutText ws, "D1", U("0051005230B330FC30C9"), 11, True
    PutText ws, "E1", U("0051005230C630F330D730EC30FC30C8FF08007B0043004F00440045007D30FB007B004E0055004D004200450052007D30927F6E63DBFF09"), 11, True
    PutText ws, "F1", U("533A5206540D53705B57"), 11, True
    PutText ws, "G1", U("7BC456F253705B57"), 11, True
    PutText ws, "H1", U("4E0B90E853705B5790F54FBF756A53F7"), 11, True
    PutText ws, "I1", U("4E0B90E853705B575B9B5148540D"), 11, True
    PutText ws, "J1", U("50998003"), 11, True
    ws.Cells(2, 1).NumberFormat = "@"
    PutText ws, "A2", U("512A5148573057DF"), 11, False
    ws.Cells(2, 2).NumberFormat = "@"
    PutText ws, "B2", U("4F7F752853EF"), 11, False
    ws.Cells(2, 3).NumberFormat = "@"
    PutText ws, "C2", U("512A5148"), 11, False
    ws.Cells(2, 4).NumberFormat = "@"
    PutText ws, "D2", "35", 11, False
    ws.Cells(2, 5).NumberFormat = "@"
    PutText ws, "E2", U("004600410041003A00300031002C00300034002C007B0043004F00440045007D002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064") & _
        U("304F4F5C696D002C3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C007B004E0055004D004200450052007D003B"), 11, False
    ws.Cells(2, 6).NumberFormat = "@"
    PutText ws, "F2", U("512A5148573057DF"), 11, False
    ws.Cells(2, 7).NumberFormat = "@"
    PutText ws, "G2", U("00330038301C00380032FF0F00390031301C00300039"), 11, False
    ws.Cells(2, 8).NumberFormat = "@"
    PutText ws, "H2", "306-8799", 11, False
    ws.Cells(2, 9).NumberFormat = "@"
    PutText ws, "I2", U("53E46CB35C40"), 11, False
    ws.Cells(2, 10).NumberFormat = "@"
    PutText ws, "J2", U("512A5148306F3053306E533A5206306030513002756A53F7306F0032003600300035002B00376841"), 11, False
    ws.Cells(3, 1).NumberFormat = "@"
    PutText ws, "A3", U("95A26771573057DF"), 11, False
    ws.Cells(3, 2).NumberFormat = "@"
    PutText ws, "B3", U("4F7F752853EF"), 11, False
    ws.Cells(3, 3).NumberFormat = "@"
    PutText ws, "C3", U("975E512A5148"), 11, False
    ws.Cells(3, 4).NumberFormat = "@"
    PutText ws, "D3", "36", 11, False
    ws.Cells(3, 5).NumberFormat = "@"
    PutText ws, "E3", U("004600410041003A00300031002C00300034002C007B0043004F00440045007D002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064") & _
        U("304F4F5C696D002C3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C007B004E0055004D004200450052007D003B"), 11, False
    ws.Cells(3, 6).NumberFormat = "@"
    PutText ws, "F3", U("95A26771573057DF"), 11, False
    ws.Cells(3, 7).NumberFormat = "@"
    PutText ws, "G3", U("00310039301C00330037"), 11, False
    ws.Cells(3, 8).NumberFormat = "@"
    PutText ws, "H3", "306-8799", 11, False
    ws.Cells(3, 9).NumberFormat = "@"
    PutText ws, "I3", U("53E46CB35C40"), 11, False
    ws.Cells(3, 10).NumberFormat = "@"
    PutText ws, "J3", U("756A53F7306F0032003600310030002B00376841"), 11, False
    ws.Cells(4, 1).NumberFormat = "@"
    PutText ws, "A4", U("65B067714EAC002000310030301C00310033"), 11, False
    ws.Cells(4, 2).NumberFormat = "@"
    PutText ws, "B4", U("4F7F752853EF"), 11, False
    ws.Cells(4, 3).NumberFormat = "@"
    PutText ws, "C4", U("975E512A5148"), 11, False
    ws.Cells(4, 4).NumberFormat = "@"
    PutText ws, "D4", "36", 11, False
    ws.Cells(4, 5).NumberFormat = "@"
    PutText ws, "E4", U("004600410041003A00300031002C00300034002C007B0043004F00440045007D002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064") & _
        U("304F4F5C696D002C3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C007B004E0055004D004200450052007D003B"), 11, False
    ws.Cells(4, 6).NumberFormat = "@"
    PutText ws, "F4", U("65B067714EAC"), 11, False
    ws.Cells(4, 7).NumberFormat = "@"
    PutText ws, "G4", U("00310030301C00310033"), 11, False
    ws.Cells(4, 8).NumberFormat = "@"
    PutText ws, "H4", "306-8799", 11, False
    ws.Cells(4, 9).NumberFormat = "@"
    PutText ws, "I4", U("53E46CB35C40"), 11, False
    ws.Cells(4, 10).NumberFormat = "@"
    PutText ws, "J4", U("756A53F7306F0032003600310030002B00376841"), 11, False
    ws.Cells(5, 1).NumberFormat = "@"
    PutText ws, "A5", U("65B067714EAC00200031003430FB00310035"), 11, False
    ws.Cells(5, 2).NumberFormat = "@"
    PutText ws, "B5", U("4F7F752853EF"), 11, False
    ws.Cells(5, 3).NumberFormat = "@"
    PutText ws, "C5", U("975E512A5148"), 11, False
    ws.Cells(5, 4).NumberFormat = "@"
    PutText ws, "D5", "36", 11, False
    ws.Cells(5, 5).NumberFormat = "@"
    PutText ws, "E5", U("004600410041003A00300031002C00300034002C007B0043004F00440045007D002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064") & _
        U("304F4F5C696D002C3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C007B004E0055004D004200450052007D003B"), 11, False
    ws.Cells(5, 6).NumberFormat = "@"
    PutText ws, "F5", U("65B067714EAC"), 11, False
    ws.Cells(5, 7).NumberFormat = "@"
    PutText ws, "G5", U("0031003430FB00310035"), 11, False
    ws.Cells(5, 8).NumberFormat = "@"
    PutText ws, "H5", "306-8799", 11, False
    ws.Cells(5, 9).NumberFormat = "@"
    PutText ws, "I5", U("53E46CB35C40"), 11, False
    ws.Cells(5, 10).NumberFormat = "@"
    PutText ws, "J5", U("756A53F7306F0032003600310030002B00376841"), 11, False
    ws.Cells(6, 1).NumberFormat = "@"
    PutText ws, "A6", U("67714EAC531790E8002000310036301C00310038"), 11, False
    ws.Cells(6, 2).NumberFormat = "@"
    PutText ws, "B6", U("4F7F752853EF"), 11, False
    ws.Cells(6, 3).NumberFormat = "@"
    PutText ws, "C6", U("975E512A5148"), 11, False
    ws.Cells(6, 4).NumberFormat = "@"
    PutText ws, "D6", "36", 11, False
    ws.Cells(6, 5).NumberFormat = "@"
    PutText ws, "E6", U("004600410041003A00300031002C00300034002C007B0043004F00440045007D002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064") & _
        U("304F4F5C696D002C3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C007B004E0055004D004200450052007D003B"), 11, False
    ws.Cells(6, 6).NumberFormat = "@"
    PutText ws, "F6", U("67714EAC531790E8"), 11, False
    ws.Cells(6, 7).NumberFormat = "@"
    PutText ws, "G6", U("00310036301C00310038"), 11, False
    ws.Cells(6, 8).NumberFormat = "@"
    PutText ws, "H6", "306-8799", 11, False
    ws.Cells(6, 9).NumberFormat = "@"
    PutText ws, "I6", U("53E46CB35C40"), 11, False
    ws.Cells(6, 10).NumberFormat = "@"
    PutText ws, "J6", U("756A53F7306F0032003600310030002B00376841"), 11, False
    ws.Cells(7, 1).NumberFormat = "@"
    PutText ws, "A7", U("822A7A7A642D8F09573057DF"), 11, False
    ws.Cells(7, 2).NumberFormat = "@"
    PutText ws, "B7", U("4F7F752853EF"), 11, False
    ws.Cells(7, 3).NumberFormat = "@"
    PutText ws, "C7", U("975E512A5148"), 11, False
    ws.Cells(7, 4).NumberFormat = "@"
    PutText ws, "D7", "36", 11, False
    ws.Cells(7, 5).NumberFormat = "@"
    PutText ws, "E7", U("004600410041003A00300031002C00300034002C007B0043004F00440045007D002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064") & _
        U("304F4F5C696D002C3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C007B004E0055004D004200450052007D003B"), 11, False
    ws.Cells(7, 6).NumberFormat = "@"
    PutText ws, "F7", U("822A7A7A642D8F09573057DF"), 11, False
    ws.Cells(7, 7).NumberFormat = "@"
    PutText ws, "G7", U("00380033301C00390030FF0F003100300030002D00310034002C00310035002C00310036"), 11, False
    ws.Cells(7, 8).NumberFormat = "@"
    PutText ws, "H7", "306-8799", 11, False
    ws.Cells(7, 9).NumberFormat = "@"
    PutText ws, "I7", U("53E46CB35C40"), 11, False
    ws.Cells(7, 10).NumberFormat = "@"
    PutText ws, "J7", U("756A53F7306F0032003600310030002B00376841"), 11, False
    ws.Cells(8, 1).NumberFormat = "@"
    PutText ws, "A8", U("571F6D66002000330030"), 11, False
    ws.Cells(8, 2).NumberFormat = "@"
    PutText ws, "B8", U("4F7F752853EF"), 11, False
    ws.Cells(8, 3).NumberFormat = "@"
    PutText ws, "C8", U("975E512A5148"), 11, False
    ws.Cells(8, 4).NumberFormat = "@"
    PutText ws, "D8", "36", 11, False
    ws.Cells(8, 5).NumberFormat = "@"
    PutText ws, "E8", U("004600410041003A00300031002C00300034002C007B0043004F00440045007D002C003300300030003800370039003900300030003100300031002C0033003000300038003700390039002C002C571F") & _
        U("6D66002C571F6D665C40002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C007B004E0055004D004200450052007D003B"), 11, False
    ws.Cells(8, 6).NumberFormat = "@"
    PutText ws, "F8", U("571F6D66"), 11, False
    ws.Cells(8, 7).NumberFormat = "@"
    PutText ws, "G8", "30", 11, False
    ws.Cells(8, 8).NumberFormat = "@"
    PutText ws, "H8", "306-8799", 11, False
    ws.Cells(8, 9).NumberFormat = "@"
    PutText ws, "I8", U("53E46CB35C40"), 11, False
    ws.Cells(8, 10).NumberFormat = "@"
    PutText ws, "J8", U("00510052306F571F6D665C40FF080033003000300038003700390039FF0930024E0B90E853705B57306F53E46CB356FA5B9A30025B9F72695199771F3067898178BA8A8D"), 11, False
    PutMerged ws, "A10:J11", U("301000510052306E5F623011512A5148306F30B330FC30C90033003530FB756A53F70032003600300035002B003768413001975E512A5148306F30B330FC30C90033003630FB756A53F7003200360031") & _
        U("0030002B003768413002571F6D66003300303060305100510052306E3064304F30704F5C696D624090E85206304C571F6D665C40FF080033003000300038003700390039FF09306B5909308F308A307E") & _
        U("3059FF085B9F72695199771F3067306E78BA8A8D304C307E306030673059FF09300253E46CB3003300300036002D0038003700390039306F9001308A514356FA5B9A306730014E0B90E853705B57306F") & _
        U("5168533A5206300C30D130EC30C330C80020003300300036002D0038003700390039002053E46CB35C40300D30673059300265E5672C8A9E90E85206306F00530068006900660074005F004A00490053") & _
        U("3067751F62103057307E30593002"), 11, False
    ws.Rows(10).RowHeight = 30
End Sub

Private Sub BuildLedger(ByVal ws As Object)
    Dim widths As Variant, i As Long
    widths = Array(20, 16, 18, 12, 90, 36)
    For i = 1 To 6: ws.Columns(i).ColumnWidth = widths(i - 1): Next i
    If Trim$(CStr(ws.Range("B2").Value)) <> "" Then Exit Sub
    ClearSheet ws
    PutText ws, "A1", U("65E56642"), 11, True
    PutText ws, "B1", U("756A53F7"), 11, True
    PutText ws, "C1", U("533A5206"), 11, True
    PutText ws, "D1", U("512A5148533A5206"), 11, True
    PutText ws, "E1", U("0051005265875B575217"), 11, True
    PutText ws, "F1", U("50998003"), 11, True
    PutText ws, "A2", U("30B530F330D730EBFF087AEF672B78BA8A8D6E08307FFF09"), 11, False
    ws.Cells(2, 2).NumberFormat = "@"
    PutText ws, "B2", "26050009999", 11, False
    PutText ws, "C2", U("512A5148573057DF"), 11, False
    PutText ws, "D2", U("512A5148"), 11, False
    PutText ws, "E2", U("004600410041003A00300031002C00300034002C00330035002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064304F4F5C696D002C") & _
        U("3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C00320036003000350030003000300039003900390039003B"), 11, False
    PutText ws, "F2", U("30B530F330D730EB756A53F730FB91CD890796326B62306E305F3081767B93326E08307F"), 11, False
    PutText ws, "A3", U("30B530F330D730EBFF087AEF672B78BA8A8D6E08307FFF09"), 11, False
    ws.Cells(3, 2).NumberFormat = "@"
    PutText ws, "B3", "26100019999", 11, False
    PutText ws, "C3", U("95A26771573057DF"), 11, False
    PutText ws, "D3", U("975E512A5148"), 11, False
    PutText ws, "E3", U("004600410041003A00300031002C00300034002C00330036002C003300300035003000380031003600300030003100300031002C0033003000350030003800310036002C002C3064304F4F5C696D002C") & _
        U("3064304F30704F5C696D6240002C003300300036003800370039003900300030003100300031002C002C002C00330030002C002C002C00320036003100300030003000310039003900390039003B"), 11, False
    PutText ws, "F3", U("30B530F330D730EB756A53F730FB91CD890796326B62306E305F3081767B93326E08307F"), 11, False
End Sub

Private Sub BuildOp(ByVal ws As Object, ByVal nextPri As String, ByVal nextNon As String)
    Dim masterName As String, listFormula As String
    ClearSheet ws
    masterName = U("533A520630DE30B930BF")
    ws.Columns(1).ColumnWidth = 30
    ws.Columns(2).ColumnWidth = 24
    ws.Columns(3).ColumnWidth = 72
    ws.Columns(26).ColumnWidth = 2
    ws.Columns(26).Hidden = True
    ws.Range("Z1").Value = "0"
    PutMerged ws, "A1:C1", U("5DEE7ACB30E130F330B34F5C6210FF0800560042004130B330FC30C98CBC308A4ED830517248FF09"), 16, True
    ws.Rows(1).RowHeight = 28
    PutMerged ws, "A2:C2", U("533A52068868793AFF089ED25E2F30FB533A5206540D30FB90F54FBF756A53F77BC456F2FF09306830E130F330B3FF0871218A3C30FB53415B5730FB512A5148FF0F975E512A514830FB00510052FF09") & _
        U("30920031679A306B307E30683081305F7E26957730E930D930EB30923001004100346A2A306B0032679A4E26307930664F5C62103057307E30593002512A5148306F512A5148573057DF306030513001") & _
        U("4ED6306F975E512A5148306730593002"), 11, False
    ws.Rows(2).RowHeight = 36
    PutText ws, "A4", U("533A5206FF085DE6FF09"), 12, True
    PutText ws, "B4", U("512A5148573057DF"), 12, False
    ws.Range("C4").Formula = "=IFERROR(VLOOKUP(B4,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C4").Font.Name = "Yu Gothic"
    ws.Range("C4").Font.Size = 12
    ws.Range("C4").Font.Bold = True
    ws.Rows(4).RowHeight = 24
    PutText ws, "A5", U("533A5206FF0853F330FB0032679A4F5C62107528FF09"), 12, True
    PutText ws, "B5", U("95A26771573057DF"), 12, False
    ws.Range("C5").Formula = "=IFERROR(VLOOKUP(B5,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C5").Font.Name = "Yu Gothic"
    ws.Range("C5").Font.Size = 12
    ws.Range("C5").Font.Bold = True
    ws.Rows(5).RowHeight = 24
    PutText ws, "A6", U("679A6570"), 12, True
    ws.Range("B6").Value = 1
    ws.Range("B6").Font.Name = "Yu Gothic"
    ws.Range("B6").Font.Size = 12
    PutText ws, "C6", U("0031301C00350030679AFF08679A657063075B9A30674F5C6210306E3068304D4F7F3044307E3059FF09"), 11, False
    PutText ws, "A7", U("512A5148306E6B21306B4F7F3046756A53F7"), 12, True
    ws.Range("B7").NumberFormat = "@"
    ws.Range("B7").Value = nextPri
    ws.Range("B7").Font.Name = "Consolas"
    ws.Range("B7").Font.Size = 12
    PutText ws, "C7", U("0032003600300035306759CB307E308B00310031684130024F5C6210306E305F3073306B81EA52D530679032307F307E3059"), 11, False
    PutText ws, "A8", U("975E512A5148306E6B21306B4F7F3046756A53F7"), 12, True
    ws.Range("B8").NumberFormat = "@"
    ws.Range("B8").Value = nextNon
    ws.Range("B8").Font.Name = "Consolas"
    ws.Range("B8").Font.Size = 12
    PutText ws, "C8", U("0032003600310030306759CB307E308B00310031684130024F5C6210306E305F3073306B81EA52D530679032307F307E3059"), 11, False
    PutText ws, "A9", U("72B6614B"), 12, True
    PutMerged ws, "B9:C9", U("672A4F5C6210"), 11, False
    ws.Rows(10).RowHeight = 40
    AddButton ws, "A10", U("4E00679A53705237FF086A2A5411304D75287D193044306330713044FF09"), "PrintOneRotated", RGB(44, 160, 44)
    PutText ws, "A11", U("4F5C621030DC30BF30F3"), 12, True
    ws.Rows(12).RowHeight = 40
    AddButton ws, "A12", U("4E00679A4F5C6210"), "CreateOne", RGB(31, 119, 180)
    ws.Rows(13).RowHeight = 40
    AddButton ws, "A13", U("0032679A4F5C6210FF085DE6FF0B53F3FF09"), "CreateTwo", RGB(31, 119, 180)
    ws.Rows(14).RowHeight = 40
    AddButton ws, "A14", U("4E0062EC4F5C6210FF08304430643082306E0036679AFF09"), "CreatePreset", RGB(44, 160, 44)
    ws.Rows(15).RowHeight = 40
    AddButton ws, "A15", U("679A657063075B9A30674F5C6210"), "CreateAndPreview", RGB(255, 127, 14)
    ws.Rows(16).RowHeight = 40
    AddButton ws, "A16", U("4F5C6210306E307FFF0830D730EC30D330E530FC306A3057FF09"), "CreateOnly", RGB(127, 127, 127)
    PutMerged ws, "A17:C17", U("4E00679A4F5C6210306F5370523730B730FC30C8306B7E268868793A306730D730EC30D330E530FC304C51FA307E3059300253705237306F300C4E00679A53705237300D30DC30BF30F3FF0864CD4F5C30B730FC30C830FB5370523730B730FC30C8FF0930673001004100346A2A306E75287D193044306330713044306B6A2A5411304DFF08003900305EA656DE8EE230014E0A8FBA304C53F3FF0930670031679A51FA307E3059300230DC30BF30F3304C53CD5FDC3057306A30443068304D306F30DE30AF30ED304C670952B9304B78BA8A8D30573066304F3060305530443002"), 11, False
    PutText ws, "A18", U("304430643082306E0036679A30D730EA30BB30C330C88868FF08533A52063068679A6570306F7DE896C63067304D307E3059FF09"), 12, True
    PutMerged ws, "A19:C19", U("512A5148573057DFFF08512A5148FF090031679A300195A26771573057DF30FB65B067714EAC00310030301C0031003330FB65B067714EAC0031003430FB0031003530FB67714EAC531790E800310036") & _
        U("301C0031003830FB822A7A7A642D8F09573057DFFF083044305A308C3082975E512A5148FF0954040031679A3002"), 11, False
    PutText ws, "A20", U("533A5206"), 11, True
    PutText ws, "B20", U("512A5148533A5206FF0881EA52D5FF09"), 11, True
    PutText ws, "C20", U("679A6570"), 11, True
    PutText ws, "A21", U("512A5148573057DF"), 11, False
    ws.Range("B21").Formula = "=IFERROR(VLOOKUP(A21,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C21").Value = 1
    PutText ws, "A22", U("95A26771573057DF"), 11, False
    ws.Range("B22").Formula = "=IFERROR(VLOOKUP(A22,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C22").Value = 1
    PutText ws, "A23", U("65B067714EAC002000310030301C00310033"), 11, False
    ws.Range("B23").Formula = "=IFERROR(VLOOKUP(A23,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C23").Value = 1
    PutText ws, "A24", U("65B067714EAC00200031003430FB00310035"), 11, False
    ws.Range("B24").Formula = "=IFERROR(VLOOKUP(A24,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C24").Value = 1
    PutText ws, "A25", U("67714EAC531790E8002000310036301C00310038"), 11, False
    ws.Range("B25").Formula = "=IFERROR(VLOOKUP(A25,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C25").Value = 1
    PutText ws, "A26", U("822A7A7A642D8F09573057DF"), 11, False
    ws.Range("B26").Formula = "=IFERROR(VLOOKUP(A26,'" & masterName & "'!$A$2:$C$8,3,FALSE)," & Chr(34) & Chr(34) & ")"
    ws.Range("C26").Value = 1
    PutMerged ws, "A33:C33", U("884C306F00330032884C76EE307E30678FFD52A03067304D307E30593002679A6570304C7A7A6B0430FB0030306E884C306F98DB30703057307E3059300254088A08306F00350030679A307E30673067") & _
        U("30593002"), 11, False
    PutMerged ws, "A35:C36", U("301063A1756A306E6CE8610F30113053306E30D630C330AF309200313064306030516B633068305730664F7F3044300130B330D430FC30573066890765700050004330674F7F308F306A30443067304F") & _
        U("306030553044FF08756A53F7304C91CD89073057307E3059FF09300230DB30FC30E030DA30FC30B8724830FB0045007800630065006C72483068756A53F75E2F304C540C3058306A306E306730014F75") & _
        U("75283059308B58345408306F306930613089304B4E0065B9306E958B59CB756A53F73092305A308930573066304F3060305530443002767A756A53F05E33306E884C30926D883057305F308A30016B21") & _
        U("306B4F7F3046756A53F73092623B3057305F308A3057306A30443067304F3060305530443002"), 11, True
    ws.Rows(35).RowHeight = 30
    listFormula = "='" & masterName & "'!$A$2:$A$8"
    On Error Resume Next
    ws.Range("B4:B5").Validation.Add Type:=3, AlertStyle:=1, Formula1:=listFormula
    ws.Range("A21:A32").Validation.Add Type:=3, AlertStyle:=1, Formula1:=listFormula
    ws.Range("B6").Validation.Add Type:=1, AlertStyle:=1, Operator:=1, Formula1:="1", Formula2:="50"
    ws.Range("C21:C32").Validation.Add Type:=1, AlertStyle:=1, Operator:=1, Formula1:="0", Formula2:="50"
    On Error GoTo 0
End Sub

Private Sub BuildHelp(ByVal ws As Object)
    ClearSheet ws
    ws.Columns(1).ColumnWidth = 130
    PutMerged ws, "A1:A1", U("5DEE7ACB30E130F330B34F5C6210FF0800560042004130B330FC30C98CBC308A4ED830517248FF09306E4F7F304465B9"), 16, True
    ws.Rows(1).RowHeight = 28
    PutMerged ws, "A2:A2", U("30104FDD5B58301130BB30C330C830A230C330D776F45F8C306B300C0045007800630065006C30DE30AF30ED670952B930D630C330AFFF08002E0078006C0073006DFF09300D3068305730664FDD5B58") & _
        U("30573066304F30603055304430026B2156DE304B3089306F305D306E30D530A130A430EB3092958B304D300130DE30AF30ED3092670952B95316305730664F7F3044307E30593002"), 11, False
    ws.Rows(2).RowHeight = 30
    PutMerged ws, "A3:A3", U("301054084F5330E930D930EB30114E0A304B308930019ED25E2F300C3064304F30704F5C696D6240FF0F884C5148300D3001533A5206540D30019ED25730306B767D65875B57306E90F54FBF756A53F7") & _
        U("7BC456F2300171218A3C30FB53415B573001512A5148FF0F975E512A514830010051005230B330FC30C93068756A53F73001592A7DDA3001300C30D130EC30C330C80020003300300036002D00380037") & _
        U("00390039002053E46CB35C40300D306730593002"), 11, False
    ws.Rows(3).RowHeight = 30
    PutMerged ws, "A4:A4", U("3010533A52063011512A5148573057DFFF0800330038301C00380032FF0F00390031301C00300039FF0930603051304C512A51483067300195A26771573057DFFF0800310039301C00330037FF0930FB") & _
        U("65B067714EAC00310030301C0031003330FB65B067714EAC0031003430FB0031003530FB67714EAC531790E800310036301C0031003830FB822A7A7A642D8F09573057DFFF0800380033301C00390030") & _
        U("FF0F003100300030002D00310034002C00310035002C00310036FF0930FB571F6D6600330030306F975E512A5148306730593002"), 11, False
    ws.Rows(4).RowHeight = 30
    PutMerged ws, "A5:A5", U("30104E00679A4F5C62103011533A5206FF085DE6FF093092907830933067300C4E00679A4F5C6210300D30025370523730B730FC30C8306B7E268868793A306730D730EC30D330E530FC304C51FA307E3059300253705237306F300C4E00679A53705237300D30DC30BF30F330673001004100346A2A306E75287D193044306330713044306B6A2A5411304DFF08003900305EA656DE8EE230014E0A8FBA304C53F3FF0930670031679A51FA307E3059FF085207308A53D6308A7DDA30FB7A7A767D306A30573001756A53F7306F9032307F307E305B3093FF093002"), 11, False
    ws.Rows(5).RowHeight = 30
    PutMerged ws, "A6:A6", U("30100032679A4F5C62103011533A5206FF085DE6FF093068533A5206FF0853F3FF093092907830933067300C0032679A4F5C6210300D3002004100346A2A003130DA30FC30B8306B5DE653F30032679A") & _
        U("30015225756A53F730FB522500510052306730593002"), 11, False
    ws.Rows(6).RowHeight = 30
    PutMerged ws, "A7:A7", U("30104E0062EC4F5C62103011300C4E0062EC4F5C6210FF08304430643082306E0036679AFF09300D3067512A51480031679AFF0B975E512A51480035679A306E8A080036679AFF08004100346A2A0033") & _
        U("30DA30FC30B8FF09300230D730EA30BB30C330C888683067590966F43067304D307E30593002"), 11, False
    ws.Rows(7).RowHeight = 30
    PutMerged ws, "A8:A8", U("3010679A657063075B9A3011533A5206FF085DE6FF093068679A6570FF080031301C00350030FF0930925165308C3066300C679A657063075B9A30674F5C6210300D300259476570679A306E67005F8C") & _
        U("306E30DA30FC30B8306F53F35074304C7A7A767D306730593002"), 11, False
    ws.Rows(8).RowHeight = 30
    PutMerged ws, "A9:A9", U("301063A1756A3011512A5148306F00320036003000350030003000310030003000300030304B30893001975E512A5148306F00320036003100300030003000320030003000300030304B30899023756A") & _
        U("30679032307F3001767A756A53F05E33306B8A1893323057306681EA52D54FDD5B583057307E3059300253F05E33306B3042308B756A53F7306F518D767A884C3057307E305B30933002"), 11, False
    ws.Rows(9).RowHeight = 30
    PutMerged ws, "A10:A10", U("30106CE8610F301130DB30FC30E030DA30FC30B8724830FB0045007800630065006C72483068540C3058756A53F75E2F3067305930024F7575283059308B3068756A53F7304C91CD89073059308B306E") & _
        U("306730014F7F304690535177309200313064306B6C7A3081308B304B3001958B59CB756A53F73092305A308930573066304F3060305530443002"), 11, False
    ws.Rows(10).RowHeight = 30
    PutMerged ws, "A11:A11", U("3010571F6D6600330030301100510052306F571F6D665C40FF080033003000300038003700390039FF09306E5F6230674F5C308A307E3059304C30015B9F72695199771F3067306E78BA8A8D304C307E") & _
        U("306030673059300278BA8A8D3067304D308B307E3067306F6CE8610F305730664F7F30633066304F3060305530443002"), 11, False
    ws.Rows(11).RowHeight = 30
    PutMerged ws, "A12:A12", U("30105370523730115370523730B730FC30C8306F004100346A2A30FB4F59767D67005C0F30FB30DA30FC30B8306B5408308F305B306662E159277E2E5C0F3057307E305930020032679A4E263073306E3068304D306F4E2D592E306E70B97DDA30675207308A53D630633066304F306030553044FF084E00679A4F5C6210306F5207308A53D6308A7DDA306A3057FF093002"), 11, False
    ws.Rows(12).RowHeight = 30
End Sub
