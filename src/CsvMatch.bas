Attribute VB_Name = "CsvMatch"
Option Explicit
Option Compare Binary

' Excel for Windows. No workbook events or automatic execution.
Private Const MAX_BYTES As Long = 10485760
Private Const MAX_RECORDS As Long = 100000
Private Const MAX_COLUMNS As Long = 128
Private Const MAX_CELLS As Long = 1000000

Private Sub Reject(ByVal reason As String)
    Err.Raise vbObjectError + 271, "CsvMatch", reason
End Sub

' Parse one CSV text into a 1-based collection of zero-based fields.
' Only record separators outside quoted fields split rows.
Public Function EAT_ParseCsv(ByVal source As String) As Collection
    Dim result As New Collection, fields() As String, snapshot As Variant
    Dim pos As Long, n As Long, start As Long, ending As Long
    Dim expectedWidth As Long, col As Long, cellText As String, symbol As String
    If Left$(source, 1) = ChrW(&HFEFF) Then source = Mid$(source, 2)
    n = Len(source)
    If n = 0 Then Reject "Empty CSV."
    If InStr(source, vbNullChar) > 0 Then Reject "NUL byte or unsupported encoding."
    pos = 1
    Do While pos <= n
        If result.Count > MAX_RECORDS Then Reject "Too many CSV records."
        col = 0
        ReDim fields(0 To MAX_COLUMNS - 1)
        Do
            If col >= MAX_COLUMNS Then Reject "Too many columns."
            start = pos
            If Mid$(source, pos, 1) = """" Then
                start = pos + 1
                ending = start
                Do
                    ending = InStr(ending, source, """", vbBinaryCompare)
                    If ending = 0 Then Reject "Unclosed quote at record " & (result.Count + 1)
                    If Mid$(source, ending + 1, 1) <> """" Then Exit Do
                    ending = ending + 2
                Loop
                cellText = Replace(Mid$(source, start, ending - start), """""", """")
                pos = ending + 1
            Else
                Do While pos <= n
                    symbol = Mid$(source, pos, 1)
                    If symbol = "," Or symbol = vbCr Or symbol = vbLf Then Exit Do
                    If symbol = """" Then Reject "Unexpected quote at record " & (result.Count + 1)
                    pos = pos + 1
                Loop
                cellText = Mid$(source, start, pos - start)
            End If
            If Len(cellText) > 32767 Then Reject "Field exceeds Excel cell length."
            fields(col) = cellText
            col = col + 1
            symbol = Mid$(source, pos, 1)
            If symbol <> "," Then Exit Do
            pos = pos + 1
        Loop
        If symbol <> vbCr And symbol <> vbLf And symbol <> "" Then Reject "Unexpected text after quote at record " & (result.Count + 1)
        If symbol = vbCr And Mid$(source, pos + 1, 1) = vbLf Then pos = pos + 1
        pos = pos + 1
        If result.Count = 0 Then expectedWidth = col
        If col <> expectedWidth Then Reject "Wrong field count at record " & (result.Count + 1)
        If (result.Count + 1) * expectedWidth > MAX_CELLS Then Reject "CSV cell limit exceeded."
        ReDim Preserve fields(0 To col - 1)
        snapshot = fields
        result.Add snapshot
    Loop
    Set EAT_ParseCsv = result
End Function

Private Function NewMap() As Object
    Dim lookup As Object
    Set lookup = CreateObject("Scripting.Dictionary")
    lookup.CompareMode = vbBinaryCompare
    Set NewMap = lookup
End Function

Private Function HeaderMap(ByVal table As Collection) As Object
    Dim lookup As Object, names As Variant, j As Long
    If table.Count < 2 Then Reject "Expected a header and at least one data row."
    Set lookup = NewMap()
    names = table(1)
    For j = 0 To UBound(names)
        If Len(Trim$(names(j))) = 0 Then Reject "Blank header."
        If lookup.Exists(names(j)) Then Reject "Duplicate header: " & names(j)
        lookup.Add names(j), j
    Next
    Set HeaderMap = lookup
End Function

Private Function RequireColumn(ByVal headers As Object, ByVal label As String) As Long
    If Not headers.Exists(label) Then Reject "Header not found: " & label
    RequireColumn = headers.Item(label)
End Function

' Inputs is a collection of parsed tables. Sources contains their display names.
' Duplicate master keys are ambiguous even when both labels are identical.
Public Function EAT_Match(ByVal master As Collection, ByVal inputs As Collection, _
        ByVal sources As Collection, ByVal keyName As String, ByVal valueName As String) As Variant
    Dim headers As Object, index As Object, seen As Object, table As Collection
    Dim keyCol As Long, valueCol As Long, j As Long, r As Long, f As Long
    Dim first As Variant, row As Variant, key As String, current As Variant
    Dim total As Long, size As Long, offset As Long, reportData() As Variant
    Dim meta As Variant, state As String, occurrences As Long, ref As Variant
    If inputs.Count = 0 Or inputs.Count <> sources.Count Then Reject "Check input list."
    Set headers = HeaderMap(master)
    keyCol = RequireColumn(headers, keyName)
    valueCol = RequireColumn(headers, valueName)
    Set index = NewMap()
    For r = 2 To master.Count
        row = master(r)
        key = row(keyCol)
        If Len(Trim$(key)) = 0 Then Reject "Blank master key at record " & r
        If index.Exists(key) Then
            index.Item(key) = 0
        Else
            index.Add key, r
        End If
    Next
    meta = Array("EAT_Source", "EAT_Record", "EAT_Status", "EAT_Count", "EAT_Value")
    For f = 1 To inputs.Count
        Set table = inputs(f)
        Set headers = HeaderMap(table)
        current = table(1)
        If f = 1 Then
            first = current
            size = UBound(first) + 1
            keyCol = RequireColumn(headers, keyName)
            For j = 0 To UBound(meta)
                If headers.Exists(meta(j)) Then Reject "Reserved header: " & meta(j)
            Next
        Else
            If UBound(current) <> UBound(first) Then Reject "Different input widths."
            For j = 0 To UBound(first)
                If current(j) <> first(j) Then Reject "Different input headers or order."
            Next
        End If
        total = total + table.Count - 1
        If total > MAX_RECORDS Then Reject "Too many input records."
        If (total + 1) * (size + 5) > MAX_CELLS Then Reject "Output cell limit exceeded."
    Next
    Set seen = NewMap()
    For Each table In inputs
        For r = 2 To table.Count
            row = table(r)
            key = row(keyCol)
            If Len(Trim$(key)) > 0 Then
                If Not seen.Exists(key) Then seen.Add key, 0&
                seen.Item(key) = seen.Item(key) + 1
            End If
        Next
    Next
    ReDim reportData(1 To total + 1, 1 To size + 5)
    For j = 0 To UBound(first)
        reportData(1, j + 1) = first(j)
    Next
    For j = 0 To UBound(meta)
        reportData(1, size + j + 1) = meta(j)
    Next
    offset = 1
    For f = 1 To inputs.Count
        Set table = inputs(f)
        For r = 2 To table.Count
            row = table(r)
            offset = offset + 1
            For j = 0 To UBound(row)
                reportData(offset, j + 1) = row(j)
            Next
            key = row(keyCol)
            occurrences = 0
            reportData(offset, size + 5) = ""
            If Len(Trim$(key)) = 0 Then
                state = "BLANK_KEY"
            Else
                occurrences = seen.Item(key)
                If Not index.Exists(key) Then
                    state = "NOT_FOUND"
                ElseIf index.Item(key) = 0 Then
                    state = "AMBIGUOUS"
                Else
                    state = "MATCH"
                    ref = master(index.Item(key))
                    reportData(offset, size + 5) = ref(valueCol)
                End If
            End If
            reportData(offset, size + 1) = CStr(sources(f))
            reportData(offset, size + 2) = CStr(r)
            reportData(offset, size + 3) = state
            reportData(offset, size + 4) = CStr(occurrences)
        Next
    Next
    EAT_Match = reportData
End Function

' Read only. Require a lossless UTF-8 round trip, with or without BOM.
Private Function LoadTable(ByVal path As String, ByRef byteBudget As Long) As Collection
    Dim stream As Object, encoded As Object, raw As Variant, check As Variant
    Dim value As String, n As Long, start As Long, i As Long
    n = FileLen(path)
    If n <= 0 Or n > byteBudget Then Reject "Empty file or batch exceeds 10 MiB."
    byteBudget = byteBudget - n
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.LoadFromFile path
    If stream.Size <> n Then Reject "File changed during import."
    raw = stream.Read
    stream.Position = 0
    stream.Type = 2
    stream.Charset = "utf-8"
    value = stream.ReadText
    stream.Close
    If n >= 3 Then
        If raw(0) = 239 And raw(1) = 187 And raw(2) = 191 Then start = 3
    End If
    If Len(value) = 0 Then Reject "Empty text."
    Set encoded = CreateObject("ADODB.Stream")
    encoded.Type = 2
    encoded.Charset = "utf-8"
    encoded.Open
    encoded.WriteText value
    encoded.Position = 0
    encoded.Type = 1
    If encoded.Size <> n - start + 3 Then Reject "Expected UTF-8 CSV."
    encoded.Position = 3
    check = encoded.Read
    encoded.Close
    For i = start To n - 1
        If raw(i) <> check(i - start) Then Reject "Expected UTF-8 CSV."
    Next
    Set LoadTable = EAT_ParseCsv(value)
End Function

Private Sub WriteReport(ByRef data As Variant)
    Dim book As Workbook, sheet As Worksheet, area As Range, copy As Variant
    Dim r As Long, c As Long, h As Long, w As Long, hits As Long
    Dim priorEvents As Boolean, priorScreen As Boolean, reason As String
    priorEvents = Application.EnableEvents
    priorScreen = Application.ScreenUpdating
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    h = UBound(data, 1)
    w = UBound(data, 2)
    Set book = Application.Workbooks.Add(xlWBATWorksheet)
    Set sheet = book.Worksheets(1)
    sheet.Name = "Report"
    Set area = sheet.Cells(1, 1).Resize(h, w)
    area.NumberFormat = "@"
    area.Value2 = data
    If IsNull(area.HasFormula) Then Reject "Formula detected."
    If area.HasFormula Then Reject "Formula detected."
    copy = area.Value2
    For r = 1 To h
        For c = 1 To w
            If CStr(copy(r, c)) <> CStr(data(r, c)) Then Reject "Excel changed a value at row " & r & ", column " & c
        Next
        If data(r, w - 2) = "MATCH" Then hits = hits + 1
    Next
    With area.Rows(1)
        .Interior.Color = RGB(22, 53, 80)
        .Font.Color = vbWhite
        .Font.Bold = True
        .RowHeight = 24
    End With
    With area.Columns(w - 2).Offset(1, 0).Resize(h - 1)
        .Interior.Color = RGB(255, 239, 203)
        With .FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""MATCH""")
            .Interior.Color = RGB(211, 244, 234)
        End With
    End With
    With area.Columns(w - 1).Offset(1, 0).Resize(h - 1)
        With .FormatConditions.Add(Type:=xlExpression, Formula1:="=VALUE(" & .Cells(1, 1).Address(False, False) & ")>1")
            .Interior.Color = RGB(255, 217, 211)
        End With
    End With
    area.AutoFilter
    area.Columns.AutoFit
    For c = 1 To w
        With area.Columns(c)
            .ColumnWidth = Application.Min(54, Application.Max(12, .ColumnWidth + 3))
        End With
    Next
    book.Windows(1).SplitRow = 1
    book.Windows(1).FreezePanes = True
    Application.ScreenUpdating = priorScreen
    Application.EnableEvents = priorEvents
    If hits = 0 Then
        MsgBox "No matches. Check keys and master before using this report.", vbExclamation
    Else
        MsgBox "Rows: " & (h - 1) & " | MATCH: " & hits & " | Review: " & (h - 1 - hits) & vbCrLf & _
               "Check EAT_Count > 1 separately for repeated input keys.", vbInformation
    End If
    Exit Sub
Failed:
    reason = Err.Description
    On Error Resume Next
    If Not book Is Nothing Then book.Close SaveChanges:=False
    Application.ScreenUpdating = priorScreen
    Application.EnableEvents = priorEvents
    On Error GoTo 0
    Reject reason
End Sub

Public Sub RunCsvMatch()
    Dim masterPath As Variant, paths As Variant, path As Variant
    Dim keyName As String, valueName As String, stage As String
    Dim master As Collection, inputs As New Collection, sources As New Collection
    Dim data As Variant, budget As Long, table As Collection, cellsUsed As Double, head As Variant
    On Error GoTo Failed
    stage = "Select files"
    masterPath = Application.GetOpenFilename("CSV (*.csv),*.csv", , "1 / 2 - Master CSV")
    If VarType(masterPath) = vbBoolean Then Exit Sub
    paths = Application.GetOpenFilename("CSV (*.csv),*.csv", , "2 / 2 - Input CSV files", , True)
    If Not IsArray(paths) Then Exit Sub
    keyName = InputBox("Exact key header shared by all files", "CSV Match", "id")
    If Len(keyName) = 0 Then Exit Sub
    valueName = InputBox("Header to return from the master", "CSV Match", "label")
    If Len(valueName) = 0 Then Exit Sub
    budget = MAX_BYTES
    stage = "Master"
    Set master = LoadTable(CStr(masterPath), budget)
    For Each path In paths
        stage = Mid$(CStr(path), InStrRev(CStr(path), Application.PathSeparator) + 1)
        If StrComp(CStr(path), CStr(masterPath), vbTextCompare) = 0 Then Reject "Remove master from input list."
        Set table = LoadTable(CStr(path), budget)
        head = table(1)
        cellsUsed = cellsUsed + (table.Count - 1) * (UBound(head) + 6)
        If cellsUsed > MAX_CELLS Then Reject "Output cell limit exceeded."
        inputs.Add table
        sources.Add stage
    Next
    stage = "Match"
    data = EAT_Match(master, inputs, sources, keyName, valueName)
    stage = "Report"
    WriteReport data
    Exit Sub
Failed:
    MsgBox stage & vbCrLf & Err.Description, vbExclamation, "CSV Match"
End Sub
