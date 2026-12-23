Attribute VB_Name = "CsvMatchTests"
Option Explicit

Private Sub Expect(ByVal ok As Boolean, ByVal label As String)
    If Not ok Then Err.Raise vbObjectError + 901, "TestCsvMatch", label
End Sub

Private Sub ExpectRejection(ByVal source As String, ByVal fragment As String)
    Dim t As Collection, description As String, origin As String
    On Error Resume Next
    Set t = EAT_ParseCsv(source)
    description = Err.Description
    origin = Err.Source
    On Error GoTo 0
    Expect origin = "CsvMatch" And InStr(description, fragment) > 0, "Expected rejection: " & fragment
End Sub

Private Sub ExpectMatchError(ByVal masterText As String, ByVal inputText As String, ByVal fragment As String)
    Dim master As Collection, inputs As New Collection, names As New Collection
    Dim data As Variant, description As String, origin As String, t As Collection
    Set master = EAT_ParseCsv(masterText)
    Set t = EAT_ParseCsv(inputText)
    inputs.Add t
    names.Add "a.csv"
    On Error Resume Next
    data = EAT_Match(master, inputs, names, "id", "label")
    description = Err.Description
    origin = Err.Source
    On Error GoTo 0
    Expect origin = "CsvMatch" And InStr(description, fragment) > 0, "Expected validation: " & fragment
End Sub

Public Sub TestCsvMatch()
    Dim master As Collection, inputs As New Collection, names As New Collection
    Dim a As Collection, b As Collection, data As Variant, q As String, longId As String
    q = Chr$(34)
    longId = "00012345678901234567"
    Set master = EAT_ParseCsv(ChrW(&HFEFF) & "label,id" & vbCrLf & "X,007" & vbLf & _
        "Y,8" & vbLf & "Z,8" & vbLf & "Long," & longId & vbCr & "Caps,A")
    Set a = EAT_ParseCsv("id,memo" & vbCrLf & "007," & q & "a,b" & q & vbLf & _
        "8," & vbLf & "9,unknown" & vbLf & ",blank" & vbLf)
    Set b = EAT_ParseCsv("id,memo" & vbLf & "007," & q & "x" & q & q & "y" & q & vbCr & _
        longId & "," & q & "a" & vbLf & "b" & q & vbLf & "A,=1+1" & vbLf & "a,")
    inputs.Add a
    inputs.Add b
    names.Add "a.csv"
    names.Add "b.csv"
    data = EAT_Match(master, inputs, names, "id", "label")
    Expect UBound(data, 1) = 9 And UBound(data, 2) = 7, "Shape"
    Expect data(2, 1) = "007" And data(2, 2) = "a,b", "Quoted comma"
    Expect data(2, 6) = "2" And data(6, 6) = "2", "Cross-file repeats"
    Expect data(2, 7) = "X" And data(6, 7) = "X", "Both repeated rows retained"
    Expect data(3, 5) = "AMBIGUOUS" And data(3, 7) = "", "Ambiguous key"
    Expect data(4, 5) = "NOT_FOUND", "No match"
    Expect data(5, 5) = "BLANK_KEY" And data(5, 6) = "0", "Empty key"
    Expect data(6, 2) = "x" & q & "y", "Escaped quote"
    Expect data(7, 1) = longId And data(7, 2) = "a" & vbLf & "b", "Multiline"
    Expect data(7, 3) = "b.csv" And data(7, 4) = "3", "Source record"
    Expect data(8, 2) = "=1+1" And data(8, 5) = "MATCH", "Literal text"
    Expect data(9, 5) = "NOT_FOUND" And data(9, 2) = "", "Case and trailing empty field"
    ExpectRejection "", "Empty CSV"
    ExpectRejection "id" & vbLf & q & "x", "Unclosed"
    ExpectRejection "id" & vbLf & "a" & q, "Unexpected quote"
    ExpectRejection q & "id" & q & "x", "after quote"
    ExpectRejection "a,b" & vbLf & "1", "field count"
    ExpectMatchError "id,label" & vbLf & ",a", "id" & vbLf & "1", "Blank master"
    ExpectMatchError "id,id" & vbLf & "1,a", "id" & vbLf & "1", "Duplicate header"
    ExpectMatchError "id,label" & vbLf & "1,a", "ID" & vbLf & "1", "Header not found"
    ExpectMatchError "id,label" & vbLf & "1,a", "id", "at least one data row"
    MsgBox "CSV Match tests passed.", vbInformation
End Sub
