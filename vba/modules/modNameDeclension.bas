Attribute VB_Name = "modNameDeclension"
Option Explicit

' Public worksheet API. No file access, process creation, COM, WinAPI or network.
Public Function DeclineName(ByVal source As Variant, Optional ByVal grammaticalCase As String = "Accusative", Optional ByVal gender As String = "") As Variant
    Dim inputValue As Variant, output() As Variant
    Dim c As Long, g As Long, r As Long, col As Long
    On Error GoTo Failed
    c = ND_CaseCode(grammaticalCase)
    g = ND_GenderCode(gender)
    If c < 0 Or g < 0 Then
        DeclineName = CVErr(xlErrValue)
        Exit Function
    End If
    If IsObject(source) Then
        If TypeName(source) <> "Range" Then
            DeclineName = CVErr(xlErrValue)
            Exit Function
        End If
        If source.Areas.Count <> 1 Then
            DeclineName = CVErr(xlErrValue)
            Exit Function
        End If
        inputValue = source.Value2
    Else
        inputValue = source
    End If
    If IsArray(inputValue) Then
        ' Excel evaluates a contiguous range into a two-dimensional Variant array.
        ReDim output(LBound(inputValue, 1) To UBound(inputValue, 1), LBound(inputValue, 2) To UBound(inputValue, 2))
        For r = LBound(inputValue, 1) To UBound(inputValue, 1)
            For col = LBound(inputValue, 2) To UBound(inputValue, 2)
                output(r, col) = ND_DeclineCell(inputValue(r, col), c, g)
            Next col
        Next r
        DeclineName = output
    Else
        DeclineName = ND_DeclineCell(inputValue, c, g)
    End If
    Exit Function
Failed:
    DeclineName = CVErr(xlErrValue)
End Function

Public Function ND_DeclineCell(ByVal value As Variant, ByVal grammaticalCase As Long, ByVal explicitGender As Long) As Variant
    Dim text As String, parts() As String, i As Long, g As Long
    On Error GoTo Failed
    If IsError(value) Then
        ND_DeclineCell = value
        Exit Function
    End If
    If IsEmpty(value) Or IsNull(value) Then
        ND_DeclineCell = vbNullString
        Exit Function
    End If
    If VarType(value) <> vbString Then GoTo Failed
    text = ND_NormalizeFull(CStr(value))
    If Len(text) = 0 Then
        ND_DeclineCell = vbNullString
        Exit Function
    End If
    parts = Split(text, " ")
    If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo Failed
    For i = LBound(parts) To UBound(parts)
        If Not ND_ValidPart(parts(i)) Then GoTo Failed
    Next i
    g = explicitGender
    If g = 0 And UBound(parts) = 2 Then g = ND_DetectGender(parts(2))
    If grammaticalCase = ND_CASE_NOMINATIVE Then
        ND_DeclineCell = text
        Exit Function
    End If
    If g = 0 Then
        ND_DeclineCell = CVErr(xlErrNA)
        Exit Function
    End If
    ND_DeclineCell = ND_DeclineCore(text, g, grammaticalCase)
    Exit Function
Failed:
    ND_DeclineCell = CVErr(xlErrValue)
End Function

Private Function ToNominative(ByVal source As Variant, Optional ByVal gender As String = "") As Variant
    ToNominative = DeclineName(source, "Nominative", gender)
End Function

Public Function ToGenitive(ByVal source As Variant, Optional ByVal gender As String = "") As Variant
    ToGenitive = DeclineName(source, "Genitive", gender)
End Function

Public Function ToDative(ByVal source As Variant, Optional ByVal gender As String = "") As Variant
    ToDative = DeclineName(source, "Dative", gender)
End Function

Public Function ToAccusative(ByVal source As Variant, Optional ByVal gender As String = "") As Variant
    ToAccusative = DeclineName(source, "Accusative", gender)
End Function

Public Function ToInstrumental(ByVal source As Variant, Optional ByVal gender As String = "") As Variant
    ToInstrumental = DeclineName(source, "Instrumental", gender)
End Function

Public Function ToLocative(ByVal source As Variant, Optional ByVal gender As String = "") As Variant
    ToLocative = DeclineName(source, "Locative", gender)
End Function

Public Function ToVocative(ByVal source As Variant, Optional ByVal gender As String = "") As Variant
    ToVocative = DeclineName(source, "Vocative", gender)
End Function
