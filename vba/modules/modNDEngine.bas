Attribute VB_Name = "modNDEngine"
Option Explicit

Public Const ND_CASE_NOMINATIVE As Long = 0
Public Const ND_CASE_GENITIVE As Long = 1
Public Const ND_CASE_DATIVE As Long = 2
Public Const ND_CASE_ACCUSATIVE As Long = 3
Public Const ND_CASE_INSTRUMENTAL As Long = 4
Public Const ND_CASE_LOCATIVE As Long = 5
Public Const ND_CASE_VOCATIVE As Long = 6
Public Const ND_GENDER_MASCULINE As Long = 1
Public Const ND_GENDER_FEMININE As Long = 2

Public Function ND_Code(ByVal ch As String) As Long
    ND_Code = CLng(AscW(ch)) And &HFFFF&
End Function

Public Function ND_U(ByVal hexCodes As String) As String
    ' Unicode literals remain ASCII in exported BAS modules.
    Dim token As Variant, text As String
    For Each token In Split(hexCodes, " ")
        If Len(CStr(token)) > 0 Then text = text & ChrW(CLng("&H" & token))
    Next token
    ND_U = text
End Function

Private Function LowerCode(ByVal code As Long) As Long
    Select Case code
        Case 65 To 90, &H410 To &H42F: LowerCode = code + 32
        Case &H400 To &H40F: LowerCode = code + 80
        Case &H490: LowerCode = &H491
        Case Else: LowerCode = code
    End Select
End Function

Private Function UpperCode(ByVal code As Long) As Long
    Select Case code
        Case 97 To 122, &H430 To &H44F: UpperCode = code - 32
        Case &H450 To &H45F: UpperCode = code - 80
        Case &H491: UpperCode = &H490
        Case Else: UpperCode = code
    End Select
End Function

Public Function ND_Lower(ByVal word As String) As String
    Dim i As Long, result As String
    result = word
    For i = 1 To Len(word)
        Mid$(result, i, 1) = ChrW(LowerCode(ND_Code(Mid$(word, i, 1))))
    Next i
    ND_Lower = result
End Function

Public Function ND_CopyCase(ByVal template As String, ByVal target As String) As String
    Dim i As Long, pos As Long, t As Long, c As Long, result As String
    If Len(template) = 0 Then
        ND_CopyCase = target
        Exit Function
    End If
    result = target
    For i = 1 To Len(target)
        pos = i
        If pos > Len(template) Then pos = Len(template)
        t = ND_Code(Mid$(template, pos, 1))
        c = ND_Code(Mid$(target, i, 1))
        If t = LowerCode(t) Then
            c = LowerCode(c)
        ElseIf t = UpperCode(t) Then
            c = UpperCode(c)
        End If
        Mid$(result, i, 1) = ChrW(c)
    Next i
    ND_CopyCase = result
End Function

Public Function ND_NormalizeFull(ByVal text As String) As String
    Dim s As String
    s = Replace(text, vbTab, " ")
    s = Replace(s, ChrW(&HA0), " ")
    s = Replace(s, ChrW(&H202F), " ")
    ' Compose the common decomposed Cyrillic letters without external APIs.
    s = Replace(s, ND_U("0456 0308"), ChrW(&H457))
    s = Replace(s, ND_U("0406 0308"), ChrW(&H407))
    s = Replace(s, ND_U("0438 0306"), ChrW(&H439))
    s = Replace(s, ND_U("0418 0306"), ChrW(&H419))
    s = Replace(s, ND_U("0435 0308"), ChrW(&H451))
    s = Replace(s, ND_U("0415 0308"), ChrW(&H401))
    s = Trim$(s)
    Do While InStr(1, s, "  ", vbBinaryCompare) > 0
        s = Replace(s, "  ", " ")
    Loop
    ND_NormalizeFull = s
End Function

Private Function IsNameLetter(ByVal code As Long) As Boolean
    code = LowerCode(code)
    IsNameLetter = ((code >= &H430 And code <= &H44F) Or code = &H451 Or code = &H454 Or code = &H456 Or code = &H457 Or code = &H491)
End Function

Public Function ND_ValidPart(ByVal part As String) As Boolean
    Dim i As Long, code As Long, previousLetter As Boolean
    If Len(part) = 0 Then Exit Function
    If Len(part) > 150 Then Exit Function
    For i = 1 To Len(part)
        code = ND_Code(Mid$(part, i, 1))
        If IsNameLetter(code) Then
            previousLetter = True
        ElseIf code = 45 Or code = 39 Or code = &H2019 Or code = &H2BC Then
            If Not previousLetter Then Exit Function
            previousLetter = False
        Else
            Exit Function
        End If
    Next i
    ND_ValidPart = previousLetter
End Function

Public Function ND_DetectGender(ByVal patronymic As String) As Long
    Dim suffix As String
    suffix = Right$(ND_Lower(patronymic), 2)
    If suffix = ND_U("0438 0447") Or suffix = ND_U("0456 0447") Then
        ND_DetectGender = ND_GENDER_MASCULINE
    ElseIf suffix = ND_U("043D 0430") Then
        ND_DetectGender = ND_GENDER_FEMININE
    End If
End Function

Public Function ND_GenderCode(ByVal gender As String) As Long
    Dim s As String
    s = ND_Lower(Trim$(gender))
    Select Case s
        Case "": ND_GenderCode = 0
        Case "m", "male", "masculine", ChrW(&H447), ND_U("0447 043E 043B")
            ND_GenderCode = ND_GENDER_MASCULINE
        Case "f", "female", "feminine", ChrW(&H436), ND_U("0436 0456 043D")
            ND_GenderCode = ND_GENDER_FEMININE
        Case Else: ND_GenderCode = -1
    End Select
End Function

Public Function ND_CaseCode(ByVal grammaticalCase As String) As Long
    Select Case ND_Lower(Trim$(grammaticalCase))
        Case "nominative", ND_U("043D 0430 0437 0438 0432 043D 0438 0439"): ND_CaseCode = ND_CASE_NOMINATIVE
        Case "genitive", ND_U("0440 043E 0434 043E 0432 0438 0439"): ND_CaseCode = ND_CASE_GENITIVE
        Case "dative", ND_U("0434 0430 0432 0430 043B 044C 043D 0438 0439"): ND_CaseCode = ND_CASE_DATIVE
        Case "accusative", ND_U("0437 043D 0430 0445 0456 0434 043D 0438 0439"): ND_CaseCode = ND_CASE_ACCUSATIVE
        Case "instrumental", "ablative", ND_U("043E 0440 0443 0434 043D 0438 0439"): ND_CaseCode = ND_CASE_INSTRUMENTAL
        Case "locative", ND_U("043C 0456 0441 0446 0435 0432 0438 0439"): ND_CaseCode = ND_CASE_LOCATIVE
        Case "vocative", ND_U("043A 043B 0438 0447 043D 0438 0439"): ND_CaseCode = ND_CASE_VOCATIVE
        Case Else: ND_CaseCode = -1
    End Select
End Function

Private Function IsMonosyllable(ByVal lowerWord As String) As Boolean
    Dim count As Long, i As Long, code As Long
    For i = 1 To Len(lowerWord)
        code = ND_Code(Mid$(lowerWord, i, 1))
        Select Case code
            Case &H430, &H43E, &H443, &H435, &H438, &H456, &H44F, &H44E, &H454, &H457
                count = count + 1
                If count > 1 Then Exit Function
        End Select
    Next i
    IsMonosyllable = (count = 1)
End Function

Private Function FamilySlot(ByVal lowerWord As String, ByVal gender As Long) As Long
    Dim suffix As String, ambiguous As Boolean
    If gender = ND_GENDER_FEMININE Then
        suffix = Right$(lowerWord, 1)
        ambiguous = (suffix = ChrW(&H430) Or suffix = ChrW(&H44F))
    Else
        suffix = Right$(lowerWord, 2)
        ambiguous = (suffix = ND_U("043E 0439") Or suffix = ND_U("0438 0439") Or suffix = ND_U("0456 0439") Or suffix = ND_U("0438 0445"))
    End If
    If ambiguous Then FamilySlot = ND_Classify(lowerWord)
End Function

Private Function InflectPart(ByVal word As String, ByVal gender As Long, ByVal grammaticalCase As Long, ByVal nameSlot As Long, ByVal isLast As Boolean, ByVal applyOverrides As Boolean) As String
    Dim lowerWord As String, slot As Long, rule As Long, result As String
    lowerWord = ND_Lower(word)
    slot = nameSlot
    If nameSlot = 0 Then
        If Not isLast Then
            If IsMonosyllable(lowerWord) Then
                InflectPart = word
                Exit Function
            End If
        End If
        If applyOverrides Then
            If ND_OverrideFamilyPart(word, lowerWord, gender, grammaticalCase, result) Then
                InflectPart = result
                Exit Function
            End If
        End If
        slot = FamilySlot(lowerWord, gender)
    End If
    rule = ND_RuleFor(lowerWord, gender, slot)
    InflectPart = ND_ApplyRule(word, rule, grammaticalCase)
End Function

Private Function InflectWord(ByVal word As String, ByVal gender As Long, ByVal grammaticalCase As Long, ByVal nameSlot As Long, ByVal applyOverrides As Boolean) As String
    ' Validated names may contain hyphenated parts, but not digits.
    Dim parts() As String, i As Long
    parts = Split(word, "-")
    For i = LBound(parts) To UBound(parts)
        parts(i) = InflectPart(parts(i), gender, grammaticalCase, nameSlot, i = UBound(parts), applyOverrides)
    Next i
    InflectWord = Join(parts, "-")
End Function

Public Function ND_DeclineCore(ByVal normalizedName As String, ByVal gender As Long, ByVal grammaticalCase As Long, Optional ByVal applyOverrides As Boolean = True) As String
    ' Internal method: validated, normalized two- or three-component name.
    Dim parts() As String
    If grammaticalCase = ND_CASE_NOMINATIVE Then
        ND_DeclineCore = normalizedName
        Exit Function
    End If
    ND_EnsureData
    parts = Split(normalizedName, " ")
    parts(0) = InflectWord(parts(0), gender, grammaticalCase, 0, applyOverrides)
    parts(1) = InflectWord(parts(1), gender, grammaticalCase, 3, applyOverrides)
    If UBound(parts) = 2 Then parts(2) = InflectWord(parts(2), gender, grammaticalCase, 4, applyOverrides)
    ND_DeclineCore = Join(parts, " ")
End Function
