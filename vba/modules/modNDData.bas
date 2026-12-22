Attribute VB_Name = "modNDData"
Option Explicit

' Rule data and weights originate from shevchenko.js 4.0.3 (MIT).
' All tables are generated at build time. Runtime needs only VBA.
Private mReady As Boolean
Private mDfaWidth As Long
Private mCharMap() As Byte
Private mTransition() As Integer
Private mWinner() As Byte
Private mGroupCount() As Byte
Private mGroupSize() As Byte
Private mEnabled() As Boolean
Private mAction() As Byte
Private mReplacement() As String
Private mCacheWord() As String
Private mCacheClass() As Byte
Private mCacheCount As Long
Private mWeight() As Double
Private mInput(0 To 33, 0 To 15) As Double
Private mModelAlphabet As String
Private mRecentWords() As String
Private mRecentClass() As Byte

Public Function ND_DecodeBase64(ByVal encoded As String) As Byte()
    Dim result() As Byte, lookup(0 To 127) As Long
    Dim n As Long, padding As Long, i As Long, j As Long, k As Long
    Dim a As Long, b As Long, c As Long, d As Long, packed As Long
    Const alphabet As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
    n = Len(encoded)
    If n = 0 Or n Mod 4 <> 0 Then Err.Raise 5, "ND_DecodeBase64", ND_U("041D 0435 043A 043E 0440 0435 043A 0442 043D 0456 0020 0432 0431 0443 0434 043E 0432 0430 043D 0456 0020 0434 0430 043D 0456 002E")
    For i = 0 To 127
        lookup(i) = -1
    Next i
    For i = 1 To 64
        lookup(Asc(Mid$(alphabet, i, 1))) = i - 1
    Next i
    lookup(61) = 0
    If Right$(encoded, 1) = "=" Then padding = 1
    If Right$(encoded, 2) = "==" Then padding = 2
    ' Integer division has lower precedence than multiplication in VBA.
    k = (n \ 4) * 3 - padding
    ReDim result(0 To k - 1)
    For i = 1 To n Step 4
        a = lookup(Asc(Mid$(encoded, i, 1)))
        b = lookup(Asc(Mid$(encoded, i + 1, 1)))
        c = lookup(Asc(Mid$(encoded, i + 2, 1)))
        d = lookup(Asc(Mid$(encoded, i + 3, 1)))
        If a < 0 Or b < 0 Or c < 0 Or d < 0 Then Err.Raise 5, "ND_DecodeBase64", ND_U("041D 0435 043A 043E 0440 0435 043A 0442 043D 0456 0020 0432 0431 0443 0434 043E 0432 0430 043D 0456 0020 0434 0430 043D 0456 002E")
        packed = a * 262144 + b * 4096 + c * 64 + d
        If j < k Then result(j) = packed \ 65536
        If j + 1 < k Then result(j + 1) = (packed \ 256) And 255
        If j + 2 < k Then result(j + 2) = packed And 255
        j = j + 3
    Next i
    ND_DecodeBase64 = result
End Function

Public Function ND_UnpackEmbedded(ByVal encoded As String) As Byte()
    Dim compressed() As Byte, result() As Byte
    Dim p As Long, size As Long, written As Long, control As Long, count As Long
    Dim distance As Long, i As Long
    compressed = ND_DecodeBase64(encoded)
    ND_RequireBytes compressed, 0, 4
    size = CLng(compressed(0)) + CLng(compressed(1)) * 256 + CLng(compressed(2)) * 65536
    If compressed(3) <> 0 Or size < 1 Or size > 2000000 Then Err.Raise 5, "ND_UnpackEmbedded", ND_U("041D 0435 043A 043E 0440 0435 043A 0442 043D 0438 0439 0020 0440 043E 0437 043C 0456 0440 0020 0434 0430 043D 0438 0445 002E")
    ReDim result(0 To size - 1)
    p = 4
    Do While written < size
        control = ND_ReadU8(compressed, p)
        If control < 128 Then
            count = control + 1
            If written + count > size Then Err.Raise 5, "ND_UnpackEmbedded", ND_U("041D 0435 043A 043E 0440 0435 043A 0442 043D 0430 0020 0434 043E 0432 0436 0438 043D 0430 0020 0431 043B 043E 043A 0430 002E")
            ND_RequireBytes compressed, p, count
            For i = 1 To count
                result(written) = compressed(p)
                p = p + 1
                written = written + 1
            Next i
        Else
            count = control - 128 + 3
            distance = ND_ReadU16(compressed, p)
            If distance < 1 Or distance > written Or written + count > size Then Err.Raise 5, "ND_UnpackEmbedded", ND_U("041D 0435 043A 043E 0440 0435 043A 0442 043D 0435 0020 043F 043E 0441 0438 043B 0430 043D 043D 044F 0020 043F 0456 0434 0020 0447 0430 0441 0020 0440 043E 0437 043F 0430 043A 0443 0432 0430 043D 043D 044F 002E")
            For i = 1 To count
                result(written) = result(written - distance)
                written = written + 1
            Next i
        End If
    Loop
    If p <> UBound(compressed) + 1 Then Err.Raise 5, "ND_UnpackEmbedded", ND_U("041D 0435 043E 0447 0456 043A 0443 0432 0430 043D 0430 0020 0434 043E 0432 0436 0438 043D 0430 0020 0441 0442 0438 0441 043D 0435 043D 0438 0445 0020 0434 0430 043D 0438 0445 002E")
    ND_UnpackEmbedded = result
End Function

Private Sub ND_RequireBytes(ByRef data() As Byte, ByVal position As Long, ByVal count As Long)
    If position < LBound(data) Or count < 0 Or position + count > UBound(data) + 1 Then
        Err.Raise 5, "ND_RequireBytes", ND_U("0412 0438 0445 0456 0434 0020 0437 0430 0020 043C 0435 0436 0456 0020 0434 0430 043D 0438 0445 002E 0020 041F 043E 0437 0438 0446 0456 044F 003A 0020") & position & "; count=" & count & "; size=" & (UBound(data) + 1)
    End If
End Sub

Public Function ND_ReadU8(ByRef data() As Byte, ByRef position As Long) As Long
    ND_RequireBytes data, position, 1
    ND_ReadU8 = data(position)
    position = position + 1
End Function

Public Function ND_ReadU16(ByRef data() As Byte, ByRef position As Long) As Long
    ND_RequireBytes data, position, 2
    ND_ReadU16 = CLng(data(position)) + CLng(data(position + 1)) * 256
    position = position + 2
End Function

Public Function ND_ReadText(ByRef data() As Byte, ByRef position As Long) As String
    Dim n As Long, i As Long, v As Long, s As String
    n = ND_ReadU16(data, position)
    ND_RequireBytes data, position, n * 2
    s = String$(n, vbNullChar)
    For i = 1 To n
        v = ND_ReadU16(data, position)
        Mid$(s, i, 1) = ChrW(v)
    Next i
    ND_ReadText = s
End Function

Private Function ReadF32(ByRef data() As Byte, ByRef position As Long) As Double
    Dim mantissa As Long, exponent As Long, sign As Double
    ND_RequireBytes data, position, 4
    mantissa = CLng(data(position)) + CLng(data(position + 1)) * 256 + (CLng(data(position + 2)) And 127) * 65536
    exponent = CLng(data(position + 2)) \ 128 + (CLng(data(position + 3)) And 127) * 2
    sign = 1#
    If data(position + 3) >= 128 Then sign = -1#
    position = position + 4
    If exponent = 255 Then Err.Raise 5, "ReadF32", ND_U("041D 0435 043A 043E 0440 0435 043A 0442 043D 0438 0439 0020 043A 043E 0435 0444 0456 0446 0456 0454 043D 0442 0020 043C 043E 0434 0435 043B 0456 002E")
    If exponent = 0 Then
        ReadF32 = sign * (mantissa / 8388608#) * (2# ^ -126)
    Else
        ReadF32 = sign * (1# + mantissa / 8388608#) * (2# ^ (exponent - 127))
    End If
End Function

Public Sub ND_EnsureData()
    If mReady Then Exit Sub
    Dim data() As Byte, p As Long, stateCount As Long, charCount As Long, other As Long
    Dim i As Long, j As Long, r As Long, g As Long, c As Long, n As Long, code As Long
    Dim weightCount As Long, k As Long, sum As Double
    Dim errNum As Long, errDescription As String, errSource As String, phase As String
    On Error GoTo Failed
    phase = "ND_UnpackEmbedded"
    data = ND_UnpackEmbedded(ND_EncodedData())
    phase = "Header"
    ND_RequireBytes data, 0, 11
    If data(0) <> 78 Or data(1) <> 68 Or data(2) <> 66 Or data(3) <> 49 Then Err.Raise 5, "ND_EnsureData", ND_U("041D 0435 043A 043E 0440 0435 043A 0442 043D 0430 0020 0432 0435 0440 0441 0456 044F 0020 0434 0430 043D 0438 0445 002E")
    p = 4
    stateCount = ND_ReadU16(data, p)
    mDfaWidth = ND_ReadU16(data, p)
    charCount = ND_ReadU16(data, p)
    other = ND_ReadU8(data, p)
    phase = "CharMap"
    ReDim mCharMap(0 To 65535)
    ReDim mRecentWords(0 To 2047)
    ReDim mRecentClass(0 To 2047)
    For i = 0 To 65535
        mCharMap(i) = other
    Next i
    For i = 1 To charCount
        code = ND_ReadU16(data, p)
        mCharMap(code) = ND_ReadU8(data, p)
    Next i
    phase = "Transitions"
    ReDim mTransition(0 To stateCount * mDfaWidth - 1)
    For i = LBound(mTransition) To UBound(mTransition)
        mTransition(i) = ND_ReadU16(data, p)
    Next i
    phase = "Winners"
    ReDim mWinner(0 To stateCount * 10 - 1)
    For i = LBound(mWinner) To UBound(mWinner)
        mWinner(i) = ND_ReadU8(data, p)
    Next i
    phase = "Rules"
    n = ND_ReadU16(data, p)
    ReDim mGroupCount(1 To n)
    ReDim mGroupSize(1 To n, 1 To 3)
    ReDim mEnabled(1 To n, 0 To 6)
    ReDim mAction(1 To n, 0 To 6, 1 To 3)
    ReDim mReplacement(1 To n, 0 To 6, 1 To 3)
    For r = 1 To n
        mGroupCount(r) = ND_ReadU8(data, p)
        For g = 1 To mGroupCount(r)
            mGroupSize(r, g) = ND_ReadU8(data, p)
        Next g
        For c = 0 To 6
            mEnabled(r, c) = (ND_ReadU8(data, p) <> 0)
            If mEnabled(r, c) Then
                For g = 1 To mGroupCount(r)
                    mAction(r, c, g) = ND_ReadU8(data, p)
                    If mAction(r, c, g) <> 0 Then
                        mReplacement(r, c, g) = ND_ReadText(data, p)
                    End If
                Next g
            End If
        Next c
    Next r
    phase = "Cache"
    mCacheCount = ND_ReadU16(data, p)
    ReDim mCacheWord(0 To mCacheCount - 1)
    ReDim mCacheClass(0 To mCacheCount - 1)
    For i = 0 To mCacheCount - 1
        mCacheWord(i) = ND_ReadText(data, p)
        mCacheClass(i) = ND_ReadU8(data, p)
    Next i
    phase = "Weights"
    weightCount = ND_ReadU16(data, p)
    If weightCount <> 1089 Then Err.Raise 5, "ND_EnsureData", ND_U("041D 0435 043E 0447 0456 043A 0443 0432 0430 043D 0438 0439 0020 0440 043E 0437 043C 0456 0440 0020 043C 043E 0434 0435 043B 0456 002E")
    ReDim mWeight(0 To weightCount - 1)
    For i = 0 To weightCount - 1
        mWeight(i) = ReadF32(data, p)
    Next i
    If p <> UBound(data) + 1 Then Err.Raise 5, "ND_EnsureData", ND_U("041D 0435 043E 0447 0456 043A 0443 0432 0430 043D 0430 0020 0434 043E 0432 0436 0438 043D 0430 0020 0434 0430 043D 0438 0445 002E")
    ' Precompute embedding * input kernel + bias for the 34-character alphabet.
    phase = "Model"
    mModelAlphabet = ND_U("0430 0431 0432 0433 0491 0434 0435 0454 0436 0437 0438 0456 0457 0439 043A 043B 043C 043D 043E 043F 0440 0441 0442 0443 0444 0445 0446 0447 0448 0449 044C 044E 044F")
    For i = 0 To 33
        For j = 0 To 15
            sum = mWeight(1056 + j)
            For k = 0 To 15
                sum = sum + mWeight(i * 16 + k) * mWeight(544 + k * 16 + j)
            Next k
            mInput(i, j) = sum
        Next j
    Next i
    mReady = True
    Exit Sub
Failed:
    errNum = Err.Number
    errDescription = Err.Description
    errSource = Err.Source
    mReady = False
    Err.Raise errNum, "ND_EnsureData/" & phase & "/" & errSource, errDescription & " [p=" & p & "]"
End Sub

Public Function ND_RuleFor(ByVal lowerWord As String, ByVal gender As Long, ByVal slot As Long) As Long
    Dim state As Long, i As Long, code As Long
    For i = 1 To Len(lowerWord)
        code = ND_Code(Mid$(lowerWord, i, 1))
        state = mTransition(state * mDfaWidth + CLng(mCharMap(code)))
    Next i
    ND_RuleFor = mWinner(state * 10 + (gender - 1) * 5 + slot)
End Function

Public Function ND_ApplyRule(ByVal word As String, ByVal rule As Long, ByVal grammaticalCase As Long) As String
    Dim prefixLen As Long, g As Long, pos As Long, part As String, result As String
    ND_ApplyRule = word
    If rule = 0 Then Exit Function
    If Not mEnabled(rule, grammaticalCase) Then Exit Function
    prefixLen = Len(word)
    For g = 1 To mGroupCount(rule)
        prefixLen = prefixLen - mGroupSize(rule, g)
    Next g
    If prefixLen < 0 Then Exit Function
    result = Left$(word, prefixLen)
    pos = prefixLen + 1
    For g = 1 To mGroupCount(rule)
        part = Mid$(word, pos, mGroupSize(rule, g))
        pos = pos + mGroupSize(rule, g)
        Select Case mAction(rule, grammaticalCase, g)
            Case 1: part = part & mReplacement(rule, grammaticalCase, g)
            Case 2: part = mReplacement(rule, grammaticalCase, g)
        End Select
        result = result & part
    Next g
    ND_ApplyRule = ND_CopyCase(word, result)
End Function

Public Function ND_Classify(ByVal lowerWord As String) As Long
    ' 1 = noun, 2 = adjective; final sigmoid threshold is equivalent to logit >= 0.
    Dim lo As Long, hi As Long, middle As Long, cmp As Long, h As Long
    Dim i As Long, j As Long, k As Long, pos As Long, idx As Long, ln As Long
    Dim state(0 To 15) As Double, nextState(0 To 15) As Double, sum As Double
    lo = 0
    hi = mCacheCount - 1
    Do While lo <= hi
        middle = (lo + hi) \ 2
        cmp = StrComp(lowerWord, mCacheWord(middle), vbBinaryCompare)
        If cmp = 0 Then
            ND_Classify = mCacheClass(middle)
            Exit Function
        ElseIf cmp < 0 Then
            hi = middle - 1
        Else
            lo = middle + 1
        End If
    Loop
    For i = 1 To Len(lowerWord)
        h = (h * 131 + ND_Code(Mid$(lowerWord, i, 1))) Mod 2048
    Next i
    If mRecentClass(h) <> 0 Then
        If StrComp(mRecentWords(h), lowerWord, vbBinaryCompare) = 0 Then
            ND_Classify = mRecentClass(h)
            Exit Function
        End If
    End If
    ln = Len(lowerWord)
    For pos = 1 To 20
        i = ln - 20 + pos
        idx = 0
        If i > 0 Then idx = InStr(1, mModelAlphabet, Mid$(lowerWord, i, 1), vbBinaryCompare)
        For j = 0 To 15
            sum = mInput(idx, j)
            For k = 0 To 15
                sum = sum + state(k) * mWeight(800 + k * 16 + j)
            Next k
            If sum < 0# Then sum = 0#
            nextState(j) = sum
        Next j
        For j = 0 To 15
            state(j) = nextState(j)
        Next j
    Next pos
    sum = mWeight(1088)
    For j = 0 To 15
        sum = sum + state(j) * mWeight(1072 + j)
    Next j
    If sum >= 0# Then
        ND_Classify = 1
    Else
        ND_Classify = 2
    End If
    mRecentWords(h) = lowerWord
    mRecentClass(h) = ND_Classify
End Function
