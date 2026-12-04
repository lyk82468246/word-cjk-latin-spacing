Attribute VB_Name = "CjkLatinSpacingTools"
Option Explicit

' Normalize spaces only when adjacent characters are CJK Han and Latin/digit.
' No non-ASCII characters are embedded in this source file.
Public Sub NormalizeCjkLatinSpacingV2()
    Dim doc As Document
    Dim para As Paragraph
    Dim s As String
    Dim basePos As Long
    Dim paraNo As Long
    Dim i As Long, firstGap As Long, lastGap As Long
    Dim protectedGap As Long
    Dim removed As Long, keptCount As Long
    Dim normalGaps As Long, otherGaps As Long
    Dim oldUpdating As Boolean
    Dim undoStarted As Boolean
    Dim candidate As Boolean
    Dim errorText As String

    Set doc = ActiveDocument
    oldUpdating = Application.ScreenUpdating
    On Error GoTo Fail
    Application.ScreenUpdating = False

    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "Normalize CJK/Latin spacing"
    undoStarted = (Err.Number = 0)
    Err.Clear
    On Error GoTo Fail

    ' Walk backward so document character offsets remain stable.
    For paraNo = doc.Paragraphs.Count To 1 Step -1
        Set para = doc.Paragraphs(paraNo)
        s = para.Range.Text
        basePos = para.Range.Start
        protectedGap = NCLS_HeadingGap(s, _
            para.Range.ParagraphFormat.OutlineLevel <> wdOutlineLevelBodyText)

        i = Len(s)
        Do While i >= 1
            If NCLS_IsGap(Mid$(s, i, 1)) Then
                lastGap = i
                firstGap = i
                Do While firstGap > 1
                    If Not NCLS_IsGap(Mid$(s, firstGap - 1, 1)) Then Exit Do
                    firstGap = firstGap - 1
                Loop

                If Mid$(s, firstGap, 1) = " " Then
                    normalGaps = normalGaps + 1
                Else
                    otherGaps = otherGaps + 1
                End If

                candidate = False
                If firstGap > 1 And lastGap < Len(s) Then
                    candidate = _
                        (NCLS_IsHan(Mid$(s, firstGap - 1, 1)) And _
                         NCLS_IsWestern(Mid$(s, lastGap + 1, 1))) Or _
                        (NCLS_IsWestern(Mid$(s, firstGap - 1, 1)) And _
                         NCLS_IsHan(Mid$(s, lastGap + 1, 1)))
                End If

                If candidate Then
                    If firstGap = protectedGap Then
                        keptCount = keptCount + 1
                    Else
                        doc.Range(basePos + firstGap - 1, _
                                  basePos + lastGap).Delete
                        removed = removed + (lastGap - firstGap + 1)
                    End If
                End If
                i = firstGap - 1
            Else
                i = i - 1
            End If
        Loop
    Next paraNo

    If undoStarted Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = oldUpdating

    MsgBox "Finished." & vbCrLf & _
           "Characters removed: " & removed & vbCrLf & _
           "Heading gaps preserved: " & keptCount & vbCrLf & _
           "Normal-space groups seen: " & normalGaps & vbCrLf & _
           "Other-space groups seen: " & otherGaps, _
           vbInformation, "CJK/Latin spacing"
    Exit Sub

Fail:
    errorText = Err.Description
    On Error Resume Next
    If undoStarted Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = oldUpdating
    MsgBox "Error: " & errorText, vbExclamation, "CJK/Latin spacing"
End Sub

' Select a short document sample and run this to inspect Unicode code units.
Public Sub InspectSelectedUnicode()
    Dim s As String, result As String
    Dim i As Long, u As Long, limit As Long

    s = Selection.Range.Text
    If Len(s) = 0 Then
        MsgBox "Select a short text sample first.", vbInformation
        Exit Sub
    End If

    limit = Len(s)
    If limit > 50 Then limit = 50
    For i = 1 To limit
        u = NCLS_CodeUnit(Mid$(s, i, 1))
        result = result & "U+" & Right$("0000" & Hex$(u), 4) & " "
        If i Mod 6 = 0 Then result = result & vbCrLf
    Next i
    If Len(s) > limit Then result = result & vbCrLf & "(truncated)"

    MsgBox result, vbInformation, "Selected Unicode code units"
End Sub

Private Function NCLS_CodeUnit(ByVal ch As String) As Long
    If Len(ch) = 0 Then Exit Function
    NCLS_CodeUnit = AscW(ch)
    If NCLS_CodeUnit < 0 Then NCLS_CodeUnit = NCLS_CodeUnit + 65536
End Function

Private Function NCLS_IsGap(ByVal ch As String) As Boolean
    Dim u As Long
    u = NCLS_CodeUnit(ch)
    NCLS_IsGap = (u = 32 Or u = 160 Or _
                  (u >= &H2000 And u <= &H200B) Or _
                  u = 8239 Or u = 8287 Or _
                  u = 12288 Or u = 65279)
End Function

Private Function NCLS_IsHan(ByVal ch As String) As Boolean
    Dim u As Long
    u = NCLS_CodeUnit(ch)
    NCLS_IsHan = ((u >= 13312 And u <= 19903) Or _
                  (u >= 19968 And u <= 40959) Or _
                  (u >= 63744 And u <= 64255) Or _
                  u = 12295)
End Function

Private Function NCLS_IsWestern(ByVal ch As String) As Boolean
    Dim u As Long
    u = NCLS_CodeUnit(ch)
    NCLS_IsWestern = ((u >= 48 And u <= 57) Or _
                      (u >= 65 And u <= 90) Or _
                      (u >= 97 And u <= 122) Or _
                      (u >= &HC0 And u <= &HD6) Or _
                      (u >= &HD8 And u <= &HF6) Or _
                      (u >= &HF8 And u <= &H2AF) Or _
                      (u >= &H1E00 And u <= &H1EFF))
End Function

Private Function NCLS_IsDigit(ByVal ch As String) As Boolean
    Dim u As Long
    u = NCLS_CodeUnit(ch)
    NCLS_IsDigit = (u >= 48 And u <= 57)
End Function

' Returns the 1-based start of the protected gap following a heading number.
' In body paragraphs, a heading number must contain at least one numeric dot.
Private Function NCLS_HeadingGap(ByVal s As String, _
                                 ByVal styledHeading As Boolean) As Long
    Dim p As Long, n As Long, dotCount As Long
    n = Len(s)
    p = 1

    Do While p <= n
        If Not NCLS_IsGap(Mid$(s, p, 1)) And _
           Mid$(s, p, 1) <> vbTab Then Exit Do
        p = p + 1
    Loop

    If p > n Then Exit Function
    If Not NCLS_IsDigit(Mid$(s, p, 1)) Then Exit Function

    Do While p <= n
        If Not NCLS_IsDigit(Mid$(s, p, 1)) Then Exit Do
        p = p + 1
    Loop

    Do While p < n
        If Mid$(s, p, 1) <> "." Then Exit Do
        If Not NCLS_IsDigit(Mid$(s, p + 1, 1)) Then Exit Do
        dotCount = dotCount + 1
        p = p + 1
        Do While p <= n
            If Not NCLS_IsDigit(Mid$(s, p, 1)) Then Exit Do
            p = p + 1
        Loop
    Loop

    If dotCount = 0 And Not styledHeading Then Exit Function

    ' Allow 1. or 2.1. at the end of a numbering prefix.
    If p <= n Then
        If Mid$(s, p, 1) = "." Then p = p + 1
    End If
    If p > n Then Exit Function
    If NCLS_IsGap(Mid$(s, p, 1)) Then NCLS_HeadingGap = p
End Function
