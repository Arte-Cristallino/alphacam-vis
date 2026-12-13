'--------------------extractBetween---------------------------------------------------'
Public Function extractBetween(ByVal strMain As String, str1 As String, str2 As String, Optional reverse As Boolean) As String
    Dim i As Integer, j As Integer, temp As Variant
    On Error GoTo errhandler:
    If reverse = True Then
        i = InStrRev(strMain, str1)
        j = InStrRev(strMain, str2)
        If Abs(j - i) < Len(str1) Then j = InStrRev(strMain, str2, i)
            If i = j Then
            j = InStrRev(strMain, str2, i - 1)
        End If
    Else
        i = InStr(1, strMain, str1)
        j = InStr(1, strMain, str2)
        If Abs(j - i) < Len(str1) Then j = InStr(i + Len(str1), strMain, str2)
        If i = j Then
            j = InStr(i + 1, strMain, str2)
        End If
    End If
    If i = 0 And j = 0 Then GoTo errhandler:
    If j = 0 Then j = Len(strMain) + Len(str2)
    If i = 0 Then i = Len(strMain) + Len(str1)
    If i > j And j <> 0 Then
        temp = j
        j = i
        i = temp
        temp = str2
        str2 = str1
        str1 = temp
    End If
    i = i + Len(str1)
    extractBetween = Mid(strMain, i, j - i)
    Exit Function
errhandler:
    'dato mancante: la macro si ferma, ma dice cosa cercava e dove
    MsgBox "Non trovo '" & str1 & "' ... '" & str2 & "' in:" & vbNewLine & strMain, vbExclamation
    End
End Function
'--------------------extractAfter-----------------------------------------------------'
Public Function extractAfter(ByVal strMain As String, str As String) As String
    Dim i As Integer, j As Integer, temp As Variant
    On Error GoTo errhandler:
    i = InStr(1, strMain, str)
    If i = 0 Then GoTo errhandler:
    i = i + Len(str) - 1
    extractAfter = Right(strMain, Len(strMain) - i)
    Exit Function
errhandler:
    'dato mancante: la macro si ferma, ma dice cosa cercava e dove
    MsgBox "Non trovo '" & str & "' in:" & vbNewLine & strMain, vbExclamation
    End
End Function
'------------------------str2dou--------------------------------------------------------'
Public Function str2dou(ByVal num As String) As Double
    ' numero scritto con la virgola o con il punto, qualunque siano le impostazioni di Windows
    str2dou = Val(Replace(Trim$(num), ",", "."))
End Function
'----------------isnum(check se numero e sostituisce virgola)---------------------------'
Public Function isnum(X As String) As Boolean
    isnum = IsNumeric(Replace(X, ",", "."))
End Function
'----------acos()-----------------------------------------------------------------------'
Public Function acos(X As Double) As Double
    If X > 1 Or X < -1 Then
        MsgBox "errore angolo"
    ElseIf X = 1 Then
        acos = 0
    ElseIf X = -1 Then
        acos = 4 * Atn(1)
    Else
        acos = Atn(-X / Sqr(-X * X + 1)) + 2 * Atn(1)
    End If
End Function
'---------------pi----------------------------------------------------------------------'
Public Function pi() As Double
    pi = 4 * Atn(1)
End Function
