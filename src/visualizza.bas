Option Explicit

Public Function Main(ByRef drw As Drawing, MyDir As String, FILTER() As Double)
Dim Pin As Integer: Pin = FreeFile()
Dim A() As String 'array dove salvo ISO'
Dim utensili() As String 'array dove leggo utensili'
Dim i As Long 'i=indice linea input ISO'
Dim line As String: line = ""
Dim NOMUT As String: NOMUT = ""
Dim firstlav As Integer: firstlav = 1
Dim lastlav As Integer: lastlav = 0
Dim PRF As Double: PRF = 0
Dim VI As Double: VI = 0
Dim VF As Double: VF = 0
Dim S As Double: S = 0
Dim LX As Double: LX = 0
Dim LY As Double: LY = 0
Dim LZ As Double: LZ = 0
Dim OX As Double: OX = 0
Dim OY As Double: OY = 0
Dim OZ As Double: OZ = 0
Dim X0 As Double: X0 = 0
Dim Y0 As Double: Y0 = 0
Dim Z0 As Double: Z0 = 0
Dim R As Double: R = 0
Dim lyr As Layer
Dim op As Operation
'-----------elimino le operazioni vecchie-------------------------------------'
drw.Clear False, False, True, False, False, False, False, False
'-----------inizializzo i milldata--------------------------------------------'
Dim MD As MillData
Dim MTP As MillManualToolPath
'--------apro il Pan e salvo tutto dentro lines() come string array-----------'
Open MyDir + "\VISUAL" For Input As #Pin
    A = Split(Input$(LOF(Pin), #Pin), vbNewLine)
Close #Pin
'---------apro file frese e lo leggo------------------------------------------'
Open MyDir + "/utensili/UTENSILI.DAT" For Input As #Pin
    utensili = Split(Input$(LOF(Pin), #Pin), vbNewLine)
Close #Pin
'--------inizio a ciclare-----------------------------------------------------'
For i = 0 To UBound(A)
    line = A(i)
    'chiudo lavorazione precedente
    If InStr(line, "L=POFF") <> 0 Then
        If lastlav = 1 Then
            MTP.Finish
        End If
        firstlav = 1
        lastlav = 0
    'inizio programma
    ElseIf InStr(line, "PARAMETRI:") <> 0 Then
        START drw, line, LX, LY, LZ
    'scrivo gli offset
    ElseIf InStr(line, "OFFSET:") <> 0 Then
        origine drw, line, OX, OY
    'leggo nome fresa e salvo in NOMUT
    ElseIf InStr(line, "L=PCUA") <> 0 Then
        Ilav_CUA line, NOMUT
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + NOMUT + ".art"
    'nuova lavorazione PON
    ElseIf InStr(line, "L=PON") <> 0 Then
        'controllo lunghezza lavorazione in anticipo
        Ilav_ON MD, MTP, line, NOMUT, X0, Y0, Z0, firstlav, PRF, S, VI, VF
    'segmento
    ElseIf InStr(Right(A(i), 3), " G1") <> 0 Then
        SEG MTP, line, X0, Y0, Z0, NOMUT, lastlav, FILTER
    'arco
    ElseIf InStr(Right(A(i), 3), " G4") <> 0 Or InStr(Right(A(i), 3), " G5") <> 0 Then
        ARC MTP, line, X0, Y0, Z0, R, NOMUT, lastlav, FILTER
    'lama
    ElseIf InStr(Right(A(i), 5), " L=G7") <> 0 Or InStr(Right(A(i), 5), " L=G9") <> 0 Then
        LAMA drw, line, X0, Y0, Z0, lastlav, MyDir
    'foro orizzontale
    ElseIf InStr(Right(A(i), 5), " L=G1") <> 0 Or InStr(Right(A(i), 5), " L=G2") <> 0 Or InStr(Right(A(i), 5), " L=G3") <> 0 Or InStr(Right(A(i), 5), " L=G4") <> 0 Then
        FO drw, line, X0, Y0, Z0, lastlav, LX, LY, LZ, utensili()
    'foro verticale
    ElseIf InStr(Right(A(i), 6), " L=G99") <> 0 Then
        FV drw, line, NOMUT, X0, Y0, Z0, lastlav, utensili()
    End If
Next
drw.ScreenUpdating = True

End Function
