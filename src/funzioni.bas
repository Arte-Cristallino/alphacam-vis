'---------- get settings -------------------------------------------'
Public Function readOP(ByRef drw As Drawing, ByRef INFO As drwINFO) As Boolean
  If drw.SolidParts.Count > 0 Then
    Dim SOLID As SolidPart: Set SOLID = drw.SolidParts(1)
    INFO.PANEL_X = Replace(CStr(Abs(SOLID.maxX - SOLID.minX)), ",", ".")
    INFO.PANEL_Y = Replace(CStr(Abs(SOLID.maxY - SOLID.minY)), ",", ".")
    INFO.PANEL_Z = Replace(CStr(Abs(SOLID.maxZ - SOLID.minZ)), ",", ".")
  '-----------no solido --> se ho un grezzo lo leggo-----------------'
  Else
    Dim lyr As Layer, GREZZO As Boolean
    For Each lyr In drw.Layers
        If lyr.Name = "MATERIALE GREZZO" Then
            Dim minX As Double, minY As Double, minZ As Double, maxX As Double, maxY As Double, maxZ As Double
            lyr.Geometries(1).GetFeedExtentXYG minX, minY, maxX, maxY
            minZ = lyr.Geometries(1).Attribute("LicomUKDMBGeoZLevelBottom")
            maxZ = lyr.Geometries(1).Attribute("LicomUKDMBGeoZLevelTop")
            INFO.PANEL_X = Replace(CStr(Abs(maxX - minX)), ",", ".")
            INFO.PANEL_Y = Replace(CStr(Abs(maxY - minY)), ",", ".")
            INFO.PANEL_Z = Replace(CStr(Abs(maxZ - minZ)), ",", ".")
            GREZZO = True
        End If
    Next lyr
    If Not GREZZO Then
        readOP = False
        Exit Function
    End If
  End If
  readOP = True
End Function
'---------- get settings -------------------------------------------'
Public Function readInfo(InfoDir As String, ByRef INFO As drwINFO)
  Dim Pin As Integer: Pin = FreeFile()
  '-----apro database e setto valori---------------------------------'
  Open InfoDir + "\DATA" For Input As #Pin
    Dim A() As String: A = Split(Input$(LOF(Pin), #Pin), vbNewLine)
  Close #Pin
  Dim i As Long
  For i = 0 To UBound(A)
    If InStr(A(i), "TRG") <> 0 Then
        INFO.TRG = extractAfter(A(i), "TRG = ")
    ElseIf InStr(A(i), "OFFSET") <> 0 Then
        INFO.Xoff = Replace(extractBetween(A(i), " OX = ", " OY = "), ",", ".")
        INFO.Yoff = Replace(extractAfter(A(i), " OY = "), ",", ".")
    ElseIf InStr(A(i), "FILTRO") <> 0 Then
        INFO.FILTER(0) = CDbl(Replace(extractBetween(A(i), "dX = ", " dY = "), ".", ","))
        INFO.FILTER(1) = CDbl(Replace(extractBetween(A(i), "dY = ", " dZ = "), ".", ","))
        INFO.FILTER(2) = CDbl(Replace(extractBetween(A(i), "dZ = ", " dARC = "), ".", ","))
        INFO.FILTER(3) = CDbl(Replace(extractBetween(A(i), "dARC = ", " dANG = "), ".", ","))
        INFO.FILTER(4) = CDbl(Replace(extractAfter(A(i), "dANG = "), ".", ","))
    End If
  Next
End Function
'------------- torno indietro ----------------------------'
Public Function back()
    Dim drw As Drawing
    Set drw = App.ActiveDrawing
    '------ritorno a punto salvato-------------------------'
    drw.undo
    '------------------------------------------------------'
End Function
'----------START-------------------------------------------------------------------------'
Function START(ByRef drw As Drawing, line As String, ByRef LX As Double, ByRef LY As Double, ByRef LZ As Double)
    LX = str2dou(extractBetween(line, "LX=", " LY="))
    LY = str2dou(extractBetween(line, "LY=", " LZ="))
    LZ = str2dou(extractAfter(line, "LZ="))
End Function
'-----------------definisco ORIGINE e OFFSET-------------------------------------------------'
Public Function origine(ByRef drw As Drawing, line As String, ByRef OX As Double, ByRef OY As Double)
    OX = str2dou(extractBetween(line, "XO=", " YO="))
    OY = str2dou(extractAfter(line, "YO="))
    Dim OZ As Double: OZ = 0
End Function
'--------------leggo il nome della fresa usata--------------------------------'
Public Function Ilav_CUA(line As String, ByRef NOMUT As String)
    NOMUT = extractBetween(line, "ST1=" & Chr(34), Chr(34) & " L=PCUA")
End Function
'-------------inizio lavorazione----------------------------------------------'
Public Function Ilav_ON(ByRef MD As MillData, ByRef MTP As MillManualToolPath, line As String, ByRef NOMUT As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef firstlav As Integer, ByRef PRF As Double, ByRef S As Double, ByRef VI As Double, ByRef VF As Double)
    'inizializzo a valori sicuri
    S = 18000
    VI = 3000
    VF = 3000
    'se prima lavorazione aggiorno a successive
    If firstlav = 1 Then
        firstlav = 0
    'se lavorazione successiva chiudo precedente
    ElseIf firstlav = 0 Then
        MTP.Finish
    End If
    'lavorazioni con G1 da rapidi non hanno velocità --> leggo da frese
    If Not InStr(line, " CHECKSPEED") Then
        VI = str2dou(extractBetween(line, " F=", " VF="))
        VF = str2dou(extractBetween(line, " VF=", " S="))
        S = str2dou(extractBetween(line, "S=", " L=PON"))
    End If
        PRF = str2dou(extractBetween(line, " PRF=", " F="))
    If InStr(line, " X") Then
        X0 = str2dou(extractBetween(line, " X", " Y"))
    End If
    If InStr(line, " Y") Then
        Y0 = str2dou(extractBetween(line, " Y", " Z"))
    End If
    If InStr(line, " Z") Then
        Z0 = str2dou(extractBetween(line, " Z=", " TP"))
    End If
    Set MD = App.CreateMillData
    Set MTP = MD.ManualToolPath(X0, Y0, Z0)
End Function
'----------------stampo i segmenti-----------------------------------'
Public Function SEG(ByRef MTP As MillManualToolPath, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, NOMUT As String, ByRef lastlav As Integer, FILTER() As Double)
    Dim X1 As Double: X1 = X0
    Dim Y1 As Double: Y1 = X0
    Dim Z1 As Double: Z1 = X0
    'estraggo coordinate
    If InStr(line, " X") <> 0 Then
        X1 = str2dou(extractBetween(line, " X", " Y"))
    End If
    If InStr(line, " Y") <> 0 Then
        Y1 = str2dou(extractBetween(line, " Y", " Z"))
    End If
    If InStr(line, " Z") <> 0 Then
        Z1 = str2dou(extractBetween(line, " Z", " G1"))
    End If
    'elimino i movimenti nulli
    If Not (Abs(X1 - X0) <= FILTER(0) And Abs(Y1 - Y0) <= FILTER(1) And Abs(Z1 - Z0) <= FILTER(2)) Then
        lastlav = 1
        MTP.Add3DLine X1, Y1, Z1
        'aggiorno la posizione
        X0 = X1
        Y0 = Y1
        Z0 = Z1
    End If
End Function
'----------------stampo gli archi-----------------------------------'
Public Function ARC(ByRef MTP As MillManualToolPath, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef R As Double, NOMUT As String, ByRef lastlav As Integer, FILTER() As Double)
    Dim up180 As Boolean: up180 = False
    Dim CW As Boolean
    Dim X1 As Double: X1 = X0
    Dim Y1 As Double: Y1 = Y0
    Dim Z1 As Double: Z1 = Z0
    Dim Xc As Double: Xc = 0
    Dim Yc As Double: Yc = 0
    'estraggo coordinate
    If InStr(line, " X") <> 0 Then
        X1 = str2dou(extractBetween(line, " X", " Y"))
    End If
    If InStr(line, " Y") <> 0 Then
        Y1 = str2dou(extractBetween(line, " Y", " Z"))
    End If
    If InStr(line, " Z") <> 0 Then
        Z1 = str2dou(extractBetween(line, " Z", " R"))
    End If
    If InStr(line, " R") <> 0 Then
        R = str2dou(extractBetween(line, " R", " G"))
    End If
    'calcolo parametri per trovare centro circonferenza relativa
    Dim q As Double: q = Sqr((X1 - X0) ^ 2 + (Y1 - Y0) ^ 2)
    Dim Xm As Double: Xm = (X1 + X0) / 2
    Dim Ym As Double: Ym = (Y1 + Y0) / 2
    Dim Dx As Double: Dx = Abs(Sqr(Abs((R) ^ 2 - (q / 2) ^ 2)) * (Y0 - Y1) / q)
    Dim Dy As Double: Dy = Abs(Sqr(Abs((R) ^ 2 - (q / 2) ^ 2)) * (X1 - X0) / q)
    'arco antiorario dato centro
    If InStr(line, " G5") Then
        If R >= 0 Then
            CW = False
        Else
            CW = True
        End If
        'tabelle logiche per centrare archi
        If (X0 >= X1) And (Y0 < Y1) Then
           Xc = Xm - Dx
           Yc = Ym - Dy
        ElseIf (X0 >= X1) And (Y0 >= Y1) Then
           Xc = Xm + Dx
           Yc = Ym - Dy
        ElseIf (X0 < X1) And (Y0 >= Y1) Then
           Xc = Xm + Dx
           Yc = Ym + Dy
        ElseIf (X0 < X1) And (Y0 < Y1) Then
           Xc = Xm - Dx
           Yc = Ym + Dy
        End If
    'arco orario dato centro
    ElseIf InStr(line, " G4") Then
        If R >= 0 Then
            CW = Tue
        Else
            CW = False
        End If
        If (X0 < X1) And (Y0 >= Y1) Then
            Xc = Xm - Dx
            Yc = Ym - Dy
        ElseIf (X0 < X1) And (Y0 < Y1) Then
            Xc = Xm + Dx
            Yc = Ym - Dy
        ElseIf (X0 >= X1) And (Y0 < Y1) Then
            Xc = Xm + Dx
            Yc = Ym + Dy
        ElseIf (X0 >= X1) And (Y0 >= Y1) Then
            Xc = Xm - Dx
            Yc = Ym + Dy
        End If
    End If
    'elimino le lavorazioni nulle
    If Not (Abs(X1 - X0) <= FILTER(0) And Abs(Y1 - Y0) <= FILTER(1) And Abs(Z1 - Z0) <= FILTER(2)) Then
        lastlav = 1
        Dim e As Double: e = Sqr((X0 - Xc) ^ 2 + (Y0 - Yc) ^ 2)
        Dim D As Double: D = Sqr((X1 - Xc) ^ 2 + (Y1 - Yc) ^ 2)
        Dim c As Double: c = Sqr((X1 - X0) ^ 2 + (Y1 - Y0) ^ 2)
        Dim ANG As Double: ANG = acos(((e) ^ 2 + (D) ^ 2 - (c) ^ 2) / (2 * e * D)) * 180 / pi
        
        '-----------ARC --> SEG quando filtrati-------------------------------------------
        If c < FILTER(3) And ANG < FILTER(4) Then
            Arc2Seg MTP, X0, Y0, Z0, X1, Y1, Z1, lastlav
            Exit Function
        End If
        '---------------------------------------------------------------------------------
        
        If ANG > 180 Then
            up180 = True
        End If
        MTP.Add3DArcPointRadius X1, Y1, Z1, Abs(R), CW, up180
        'aggiorno la posizione
        X0 = X1
        Y0 = Y1
        Z0 = Z1
    End If
End Function
'----------------ARC --> SEG se filtrato ----------------------------------------'
Public Function Arc2Seg(ByRef MTP As MillManualToolPath, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef X1 As Double, ByRef Y1 As Double, ByRef Z1 As Double, ByRef lastlav As Integer)
   lastlav = 1
   MTP.Add3DLine X1, Y1, Z1
   'aggiorno la posizione
   X0 = X1
   Y0 = Y1
   Z0 = Z1
End Function

'----------------tagli di lama-----------------------------------'
Public Function LAMA(ByRef drw As Drawing, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef lastlav As Integer, MyDir As String)
    Dim PRO As Double: PRO = str2dou(extractBetween(line, " PRF=", " VT="))
    Dim Xin As Double
    Dim Xf As Double
    Dim Yin As Double
    Dim Yf As Double
    Dim QX As Double
    Dim QY As Double
    Dim Left As Path
    Dim Right As Path
    Dim Middle As Path
    Dim MD As MillData
    'taglio verticale
    If InStr(line, " L=G7") Then
        Yin = str2dou(extractBetween(line, " YIN=", " YF="))
        Yf = str2dou(extractBetween(line, " YF=", " QX="))
        QX = str2dou(extractBetween(line, " QX=", " PRF="))
        Set Left = drw.Create2DLine(QX - 1.6, Yin, QX - 1.6, Yf)
        Set Right = drw.Create2DLine(QX + 1.6, Yin, QX + 1.6, Yf)
        Set Middle = drw.Create2DLine(QX, Yin, QX, Yf)
    'taglio orizzontale
    ElseIf InStr(line, " L=G9") Then
        Xin = str2dou(extractBetween(line, " XIN=", " XF="))
        Xf = str2dou(extractBetween(line, " XF=", " QY="))
        QY = str2dou(extractBetween(line, " QY=", " PRF="))
        Set Left = drw.Create2DLine(Xin, QY - 1.6, Xf, QY - 1.6)
        Set Right = drw.Create2DLine(Xin, QY + 1.6, Xf, QY + 1.6)
        Set Middle = drw.Create2DLine(Xin, QY, Xf, QY)
    End If
    
    'seleziono tool
    App.SelectTool MyDir + "\utensili\LAMA.art"
    'set mill data
    Middle.ToolInOut = acamOUTSIDE
    Middle.Selected = True
    Set MD = App.CreateMillData
    MD.SawOpenEnds = acamSawCUT_ON
    MD.FinalDepth = -PRO
    MD.NumberOfCuts = 1
    MD.saw
    lastlav = 0
End Function
'-----------fori oroizzontali----------------------------------------------------------------
Public Function FO(ByRef drw As Drawing, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef lastlav As Integer, LX As Double, LY As Double, LZ As Double, ByRef utensili() As String)
    'fori orizzontali solo con punte
    Dim QX As Double: QX = str2dou(extractBetween(line, " QX=", " QY="))
    Dim QY As Double: QY = str2dou(extractBetween(line, " QY=", " QZ="))
    Dim QZ As Double: QZ = str2dou(extractBetween(line, " QZ=", " QQN="))
    Dim NOMUT As String: NOMUT = str2dou(extractBetween(line, " TH=", " VF="))
    Dim TNM As String: TNM = extractBetween(line, " TNM=", " QX")
    Dim D As Double: D = DIA(NOMUT, utensili())
    Dim PRO As Double: PRO = str2dou(extractBetween(line, " PRF=", " L=G"))
    Dim pat As Path
    Const ATTR_GEO_Z_LEVEL_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const ATTR_GEO_Z_LEVEL_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    'faccia SX
    If InStr(line, " L=G1") Then
        drw.SetWorkPlane drw.CreateWorkPlane(0, 0, 0, 0, -1, 0, 0, 0, 1)
        Set pat = drw.CreateCircle(D, -QY, -QZ)
        pat.Attribute(ATTR_GEO_Z_LEVEL_TOP) = 0#
        pat.Attribute(ATTR_GEO_Z_LEVEL_BOTTOM) = -PRO#
        pat.Selected = True
    'faccia frontale
    ElseIf InStr(line, " L=G2") Then
        drw.SetWorkPlane drw.CreateWorkPlane(0, 0, 0, 1, 0, 0, 0, 0, 1)
        Set pat = drw.CreateCircle(D, QX, -QZ)
        pat.Attribute(ATTR_GEO_Z_LEVEL_TOP) = 0#
        pat.Attribute(ATTR_GEO_Z_LEVEL_BOTTOM) = -PRO#
        pat.Selected = True
    'faccia DX
    ElseIf InStr(line, " L=G3") Then
        drw.SetWorkPlane drw.CreateWorkPlane(LX, 0, 0, LX, 1, 0, LX, 0, 1)
        Set pat = drw.CreateCircle(D, QY, -QZ)
        pat.Attribute(ATTR_GEO_Z_LEVEL_TOP) = 0#
        pat.Attribute(ATTR_GEO_Z_LEVEL_BOTTOM) = -PRO#
        pat.Selected = True
    'faccia posteriore
    ElseIf InStr(line, " L=G4") Then
        drw.SetWorkPlane drw.CreateWorkPlane(0, LY, 0, -1, LY, 0, 0, LY, 1)
        Set pat = drw.CreateCircle(D, -QX, -QZ)
        pat.Attribute(ATTR_GEO_Z_LEVEL_TOP) = 0#
        pat.Attribute(ATTR_GEO_Z_LEVEL_BOTTOM) = -PRO#
        pat.Selected = True
    End If
    'seleziono utensile giusto
    App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\Punte a forare\" + TNM + ".art"
    'nuovo percorso utensile
    Dim MD As MillData
    Set MD = App.CreateMillData
    MD.AutoZ = True
    MD.DrillType = acamDRILL
    MD.HoleDepthIsShoulder = False
    MD.SafeRapidLevel = 30
    MD.FeedDownDistance = 3
    MD.DrillTap
    'torno al woorkplane base
    drw.SetWorkPlane drw.CreateWorkPlane(0, 0, 0, 1, 0, 0, 0, 1, 0)
    lastlav = 0
End Function
'-----------fori verticali-------------------------------------------------------------------
Public Function FV(ByRef drw As Drawing, line As String, ByRef NOMUT As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef lastlav As Integer, ByRef utensili() As String)
    'sia punte che frese
    X0 = str2dou(extractBetween(line, " X", " Y"))
    Y0 = str2dou(extractBetween(line, " Y", " QQN="))
    Z0 = 0 'livello di riferimento standard per PRF
    Dim PRO As Double: PRO = str2dou(extractBetween(line, " PRF=", " L="))
    NOMUT = extractBetween(line, " TH=", " VF=")
    Dim TNM As String: TNM = extractBetween(line, " TNM=", " X")
    Dim D As Double: D = DIA(NOMUT, utensili())
    Dim pat As Path: Set pat = drw.CreateCircle(D, X0, Y0)
    Const ATTR_GEO_Z_LEVEL_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const ATTR_GEO_Z_LEVEL_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    'creo percorso utensile
    pat.Attribute(ATTR_GEO_Z_LEVEL_TOP) = 0#
    pat.Attribute(ATTR_GEO_Z_LEVEL_BOTTOM) = -PRO#
    pat.Selected = True
    'seleziono utensile giusto
    If isnum(NOMUT) Then
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\Punte a forare\" + TNM + ".art"
    Else
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + TNM + ".art"
    End If
    'nuovo percorso utensile
    Dim MD As MillData
    Set MD = App.CreateMillData
    MD.AutoZ = True
    MD.DrillType = acamDRILL
    MD.HoleDepthIsShoulder = False
    MD.SafeRapidLevel = 30
    MD.FeedDownDistance = 3
    MD.DrillTap
    lastlav = 0
End Function
'-------------------info fresa velocità-------------------------------------------------'
Public Function infofresa(NOMUT As String, utensili() As String, ByRef S As Double, ByRef VF As Double)
    For i = 0 To UBound(utensili()) - 10
        If InStr(utensili(i + 8), NOMUT) Then
            S = str2dou(extractBetween(utensili(i + 5), "VELROT=", " VELMAX="))
            VF = str2dou(extractAfter(utensili(i + 10), "VF="))
            Exit Function
        End If
    Next i
End Function
'-----------getDia-------------------------------------------------------------'
Public Function DIA(TN As String, utensili() As String) As Double
    'punte
    If TN = "21" Or TN = "7" Or TN = "11" Or TN = "19" Or TN = "6" Or TN = "27" Or TN = "22" Or TN = "28" Then
        DIA = 8
    ElseIf TN = "23" Or TN = "26" Or TN = "14" Then
        DIA = 10
    ElseIf TN = "25" Or TN = "24" Or TN = "12" Then
        DIA = 14
    ElseIf TN = "17" Then
        DIA = 4
    ElseIf TN = "13" Or TN = "20" Then
        DIA = 5
    ElseIf TN = "18" Or TN = "8" Then
        DIA = 7
    ElseIf TN = "10" Then
        DIA = 15
    ElseIf TN = "15" Then
        DIA = 20
    ElseIf TN = "2" Then
        DIA = 35
    'frese
    ElseIf Not (isnum(TN)) Then
        For i = 0 To UBound(utensili()) - 10
            If InStr(utensili(i + 8), TN) Then
                DIA = str2dou(extractAfter(utensili(i + 3), "D=")) / 10000
            End If
        Next i
    End If
End Function
'------ funzione per passare dati al post ---------------------------'
Public Function comunica(PANEL_X As String, PANEL_Y As String, PANEL_Z As String, Xoff As String, Yoff As String, TRG As String)
    App.SetPostUserVariable "PANEL_X", PANEL_X
    App.SetPostUserVariable "PANEL_Y", PANEL_Y
    App.SetPostUserVariable "PANEL_Z", PANEL_Z
    App.SetPostUserVariable "XOFFSET", Xoff
    App.SetPostUserVariable "YOFFSET", Yoff
    App.SetPostUserVariable "DIST_REF", TRG
End Function
'-------stampo B su file.PAN--------------------------------------------------'
Public Function esporta(apri As String, B() As String)
    Dim Pout As Integer: Pout = FreeFile()
    Open apri For Output As #Pout
    For i = 0 To UBound(B)
        Print #Pout, B(i)
    Next
    Close #Pout
End Function
