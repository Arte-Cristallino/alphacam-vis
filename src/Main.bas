Option Explicit

Public Sub Run()
  '-----percorso cartella in StartUp (cambia) -----------------------'
  Dim MyDir As String: MyDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup\VIS"
  Dim InfoDir As String: InfoDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup\CNC"
  Dim INFO As drwINFO
  '--------------INIZIO PROGRAMMA------------------------------------'
  App.SelectPost (MyDir + "\PP.arp")
  Dim drw As Drawing: Set drw = App.ActiveDrawing
  '-------- salvo punto di undo -------------------------------------'
  App.SetUndoPoint
  drw.ScreenUpdating = False
  '------------ leggo info da disegno e da database -----------------'
  readInfo InfoDir, INFO
  If Not readOP(drw, INFO) Then
    MsgBox ("inserisci solido o grezzo")
    Exit Sub
  End If
  On Error GoTo errore
  '------------ eseguo tutto se conferma form -----------------------'
  comunica INFO.PANEL_X, INFO.PANEL_Y, INFO.PANEL_Z, INFO.Xoff, INFO.Yoff, INFO.TRG
  On Error GoTo errore
  drw.OutputNC MyDir + "\VISUAL", 0, 0
  On Error GoTo errore
  visualizza.Main drw, MyDir, INFO.FILTER
  On Error GoTo errore
  figura.Show
  
  GoTo fine
errore:
  MsgBox ("errore")
fine:
  drw.ScreenUpdating = True
  
End Sub
