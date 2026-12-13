Option Explicit
Function InitAlphacamAddIn(AcamVersion As Long) As Integer
    Dim frm As Frame
    Set frm = App.Frame
    frm.AddMenuItem2 "VIS", "launcher", acamMenuNEW, "NASCONDI"
    frm.AddButton frm.CreateButtonBar("VIS"), "VIS.bmp", frm.LastMenuCommandID
    InitAlphacamAddIn = 1
End Function
Function launcher() 'funzione chiamata dal bottone che apre userform base'
    Main.Run
End Function
