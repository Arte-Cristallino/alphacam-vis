Option Explicit
'set focus a esc
Private Sub UserForm_Activate()
    ESC.SetFocus
End Sub
'esc click
Public Sub ESC_Click()
    funzioni.back
    Me.Hide
End Sub
'chiusura figura
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    funzioni.back
    Me.Hide
End Sub
