
'-----------------------------------------------------------
Private Sub UserForm_Activate()
    PANdest.Value = INFO.PANdest
    LX.Value = INFO.PANEL_X
    LY.Value = INFO.PANEL_Y
    LZ.Value = INFO.PANEL_Z
    OX.Value = INFO.Xoff
    OY.Value = INFO.Yoff
    trigger.Value = INFO.TRG
    cutlength.Value = INFO.cutlength
    '----filtri----------
    FX.Value = CStr(INFO.FILTER(0))
    FY.Value = CStr(INFO.FILTER(1))
    FZ.Value = CStr(INFO.FILTER(2))
    ARC.Value = CStr(INFO.FILTER(3))
    ANG.Value = CStr(INFO.FILTER(4))
    '--------------------
    doALL = False
    PANname.SetFocus
End Sub
'-----------------------------------------------------------
Private Sub OK_Click()
    doALL = True
    Me.hide
End Sub
'-----------------------------------------------------------
Private Sub SALVA_Click()
    funzioni.writeINFO
End Sub
'-----------cambia destinazione pan--------------------------
Private Sub cambiaPAN_Click()
    Set Pin = CreateObject("Shell.Application")
    Set root = Pin.BrowseForFolder(0, "destinazione PAN", 1)
    If root Is Nothing Then
        MsgBox "Nessuna cartella selezionata"
    Else
        figura.PANdest.Value = root.self.path
        INFO.PANdest = root.self.path
    End If
End Sub
'------ trigger --------------------------------------------
Private Sub trigger_AfterUpdate()
    INFO.TRG = Replace(trigger.Value, ",", ".")
End Sub
'-------- PANname ------------------------------------------
Private Sub PANname_AfterUpdate()
    INFO.NOME = PANname.Value
    OK.SetFocus
End Sub
'-----------------------------------------------------------
Private Sub PANname_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then
        OK.SetFocus
    End If
End Sub
'-----------------------------------------------------------
Private Sub ANG_AfterUpdate()
    INFO.FILTER(4) = CDbl(Replace(ANG.Value, ".", ","))
End Sub
'-----------------------------------------------------------
Private Sub ARC_AfterUpdate()
    INFO.FILTER(3) = CDbl(Replace(ARC.Value, ".", ","))
End Sub
'-----------------------------------------------------------
Private Sub cutlength_AfterUpdate()
    INFO.cutlength = CLng(Replace(cutlength.Value, ".", ","))
End Sub
'-----------------------------------------------------------
Private Sub FX_AfterUpdate()
    INFO.FILTER(0) = CDbl(Replace(FX.Value, ".", ","))
End Sub
'-----------------------------------------------------------
Private Sub FY_AfterUpdate()
    INFO.FILTER(1) = CDbl(Replace(FY.Value, ".", ","))
End Sub
'-----------------------------------------------------------
Private Sub FZ_AfterUpdate()
    INFO.FILTER(2) = CDbl(Replace(FZ.Value, ".", ","))
End Sub
'-----------------------------------------------------------
Private Sub LX_AfterUpdate()
    INFO.PANEL_X = Replace(LX.Value, ",", ".")
End Sub
'-----------------------------------------------------------
Private Sub LY_AfterUpdate()
    INFO.PANEL_Y = Replace(LY.Value, ",", ".")
End Sub
'-----------------------------------------------------------
Private Sub LZ_AfterUpdate()
    INFO.PANEL_Z = Replace(LZ.Value, ",", ".")
End Sub
'-----------------------------------------------------------
Private Sub OX_AfterUpdate()
    INFO.Xoff = Replace(OX.Value, ",", ".")
End Sub
'-----------------------------------------------------------
Private Sub OY_AfterUpdate()
    INFO.Yoff = Replace(OY.Value, ",", ".")
End Sub
