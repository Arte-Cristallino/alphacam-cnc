Option Explicit

Public INFO As drwINFO
Public MyDir As String
Public doALL As Boolean

Public Sub Run()
  '-----percorso cartella in StartUp (cambia) -----------------------'
  MyDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup\CNC"
  '--------------INIZIO PROGRAMMA------------------------------------'
  App.SelectPost (MyDir + "\PP.arp")
  Dim drw As Drawing: Set drw = App.ActiveDrawing
  '------------ leggo info da disegno e da database -----------------'
  If Not readInfo(drw) Then
    MsgBox ("inserisci solido o grezzo")
    Exit Sub
  End If

  'On Error GoTo errore
  '------------ mostro form -----------------------------------------'
riprova:
  figura.Show
  'On Error GoTo errore
  '------------ eseguo tutto se conferma form -----------------------'
  If doALL Then
    If Dir(INFO.PANdest, vbDirectory) <> "" Then
        comunica INFO.PANEL_X, INFO.PANEL_Y, INFO.PANEL_Z, INFO.Xoff, INFO.Yoff, INFO.TRG
        'On Error GoTo errore
        drw.OutputNC MyDir + "\ISO", 0, 0
        'On Error GoTo errore
        IsoToPan.IsoToPan INFO.NOME, INFO.PANdest, INFO.cutlength, MyDir, INFO.FILTER
        'On Error GoTo errore
        MsgBox ("file pronto")
    Else
        MsgBox ("inserisci directory PAN corretta")
        GoTo riprova
    End If
  End If
  
  GoTo fine
errore:
  MsgBox ("errore")
fine:
  
End Sub
