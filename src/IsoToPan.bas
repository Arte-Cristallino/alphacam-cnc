Option Explicit

Public Function IsoToPan(NOME As String, percorso As String, cutlength As Long, MyDir As String, FILTER() As Double)
Dim Pin As Integer: Pin = FreeFile()
Dim A() As String 'array dove salvo ISO'
Dim B() As String 'array dove scrivo PAN'
Dim utensili() As String 'array dove leggo utensili'
Dim i As Long 'i=indice linea input ISO'
Dim j As Long 'j=indice linea output PAN'
Dim cnt As Long: cnt = 0
Dim line As String: line = ""
Dim NOMUT As String: NOMUT = ""
Dim firstlav As Integer: firstlav = 1
Dim lastlav As Integer: lastlav = 0
Dim PRF As Double: PRF = 0
Dim VI As Double: VI = 0
Dim VF As Double: VF = 0
Dim s As Double: s = 0
Dim LX As Double: LX = 0
Dim LY As Double: LY = 0
Dim LZ As Double: LZ = 0
Dim OX As Double: OX = 0
Dim OY As Double: OY = 0
Dim OZ As Double: OZ = 0
Dim X0 As Double: X0 = 0
Dim Y0 As Double: Y0 = 0
Dim Z0 As Double: Z0 = 0
Dim Zini As Double: Zini = 0
Dim R As Double: R = 0
Dim Zsic As Double: Zsic = 100000
Dim parte As Double: parte = 0
Dim MUL As Integer: MUL = 4
'--------------nome file ISO e PAN--------------------------------------------'
Dim leggi As String: leggi = MyDir + "\ISO"
Dim apri As String: apri = percorso + "\" + NOME + ".PAN"
'--------apro il Pan e salvo tutto dentro lines() come string array-----------'
Open leggi For Input As #Pin
    A = Split(Input$(LOF(Pin), #Pin), vbNewLine)
Close #Pin
'---------apro file frese e lo leggo------------------------------------------'
Open MyDir + "/utensili/UTENSILI.DAT" For Input As #Pin
    utensili = Split(Input$(LOF(Pin), #Pin), vbNewLine)
Close #Pin
'--------inizio a ciclare-----------------------------------------------------'
j = 0
For i = 0 To UBound(A)
    line = A(i)
    'spezzo la singola lavorazione se troppo lunga
    If cnt > cutlength * MUL Then
        LONGLAV j, B(), LX, LY, LZ, OX, OY, OZ, NOME, parte, NOMUT, X0, Y0, Zini, firstlav, lastlav, cnt, PRF, s, VI, VF, apri, percorso
    End If
    'chiudo lavorazione precedente
    If InStr(line, "L=POFF") <> 0 Then
        If lastlav = 1 Then
            j = j + 1
            ReDim Preserve B(j)
            B(j) = "FLAV" + vbCrLf + "END"
            cnt = cnt + 2
        End If
        firstlav = 1
        lastlav = 0
    'inizio programma
    ElseIf InStr(line, "PARAMETRI:") <> 0 Then
        start j, line, B, NOME, LX, LY, LZ
        cnt = cnt + 13
    'scrivo gli offset
    ElseIf InStr(line, "OFFSET:") <> 0 Then
        origine j, B(), line, OX, OY
        cnt = cnt + 4
    'leggo nome fresa e salvo in NOMUT
    ElseIf InStr(line, "L=PCUA") <> 0 Then
        Ilav_CUA j, B(), line, NOMUT
        Zsicurezza NOMUT, utensili(), Zsic 'aggiorno lo Z di sicurezza
    'nuova lavorazione PON
    ElseIf InStr(line, "L=PON") <> 0 Then
        'controllo lunghezza lavorazione in anticipo
        If L(A(), i) + cnt > cutlength * MUL And firstlav = 0 Then
            NewPan j, B(), LX, LY, LZ, OX, OY, OZ, NOME, parte, firstlav, lastlav, cnt, percorso, apri
        End If
            Ilav_ON j, B(), line, NOMUT, X0, Y0, Z0, firstlav, PRF, s, VI, VF, Zini
            cnt = cnt + 6
    'segmento
    ElseIf InStr(Right(A(i), 3), " G1") <> 0 Then
        SEG j, B(), line, X0, Y0, Z0, NOMUT, lastlav, PRF, Zsic, FILTER
        cnt = cnt + 5
    'arco
    ElseIf InStr(Right(A(i), 3), " G4") <> 0 Or InStr(Right(A(i), 3), " G5") <> 0 Then
        ARC j, B(), line, X0, Y0, Z0, R, NOMUT, lastlav, PRF, Zsic, FILTER
        cnt = cnt + 5
    'lama
    ElseIf InStr(Right(A(i), 5), " L=G7") <> 0 Or InStr(Right(A(i), 5), " L=G9") <> 0 Then
        LAMA j, B(), line, X0, Y0, Z0, lastlav
        cnt = cnt + 5
    'foro orizzontale
    ElseIf InStr(Right(A(i), 5), " L=G1") <> 0 Or InStr(Right(A(i), 5), " L=G2") <> 0 Or InStr(Right(A(i), 5), " L=G3") <> 0 Or InStr(Right(A(i), 5), " L=G4") <> 0 Then
        FO j, B(), line, X0, Y0, Z0, lastlav
        cnt = cnt + 7
    'foro verticale
    ElseIf InStr(Right(A(i), 6), " L=G99") <> 0 Then
        'se foro con punta lavorazione precedente (no cambio utensile) --> chiudo lavorazione precedente
        If lastlav = 1 Then
            j = j + 1
            ReDim Preserve B(j)
            B(j) = "FLAV" + vbCrLf + "END"
            cnt = cnt + 2
            firstlav = 1 'refresh prima lavorazione
            lastlav = 0 'no lavorazioni aperte
        End If
        
        FV j, B(), line, NOMUT, X0, Y0, Z0, lastlav, Zsic
        cnt = cnt + 7
        
    End If
    
Next
'-------------------chiusura file--------------------------------------------'
If lastlav = 1 Then
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "FLAV" + vbCrLf + "END"
End If
j = j + 1
ReDim Preserve B(j)
B(j) = "E_AS" + vbCrLf + "BCONF" + vbCrLf + "ECONF"
cnt = cnt + 3
'-------stampo B su file.PAN (ultima parte)-----------------------------------'
esporta apri, B()
'-----------------------------------------------------------------------------'
End Function
