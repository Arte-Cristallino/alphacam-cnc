'---------- get settings -------------------------------------------'
Public Function readInfo(ByRef drw As Drawing) As Boolean
  On Error GoTo errore
  Dim Pin As Integer: Pin = FreeFile()
  If drw.SolidParts.Count > 0 Then
    Dim SOLID As SolidPart: Set SOLID = drw.SolidParts(1)
    INFO.PANEL_X = Replace(CStr(Abs(SOLID.maxX - SOLID.minX)), ",", ".")
    INFO.PANEL_Y = Replace(CStr(Abs(SOLID.maxY - SOLID.minY)), ",", ".")
    INFO.PANEL_Z = Replace(CStr(Abs(SOLID.maxZ - SOLID.minZ)), ",", ".")
    '----------disegno le misure sul cad-------------------------------'
    With drw.Dimension
        .TextHeight = 30
        .ArrowLength = 30
        .TextPosition = acamDimABOVE_LINE
        .CreateHorizontal SOLID.minX, SOLID.maxY, SOLID.maxX, SOLID.maxY, SOLID.minX + 100, SOLID.maxY + 100
        .TextAlignment = acamDimALIGNED
        .CreateVertical SOLID.minX, SOLID.maxY, SOLID.minX, SOLID.minY, SOLID.minX - 100, SOLID.maxY - 100
    End With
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
            With drw.Dimension
                .TextHeight = 30
                .ArrowLength = 30
                .TextPosition = acamDimABOVE_LINE
                .CreateHorizontal minX, maxY, maxX, maxY, minX + 100, maxY + 100
                .TextAlignment = acamDimALIGNED
                .CreateVertical minX, maxY, minX, minY, minX - 100, maxY - 100
            End With
            GREZZO = True
        End If
    Next lyr
    If Not GREZZO Then
        readInfo = False
        Exit Function
    End If
  End If
 
  '-----apro database e setto valori---------------------------------'
  Open MyDir + "\DATA" For Input As #Pin
    Dim A() As String: A = Split(Input$(LOF(Pin), #Pin), vbNewLine)
  Close #Pin
  Dim i As Long
  For i = 0 To UBound(A)
    If InStr(A(i), "PERCORSO_PAN") <> 0 Then
        INFO.PANdest = extractAfter(A(i), "PERCORSO_PAN = ")
    ElseIf InStr(A(i), "TRG") <> 0 Then
        INFO.TRG = extractAfter(A(i), "TRG = ")
    ElseIf InStr(A(i), "CUTLENGTH") <> 0 Then
        INFO.cutlength = CLng(extractAfter(A(i), "CUTLENGTH = "))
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
  readInfo = True
errore:
End Function
'----------- salvo impostazioni sudata-------------------'
Public Function writeINFO()
    Dim DATABASE() As String
    ReDim Preserve DATABASE(0)
    DATABASE(0) = "PERCORSO_PAN = " + INFO.PANdest
    ReDim Preserve DATABASE(1)
    DATABASE(1) = "TRG = " + INFO.TRG
    ReDim Preserve DATABASE(2)
    DATABASE(2) = "CUTLENGTH = " + CStr(INFO.cutlength)
    ReDim Preserve DATABASE(3)
    DATABASE(3) = "OFFSET: OX = " + INFO.Xoff + " OY = " + INFO.Yoff
    ReDim Preserve DATABASE(4)
    DATABASE(4) = "FILTRO: dX = " + CStr(INFO.FILTER(0)) + " dY = " + CStr(INFO.FILTER(1)) + " dZ = " + CStr(INFO.FILTER(2)) + " dARC = " + CStr(INFO.FILTER(3)) + " dANG = " + CStr(INFO.FILTER(4))
    '------salvo i valori nel database--------------------'
    esporta MyDir + "\DATA", DATABASE()
End Function

'-------------------Z di sicurezza-------------------------------------------------'
Public Function Zsicurezza(NOMUT As String, utensili() As String, Zsic As Double)
    
    For i = 0 To UBound(utensili()) - 10
        If InStr(utensili(i + 8), NOMUT) Then
            Zsic = str2dou(extractBetween(utensili(i + 4), "S=", " TIPO="))
            Exit Function
        End If
    Next i

End Function
'-------------------info fresa velocità-------------------------------------------------'
Public Function infofresa(NOMUT As String, utensili() As String, ByRef s As Double, ByRef VF As Double)
    
    For i = 0 To UBound(utensili()) - 10
        If InStr(utensili(i + 8), NOMUT) Then
            s = str2dou(extractBetween(utensili(i + 5), "VELROT=", " VELMAX="))
            VF = str2dou(extractAfter(utensili(i + 10), "VF="))
            Exit Function
        End If
    Next i

End Function
'----------START-------------------------------------------------------------------------'
Function start(ByRef j As Long, line As String, ByRef B() As String, ByRef NOME As String, ByRef LX As Double, ByRef LY As Double, ByRef LZ As Double)
    
    ReDim Preserve B(j)
    LX = str2dou(extractBetween(line, "LX=", " LY="))
    LY = str2dou(extractBetween(line, "LY=", " LZ="))
    LZ = str2dou(extractAfter(line, "LZ="))
    B(j) = vbCrLf + "PROFILI REL4_2" + vbCrLf + "B_PAN"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    NOME=" + Chr(34) + NOME + ".PAN" + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    X=" + num2str(LX, 4) + " Y=" + num2str(LY, 4) + " Z=" + num2str(LZ, 4)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    CNFT=""1"" XS=2800.0000 CS=0.0000"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    STRET=0 FILABAT=1 RUOTE=2 ACC=0 OFFSETORI=0 MM_P=0 CNFTP=""1"""
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    B_SYMBOL X=""" + num2str(LX, 4) + """ Y=""" + num2str(LY, 4) + """ Z=""" + num2str(LZ, 4) + """ E_SYM"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "E_PANNELLO" + vbCrLf + vbCrLf + "B_FORO" + vbCrLf + "E_FORI" + vbCrLf
    
End Function
'-----------------definisco ORIGINE e OFFSET-------------------------------------------------'
Public Function origine(ByRef j As Long, ByRef B() As String, line As String, ByRef OX As Double, ByRef OY As Double)
    
    OX = str2dou(extractBetween(line, "XO=", " YO="))
    OY = str2dou(extractAfter(line, "YO="))
    Dim OZ As Double: OZ = 0
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "B_AS" + vbCrLf + "    DELTAOR"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    OX=" + num2str(OX * 1000, 0) + " OY=" + num2str(OY * 1000, 0) + " OZ=" + num2str(OZ * 1000, 0) + " SX=""" + num2str(OX, 4) + """ SY=""" + num2str(OY, 4) + """ SZ=""" + num2str(OZ, 2) + """"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "END"
    
End Function
'--------------leggo il nome della fresa usata--------------------------------'
Public Function Ilav_CUA(ByRef j As Long, ByRef B() As String, line As String, ByRef NOMUT As String)
    
    NOMUT = extractBetween(line, "ST1=" & Chr(34), Chr(34) & " L=PCUA")

End Function
'-------------inizio lavorazione----------------------------------------------'
Public Function Ilav_ON(ByRef j As Long, ByRef B() As String, line As String, ByRef NOMUT As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef firstlav As Integer, ByRef PRF As Double, ByRef s As Double, ByRef VI As Double, ByRef VF As Double, ByRef Zini As Double)
    'inizializzo a valori sicuri
    s = 18000
    VI = 3000
    VF = 3000
    'se prima lavorazione aggiorno a successive
    If firstlav = 1 Then
        firstlav = 0
    'se lavorazione successiva chiudo precedente
    ElseIf firstlav = 0 Then
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "FLAV" + vbCrLf + "END"
    End If

    'lavorazioni con G1 da rapidi non hanno velocità --> leggo da frese
    If Not InStr(line, " CHECKSPEED") Then
        VI = str2int(extractBetween(line, " F=", " VF="))
        VF = str2int(extractBetween(line, " VF=", " S="))
        s = str2int(extractBetween(line, "S=", " L=PON"))
    End If
        PRF = str2dou(extractBetween(line, " PRF=", " F="))
    If InStr(line, " X") Then
        X0 = str2dou(extractBetween(line, " X", " Y"))
    End If
    If InStr(line, " Y") Then
        Y0 = str2dou(extractBetween(line, " Y", " Z"))
    End If
    If InStr(line, " Z") Then
        Z0 = -str2dou(extractBetween(line, " Z=", " TP")) - PRF
        'Zini serve per il LONGLAV
        Zini = Z0
    End If
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "ILAV" + vbCrLf + "    PROF TIPO=0 INDMACRO=0 IND=-1 IND=-1 AR=0 IF=0 AF=0 SF=0 PF=0 NC=0 DC=0 PC=0 VC=0  GIUST=0 OX=0 SOX=" + Chr(34) + "0.00" + Chr(34) + " OY=0 SOY=" + Chr(34) + "0.00" + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    DTECH PIANO=3 VI=" + num2str(VI, 0) + " VA=" + num2str(VF, 0) + " VR=" + num2str(s, 0) + " P=" + num2str(PRF, 4) + "  DPRF=190000 NOMUT=" + Chr(34) + NOMUT + Chr(34) + " SLOT1=-1 SLOT2=-1 PAS=0 SPRF=" + Chr(34) + num2str(PRF, 4) + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    COMP=0 VER=1 DELTA=0 SOVRA=0 VSOVR=0 UTSOV=" + Chr(34) + Chr(34) + " PRFSOV=0 SPRFSOV=" + Chr(34) + "0.00" + Chr(34) + " ING=2 OUT=2 SCAS=0 RAC=0 AT=50 RIU=200000 END"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    X0=" + num2str(X0, 4) + " SX=" + Chr(34) + num2str(X0, 4) + Chr(34) + " Y0=" + num2str(Y0, 4) + " SY=" + Chr(34) + num2str(Y0, 4) + Chr(34) + " Z0=" + num2str(Z0, 4)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "END"
    
End Function
'----------------stampo i segmenti-----------------------------------'
Public Function SEG(ByRef j As Long, ByRef B() As String, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, NOMUT As String, ByRef lastlav As Integer, PRF As Double, ByRef Zsic As Double, FILTER() As Double)
    
    Dim X1 As Double: X1 = X0
    Dim Y1 As Double: Y1 = X0
    Dim Z1 As Double: Z1 = X0
    
    If InStr(line, " X") <> 0 Then
        X1 = str2dou(extractBetween(line, " X", " Y"))
    End If
    If InStr(line, " Y") <> 0 Then
        Y1 = str2dou(extractBetween(line, " Y", " Z"))
    End If
    If InStr(line, " Z") <> 0 Then
        Z1 = -str2dou(extractBetween(line, " Z", " G1")) - PRF
    End If
    
    'controllo di sicurezza su profondità leggendo fresa
    If Z1 + PRF > Zsic Then
        MsgBox ("attenzione lavorazione con: " + Chr(34) + NOMUT + Chr(34) + " troppo profonda!")
        Zsic = 1E+99 'lo alzo al max senno lo stampa ogni volta
    End If
    
    'elimino i movimenti nulli
    If Not (Abs(X1 - X0) <= FILTER(0) And Abs(Y1 - Y0) <= FILTER(1) And Abs(Z1 - Z0) <= FILTER(2)) Then
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "SEG"
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    TIPO=51 X0=" + num2str(X0, 4) + " Y0=" + num2str(Y0, 4) + " X1=" + num2str(X1, 4) + "  SX1=" + Chr(34) + num2str(X1, 4) + Chr(34) + " Y1=" + num2str(Y1, 4) + " SY1=" + Chr(34) + num2str(Y1, 4) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    ANG=0 SANG=" + Chr(34) + "0.00" + Chr(34) + " DIS=0 SDIS=" + Chr(34) + "0.00" + Chr(34) + " SOL=0 OV=100 Z0=" + num2str(Z0, 4) + " Z1=" + num2str(Z1, 4) + " SZI=" + Chr(34) + num2str(Z0, 2) + Chr(34) + " SZF=" + Chr(34) + num2str(Z1, 6) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "END"
        'lastlav = 1 'potenziale problema con prima lavorazione se filtrata
        'aggiorno la posizione
        X0 = X1
        Y0 = Y1
        Z0 = Z1
    End If
    lastlav = 1 'potenziale problema con prima lavorazione se filtrata
    
End Function
'----------------stampo gli archi-----------------------------------'
Public Function ARC(ByRef j As Long, ByRef B() As String, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef R As Double, NOMUT As String, ByRef lastlav As Integer, PRF As Double, ByRef Zsic As Double, FILTER() As Double)
    
    Dim X1 As Double: X1 = X0
    Dim Y1 As Double: Y1 = X0
    Dim Z1 As Double: Z1 = X0
    Dim Xc As Double: Xc = 0
    Dim Yc As Double: Yc = 0
    Dim SENSO As String: SENSO = "1"
    
    If InStr(line, " X") <> 0 Then
        X1 = str2dou(extractBetween(line, " X", " Y"))
    End If
    If InStr(line, " Y") <> 0 Then
        Y1 = str2dou(extractBetween(line, " Y", " Z"))
    End If
    If InStr(line, " Z") <> 0 Then
        Z1 = -str2dou(extractBetween(line, " Z", " R")) - PRF
    End If
    If InStr(line, " R") <> 0 Then
        R = str2dou(extractBetween(line, " R", " G"))
    End If
    
    'controllo di sicurezza su profondità leggendo fresa
    If Z1 + PRF > Zsic Then
        MsgBox ("attenzione lavorazione con: " + Chr(34) + NOMUT + Chr(34) + " troppo profonda!")
        Zsic = 1E+99
    End If
    
    
    'elimino le lavorazioni nulle
    If Not (Abs(X1 - X0) <= FILTER(0) And Abs(Y1 - Y0) <= FILTER(1) And Abs(Z1 - Z0) <= FILTER(2)) Then
    
        'calcolo parametri per trovare centro circonferenza relativa
        Dim q As Double: q = Sqr((X1 - X0) ^ 2 + (Y1 - Y0) ^ 2)
        
        Dim Xm As Double: Xm = (X1 + X0) / 2
        Dim Ym As Double: Ym = (Y1 + Y0) / 2
        Dim Dx As Double: Dx = Abs(Sqr(Abs((R) ^ 2 - (q / 2) ^ 2)) * (Y0 - Y1) / q)
        Dim Dy As Double: Dy = Abs(Sqr(Abs((R) ^ 2 - (q / 2) ^ 2)) * (X1 - X0) / q)
        
        'arco antiorario dato centro
        If InStr(line, " G5") Then
            SENSO = "1"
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
            SENSO = "2"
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
    
        'calcolo parametri anglo
        Dim e As Double: e = Sqr((X0 - Xc) ^ 2 + (Y0 - Yc) ^ 2)
        Dim d As Double: d = Sqr((X1 - Xc) ^ 2 + (Y1 - Yc) ^ 2)
        Dim c As Double: c = Sqr((X1 - X0) ^ 2 + (Y1 - Y0) ^ 2)
        Dim ANG As Double: ANG = acos(((e) ^ 2 + (d) ^ 2 - (c) ^ 2) / (2 * e * d)) * 180 / pi
        
        '-----------ARC --> SEG quando filtrati-------------------------------------------
        If c < FILTER(3) And ANG < FILTER(4) Then
            Arc2Seg j, B(), X0, Y0, Z0, X1, Y1, Z1, NOMUT, lastlav, PRF, Zsic, FILTER()
            Exit Function
        End If
        '---------------------------------------------------------------------------------
                
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "ARC"
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    TIPO=49 X0=" + num2str(X0, 4) + " Y0=" + num2str(Y0, 4) + " X1=" + num2str(X1, 4) + " SX1=" + Chr(34) + num2str(X1, 4) + Chr(34) + " Y1=" + num2str(Y1, 4) + " SY1=" + Chr(34) + num2str(Y1, 4) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    XC=" + num2str(Xc, 4) + " SXC=" + Chr(34) + num2str(Xc, 4) + Chr(34) + " YC=" + num2str(Yc, 4) + " SYC=" + Chr(34) + num2str(Yc, 4) + Chr(34) + " SENSO=" + SENSO + " X2=0 SX2=" + Chr(34) + Chr(34) + " Y2=0 SY2=" + Chr(34) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    R=" + num2str(Abs(R), 4) + " SR=" + Chr(34) + num2str(Abs(R), 4) + Chr(34) + " ANG=" + num2str(ANG * 10000, 0) + " SANG=" + Chr(34) + num2str(ANG, 4) + Chr(34) + " LUN=0 SLUN=" + Chr(34) + "0.0000" + Chr(34) + " SOL=0 OV=100 Z0=" + num2str(Z0, 4) + " Z1=" + num2str(Z1, 4) + " SZI=" + Chr(34) + num2str(Z0, 2) + Chr(34) + " SZF=" + Chr(34) + num2str(Z1, 6) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "END"
        'aggiorno la posizione
        X0 = X1
        Y0 = Y1
        Z0 = Z1
    End If
    lastlav = 1 'potenziale problema con prima lavorazione
    
End Function
'----------------converto archi in segmenti-----------------------------------'
Public Function Arc2Seg(ByRef j As Long, ByRef B() As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef X1 As Double, ByRef Y1 As Double, ByRef Z1 As Double, NOMUT As String, ByRef lastlav As Integer, PRF As Double, ByRef Zsic As Double, FILTER() As Double)
    
    'controllo di sicurezza su profondità leggendo fresa
    If Z1 + PRF > Zsic Then
        MsgBox ("attenzione lavorazione con: " + Chr(34) + NOMUT + Chr(34) + " troppo profonda!")
        Zsic = 1E+99 'lo alzo al max senno lo stampa ogni volta
    End If
    
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "SEG"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    TIPO=51 X0=" + num2str(X0, 4) + " Y0=" + num2str(Y0, 4) + " X1=" + num2str(X1, 4) + "  SX1=" + Chr(34) + num2str(X1, 4) + Chr(34) + " Y1=" + num2str(Y1, 4) + " SY1=" + Chr(34) + num2str(Y1, 4) + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    ANG=0 SANG=" + Chr(34) + "0.00" + Chr(34) + " DIS=0 SDIS=" + Chr(34) + "0.00" + Chr(34) + " SOL=0 OV=100 Z0=" + num2str(Z0, 4) + " Z1=" + num2str(Z1, 4) + " SZI=" + Chr(34) + num2str(Z0, 2) + Chr(34) + " SZF=" + Chr(34) + num2str(Z1, 6) + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "END"
    lastlav = 1
    'aggiorno la posizione
    X0 = X1
    Y0 = Y1
    Z0 = Z1
    
End Function

'----------------tagli di lama-----------------------------------'
Public Function LAMA(ByRef j As Long, ByRef B() As String, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef lastlav As Integer)
    lastlav = 0 'non serve inizio e fine lavorazione
        Dim PRO As Double: PRO = str2dou(extractBetween(line, " PRF=", " VT="))
        Dim VT As Double: VT = str2dou(extractBetween(line, " VT=", " VF="))
        Dim VF As Double: VF = str2dou(extractBetween(line, " VF=", "  L=G"))
        Dim tipo As String
        Dim SLOT1 As String
        Dim Xin As Double
        Dim Xf As Double
        Dim Yin As Double
        Dim Yf As Double
        Dim QX As Double
        Dim QY As Double
    'taglio verticale
    If InStr(line, " L=G7") Then
        tipo = "1"
        SLOT1 = "2"
        Yin = str2dou(extractBetween(line, " YIN=", " YF="))
        Yf = str2dou(extractBetween(line, " YF=", " QX="))
        QX = str2dou(extractBetween(line, " QX=", " PRF="))
        
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "TAG"
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    TIPO=" + tipo + " X0=" + num2str(QX, 4) + " Y0=" + num2str(Yin, 4) + " X1=" + num2str(QX, 4) + " Y1=" + num2str(Yf, 4)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    SXI=" + Chr(34) + num2str(QX, 4) + Chr(34) + " SYI=" + Chr(34) + num2str(Yin, 4) + Chr(34) + " SXF=" + Chr(34) + num2str(QX, 4) + Chr(34) + " SYF=" + Chr(34) + num2str(Yf, 4) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    DTECH PIANO=3 VI=5000 VA=800 VR=5000 P=" + num2str(PRO, 4) + " DPRF=190000 NOMUT=" + Chr(34) + "LAMA-160" + Chr(34) + " SLOT1=" + SLOT1 + " SLOT2=-1 PAS=0 SPRF=" + Chr(34) + num2str(PRO, 4) + Chr(34) + " END"
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "END"

    'taglio orizzontale
    ElseIf InStr(line, " L=G9") Then
        tipo = "0"
        SLOT1 = "1"
        Xin = str2dou(extractBetween(line, " XIN=", " XF="))
        Xf = str2dou(extractBetween(line, " XF=", " QY="))
        QY = str2dou(extractBetween(line, " QY=", " PRF="))
        
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "TAG"
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    TIPO=" + tipo + " X0=" + num2str(Xin, 4) + " Y0=" + num2str(QY, 4) + " X1=" + num2str(Xf, 4) + " Y1=" + num2str(QY, 4)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    SXI=" + Chr(34) + num2str(Xin, 4) + Chr(34) + " SYI=" + Chr(34) + num2str(QY, 4) + Chr(34) + " SXF=" + Chr(34) + num2str(Xf, 4) + Chr(34) + " SYF=" + Chr(34) + num2str(QY, 4) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    DTECH PIANO=3 VI=5000 VA=800 VR=5000 P=" + num2str(PRO, 4) + " DPRF=190000 NOMUT=" + Chr(34) + "LAMA-160" + Chr(34) + " SLOT1=" + SLOT1 + " SLOT2=-1 PAS=0 SPRF=" + Chr(34) + num2str(PRO, 4) + Chr(34) + " END"
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "END"
        
    End If
    
End Function
'-----------fori oroizzontali----------------------------------------------------------------
Public Function FO(ByRef j As Long, ByRef B() As String, line As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef lastlav As Integer)
    lastlav = 0
    Dim LATO As String: LATO = "0"
    If InStr(line, " L=G1") Then
        LATO = "1"
    ElseIf InStr(line, " L=G2") Then
        LATO = "2"
    ElseIf InStr(line, " L=G3") Then
        LATO = "3"
    ElseIf InStr(line, " L=G4") Then
        LATO = "4"
    End If
       
    'fori orizzontali solo con punte
    Dim QX As Double: QX = str2dou(extractBetween(line, " QX=", " QY="))
    Dim QY As Double: QY = str2dou(extractBetween(line, " QY=", " QZ="))
    Dim QZ As Double: QZ = str2dou(extractBetween(line, " QZ=", " QQN="))
    Dim PUNT As String: PUNT = str2dou(extractBetween(line, " TH=", " VF"))
    Dim VF As Double: VF = str2dou(extractBetween(line, " VF=", " VR="))
    Dim VR As Double: VR = VF 'per punte vuole VR=feed
    Dim PRO As Double: PRO = str2dou(extractBetween(line, " PRF=", " L=G"))
       
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "FO"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    SP=1 LATO=" + LATO
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    X0=" + num2str(QX, 4) + " SX=" + Chr(34) + num2str(QX, 4) + Chr(34) + " Y0=" + num2str(QY, 4) + " SY=" + Chr(34) + num2str(QY, 4) + Chr(34) + " Z0=" + num2str(QZ, 4) + " SZ=" + Chr(34) + num2str(QZ, 4) + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    D=0.0000 TIPO=0 CAL=" + PUNT + ",0,"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    RIP=1 SRIP=" + Chr(34) + "1" + Chr(34) + " STEPX0=0.0000 SSTEPX=" + Chr(34) + "0.00" + Chr(34) + " STEPY0=0.0000 SSTEPY=" + Chr(34) + "0.00" + Chr(34) + " STEPZ0=0.0000 SSTEPZ=" + Chr(34) + "0.00" + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    DTECH PIANO=6 VI=" + num2str(VF, 0) + " VA=2500 VR=" + num2str(VR, 0) + " P=" + num2str(PRO, 4) + " DPRF=190000 NOMUT=" + Chr(34) + PUNT + Chr(34) + " SLOT1=-1 SLOT2=-1 PAS=0 SPRF=" + Chr(34) + num2str(PRO, 4) + Chr(34) + " END"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "END"
      
End Function
'-----------fori verticali-------------------------------------------------------------------
Public Function FV(ByRef j As Long, ByRef B() As String, line As String, ByRef NOMUT As String, ByRef X0 As Double, ByRef Y0 As Double, ByRef Z0 As Double, ByRef lastlav As Integer, ByRef Zsic As Double)
    
    lastlav = 0
    Dim tipo As String: tipo = "0"
    Dim CAL As String
    
    X0 = str2dou(extractBetween(line, " X", " Y"))
    Y0 = str2dou(extractBetween(line, " Y", " QQN="))
    Z0 = 0 'livello di riferimento standard per PRF
       
    NOMUT = extractBetween(line, " TH=", " VF=")
    Dim VF As Double: VF = str2dou(extractBetween(line, " VF=", " VR="))
    Dim VR As Double: VR = 2500 'inizializzo prima di cambiarlo
    Dim VA As Double: VA = 2500 'inizializzo prima di cambiarlo
    Dim PRO As Double: PRO = str2dou(extractBetween(line, " PRF=", " L="))
    
    If isnum(NOMUT) Then 'FV con punta
        tipo = "0"
        CAL = NOMUT + ",0,"
        'punta VR=feed --> copia VF
        VR = VF
    Else 'FV con fresa
           tipo = "-1"
           CAL = "1,0,"
           'fresa VR=rotazione --> leggi
           VR = str2dou(extractBetween(line, " VR=", " PRF="))
           'controllo di sicurezza su profondità leggendo fresa
           If PRO > Zsic Then
              MsgBox ("attenzione lavorazione con: " + Chr(34) + NOMUT + Chr(34) + " troppo profonda!")
              Zsic = 1E+99
           End If
    End If
     
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "FV"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    SP=1"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    X0=" + num2str(X0, 4) + " SX=" + Chr(34) + num2str(X0, 4) + Chr(34) + " Y0=" + num2str(Y0, 4) + " SY=" + Chr(34) + num2str(Y0, 4) + Chr(34) + " Z0=" + num2str(Z0, 4) + " SZ=" + Chr(34) + num2str(Z0, 4) + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    D=0.0000 TIPO=" + tipo + " TF=0 CAL=" + CAL
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    RIP=1 SRIP=" + Chr(34) + "1" + Chr(34) + " STEPX0=0.0000 SSTEPX=" + Chr(34) + "0.00" + Chr(34) + " STEPY0=0.0000 SSTEPY=" + Chr(34) + "0.00" + Chr(34) + " ANG=0 SANG=" + Chr(34) + "0.00" + Chr(34)
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "    DTECH PIANO=3 VI=" + num2str(VF, 0) + " VA=" + num2str(VA, 0) + " VR=" + num2str(VR, 0) + " P=" + num2str(PRO, 4) + " DPRF=190000 NOMUT=" + NOMUT + " SLOT1=-1" + " SLOT2=-1 PAS=0 SPRF=" + Chr(34) + num2str(PRO, 4) + Chr(34) + " END"
    j = j + 1
    ReDim Preserve B(j)
    B(j) = "END"
    
End Function
'-----------calcolo numero righe pan future tra due lavorazioni------------------------------
Public Function L(A() As String, i As Long) As Long
    
    L = 0
    Dim k As Long: k = i + 1
    While Not (InStr(A(k), "L=PCUA") <> 0 Or InStr(A(k), "L=PON") <> 0 Or InStr(A(k), "L=POFF") <> 0)
        If InStr(A(k), "PARAMETRI:") Then
            L = L + 13
        ElseIf InStr(A(k), "OFFSET:") Then
            L = L + 4
        ElseIf InStr(A(k), " L=G1") Or InStr(A(k), " L=G2") Or InStr(A(k), " L=G3") Or InStr(A(k), " L=G4") Or InStr(A(k), " L=G99") Then
            L = L + 7
        ElseIf InStr(A(k), " L=G7") Or InStr(A(k), " L=G9") Or InStr(A(k), " G4") Or InStr(A(k), " G5") Or InStr(A(k), " G1") Or InStr(A(k), " L=PON") Then
            L = L + 5
        End If
        k = k + 1
    Wend
    
End Function
'--------------inizializzo nuova parte di pan con valori vecchi----------------------------
Public Function NewPan(ByRef j As Long, ByRef B() As String, ByRef LX As Double, ByRef LY As Double, ByRef LZ As Double, ByRef OX As Double, ByRef OY As Double, ByRef OZ As Double, ByRef NOME As String, ByRef parte As Double, ByRef firstlav As Integer, ByRef lastlav As Integer, ByRef cnt As Long, percorso As String, ByRef apri As String)
     'chiudo la precedente
     If lastlav = 1 Then
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "FLAV" + vbCrLf + "END"
     End If
     'aggiungo sospensione per tenere giù il pezzo
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "SOSP" + vbCrLf + "    TIPO=2" + vbCrLf + "END" + vbCrLf + "E_AS" + vbCrLf + "BCONF" + vbCrLf + "ECONF"
     'stampo su file B() con percorso apri
     esporta apri, B()
     'azzero i parametri
     j = 0
     cnt = 0
     ReDim B(0)
     parte = parte + 1
     'nuovo percorso per parte successiva
     apri = percorso + "\" + NOME + "_" + num2str(parte, 0) + ".PAN"
     
     'START
     B(j) = vbCrLf + "PROFILI REL4_2"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "B_PAN"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    NOME=" + Chr(34) + NOME + "_" + num2str(parte, 0) + ".PAN" + Chr(34)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    X=" + num2str(LX, 4) + " Y=" + num2str(LY, 4) + " Z=" + num2str(LZ, 4)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    CNFT=" + Chr(34) + "1" + Chr(34) + " XS=2800.0000 CS=0.0000"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    STRET=0 FILABAT=1 RUOTE=2 ACC=0 OFFSETORI=0 MM_P=0 CNFTP=" + Chr(34) + "1" + Chr(34)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    B_SYMBOL X=" + Chr(34) + num2str(LX, 4) + Chr(34) + " Y=" + Chr(34) + num2str(LY, 4) + Chr(34) + " Z=" + Chr(34) + num2str(LZ, 4) + Chr(34) + " E_SYM"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "E_PANNELLO" + vbCrLf + "B_FORO" + vbCrLf + "E_FORI" + vbCrLf
     'ORIGINE
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "B_AS" + vbCrLf + "    DELTAOR"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    OX=" + num2str(OX * 1000, 0) + " OY=" + num2str(OY * 1000, 0) + " OZ=" + num2str(OZ * 1000, 0) + " SX=" + Chr(34) + num2str(OX, 2) + Chr(34) + " SY=" + Chr(34) + num2str(OY, 2) + Chr(34) + " SZ=" + Chr(34) + num2str(OZ, 2) + Chr(34)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "END"
     
     firstlav = 1
     cnt = cnt + 17
     
End Function
'
Public Function LONGLAV(ByRef j As Long, ByRef B() As String, ByRef LX As Double, ByRef LY As Double, ByRef LZ As Double, ByRef OX As Double, ByRef OY As Double, ByRef OZ As Double, NOME As String, ByRef parte As Double, NOMUT As String, X0 As Double, Y0 As Double, Z0 As Double, ByRef firstlav As Integer, ByRef lastlav As Integer, ByRef cnt As Long, ByRef PRF As Double, ByRef s As Double, ByRef VI As Double, ByRef VF As Double, ByRef apri As String, percorso As String)
    'chiudo lavorazione precedente
    If lastlav = 1 Then
         j = j + 1
         ReDim Preserve B(j)
         B(j) = "FLAV" + vbCrLf + "END"
     End If
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "SOSP" + vbCrLf + "    TIPO=2" + vbCrLf + "END" + vbCrLf + "E_AS" + vbCrLf + "BCONF" + vbCrLf + "ECONF"
     'stampo su file B() con percorso apri
     esporta apri, B()
     'azzero i parametri
     j = 0
     cnt = 0
     ReDim B(0)
     parte = parte + 1
     'nuovo percorso per parte successiva (byref cambia esterno)
     apri = percorso + "\" + NOME & "_" + num2str(parte, 0) + ".PAN"
    
    'START
     B(j) = vbCrLf + "PROFILI REL4_2"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "B_PAN"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    NOME=" + Chr(34) + NOME + "_" + num2str(parte, 0) + ".PAN" + Chr(34)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    X=" + num2str(LX, 4) + " Y=" + num2str(LY, 4) + " Z=" + num2str(LZ, 4)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    CNFT=" + Chr(34) + "1" + Chr(34) + " XS=2800.0000 CS=0.0000"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    STRET=0 FILABAT=1 RUOTE=2 ACC=0 OFFSETORI=0 MM_P=0 CNFTP=" + Chr(34) + "1" + Chr(34)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    B_SYMBOL X=" + Chr(34) + num2str(LX, 4) + Chr(34) + " Y=" + Chr(34) + num2str(LY, 4) + Chr(34) + " Z=" + Chr(34) + num2str(LZ, 4) + Chr(34) + " E_SYM"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "E_PANNELLO" + vbCrLf + "B_FORO" + vbCrLf + "E_FORI" + vbCrLf
     'ORIGINE
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "B_AS" + vbCrLf + "    DELTAOR"
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "    OX=" + num2str(OX * 1000, 0) + " OY=" + num2str(OY * 1000, 0) + " OZ=" + num2str(OZ * 1000, 0) + " SX=" + Chr(34) + num2str(OX, 2) + Chr(34) + " SY=" + Chr(34) + num2str(OY, 2) + Chr(34) + " SZ=" + Chr(34) + num2str(OZ, 2) + Chr(34)
     j = j + 1
     ReDim Preserve B(j)
     B(j) = "END"
     cnt = cnt + 17
     'ILAV (se lastlav=1)
     If lastlav = 1 Then
        firstlav = 0 'questa è la prima lavorazione'
        cnt = cnt + 6
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "ILAV" + vbCrLf + "    PROF TIPO=0 INDMACRO=0 IND=-1 IND=-1 AR=0 IF=0 AF=0 SF=0 PF=0 NC=0 DC=0 PC=0 VC=0  GIUST=0 OX=0 SOX=" + Chr(34) + "0.00" + Chr(34) + " OY=0 SOY=" + Chr(34) + "0.00" + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    DTECH PIANO=3 VI=" + num2str(VI, 0) + " VA=" + num2str(VF, 0) + " VR=" + num2str(s, 0) + " P=" + num2str(PRF, 4) + "  DPRF=190000 NOMUT=" + Chr(34) + NOMUT + Chr(34) + " SLOT1=-1 SLOT2=-1 PAS=0 SPRF=" + Chr(34) + num2str(PRF, 4) + Chr(34)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    COMP=0 VER=1 DELTA=0 SOVRA=0 VSOVR=0 UTSOV=" + Chr(34) + Chr(34) + " PRFSOV=0 SPRFSOV=" + Chr(34) + "0.00" + Chr(34) + " ING=2 OUT=2 SCAS=0 RAC=0 AT=50 RIU=200000 END"
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "    X0=" + num2str(X0, 4) + " SX=" + Chr(34) + num2str(X0, 4) + Chr(34) + " Y0=" + num2str(Y0, 4) + " SY=" + Chr(34) + num2str(Y0, 4) + Chr(34) + " Z0=" + num2str(Z0, 4)
        j = j + 1
        ReDim Preserve B(j)
        B(j) = "END"
      End If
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
'------ funzione per passare dati al post ---------------------------'
Public Function comunica(PANEL_X As String, PANEL_Y As String, PANEL_Z As String, Xoff As String, Yoff As String, TRG As String)
    App.SetPostUserVariable "PANEL_X", PANEL_X
    App.SetPostUserVariable "PANEL_Y", PANEL_Y
    App.SetPostUserVariable "PANEL_Z", PANEL_Z
    App.SetPostUserVariable "XOFFSET", Xoff
    App.SetPostUserVariable "YOFFSET", Yoff
    App.SetPostUserVariable "DIST_REF", TRG
End Function
