Attribute VB_Name = "UzupelnijBiegi"
'==============================================================================
' UzupelnijBiegi - MicroStation CONNECT (VBA)
'
' Uzupe³nia bibliotekê Schody_techniczne_LK86_spocznik150_skarpa.cel
' o biegi z listy w Schody_techniczne_v3_LK85.cel, których jeszcze w niej nie ma.
'
' Wzorzec: cela "Schody techniczne 9.750 - 21.78" (65 stopni).
' Dla ka¿dego brakuj¹cego biegu (n stopni) makro:
'   1. kopiuje model wzorca pod nazw¹ z listy v3,
'   2. usuwa / dok³ada stopnie (0.30 m w poziomie, 0.15 m w pionie),
'   3. przycina / przed³u¿a skarpê po obu stronach
'      (ostatni segment koñczy siê nie dalej ni¿ koniec biegu),
'   4. przesuwa ostatni s³upek i zakoñczenie balustrady razem z koñcem biegu,
'      usuwa / dok³ada s³upki poœrednie (rozstaw jak we wzorcu,
'      co najmniej 0.40 m przed ostatnim s³upkiem),
'   5. ustawia koniec obu pochwytów 1.276 m przed koñcem biegu,
'   6. usuwa zdublowane znaczniki (linia + okr¹g) na X = 3.104 m,
'      które wystêpuj¹ tylko we wzorcu,
'   7. elementy stoj¹ce na s³upku (np. rury) traktuje razem ze s³upkiem,
'      pozosta³e elementy w ca³oœci za koñcem biegu usuwa, a przechodz¹ce
'      przez koniec biegu wypisuje w raporcie,
'   8. policzki (2 szt.) i rury pochwytów (2 szt.) buduje od nowa - tak jak
'      makro Excel "Kopiowanie celek_v3.xlsm" - jako bry³y wyci¹gniête po
'      œcie¿ce (poziomy odcinek nad spocznikiem + pochy³y wzd³u¿ biegu).
'      Przekrój, pocz¹tek i za³amanie odczytuje z bry³ wzorca, koniec
'      przesuwa razem z koñcem biegu. Stare bry³y usuwa.
'
' Makra do uruchomienia (Narzêdzia > Makra > Uruchom / Alt+F8):
'   UtworzTestowe     - tworzy 3 cele próbne (0.300, 4.500, 11.25)
'   UtworzWszystkie   - tworzy wszystkie brakuj¹ce cele (istniej¹ce pomija)
'   UsunWygenerowane  - usuwa wszystkie cele utworzone przez to makro
'   ZrzutElementow    - lista elementów aktywnej celi (diagnostyka)
'
' Raport: UzupelnijBiegi_log.txt w folderze otwartego pliku .cel.
'==============================================================================
Option Explicit

' ---- Konfiguracja ------------------------------------------------------------
Private Const WZORZEC As String = "Schody techniczne 9.750 - 21.78"
Private Const N_WZORCA As Long = 65
Private Const PREFIKS As String = "Schody techniczne "
Private Const OPIS_AUTO As String = "auto: UzupelnijBiegi"
Private Const USUN_ZNACZNIKI As Boolean = True

' Wymiary w jednostkach zapisu pliku wzorcowego (10000 = 1 m).
' Makro samo przelicza je na jednostki robocze na podstawie stopni wzorca.
Private Const X_START As Double = 15000           ' koniec spocznika 1.50 m = pocz¹tek biegu
Private Const KROK_X As Double = 3000             ' stopieñ: 0.30 m w poziomie
Private Const KROK_Z As Double = 1500             ' stopieñ: 0.15 m w pionie
Private Const POCHWYT_PRZED_KONCEM As Double = 12760
Private Const POCHWYT_Y As Double = -14000
Private Const POCHWYT_MIN_SKOS As Double = 1500   ' min. d³ugoœæ pochylonej czêœci pochwytu
Private Const SLUPEK_MIN_ODSTEP As Double = 4000  ' min. odstêp s³upka poœredniego od ostatniego
Private Const SKARPA_L_Y1 As Double = -18440
Private Const SKARPA_L_Y2 As Double = -10000
Private Const SKARPA_P_Y1 As Double = 5000
Private Const SKARPA_P_Y2 As Double = 13440
Private Const ZNACZNIK_X As Double = 31043
Private Const ZNACZNIK_Y As Double = 9000
Private Const TOL As Double = 20
Private Const KROTKI_BIEG As Long = 6             ' do tylu stopni: ostrze¿enie w raporcie
Private Const POLICZEK_H As Double = 4000         ' wysokoœæ przekroju policzka 0.40 m (profil 0.10 x 0.40)
Private Const RURA_MAX_SZER As Double = 700       ' wê¿sza bry³a = rura pochwytu (fi 5 cm)
Private Const BRYLA_TOL As Double = 50            ' dopuszczalna odchy³ka nowej bry³y (5 mm)

' ---- Stan --------------------------------------------------------------------
Private mJ As Double                              ' jednostki robocze na 1 jednostkê zapisu
Private mOX As Double, mOY As Double, mOZ As Double
Private mLog As String

'==============================================================================
' Makra publiczne
'==============================================================================
Public Sub UtworzTestowe()
    Uruchom Array(PREFIKS & "0.300 - 0.670", PREFIKS & "4.500 - 10.05", PREFIKS & "11.25 - 25.13")
End Sub

Public Sub UtworzWszystkie()
    Uruchom ListaBiegow()
End Sub

Public Sub UsunWygenerowane()
    Dim doUsuniecia As New Collection
    Dim m As ModelReference, v As Variant, bledy As Long

    For Each m In ActiveDesignFile.Models
        If m.Description = OPIS_AUTO Then doUsuniecia.Add m
    Next
    If doUsuniecia.Count = 0 Then
        MsgBox "Brak cel utworzonych przez makro.", vbInformation
        Exit Sub
    End If
    If MsgBox("Usun¹æ " & doUsuniecia.Count & " cel utworzonych przez makro?", _
              vbYesNo + vbQuestion) <> vbYes Then Exit Sub

    On Error Resume Next
    For Each v In doUsuniecia
        Set m = v
        Err.Clear
        ActiveDesignFile.Models.Delete m
        If Err.Number <> 0 Then bledy = bledy + 1
    Next
    On Error GoTo 0

    If bledy = 0 Then
        MsgBox "Usuniêto cel: " & doUsuniecia.Count, vbInformation
    Else
        MsgBox "Usuniêto cel: " & (doUsuniecia.Count - bledy) & vbCrLf & _
               "Nie uda³o siê usun¹æ: " & bledy & vbCrLf & _
               "(aktywnego modelu nie mo¿na usun¹æ - prze³¹cz siê na Default i powtórz)", vbExclamation
    End If
End Sub

' Zapisuje listê wszystkich elementów aktywnej celi (typ, rozpoznana klasa,
' zakres w metrach wzglêdem pocz¹tku spocznika, poziom) do UzupelnijBiegi_zrzut.txt.
Public Sub ZrzutElementow()
    Dim wz As ModelReference, v As Variant, e As Element, r As Range3d
    Dim i As Long, poziom As String, kl As String

    Set wz = ZnajdzModel(WZORZEC)
    If wz Is Nothing Then
        MsgBox "Nie znaleziono celi wzorcowej """ & WZORZEC & """ (potrzebna do ustalenia uk³adu).", vbExclamation
        Exit Sub
    End If
    mLog = "Zrzut elementów celi: " & ActiveModelReference.Name & "  " & Now & vbCrLf
    If Not Kalibruj(wz) Then Exit Sub
    Loguj "nr; typ; klasa; X od; X do; Y od; Y do; Z od; Z do [m]; poziom"

    For Each v In Elementy(ActiveModelReference)
        Set e = v
        i = i + 1
        r = e.Range
        poziom = ""
        On Error Resume Next
        poziom = e.Level.Name
        On Error GoTo 0
        kl = Klasa(e)
        If kl = "" Then kl = "-"
        Loguj i & "; " & e.Type & "; " & kl & "; " & _
              Metry(RX(r.Low.X)) & "; " & Metry(RX(r.High.X)) & "; " & _
              Metry(RY(r.Low.Y)) & "; " & Metry(RY(r.High.Y)) & "; " & _
              Metry(RZ(r.Low.Z)) & "; " & Metry(RZ(r.High.Z)) & "; " & poziom
    Next

    ZapiszLog "UzupelnijBiegi_zrzut.txt"
    MsgBox "Zapisano " & i & " elementów do:" & vbCrLf & SciezkaLogu("UzupelnijBiegi_zrzut.txt"), vbInformation
End Sub

'==============================================================================
' Lista biegów z Schody_techniczne_v3_LK85.cel
' (bieg 9.000 ma w v3 literówkê "9.000 - 10.10"; tutaj poprawnie "9.000 - 20.10")
'==============================================================================
Private Function ListaBiegow() As Variant
    Dim s As String, t() As String, i As Long
    s = ""
    s = s & "0.300 - 0.670|0.450 - 1.005|0.600 - 1.340|0.750 - 1.675|0.900 - 2.010|1.050 - 2.345|"
    s = s & "1.200 - 2.680|1.350 - 3.015|1.500 - 3.350|1.650 - 3.685|1.800 - 4.020|1.950 - 4.355|"
    s = s & "2.100 - 4.690|2.250 - 5.025|2.400 - 5.360|2.550 - 5.695|2.850 - 6.365|3.000 - 6.700|"
    s = s & "3.150 - 7.035|3.300 - 7.370|3.450 - 7.705|3.600 - 8.040|3.750 - 8.375|3.900 - 8.710|"
    s = s & "4.050 - 9.045|4.200 - 9.380|4.350 - 9.715|4.500 - 10.05|4.650 - 10.39|4.800 - 10.72|"
    s = s & "4.950 - 11.06|5.100 - 11.39|5.250 - 11.73|5.400 - 12.06|5.550 - 12.40|5.700 - 12.73|"
    s = s & "5.850 - 13.07|6.000 - 13.40|6.150 - 13.74|6.300 - 14.07|6.450 - 14.41|6.600 - 14.74|"
    s = s & "6.750 - 15.08|6.900 - 15.41|7.050 - 15.75|7.200 - 16.08|7.350 - 16.42|7.500 - 16.75|"
    s = s & "7.650 - 17.09|7.800 - 17.42|7.950 - 17.76|8.100 - 18.09|8.250 - 18.43|8.400 - 18.76|"
    s = s & "8.550 - 19.10|8.700 - 19.43|8.850 - 19.77|9.000 - 20.10|9.150 - 20.44|9.300 - 20.77|"
    s = s & "9.450 - 21.11|9.600 - 21.44|9.750 - 21.78|9.900 - 22.11|10.05 - 22.45|10.20 - 22.78|"
    s = s & "10.35 - 23.12|10.50 - 23.45|10.65 - 23.79|10.80 - 24.12|10.95 - 24.46|11.10 - 24.79|"
    s = s & "11.25 - 25.13"
    t = Split(s, "|")
    For i = LBound(t) To UBound(t)
        t(i) = PREFIKS & t(i)
    Next
    ListaBiegow = t
End Function

'==============================================================================
' Przebieg
'==============================================================================
Private Sub Uruchom(nazwy As Variant)
    Dim wz As ModelReference
    Dim i As Long, nazwa As String, utworzone As Long, pominiete As Long

    mLog = "UzupelnijBiegi  " & Now & vbCrLf & "Plik: " & ActiveDesignFile.FullName & vbCrLf & vbCrLf

    Set wz = ZnajdzModel(WZORZEC)
    If wz Is Nothing Then
        MsgBox "Nie znaleziono celi wzorcowej """ & WZORZEC & """." & vbCrLf & _
               "Otwórz w MicroStation plik Schody_techniczne_LK86_spocznik150_skarpa.cel.", vbExclamation
        Exit Sub
    End If
    If Not Kalibruj(wz) Then Exit Sub

    For i = LBound(nazwy) To UBound(nazwy)
        nazwa = nazwy(i)
        If Not ZnajdzModel(nazwa) Is Nothing Then
            pominiete = pominiete + 1
            Loguj "pominiêto (ju¿ istnieje): " & nazwa
        Else
            UtworzBieg wz, nazwa, LiczbaStopni(nazwa)
            utworzone = utworzone + 1
        End If
    Next

    ZapiszLog
    MsgBox "Utworzono cel: " & utworzone & vbCrLf & _
           "Pominiêto (ju¿ istnia³y): " & pominiete & vbCrLf & vbCrLf & _
           "Szczegó³y i ostrze¿enia:" & vbCrLf & SciezkaLogu(), vbInformation
End Sub

' Ustala skalê i po³o¿enie uk³adu wzorca na podstawie jego 65 stopni.
Private Function Kalibruj(wz As ModelReference) As Boolean
    Dim v As Variant, e As Element, r As Range3d
    Dim dx As Double, dy As Double, dz As Double
    Dim n As Long, rMin As Range3d, rMax As Range3d

    For Each v In Elementy(wz)
        Set e = v
        If e.Type = msdElementTypeCellHeader Then
            r = e.Range
            dx = r.High.X - r.Low.X
            dy = r.High.Y - r.Low.Y
            dz = r.High.Z - r.Low.Z
            If dx > 0 Then
                If Abs(dy / dx - 8# / 3#) < 0.03 And Abs(dz / dx - 0.5) < 0.03 Then
                    n = n + 1
                    If n = 1 Then
                        rMin = r
                        rMax = r
                    Else
                        If r.Low.X < rMin.Low.X Then rMin = r
                        If r.Low.X > rMax.Low.X Then rMax = r
                    End If
                End If
            End If
        End If
    Next

    If n <> N_WZORCA Then
        MsgBox "We wzorcu znaleziono " & n & " stopni, oczekiwano " & N_WZORCA & "." & vbCrLf & _
               "Makro przerwane - nic nie zmieniono.", vbExclamation
        Exit Function
    End If

    mJ = (rMax.Low.X - rMin.Low.X) / (N_WZORCA - 1) / KROK_X
    If mJ <= 0 Then
        MsgBox "Nieoczekiwany kierunek biegu we wzorcu. Makro przerwane - nic nie zmieniono.", vbExclamation
        Exit Function
    End If
    mOX = rMin.Low.X - X_START * mJ
    mOY = (rMin.Low.Y + rMin.High.Y) / 2
    mOZ = rMin.Low.Z + 2 * KROK_Z * mJ

    Loguj "Kalibracja: 1 m = " & Format(10000 * mJ, "0.######") & " jedn. roboczych" & vbCrLf
    Kalibruj = True
End Function

Private Sub UtworzBieg(wz As ModelReference, ByVal nazwa As String, ByVal n As Long)
    Dim m As ModelReference
    Dim k As Long, xKon As Double, d As Point3d
    Dim stopnie As New Collection, skL As New Collection, skP As New Collection
    Dim slupki As New Collection, pochwyty As New Collection
    Dim zakonczenia As New Collection, znaczniki As New Collection, inne As New Collection
    Dim v As Variant, e As Element, c As Element, r As Range3d
    Dim ost As Element, j As Long, wl() As Long, xKonWz As Double
    Dim lx As Double, hx As Double, ly As Double, hy As Double
    Dim usStop As Long, doStop As Long, usSk As Long, doSk As Long
    Dim usSl As Long, doSl As Long, usZn As Long, usIn As Long, doIn As Long
    Dim lz As Double, hz As Double, bryly As Long
    Dim info As String, uwagi As String

    On Error GoTo Blad

    Set m = ActiveDesignFile.Models.Copy(wz, nazwa, OPIS_AUTO)
    On Error Resume Next
    m.CanBePlacedAsCell = True
    On Error GoTo Blad

    k = n - N_WZORCA                                  ' <0 skracanie, >0 wyd³u¿anie
    xKon = X_START + n * KROK_X                       ' koniec biegu (jedn. zapisu)
    d = Wektor(k * KROK_X, 0, -k * KROK_Z)            ' przesuniêcie koñca biegu

    For Each v In Elementy(m)
        Set e = v
        Select Case Klasa(e)
            Case "stopien": stopnie.Add e
            Case "skarpaL": skL.Add e
            Case "skarpaP": skP.Add e
            Case "slupek": slupki.Add e
            Case "pochwyt": pochwyty.Add e
            Case "zakonczenie": zakonczenia.Add e
            Case "znacznik": znaczniki.Add e
            Case Else: inne.Add e
        End Select
    Next

    ' pozosta³e elementy: przypisanie do s³upków (np. rury s³upków)
    xKonWz = X_START + N_WZORCA * KROK_X
    If inne.Count > 0 Then ReDim wl(1 To inne.Count) Else ReDim wl(0 To 0)
    For j = 1 To inne.Count
        Set e = inne(j)
        wl(j) = SlupekDla(e, slupki)
    Next

    If stopnie.Count <> N_WZORCA Or slupki.Count < 3 Or pochwyty.Count <> 2 _
       Or zakonczenia.Count <> 1 Or skL.Count < 2 Or skP.Count < 2 Then
        uwagi = uwagi & " | UWAGA: nietypowy wzorzec (stopnie " & stopnie.Count & ", s³upki " & slupki.Count & _
                ", pochwyty " & pochwyty.Count & ", zakoñczenia " & zakonczenia.Count & _
                ", skarpa " & skL.Count & "/" & skP.Count & ") - sprawdŸ celê"
    End If

    ' 1. Stopnie
    Set ost = NajdalszyX(stopnie, True)
    For Each v In stopnie
        Set e = v
        r = e.Range
        If RX((r.Low.X + r.High.X) / 2) > xKon Then
            m.RemoveElement e
            usStop = usStop + 1
        End If
    Next
    If Not ost Is Nothing Then
        For j = 1 To k
            Set c = ost.Clone
            c.Move Point3dScale(Wektor(KROK_X, 0, -KROK_Z), j)
            m.AddElement c
            doStop = doStop + 1
        Next
    End If

    ' 2. Skarpa (lewa i prawa)
    DopasujSkarpe m, skL, xKon, usSk, doSk, uwagi
    DopasujSkarpe m, skP, xKon, usSk, doSk, uwagi

    ' 3. S³upki i zakoñczenie balustrady
    DopasujSlupki m, slupki, inne, wl, k, d, usSl, doSl, usIn, doIn, uwagi
    For Each v In zakonczenia
        Set e = v
        e.Move d
        e.Rewrite
    Next

    ' 4. Pochwyty
    For Each v In pochwyty
        Set e = v
        UstawPochwyt m, e, xKon, uwagi
    Next

    ' 5. Zdublowane znaczniki ze wzorca
    If USUN_ZNACZNIKI Then
        For Each v In znaczniki
            Set e = v
            m.RemoveElement e
            usZn = usZn + 1
        Next
    End If

    ' 6. Pozosta³e elementy na biegu (nieprzypisane do s³upków):
    '    w ca³oœci za koñcem biegu -> usuñ; przechodz¹ce przez koniec -> do raportu
    For j = 1 To inne.Count
        If wl(j) = 0 Then
            Set e = inne(j)
            r = e.Range
            lx = RX(r.Low.X): hx = RX(r.High.X): ly = RY(r.Low.Y): hy = RY(r.High.Y)
            lz = RZ(r.Low.Z): hz = RZ(r.High.Z)
            If ly > -20000 And hy < 15000 And lx >= X_START - TOL And hx <= xKonWz + 30000 Then
                If lx > xKon + TOL Then
                    m.RemoveElement e
                    usIn = usIn + 1
                ElseIf hx > xKon + TOL Then
                    uwagi = uwagi & " | do sprawdzenia: element typu " & e.Type & _
                            ", X " & Metry(lx) & "-" & Metry(hx) & " m, Y " & Metry(ly) & "-" & Metry(hy) & " m"
                End If
            ElseIf lx < X_START And hx > xKonWz - 30000 And hx <= xKonWz + 30000 _
                   And ly > -20000 And hy < 15000 And k <> 0 Then
                ' 7. Policzek / rura pochwytu: w¹ska bry³a schodz¹ca wzd³u¿ ca³ego biegu
                If e.Type = 106 And hy - ly <= 1500 And hz - lz > 50000 Then
                    If PrzebudujBryle(m, e, k, uwagi) Then bryly = bryly + 1
                Else
                    uwagi = uwagi & " | do sprawdzenia: d³ugi element typu " & e.Type & _
                            ", X " & Metry(lx) & "-" & Metry(hx) & " m, Y " & Metry(ly) & "-" & Metry(hy) & " m"
                End If
            End If
        End If
    Next

    If n <= KROTKI_BIEG Then
        uwagi = uwagi & " | krótki bieg - sprawdŸ rêcznie pochwyty i s³upki"
    End If

    info = nazwa & "  (stopni: " & n & ")" & _
           "  stopnie -" & usStop & "/+" & doStop & _
           ", skarpa -" & usSk & "/+" & doSk & _
           ", s³upki -" & usSl & "/+" & doSl & _
           ", inne (np. rury s³upków) -" & usIn & "/+" & doIn & _
           ", znaczniki -" & usZn & _
           ", policzki i rury pochwytów przebudowane: " & bryly & uwagi
    Loguj info
    Exit Sub

Blad:
    Loguj "B£¥D przy " & nazwa & ": " & Err.Description & " (cela mog³a zostaæ utworzona czêœciowo)"
End Sub

' Usuwa segmenty skarpy wychodz¹ce poza koniec biegu i dok³ada brakuj¹ce.
Private Sub DopasujSkarpe(m As ModelReference, segs As Collection, ByVal xKon As Double, _
                          ByRef usun As Long, ByRef dodaj As Long, ByRef uwagi As String)
    Dim a As Element, b As Element, ost As Element, e As Element, c As Element
    Dim ra As Range3d, rb As Range3d, r As Range3d
    Dim krok As Point3d, krokX As Double, ostX As Double, v As Variant, j As Long

    If segs.Count < 2 Then Exit Sub
    Set a = NajdalszyX(segs, False)
    ra = a.Range
    Set b = NajdalszyX(segs, False, ra.High.X - TOL * mJ)
    If b Is Nothing Then Exit Sub
    rb = b.Range
    krok = Point3dSubtract(ra.Low, rb.Low)
    krokX = krok.X / mJ
    If krokX < 10 * TOL Then
        uwagi = uwagi & " | UWAGA: nie ustalono kroku skarpy"
        Exit Sub
    End If

    ostX = -1E+300
    For Each v In segs
        Set e = v
        r = e.Range
        If RX(r.High.X) > xKon + TOL Then
            m.RemoveElement e
            usun = usun + 1
        ElseIf RX(r.High.X) > ostX Then
            ostX = RX(r.High.X)
            Set ost = e
        End If
    Next
    If ost Is Nothing Then Exit Sub

    j = 1
    Do While ostX + j * krokX <= xKon + TOL And j < 1000
        Set c = ost.Clone
        c.Move Point3dScale(krok, j)
        m.AddElement c
        dodaj = dodaj + 1
        j = j + 1
    Loop
End Sub

' Przesuwa ostatni s³upek z koñcem biegu, usuwa / dok³ada s³upki poœrednie.
' Elementy przypisane do s³upka (wl(j) = numer s³upka, np. rury) id¹ razem z nim.
Private Sub DopasujSlupki(m As ModelReference, slupki As Collection, inne As Collection, wl() As Long, _
                         ByVal k As Long, d As Point3d, ByRef usun As Long, ByRef dodaj As Long, _
                         ByRef usunInne As Long, ByRef dodajInne As Long, ByRef uwagi As String)
    Dim n As Long, i As Long, j As Long, s As Long
    Dim iKon As Long, iOst As Long, iPrz As Long
    Dim x() As Double, usuniety() As Boolean
    Dim e As Element, c As Element, r As Range3d, ra As Range3d, rb As Range3d
    Dim krok As Point3d, krokX As Double, granica As Double

    n = slupki.Count
    If n < 3 Then Exit Sub
    ReDim x(1 To n): ReDim usuniety(1 To n)
    For i = 1 To n
        Set e = slupki(i)
        r = e.Range
        x(i) = RX(r.Low.X)
    Next

    ' ostatni s³upek (iKon), ostatni (iOst) i przedostatni (iPrz) poœredni
    iKon = 1
    For i = 2 To n
        If x(i) > x(iKon) Then iKon = i
    Next
    For i = 1 To n
        If i <> iKon Then
            If iOst = 0 Then
                iOst = i
            ElseIf x(i) > x(iOst) Then
                iOst = i
            End If
        End If
    Next
    For i = 1 To n
        If i <> iKon And i <> iOst And x(i) < x(iOst) - TOL Then
            If iPrz = 0 Then
                iPrz = i
            ElseIf x(i) > x(iPrz) Then
                iPrz = i
            End If
        End If
    Next
    If iPrz > 0 Then
        Set e = slupki(iOst): ra = e.Range
        Set e = slupki(iPrz): rb = e.Range
        krok = Point3dSubtract(ra.Low, rb.Low)
        krokX = krok.X / mJ
    End If

    ' ostatni s³upek (z przypisanymi elementami) jedzie razem z koñcem biegu
    granica = x(iKon) + k * KROK_X - SLUPEK_MIN_ODSTEP
    Set e = slupki(iKon)
    e.Move d
    e.Rewrite
    For j = 1 To inne.Count
        If wl(j) = iKon Then
            Set e = inne(j)
            e.Move d
            e.Rewrite
        End If
    Next

    ' s³upki poœrednie za blisko ostatniego / za koñcem
    iOst = 0
    For i = 1 To n
        If i <> iKon Then
            If x(i) > granica Then
                Set e = slupki(i)
                m.RemoveElement e
                usuniety(i) = True
                usun = usun + 1
                For j = 1 To inne.Count
                    If wl(j) = i Then
                        Set e = inne(j)
                        m.RemoveElement e
                        usunInne = usunInne + 1
                    End If
                Next
            ElseIf iOst = 0 Then
                iOst = i
            ElseIf x(i) > x(iOst) Then
                iOst = i
            End If
        End If
    Next
    If iOst = 0 Then Exit Sub
    If krokX < 10 * TOL Then
        If k > 0 Then uwagi = uwagi & " | UWAGA: nie ustalono rozstawu s³upków"
        Exit Sub
    End If

    ' dok³adanie s³upków poœrednich (bieg d³u¿szy ni¿ wzorzec)
    s = 1
    Do While x(iOst) + s * krokX <= granica And s < 1000
        Set e = slupki(iOst)
        Set c = e.Clone
        c.Move Point3dScale(krok, s)
        m.AddElement c
        dodaj = dodaj + 1
        For j = 1 To inne.Count
            If wl(j) = iOst Then
                Set e = inne(j)
                Set c = e.Clone
                c.Move Point3dScale(krok, s)
                m.AddElement c
                dodajInne = dodajInne + 1
            End If
        Next
        s = s + 1
    Loop
End Sub

' Numer s³upka, na którym stoi element (rzut œrodka elementu w obrysie s³upka
' powiêkszonym o 0.10 m), albo 0. D³ugie elementy (> 0.40 m w X) nie s¹ przypisywane.
Private Function SlupekDla(e As Element, slupki As Collection) As Long
    Dim r As Range3d, rs As Range3d, s As Element, i As Long
    Dim cx As Double, cy As Double
    r = e.Range
    If RX(r.High.X) - RX(r.Low.X) > 4000 Then Exit Function
    cx = RX((r.Low.X + r.High.X) / 2)
    cy = RY((r.Low.Y + r.High.Y) / 2)
    For i = 1 To slupki.Count
        Set s = slupki(i)
        rs = s.Range
        If cx >= RX(rs.Low.X) - 1000 And cx <= RX(rs.High.X) + 1000 And _
           cy >= RY(rs.Low.Y) - 1000 And cy <= RY(rs.High.Y) + 1000 Then
            SlupekDla = i
            Exit Function
        End If
    Next
End Function

' Koniec pochwytu: POCHWYT_PRZED_KONCEM przed koñcem biegu, na tej samej pochy³ej.
Private Sub UstawPochwyt(m As ModelReference, e As Element, ByVal xKon As Double, ByRef uwagi As String)
    Dim p() As Point3d, q() As Point3d, i1 As Long, i2 As Long, idx As Long
    Dim xNowy As Double, xMin As Double, spadek As Double
    Dim nowyPkt As Point3d, staryPkt As Point3d

    p = e.AsLineElement.GetVertices()
    i1 = LBound(p) + 1                                ' za³amanie (koniec poziomego odcinka)
    i2 = LBound(p) + 2                                ' koniec pochwytu
    If p(i2).X = p(i1).X Then Exit Sub
    spadek = (p(i2).Z - p(i1).Z) / (p(i2).X - p(i1).X)

    xNowy = xKon - POCHWYT_PRZED_KONCEM
    xMin = RX(p(i1).X) + POCHWYT_MIN_SKOS
    If xNowy < xMin Then
        xNowy = xMin
        If InStr(uwagi, "pochwyt skrócony") = 0 Then
            uwagi = uwagi & " | pochwyt skrócony do minimum (0.15 m skosu)"
        End If
    End If

    nowyPkt = p(i2)
    nowyPkt.X = mOX + xNowy * mJ
    nowyPkt.Z = p(i1).Z + spadek * (nowyPkt.X - p(i1).X)

    ' Zmiana ostatniego wierzcho³ka w miejscu. Indeks liczony od zera; jeœli
    ' ModifyVertex liczy od jedynki, zmieni siê œrodkowy wierzcho³ek - wtedy
    ' przywracamy go i zmieniamy w³aœciwy.
    idx = i2 - LBound(p)
    e.AsLineElement.ModifyVertex idx, nowyPkt
    q = e.AsLineElement.GetVertices()
    If Abs(q(UBound(q)).X - nowyPkt.X) > 0.001 * mJ Then
        staryPkt = p(i1)
        e.AsLineElement.ModifyVertex idx, staryPkt
        e.AsLineElement.ModifyVertex idx + 1, nowyPkt
    End If
    e.Rewrite
End Sub

'------------------------------------------------------------------------------
' Policzek (przekrój 0.10 x 0.40, œcie¿ka po górnej krawêdzi) lub rura pochwytu
' (fi 5 cm, œcie¿ka po osi). W makrze Excel "Kopiowanie celek_v3.xlsm" powstawa³y
' poleceniem CONSTRUCT SOLID ALONG (profil + œcie¿ka), dlatego nie da siê ich
' przesun¹æ ani rozci¹gn¹æ - trzeba je wyci¹gn¹æ od nowa.
'
' Kszta³t odczytany z zakresu starej bry³y (spadek 0.15/0.30):
'   pocz¹tek X = Low.X, góra odcinka poziomego = High.Z,
'   koniec na pochy³ej (odciêty prostopadle) -> High.X i Low.Z,
'   st¹d po³o¿enie za³amania. Nowy koniec = stary + k stopni.
'------------------------------------------------------------------------------
Private Function PrzebudujBryle(m As ModelReference, stary As Element, ByVal k As Long, _
                                ByRef uwagi As String) As Boolean
    Dim r As Range3d, nr As Range3d
    Dim lx As Double, hx As Double, ly As Double, hy As Double, lz As Double, hz As Double
    Dim s As Double, sn As Double, cs As Double
    Dim yc As Double, rr As Double, zh As Double, xe As Double, ze As Double, xk As Double
    Dim rura As Boolean, opis As String
    Dim pts() As Point3d, prof() As Point3d
    Dim sciezka As Element, profil As Element, wynik As Element, obrot As Matrix3d
    Dim opisBledu As String

    On Error GoTo Blad
    r = stary.Range
    lx = RX(r.Low.X): hx = RX(r.High.X)
    ly = RY(r.Low.Y): hy = RY(r.High.Y)
    lz = RZ(r.Low.Z): hz = RZ(r.High.Z)

    s = KROK_Z / KROK_X
    cs = 1 / Sqr(1 + s * s)
    sn = s * cs
    yc = (ly + hy) / 2
    rura = (hy - ly < RURA_MAX_SZER)

    If rura Then
        opis = "rura pochwytu"
        rr = (hy - ly) / 2
        zh = hz - rr                                  ' oœ odcinka poziomego
        xe = hx - rr * sn                             ' œrodek koñca
        ze = lz + rr * cs
    Else
        opis = "policzek"
        zh = hz                                       ' górna krawêdŸ odcinka poziomego
        xe = hx                                       ' górny naro¿nik koñca
        ze = lz + POLICZEK_H * cs
    End If
    xk = xe - (zh - ze) / s                           ' za³amanie
    opis = opis & " Y " & Metry(ly) & "-" & Metry(hy) & " m"

    If xk <= lx + TOL Or xk >= xe - TOL Then
        uwagi = uwagi & " | do sprawdzenia: " & opis & " - nieoczekiwany kszta³t, nie zmieniono"
        Exit Function
    End If

    xe = xe + k * KROK_X
    ze = ze - k * KROK_Z
    If xe < xk + TOL Then
        uwagi = uwagi & " | do sprawdzenia: " & opis & " - bieg za krótki, nie zmieniono"
        Exit Function
    End If

    ReDim pts(0 To 2)
    pts(0) = PunktW(lx, yc, zh)
    pts(1) = PunktW(xk, yc, zh)
    pts(2) = PunktW(xe, yc, ze)
    Set sciezka = CreateLineElement1(Nothing, pts)

    If rura Then
        ' okr¹g w p³aszczyŸnie YZ (prostopadle do poziomego odcinka)
        obrot = Matrix3dFromRowValues(0, 0, 1, 0, 1, 0, -1, 0, 0)
        Set profil = CreateEllipseElement2(Nothing, pts(0), rr * mJ, rr * mJ, obrot)
    Else
        ReDim prof(0 To 3)
        prof(0) = PunktW(lx, ly, zh)
        prof(1) = PunktW(lx, hy, zh)
        prof(2) = PunktW(lx, hy, zh - POLICZEK_H)
        prof(3) = PunktW(lx, ly, zh - POLICZEK_H)
        Set profil = CreateShapeElement1(Nothing, prof)
    End If

    Set wynik = Wyciagnij(m, profil, sciezka)
    If wynik Is Nothing Then
        uwagi = uwagi & " | B£¥D: " & opis & " - nie uda³o siê wyci¹gn¹æ bry³y po œcie¿ce, stara bry³a zosta³a"
        Exit Function
    End If

    ' Dosuniêcie do po³o¿enia starej bry³y (pocz¹tek, bok, góra) - niezale¿nie
    ' od tego, czy MicroStation zostawi³ bry³ê przy profilu, czy przy œcie¿ce.
    nr = wynik.Range
    wynik.Move Point3dFromXYZ(r.Low.X - nr.Low.X, r.Low.Y - nr.Low.Y, r.High.Z - nr.High.Z)

    On Error Resume Next
    wynik.Level = stary.Level
    wynik.Color = stary.Color
    wynik.LineStyle = stary.LineStyle
    wynik.LineWeight = stary.LineWeight
    wynik.Class = stary.Class
    wynik.GraphicGroup = stary.GraphicGroup
    Err.Clear
    wynik.Rewrite
    If Err.Number <> 0 Then
        uwagi = uwagi & " | B£¥D: " & opis & " - nie zapisano nowej bry³y (" & Err.Description & ")"
        Exit Function
    End If
    On Error GoTo Blad

    nr = wynik.Range
    If Abs(RX(nr.High.X) - (hx + k * KROK_X)) > BRYLA_TOL Or _
       Abs(RZ(nr.Low.Z) - (lz - k * KROK_Z)) > BRYLA_TOL Then
        uwagi = uwagi & " | do sprawdzenia: " & opis & " - koniec nowej bry³y X " & Metry(RX(nr.High.X)) & _
                " / Z " & Metry(RZ(nr.Low.Z)) & " m, oczekiwano X " & Metry(hx + k * KROK_X) & _
                " / Z " & Metry(lz - k * KROK_Z) & " m"
    End If

    m.RemoveElement stary
    PrzebudujBryle = True
    Exit Function

Blad:
    opisBledu = Err.Description
    uwagi = uwagi & " | B£¥D: " & opis & " - " & opisBledu & " (sprawdŸ celê)"
End Function

' Bry³a z profilu przeci¹gniêtego po œcie¿ce, dodana do modelu m.
' Najpierw przez API (SmartSolid.SweepProfileAlongPath), a gdyby ta metoda
' by³a niedostêpna - poleceniem CONSTRUCT SOLID ALONG jak w makrze Excel.
Private Function Wyciagnij(m As ModelReference, profil As Element, sciezka As Element) As Element
    Dim ss As Object, wynik As Element

    On Error Resume Next
    Set ss = SmartSolid
    Set wynik = ss.SweepProfileAlongPath(profil, sciezka)
    If Err.Number = 0 And Not wynik Is Nothing Then
        Err.Clear
        m.AddElement wynik
        If Err.Number = 0 Then
            Set Wyciagnij = wynik
            Exit Function
        End If
    End If
    Err.Clear
    On Error GoTo 0

    Set Wyciagnij = WyciagnijPoleceniem(m, profil, sciezka)
End Function

' Wariant z makra Excel: œcie¿ka i profil w modelu, polecenie CONSTRUCT SOLID ALONG,
' klik w œcie¿kê, klik w profil, akceptacja. Œcie¿ka le¿y 1 m obok profilu
' (jak we wzorcu), ¿eby klikniêcia trafia³y w ró¿ne elementy; bry³a powstaje
' przy profilu. Elementy pomocnicze s¹ potem usuwane.
Private Function WyciagnijPoleceniem(m As ModelReference, profil As Element, sciezka As Element) As Element
    Dim v() As Point3d, pSc As Point3d, pPr As Point3d, ost As Element, r As Range3d

    On Error GoTo Blad
    sciezka.Move Wektor(0, 10000, 0)
    m.AddElement sciezka
    m.AddElement profil
    If StrComp(ActiveModelReference.Name, m.Name, vbTextCompare) <> 0 Then m.Activate

    v = sciezka.AsLineElement.GetVertices()
    pSc = v(LBound(v) + 1)
    r = profil.Range
    pPr = Point3dFromXYZ(r.Low.X, (r.Low.Y + r.High.Y) / 2, r.High.Z)

    CommandState.StartDefaultCommand
    CadInputQueue.SendKeyin "CONSTRUCT SOLID ALONG"
    CadInputQueue.SendDataPoint pSc, 1
    CadInputQueue.SendDataPoint pPr, 1
    CadInputQueue.SendDataPoint Point3dAdd(pPr, Wektor(10000, 10000, 10000)), 1
    CommandState.StartDefaultCommand

    Set ost = m.GetLastValidGraphicalElement
    If Not ost Is Nothing Then
        Select Case ost.Type
            Case msdElementTypeLine, msdElementTypeLineString, msdElementTypeShape, msdElementTypeEllipse
                Set ost = Nothing                     ' nic nie powsta³o
        End Select
    End If

    On Error Resume Next
    m.RemoveElement sciezka
    m.RemoveElement profil
    On Error GoTo 0
    Set WyciagnijPoleceniem = ost
    Exit Function

Blad:
    Set WyciagnijPoleceniem = Nothing
End Function

'==============================================================================
' Rozpoznawanie elementów (wspó³rzêdne przeliczone na jednostki zapisu wzorca)
'==============================================================================
Private Function Klasa(e As Element) As String
    Dim r As Range3d
    Dim lx As Double, ly As Double, lz As Double, hx As Double, hy As Double, hz As Double
    Dim cy As Double

    Klasa = ""
    If Not e.IsGraphical Then Exit Function
    r = e.Range
    lx = RX(r.Low.X): hx = RX(r.High.X)
    ly = RY(r.Low.Y): hy = RY(r.High.Y)
    lz = RZ(r.Low.Z): hz = RZ(r.High.Z)
    cy = (ly + hy) / 2

    Select Case e.Type
        Case msdElementTypeCellHeader
            If Abs(hx - lx - 3000) < 100 And Abs(hy - ly - 8000) < 100 And Abs(hz - lz - 1500) < 100 Then
                Klasa = "stopien"
            ElseIf cy > -8000 And cy < -5000 And lx > X_START Then
                Klasa = "zakonczenie"
            End If

        Case msdElementTypeSolid
            If Abs(hx - lx - 3000) < 100 And Abs(hy - ly - 3000) < 100 And Abs(hz - lz - 8000) < 200 _
               And lx > X_START - TOL Then
                Klasa = "slupek"
            End If

        Case msdElementTypeShape
            If lx >= X_START - TOL Then
                If ly >= SKARPA_L_Y1 - TOL And hy <= SKARPA_L_Y2 + TOL Then
                    Klasa = "skarpaL"
                ElseIf ly >= SKARPA_P_Y1 - TOL And hy <= SKARPA_P_Y2 + TOL Then
                    Klasa = "skarpaP"
                End If
            End If

        Case msdElementTypeLineString
            If Abs(ly - POCHWYT_Y) < TOL And Abs(hy - POCHWYT_Y) < TOL And hx > X_START + 5150 Then
                If e.AsLineElement.VerticesCount = 3 Then Klasa = "pochwyt"
            End If

        Case msdElementTypeLine, msdElementTypeEllipse
            If Abs((lx + hx) / 2 - ZNACZNIK_X) < 200 And Abs(cy - ZNACZNIK_Y) < 300 Then
                Klasa = "znacznik"
            End If
    End Select
End Function

'==============================================================================
' Pomocnicze
'==============================================================================
Private Function Elementy(m As ModelReference) As Collection
    Dim c As New Collection, ee As ElementEnumerator, kryt As New ElementScanCriteria
    kryt.ExcludeNonGraphical
    Set ee = m.Scan(kryt)
    Do While ee.MoveNext
        c.Add ee.Current
    Loop
    Set Elementy = c
End Function

' Element o najwiêkszym X (Low.X gdy uzyjLow, inaczej High.X), mniejszym ni¿ limit.
Private Function NajdalszyX(col As Collection, ByVal uzyjLow As Boolean, _
                            Optional ByVal limit As Double = 1E+300) As Element
    Dim v As Variant, e As Element, r As Range3d, x As Double, best As Double
    best = -1E+300
    For Each v In col
        Set e = v
        r = e.Range
        If uzyjLow Then x = r.Low.X Else x = r.High.X
        If x > best And x < limit Then
            best = x
            Set NajdalszyX = e
        End If
    Next
End Function

Private Function ZnajdzModel(ByVal nazwa As String) As ModelReference
    Dim m As ModelReference
    For Each m In ActiveDesignFile.Models
        If StrComp(m.Name, nazwa, vbTextCompare) = 0 Then
            Set ZnajdzModel = m
            Exit Function
        End If
    Next
End Function

Private Function LiczbaStopni(ByVal nazwa As String) As Long
    Dim h As Double
    h = Val(Split(Mid$(nazwa, Len(PREFIKS) + 1), " - ")(0))
    LiczbaStopni = Int(h / 0.15 + 0.5)
End Function

Private Function Wektor(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Point3d
    Wektor = Point3dFromXYZ(x * mJ, y * mJ, z * mJ)
End Function

' Punkt w jednostkach roboczych z wspó³rzêdnych w jednostkach zapisu wzorca.
Private Function PunktW(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Point3d
    PunktW = Point3dFromXYZ(mOX + x * mJ, mOY + y * mJ, mOZ + z * mJ)
End Function

Private Function RX(ByVal x As Double) As Double
    RX = (x - mOX) / mJ
End Function

Private Function RY(ByVal y As Double) As Double
    RY = (y - mOY) / mJ
End Function

Private Function RZ(ByVal z As Double) As Double
    RZ = (z - mOZ) / mJ
End Function

Private Sub Loguj(ByVal tekst As String)
    mLog = mLog & tekst & vbCrLf
End Sub

Private Function SciezkaLogu(Optional ByVal plik As String = "UzupelnijBiegi_log.txt") As String
    Dim p As String
    p = ActiveDesignFile.Path
    If Len(p) > 0 And Right$(p, 1) <> "\" Then p = p & "\"
    SciezkaLogu = p & plik
End Function

' Wartoœæ w jednostkach zapisu wzorca (10000 = 1 m) jako tekst w metrach.
Private Function Metry(ByVal v As Double) As String
    Metry = Replace(Format(v / 10000, "0.000"), ",", ".")
End Function

Private Sub ZapiszLog(Optional ByVal plik As String = "UzupelnijBiegi_log.txt")
    Dim f As Integer
    Debug.Print mLog
    On Error Resume Next
    f = FreeFile
    Open SciezkaLogu(plik) For Output As #f
    Print #f, mLog
    Close #f
End Sub
