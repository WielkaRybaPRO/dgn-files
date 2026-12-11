Attribute VB_Name = "GeneratorSchodow"
'==============================================================================
' GeneratorSchodow - panel do generowania cel schodów (Excel + MicroStation)
'
' Modu³ do skoroszytu "Kopiowanie celek_v3.xlsm". Zastêpuje rêczne wpisywanie
' list Nazwa / Z / X i sta³ych w kodzie: wszystkie parametry ustawia siê
' w jednym arkuszu "Generator schodów".
'
' Uruchomienie (jednorazowo):
'   1. W Excelu: Alt+F11 > File > Import File... > GeneratorSchodow.bas
'   2. Alt+F8 > UtworzPanelSchodow > Uruchom
'      Powstaje arkusz "Generator schodów" z polami i przyciskami.
'
' Praca z panelem:
'   1. wybierz typ schodów i kliknij [Wczytaj ustawienia typu],
'   2. popraw parametry w ¿ó³tych polach,
'   3. kliknij [Przelicz listê] i sprawdŸ listê cel po prawej
'      (mo¿na j¹ poprawiaæ rêcznie, NIE w kolumnie "Generuj" = pomiñ),
'   4. w MicroStation otwórz plik .cel i celkê startow¹,
'   5. kliknij [Generuj cele]. Wynik dla ka¿dej celi trafia do kolumny "Status".
'
' Dzia³anie na elementach celki startowej jest takie samo jak w makrach
' schody_techniczne / schody_ewakuacyjne z Module1 (te makra nadal dzia³aj¹).
' Wymaga odwo³ania do biblioteki MicroStation (jak Module1).
'==============================================================================
Option Explicit

' ---- Sta³e panelu ------------------------------------------------------------
Private Const ARKUSZ As String = "Generator schodów"
Private Const TYTUL As String = "Generator schodów"

Private Const TYP_TECH As String = "Schody techniczne"
Private Const TYP_SKARPA As String = "Schody techniczne - skarpa 1:1.5"
Private Const TYP_EWAK As String = "Schody ewakuacyjne"
Private Const TYP_WLASNE As String = "W³asne ustawienia"

Private Const FMT_3 As String = "3 miejsca po przecinku (10.050)"
Private Const FMT_4 As String = "4 cyfry (10.05)"
Private Const FMT_3W As String = "3 miejsca, wyrównane spacj¹ (0.175 )"

Private Const ILE_OZN2 As Long = 8                ' wierszy w tabeli bry³ OZN2

' kolumny listy cel (przesuniêcie wzglêdem kolumny "Lp")
Private Const K_LP As Long = 0
Private Const K_GEN As Long = 1
Private Const K_NAZWA As Long = 2
Private Const K_N As Long = 3
Private Const K_H As Long = 4
Private Const K_Z As Long = 5
Private Const K_X As Long = 6
Private Const K_L As Long = 7
Private Const K_STATUS As Long = 8

' ---- Stan generowania --------------------------------------------------------
Private gDf As DesignFile
Private gBase As ModelReference
Private gCurr As ModelReference
Private gWlOzn As String, gWlOzn2 As String
Private gOznWl(1 To 5) As Boolean
Private gOznPar(1 To 5) As Double
Private gOzn2Ile As Long
Private gOzn2() As String
Private gOzn2Y() As Double

'==============================================================================
' Makra publiczne (przyciski w panelu)
'==============================================================================

' Tworzy arkusz "Generator schodów" z polami, list¹ i przyciskami.
Public Sub UtworzPanelSchodow()
    Dim ws As Worksheet

    If IstniejeArkusz(ARKUSZ) Then
        If MsgBox("Arkusz """ & ARKUSZ & """ ju¿ istnieje." & vbCrLf & _
                  "Utworzyæ go od nowa? Obecne ustawienia i lista cel zostan¹ usuniête.", _
                  vbYesNo + vbQuestion, TYTUL) <> vbYes Then
            ThisWorkbook.Worksheets(ARKUSZ).Activate
            Exit Sub
        End If
        Excel.Application.DisplayAlerts = False
        ThisWorkbook.Worksheets(ARKUSZ).Delete
        Excel.Application.DisplayAlerts = True
    End If

    Excel.Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    ws.Name = ARKUSZ
    ZbudujPanel ws
    Pole("gs_typ").Value = TYP_TECH
    UstawTyp TYP_TECH
    PrzeliczListe False
    ws.Activate
    ws.Range("C6").Select
    Excel.Application.ScreenUpdating = True

    MsgBox "Panel gotowy." & vbCrLf & vbCrLf & _
           "Wpisano ustawienia dla typu """ & TYP_TECH & """." & vbCrLf & _
           "Zmieñ typ w polu C6 i kliknij [Wczytaj ustawienia typu]," & vbCrLf & _
           "albo popraw parametry i kliknij [Przelicz listê].", vbInformation, TYTUL
End Sub

' Przycisk [Wczytaj ustawienia typu].
Public Sub PanelWczytajTyp()
    Dim typ As String
    If Not PanelGotowy() Then Exit Sub
    typ = Trim$(CStr(Pole("gs_typ").Value))
    If typ = TYP_WLASNE Or typ = "" Then
        MsgBox "Dla typu """ & TYP_WLASNE & """ nie ma ustawieñ domyœlnych." & vbCrLf & _
               "Wpisz parametry rêcznie i kliknij [Przelicz listê].", vbInformation, TYTUL
        Exit Sub
    End If
    Dim ile As Long
    If MsgBox("Wpisaæ ustawienia domyœlne dla typu """ & typ & """?" & vbCrLf & _
              "Wszystkie parametry w panelu i lista cel zostan¹ zast¹pione.", vbYesNo + vbQuestion, TYTUL) <> vbYes Then Exit Sub
    UstawTyp typ
    ile = PrzeliczListe(False)
    If ile >= 0 Then MsgBox "Wpisano ustawienia dla typu """ & typ & """." & vbCrLf & _
                            "Lista zawiera " & ile & " cel.", vbInformation, TYTUL
End Sub

' Przycisk [Przelicz listê].
Public Sub PanelPrzeliczListe()
    If Not PanelGotowy() Then Exit Sub
    PrzeliczListe True
End Sub

' Przycisk [Generuj cele].
Public Sub PanelGeneruj()
    Dim ws As Worksheet, gl As Excel.Range, r As Long, ostatni As Long
    Dim wiersze As New Collection, v As Variant
    Dim nazwa As String, X As Double, Z As Double, wynik As String
    Dim ok As Long, pom As Long, bl As Long, nr As Long, nazwaBazy As String

    If Not PanelGotowy() Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(ARKUSZ)
    If Not CzytajAkcje() Then Exit Sub

    ' --- wiersze do wygenerowania ---
    Set gl = Pole("gs_lista")
    ostatni = OstatniWierszListy()
    For r = gl.Row + 1 To ostatni
        nazwa = Trim$(CStr(ws.Cells(r, gl.Column + K_NAZWA).Value))
        If nazwa <> "" Then
            If UCase$(Trim$(CStr(ws.Cells(r, gl.Column + K_GEN).Value))) <> "NIE" Then
                wiersze.Add r
            End If
        End If
    Next
    If wiersze.Count = 0 Then
        MsgBox "Lista cel jest pusta albo wszystkie wiersze maj¹ NIE w kolumnie ""Generuj""." & vbCrLf & _
               "Kliknij [Przelicz listê].", vbExclamation, TYTUL
        Exit Sub
    End If

    ' --- MicroStation ---
    On Error Resume Next
    Set gDf = Nothing
    Set gDf = ActiveDesignFile
    On Error GoTo 0
    If gDf Is Nothing Then
        MsgBox "Brak po³¹czenia z MicroStation." & vbCrLf & _
               "Uruchom MicroStation i otwórz plik .cel z celk¹ startow¹.", vbExclamation, TYTUL
        Exit Sub
    End If

    nazwaBazy = Trim$(CStr(Pole("gs_wzorzec").Value))
    If nazwaBazy = "" Then
        Set gBase = ActiveModelReference
    Else
        Set gBase = ZnajdzModel(nazwaBazy)
        If gBase Is Nothing Then
            MsgBox "W pliku " & gDf.Name & " nie ma celi """ & nazwaBazy & """" & vbCrLf & _
                   "(pole ""Celka startowa"", C7).", vbExclamation, TYTUL
            Exit Sub
        End If
    End If

    If MsgBox("Wygenerowaæ " & wiersze.Count & " cel?" & vbCrLf & vbCrLf & _
              "Plik:  " & gDf.Name & vbCrLf & _
              "Celka startowa:  " & gBase.Name & vbCrLf & vbCrLf & _
              "Cele, które ju¿ s¹ w pliku, zostan¹ pominiête.", vbYesNo + vbQuestion, TYTUL) <> vbYes Then Exit Sub

    ' --- generowanie ---
    gBase.UnselectAllElements
    CommandState.StartDefaultCommand
    CadInputQueue.SendKeyin "ROTATE ACTIVEVIEW TOP "

    For Each v In wiersze
        r = v
        nr = nr + 1
        nazwa = Trim$(CStr(ws.Cells(r, gl.Column + K_NAZWA).Value))
        Excel.Application.StatusBar = "Generator schodów: " & nr & " / " & wiersze.Count & "  " & nazwa

        If Not ZnajdzModel(nazwa) Is Nothing Then
            UstawStatus ws.Cells(r, gl.Column + K_STATUS), "pominiêto - ju¿ jest w pliku", RGB(128, 128, 128)
            pom = pom + 1
        ElseIf Not ParsujLiczbe(ws.Cells(r, gl.Column + K_Z).Value, Z) Or _
               Not ParsujLiczbe(ws.Cells(r, gl.Column + K_X).Value, X) Then
            UstawStatus ws.Cells(r, gl.Column + K_STATUS), "B£¥D: brak liczby w kolumnie Z lub X", RGB(192, 0, 0)
            bl = bl + 1
        Else
            UstawStatus ws.Cells(r, gl.Column + K_STATUS), "w toku...", RGB(0, 0, 0)
            DoEvents
            wynik = GenerujCele(nazwa, X, Z)
            If wynik = "" Then
                UstawStatus ws.Cells(r, gl.Column + K_STATUS), "OK", RGB(0, 128, 0)
                ok = ok + 1
            Else
                UstawStatus ws.Cells(r, gl.Column + K_STATUS), "B£¥D: " & wynik, RGB(192, 0, 0)
                bl = bl + 1
            End If
        End If
        DoEvents
    Next

    Excel.Application.StatusBar = False
    MsgBox "Koniec." & vbCrLf & vbCrLf & _
           "Utworzono:  " & ok & vbCrLf & _
           "Pominiêto (ju¿ by³y):  " & pom & vbCrLf & _
           "B³êdy:  " & bl & IIf(bl > 0, "   (szczegó³y w kolumnie ""Status"")", ""), _
           IIf(bl > 0, vbExclamation, vbInformation), TYTUL
End Sub

'==============================================================================
' Budowa arkusza
'==============================================================================
Private Sub ZbudujPanel(ws As Worksheet)
    Dim i As Long, w As Long, c As Excel.Range, lewy As Double

    Excel.Application.ActiveWindow.DisplayGridlines = False
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.VerticalAlignment = xlCenter

    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 44
    ws.Columns("C").ColumnWidth = 34
    ws.Columns("D").ColumnWidth = 52
    ws.Columns("E").ColumnWidth = 3
    ws.Columns("F").ColumnWidth = 5
    ws.Columns("G").ColumnWidth = 9
    ws.Columns("H").ColumnWidth = 44
    ws.Columns("I").ColumnWidth = 8
    ws.Columns("J:M").ColumnWidth = 9
    ws.Columns("N").ColumnWidth = 36

    ' --- listy do wyboru (ukryte kolumny R:T) ---
    ws.Range("R1").Value = TYP_TECH
    ws.Range("R2").Value = TYP_SKARPA
    ws.Range("R3").Value = TYP_EWAK
    ws.Range("R4").Value = TYP_WLASNE
    ws.Range("S1").Value = "TAK"
    ws.Range("S2").Value = "NIE"
    ws.Range("T1").Value = FMT_3
    ws.Range("T2").Value = FMT_4
    ws.Range("T3").Value = FMT_3W
    Nazwij ws, "gs_lst_typ", ws.Range("R1:R4")
    Nazwij ws, "gs_lst_taknie", ws.Range("S1:S2")
    Nazwij ws, "gs_lst_fmt", ws.Range("T1:T3")
    ws.Columns("R:T").Hidden = True

    ' --- nag³ówek ---
    With ws.Range("B1")
        .Value = "GENERATOR CEL SCHODÓW"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = RGB(31, 56, 100)
    End With
    ws.Rows(1).RowHeight = 28
    With ws.Range("B2:N2")
        .Merge
        .Value = "Jak u¿ywaæ:  1) wybierz typ schodów i kliknij [Wczytaj ustawienia typu]   " & _
                 "2) popraw parametry w ¿ó³tych polach   3) kliknij [Przelicz listê] i sprawdŸ listê po prawej   " & _
                 "4) w MicroStation otwórz plik .cel i celkê startow¹   5) kliknij [Generuj cele]"
        .Font.Color = RGB(89, 89, 89)
        .WrapText = True
    End With
    ws.Rows(2).RowHeight = 28
    ws.Rows(3).RowHeight = 30
    ws.Rows(4).RowHeight = 6

    lewy = ws.Range("B3").Left
    DodajPrzycisk ws, lewy, "1. Wczytaj ustawienia typu", "PanelWczytajTyp"
    DodajPrzycisk ws, lewy + 200, "2. Przelicz listê", "PanelPrzeliczListe"
    DodajPrzycisk ws, lewy + 400, "3. Generuj cele", "PanelGeneruj"

    ' --- 1. typ ---
    Sekcja ws, 5, "1. TYP SCHODÓW I CELKA STARTOWA"
    PoleWiersz ws, 6, "Typ schodów", "gs_typ", TYP_TECH, "po zmianie kliknij [Wczytaj ustawienia typu]", "", "gs_lst_typ"
    PoleWiersz ws, 7, "Celka startowa (wzorzec)", "gs_wzorzec", "", "nazwa celi w pliku .cel; puste = celka aktywna w MicroStation", "@"

    ' --- 2. geometria ---
    Sekcja ws, 9, "2. GEOMETRIA BIEGU"
    PoleWiersz ws, 10, "Wysokoœæ stopnia [m]", "gs_dz", 0.15, "", "0.000"
    PoleWiersz ws, 11, "G³êbokoœæ stopnia, w poziomie [m]", "gs_dx", 0.3, "", "0.000"
    PoleWiersz ws, 12, "Liczba stopni: od", "gs_n_od", 1, "", "0"
    PoleWiersz ws, 13, "Liczba stopni: do", "gs_n_do", 80, "", "0"
    PoleWiersz ws, 14, "Co ile stopni", "gs_n_krok", 1, "1 = ka¿da liczba stopni po kolei", "0"
    PoleWiersz ws, 15, "X koñca biegu przy 0 stopni [m]", "gs_x0", 0.224, "X = ta wartoœæ + n × g³êbokoœæ (+ spoczniki)", "0.000"
    PoleWiersz ws, 16, "Z przy 0 stopni [m]", "gs_z0", 0, "Z = ta wartoœæ - n × wysokoœæ", "0.000"
    PoleWiersz ws, 17, "Spocznik co ile stopni", "gs_sp_co", 0, "0 = bieg bez spoczników", "0"
    PoleWiersz ws, 18, "D³ugoœæ spocznika [m]", "gs_sp_dl", 0, "dodawana do X i do d³ugoœci L za ka¿dy spocznik", "0.000"

    ' --- 3. nazwy ---
    Sekcja ws, 20, "3. NAZWY CEL"
    PoleWiersz ws, 21, "Wzór nazwy", "gs_wzor", "Schody techniczne {H}", "{H} = wysokoœæ biegu, {L} = d³ugoœæ po skosie, {N} = liczba stopni", "@"
    PoleWiersz ws, 22, "Format {H} w nazwie", "gs_fmt_h", FMT_3, "", "@", "gs_lst_fmt"
    PoleWiersz ws, 23, "Format {L} w nazwie", "gs_fmt_l", FMT_3, "", "@", "gs_lst_fmt"
    PoleWiersz ws, 24, "D³ugoœæ jednego stopnia po skosie [m]", "gs_skos", "", "puste = obliczona z wysokoœci i g³êbokoœci stopnia", "0.000"
    PoleWiersz ws, 25, "D³ugoœæ sta³a, dodawana do L [m]", "gs_l0", 0, "np. d³ugoœæ spocznika przy wejœciu", "0.000"
    PoleWiersz ws, 26, "Zaokr¹glenie L [m]", "gs_l_zaokr", "", "np. 0.01; puste = bez zaokr¹glania", "0.000"

    ' --- 4. akcje OZN ---
    w = 28
    Sekcja ws, w, "4. AKCJE NA ELEMENTACH CELKI STARTOWEJ (w³aœciwoœæ OZN)"
    PodNaglowek ws, w + 1, "Akcja", "Parametr [m]", "Wykonaæ?"
    ws.Cells(w + 2, 2).Value = "OZN 1 - usuñ elementy, których koniec X > X biegu + parametr"
    ws.Cells(w + 3, 2).Value = "OZN 2 - usuñ elementy, których koniec X > X biegu + parametr"
    ws.Cells(w + 4, 2).Value = "OZN 3 - przytnij linie do X biegu"
    ws.Cells(w + 5, 2).Value = "OZN 4 - przesuñ celki (origin) do X biegu i Z biegu + parametr"
    ws.Cells(w + 6, 2).Value = "OZN 5 - przytnij linie do X biegu, zachowaj ostatni odcinek"
    For i = w + 2 To w + 6
        PoleKomorka ws.Cells(i, 3), "0.000"
        PoleKomorka ws.Cells(i, 4), ""
        Lista ws.Cells(i, 4), "gs_lst_taknie"
        ws.Cells(i, 4).Value = "TAK"
    Next
    For Each c In Excel.Application.Union(ws.Cells(w + 4, 3), ws.Cells(w + 6, 3))
        c.Value = "-"
        c.Interior.Color = RGB(242, 242, 242)
        c.Font.Color = RGB(150, 150, 150)
    Next
    Nazwij ws, "gs_ozn", ws.Range(ws.Cells(w + 2, 2), ws.Cells(w + 6, 4))

    ' --- 5. bry³y OZN2 ---
    w = w + 8
    Sekcja ws, w, "5. BRY£Y WYCI¥GANE PO ŒCIE¯CE (w³aœciwoœæ OZN2)"
    PodNaglowek ws, w + 1, "Wartoœæ OZN2 (profil + œcie¿ka)", "Przesuniêcie Y gotowej bry³y [m]", "Wykonaæ?"
    For i = w + 2 To w + 1 + ILE_OZN2
        PoleKomorka ws.Cells(i, 2), "0"
        ws.Cells(i, 2).HorizontalAlignment = xlLeft
        ws.Cells(i, 2).IndentLevel = 1
        PoleKomorka ws.Cells(i, 3), "0.000"
        PoleKomorka ws.Cells(i, 4), ""
        Lista ws.Cells(i, 4), "gs_lst_taknie"
    Next
    Nazwij ws, "gs_ozn2", ws.Range(ws.Cells(w + 2, 2), ws.Cells(w + 1 + ILE_OZN2, 4))

    ' --- 6. zaawansowane ---
    w = w + 3 + ILE_OZN2
    Sekcja ws, w, "6. ZAAWANSOWANE"
    PoleWiersz ws, w + 1, "Nazwa w³aœciwoœci z numerem akcji", "gs_wl_ozn", "OZN", "jak w celce startowej", "@"
    PoleWiersz ws, w + 2, "Nazwa w³aœciwoœci z numerem bry³y", "gs_wl_ozn2", "OZN2", "jak w celce startowej", "@"

    ' --- lista cel ---
    With ws.Range("F5:N5")
        .Merge
        .Value = "LISTA CEL DO WYGENEROWANIA  (mo¿na poprawiaæ rêcznie; NIE w kolumnie Generuj = pomiñ)"
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 56, 100)
        .IndentLevel = 1
    End With
    ws.Rows(5).RowHeight = 20
    With ws.Range("F6:N6")
        .Value = Array("Lp", "Generuj", "Nazwa celki", "Stopni", "H [m]", "Z [m]", "X [m]", "L [m]", "Status")
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .HorizontalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
    End With
    Nazwij ws, "gs_lista", ws.Range("F6:N6")
    Lista ws.Range("G7:G2000"), "gs_lst_taknie"
    ws.Range("I7:I2000").NumberFormat = "0"
    ws.Range("J7:M2000").NumberFormat = "0.000"
    ws.Range("F7:G2000").HorizontalAlignment = xlCenter
    ws.Range("I7:M2000").HorizontalAlignment = xlCenter

    ' zamro¿enie nag³ówka z przyciskami
    ws.Activate
    Excel.Application.ActiveWindow.FreezePanes = False
    ws.Range("A5").Select
    Excel.Application.ActiveWindow.FreezePanes = True
End Sub

Private Sub DodajPrzycisk(ws As Worksheet, lewy As Double, tekst As String, makro As String)
    Dim b As Object
    Set b = ws.Buttons.Add(lewy, ws.Range("B3").Top + 3, 190, ws.Range("B3").Height - 6)
    b.Caption = tekst
    b.OnAction = makro
    b.Font.Bold = True
    b.Placement = xlFreeFloating
End Sub

Private Sub Sekcja(ws As Worksheet, wiersz As Long, tekst As String)
    With ws.Range(ws.Cells(wiersz, 2), ws.Cells(wiersz, 4))
        .Interior.Color = RGB(31, 56, 100)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    ws.Cells(wiersz, 2).Value = tekst
    ws.Cells(wiersz, 2).IndentLevel = 1
    ws.Rows(wiersz).RowHeight = 20
End Sub

Private Sub PodNaglowek(ws As Worksheet, wiersz As Long, t1 As String, t2 As String, t3 As String)
    ws.Cells(wiersz, 2).Value = t1
    ws.Cells(wiersz, 3).Value = t2
    ws.Cells(wiersz, 4).Value = t3
    With ws.Range(ws.Cells(wiersz, 2), ws.Cells(wiersz, 4))
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
    End With
    ws.Range(ws.Cells(wiersz, 3), ws.Cells(wiersz, 4)).HorizontalAlignment = xlCenter
End Sub

' Wiersz: etykieta (B) | pole do wpisania (C) | opis (D).
Private Sub PoleWiersz(ws As Worksheet, wiersz As Long, etykieta As String, nazwa As String, _
                       wartosc As Variant, opis As String, formatLiczby As String, _
                       Optional nazwaListy As String = "")
    ws.Cells(wiersz, 2).Value = etykieta
    ws.Cells(wiersz, 2).IndentLevel = 1
    PoleKomorka ws.Cells(wiersz, 3), formatLiczby
    ws.Cells(wiersz, 3).Value = wartosc
    If nazwaListy <> "" Then Lista ws.Cells(wiersz, 3), nazwaListy
    With ws.Cells(wiersz, 4)
        .Value = opis
        .Font.Italic = True
        .Font.Color = RGB(118, 118, 118)
    End With
    Nazwij ws, nazwa, ws.Cells(wiersz, 3)
End Sub

Private Sub PoleKomorka(c As Excel.Range, formatLiczby As String)
    With c
        .Interior.Color = RGB(255, 242, 204)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
        .HorizontalAlignment = xlCenter
        If formatLiczby <> "" Then .NumberFormat = formatLiczby
    End With
End Sub

Private Sub Lista(c As Excel.Range, nazwaListy As String)
    With c.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, _
             Formula1:="=" & nazwaListy
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub

Private Sub Nazwij(ws As Worksheet, nazwa As String, c As Excel.Range)
    ThisWorkbook.Names.Add Name:=nazwa, RefersTo:="='" & ws.Name & "'!" & c.Address
End Sub

'==============================================================================
' Ustawienia domyœlne typów (wartoœci z arkuszy skoroszytu)
'==============================================================================
Private Sub UstawTyp(typ As String)
    Select Case typ
    Case TYP_TECH
        ' arkusz "schody techniczne": Z = -0.15 n, X = 0.224 + 0.30 n
        UstawGeometrie 0.15, 0.3, 1, 80, 1, 0.224, 0, 0, 0
        UstawNazwy "Schody techniczne {H}", FMT_3, FMT_3, Empty, 0, Empty
        UstawOzn 0.1, -1, 0
        UstawOzn2 Array(21, -0.5, 22, 0.5, 23, 0, 24, 0)
    Case TYP_SKARPA
        ' arkusz "schody techniczne skarpa 1do1.5": Z = -0.18 n, X = 0.174 + 0.27 n, L = 0.324 n
        UstawGeometrie 0.18, 0.27, 1, 80, 1, 0.174, 0, 0, 0
        UstawNazwy "Schody techniczne {H} ({L}) skarpa 1:1.5", FMT_3, FMT_3, 0.324, 0, Empty
        UstawOzn 0.1, -1, 0
        UstawOzn2 Array(21, -0.5, 22, 0.5, 23, 0, 24, 0)
    Case TYP_EWAK
        ' arkusz "schody ewakuacyjne": Z = -0.175 n, X = 1.90 + 0.30 n + 1.20 za ka¿de 13 stopni,
        ' w nazwie L = 1.20 + 0.347 n + 1.20 za ka¿dy spocznik, zaokr¹glone do 0.01
        UstawGeometrie 0.175, 0.3, 1, 65, 1, 1.9, 0, 13, 1.2
        UstawNazwy "Schody ewakuacyjne {H} - {L}", FMT_3W, FMT_4, 0.347, 1.2, 0.01
        UstawOzn 0.1, -1, 1.05
        UstawOzn2 Array(22, 0, 23, 0, 24, 0, 25, 0, 26, 0, 27, 0)
    Case Else
        Exit Sub
    End Select
End Sub

Private Sub UstawGeometrie(dz As Double, dx As Double, nOd As Long, nDo As Long, krok As Long, _
                           x0 As Double, z0 As Double, spCo As Long, spDl As Double)
    Pole("gs_dz").Value = dz
    Pole("gs_dx").Value = dx
    Pole("gs_n_od").Value = nOd
    Pole("gs_n_do").Value = nDo
    Pole("gs_n_krok").Value = krok
    Pole("gs_x0").Value = x0
    Pole("gs_z0").Value = z0
    Pole("gs_sp_co").Value = spCo
    Pole("gs_sp_dl").Value = spDl
End Sub

Private Sub UstawNazwy(wzor As String, fmtH As String, fmtL As String, skos As Variant, _
                       l0 As Double, zaokr As Variant)
    Pole("gs_wzor").Value = wzor
    Pole("gs_fmt_h").Value = fmtH
    Pole("gs_fmt_l").Value = fmtL
    Pole("gs_skos").Value = skos
    Pole("gs_l0").Value = l0
    Pole("gs_l_zaokr").Value = zaokr
End Sub

Private Sub UstawOzn(p1 As Double, p2 As Double, p4 As Double)
    Dim t As Excel.Range, i As Long
    Set t = Pole("gs_ozn")
    t.Cells(1, 2).Value = p1
    t.Cells(2, 2).Value = p2
    t.Cells(4, 2).Value = p4
    For i = 1 To 5
        t.Cells(i, 3).Value = "TAK"
    Next
End Sub

' para: wartoœæ OZN2, przesuniêcie Y
Private Sub UstawOzn2(dane As Variant)
    Dim t As Excel.Range, i As Long, k As Long
    Set t = Pole("gs_ozn2")
    For i = 1 To t.Rows.Count
        k = LBound(dane) + (i - 1) * 2
        If k + 1 <= UBound(dane) Then
            t.Cells(i, 1).Value = dane(k)
            t.Cells(i, 2).Value = dane(k + 1)
            t.Cells(i, 3).Value = "TAK"
        Else
            t.Cells(i, 1).Value = Empty
            t.Cells(i, 2).Value = Empty
            t.Cells(i, 3).Value = Empty
        End If
    Next
End Sub

'==============================================================================
' Lista cel
'==============================================================================
' Zwraca liczbê cel na liœcie albo -1, gdy parametry s¹ b³êdne lub przerwano.
Private Function PrzeliczListe(pytaj As Boolean) As Long
    Dim ws As Worksheet, gl As Excel.Range
    Dim dz As Double, dx As Double, x0 As Double, z0 As Double, spDl As Double
    Dim skos As Double, l0 As Double, tmp As Double, zaokr As Double
    Dim nOd As Long, nDo As Long, krok As Long, spCo As Long
    Dim wzor As String, fmtH As String, fmtL As String
    Dim n As Long, nSp As Long, r As Long, ile As Long, ostatni As Long
    Dim X As Double, Z As Double, H As Double, L As Double

    PrzeliczListe = -1
    Set ws = ThisWorkbook.Worksheets(ARKUSZ)
    Set gl = Pole("gs_lista")

    ' --- odczyt i kontrola parametrów ---
    If Not CzytajLiczbe("gs_dz", "Wysokoœæ stopnia", dz, False, 0.0001) Then Exit Function
    If Not CzytajLiczbe("gs_dx", "G³êbokoœæ stopnia", dx, False, 0.0001) Then Exit Function
    If Not CzytajLiczbe("gs_n_od", "Liczba stopni: od", tmp, False, 0) Then Exit Function
    nOd = CLng(tmp)
    If Not CzytajLiczbe("gs_n_do", "Liczba stopni: do", tmp, False, 0) Then Exit Function
    nDo = CLng(tmp)
    If Not CzytajLiczbe("gs_n_krok", "Co ile stopni", tmp, False, 1) Then Exit Function
    krok = CLng(tmp)
    If Not CzytajLiczbe("gs_x0", "X koñca biegu przy 0 stopni", x0, False) Then Exit Function
    If Not CzytajLiczbe("gs_z0", "Z przy 0 stopni", z0, True) Then Exit Function
    If Not CzytajLiczbe("gs_sp_co", "Spocznik co ile stopni", tmp, True, 0) Then Exit Function
    spCo = CLng(tmp)
    If Not CzytajLiczbe("gs_sp_dl", "D³ugoœæ spocznika", spDl, True, 0) Then Exit Function
    If Not CzytajLiczbe("gs_l0", "D³ugoœæ sta³a", l0, True) Then Exit Function
    If Not CzytajLiczbe("gs_l_zaokr", "Zaokr¹glenie L", zaokr, True, 0) Then Exit Function
    If IsEmpty(Pole("gs_skos").Value) Or Trim$(CStr(Pole("gs_skos").Value)) = "" Then
        skos = Sqr(dx * dx + dz * dz)
    ElseIf Not CzytajLiczbe("gs_skos", "D³ugoœæ jednego stopnia po skosie", skos, False, 0) Then
        Exit Function
    End If

    If nDo < nOd Then
        Blad "gs_n_do", """Liczba stopni: do"" musi byæ wiêksza lub równa ""od""."
        Exit Function
    End If
    If (nDo - nOd) \ krok + 1 > 1900 Then
        Blad "gs_n_krok", "Za du¿o cel na liœcie (najwy¿ej 1900). Zwiêksz krok albo zawêŸ zakres."
        Exit Function
    End If
    wzor = CStr(Pole("gs_wzor").Value)
    If Trim$(wzor) = "" Then
        Blad "gs_wzor", "Wpisz wzór nazwy, np. Schody techniczne {H}"
        Exit Function
    End If
    fmtH = CStr(Pole("gs_fmt_h").Value)
    fmtL = CStr(Pole("gs_fmt_l").Value)

    ' --- czyszczenie starej listy ---
    ostatni = OstatniWierszListy()
    If ostatni > gl.Row Then
        If pytaj Then
            If MsgBox("Lista cel zostanie zast¹piona now¹ (" & ((nDo - nOd) \ krok + 1) & " cel)." & vbCrLf & _
                      "Rêczne zmiany na liœcie przepadn¹. Kontynuowaæ?", vbYesNo + vbQuestion, TYTUL) <> vbYes Then Exit Function
        End If
        With ws.Range(ws.Cells(gl.Row + 1, gl.Column), ws.Cells(ostatni, gl.Column + K_STATUS))
            .ClearContents
            .Font.Color = RGB(0, 0, 0)
            .Borders.LineStyle = xlNone
        End With
    End If

    ' --- nowa lista ---
    Excel.Application.ScreenUpdating = False
    r = gl.Row + 1
    For n = nOd To nDo Step krok
        nSp = 0
        If spCo > 0 And n > 0 Then nSp = (n - 1) \ spCo
        X = Round(x0 + n * dx + nSp * spDl, 6)
        Z = Round(z0 - n * dz, 6)
        H = Round(n * dz, 6)
        L = Round(l0 + n * skos + nSp * spDl, 6)
        If zaokr > 0 Then L = Round(Int(L / zaokr + 0.5 + 0.000001) * zaokr, 6)

        ws.Cells(r, gl.Column + K_LP).Value = r - gl.Row
        ws.Cells(r, gl.Column + K_GEN).Value = "TAK"
        ws.Cells(r, gl.Column + K_NAZWA).Value = ZrobNazwe(wzor, fmtH, fmtL, H, L, n)
        ws.Cells(r, gl.Column + K_N).Value = n
        ws.Cells(r, gl.Column + K_H).Value = H
        ws.Cells(r, gl.Column + K_Z).Value = Z
        ws.Cells(r, gl.Column + K_X).Value = X
        ws.Cells(r, gl.Column + K_L).Value = L
        r = r + 1
        ile = ile + 1
    Next
    If ile > 0 Then
        With ws.Range(ws.Cells(gl.Row + 1, gl.Column), ws.Cells(r - 1, gl.Column + K_STATUS))
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(217, 217, 217)
        End With
    End If
    Excel.Application.ScreenUpdating = True
    Excel.Application.StatusBar = False
    If pytaj Then MsgBox "Lista zawiera " & ile & " cel.", vbInformation, TYTUL
    PrzeliczListe = ile
End Function

Private Function ZrobNazwe(wzor As String, fmtH As String, fmtL As String, _
                           H As Double, L As Double, n As Long) As String
    Dim s As String
    s = Replace(wzor, "{H}", TekstLiczby(H, fmtH), , , vbTextCompare)
    s = Replace(s, "{L}", TekstLiczby(L, fmtL), , , vbTextCompare)
    s = Replace(s, "{N}", CStr(n), , , vbTextCompare)
    ZrobNazwe = s
End Function

' Liczba z kropk¹ dziesiêtn¹, niezale¿nie od ustawieñ regionalnych Windows.
Private Function TekstLiczby(v As Double, fmt As String) As String
    Dim s As String
    If fmt = FMT_4 Then
        If Abs(v) >= 100 Then
            s = Format$(v, "0.0")
        ElseIf Abs(v) >= 10 Then
            s = Format$(v, "0.00")
        Else
            s = Format$(v, "0.000")
        End If
    Else
        s = Format$(v, "0.000")
    End If
    s = Replace(s, ",", ".")
    ' wyrównanie do 6 znaków (0.175 -> "0.175 ", 10.150 bez zmian), jak w starym arkuszu
    If fmt = FMT_3W And Len(s) < 6 Then s = s & Space$(6 - Len(s))
    TekstLiczby = s
End Function

Private Function OstatniWierszListy() As Long
    Dim ws As Worksheet, gl As Excel.Range, k As Long, r As Long, m As Long
    Set ws = ThisWorkbook.Worksheets(ARKUSZ)
    Set gl = Pole("gs_lista")
    m = gl.Row
    For k = K_LP To K_STATUS
        r = ws.Cells(ws.Rows.Count, gl.Column + k).End(xlUp).Row
        If r > m Then m = r
    Next
    OstatniWierszListy = m
End Function

'==============================================================================
' Odczyt parametrów
'==============================================================================
Private Function Pole(nazwa As String) As Excel.Range
    Set Pole = ThisWorkbook.Names(nazwa).RefersToRange
End Function

Private Function PanelGotowy() As Boolean
    Dim t As Excel.Range
    On Error Resume Next
    Set t = Pole("gs_lista")
    Set t = Pole("gs_ozn2")
    Set t = Pole("gs_wl_ozn2")
    PanelGotowy = (Err.Number = 0)
    On Error GoTo 0
    If Not PanelGotowy Then
        MsgBox "Brak arkusza """ & ARKUSZ & """ albo jest uszkodzony." & vbCrLf & _
               "Uruchom makro UtworzPanelSchodow (Alt+F8).", vbExclamation, TYTUL
    End If
End Function

Private Function CzytajLiczbe(nazwa As String, opis As String, ByRef wynik As Double, _
                              pusteZero As Boolean, Optional minimum As Variant) As Boolean
    Dim v As Variant
    v = Pole(nazwa).Value
    If VarType(v) = vbString Then
        If Trim$(v) = "" Then v = Empty
    End If
    If IsEmpty(v) And pusteZero Then
        wynik = 0
    ElseIf Not ParsujLiczbe(v, wynik) Then
        Blad nazwa, "Pole """ & opis & """ musi zawieraæ liczbê."
        Exit Function
    End If
    If Not IsMissing(minimum) Then
        If wynik < minimum Then
            Blad nazwa, "Pole """ & opis & """ musi byæ co najmniej " & minimum & "."
            Exit Function
        End If
    End If
    CzytajLiczbe = True
End Function

Private Function ParsujLiczbe(v As Variant, ByRef wynik As Double) As Boolean
    Dim s As String
    Select Case VarType(v)
    Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal
        wynik = CDbl(v)
        ParsujLiczbe = True
    Case vbString
        s = Trim$(Replace(v, ",", "."))
        If s = "" Then Exit Function
        If s Like "*[!0-9.+-]*" Then Exit Function
        wynik = Val(s)
        ParsujLiczbe = True
    End Select
End Function

Private Sub Blad(ByVal nazwa As String, ByVal tekst As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(ARKUSZ).Activate
    Pole(nazwa).Cells(1, 1).Select
    On Error GoTo 0
    MsgBox tekst, vbExclamation, TYTUL
End Sub

' Wczytuje ustawienia akcji OZN / OZN2 do zmiennych modu³u.
Private Function CzytajAkcje() As Boolean
    Dim t As Excel.Range, i As Long, w As Double, y As Double

    gWlOzn = Trim$(CStr(Pole("gs_wl_ozn").Value))
    gWlOzn2 = Trim$(CStr(Pole("gs_wl_ozn2").Value))
    If gWlOzn = "" Or gWlOzn2 = "" Then
        Blad IIf(gWlOzn = "", "gs_wl_ozn", "gs_wl_ozn2"), "Wpisz nazwê w³aœciwoœci (np. OZN / OZN2)."
        Exit Function
    End If

    Set t = Pole("gs_ozn")
    For i = 1 To 5
        gOznWl(i) = (UCase$(Trim$(CStr(t.Cells(i, 3).Value))) <> "NIE")
        gOznPar(i) = 0
        If i <> 3 And i <> 5 And gOznWl(i) Then
            If IsEmpty(t.Cells(i, 2).Value) Then
                gOznPar(i) = 0
            ElseIf Not ParsujLiczbe(t.Cells(i, 2).Value, gOznPar(i)) Then
                ThisWorkbook.Worksheets(ARKUSZ).Activate
                t.Cells(i, 2).Select
                MsgBox "Parametr akcji OZN " & i & " musi byæ liczb¹.", vbExclamation, TYTUL
                Exit Function
            End If
        End If
    Next

    Set t = Pole("gs_ozn2")
    gOzn2Ile = 0
    ReDim gOzn2(1 To t.Rows.Count)
    ReDim gOzn2Y(1 To t.Rows.Count)
    For i = 1 To t.Rows.Count
        If Not IsEmpty(t.Cells(i, 1).Value) And UCase$(Trim$(CStr(t.Cells(i, 3).Value))) <> "NIE" Then
            If Not ParsujLiczbe(t.Cells(i, 1).Value, w) Then
                ThisWorkbook.Worksheets(ARKUSZ).Activate
                t.Cells(i, 1).Select
                MsgBox "Wartoœæ OZN2 musi byæ liczb¹.", vbExclamation, TYTUL
                Exit Function
            End If
            y = 0
            If Not IsEmpty(t.Cells(i, 2).Value) Then
                If Not ParsujLiczbe(t.Cells(i, 2).Value, y) Then
                    ThisWorkbook.Worksheets(ARKUSZ).Activate
                    t.Cells(i, 2).Select
                    MsgBox "Przesuniêcie Y musi byæ liczb¹.", vbExclamation, TYTUL
                    Exit Function
                End If
            End If
            gOzn2Ile = gOzn2Ile + 1
            gOzn2(gOzn2Ile) = CStr(CLng(w))
            gOzn2Y(gOzn2Ile) = y
        End If
    Next
    CzytajAkcje = True
End Function

Private Sub UstawStatus(c As Excel.Range, tekst As String, kolor As Long)
    c.Value = tekst
    c.Font.Color = kolor
End Sub

Private Function IstniejeArkusz(nazwa As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nazwa Then IstniejeArkusz = True
    Next
End Function

'==============================================================================
' MicroStation - tworzenie jednej celi (te same operacje co w Module1)
'==============================================================================
Private Function GenerujCele(nazwa As String, X As Double, Z As Double) As String
    Dim i As Long
    On Error GoTo obslugaBledu

    Set gCurr = gDf.Models.Copy(gBase, nazwa)
    gCurr.Activate

    If gOznWl(1) Then UsunDalejNiz Elementy(gWlOzn, "1"), X + gOznPar(1)
    If gOznWl(2) Then UsunDalejNiz Elementy(gWlOzn, "2"), X + gOznPar(2)
    If gOznWl(3) Then PrzytnijLinie Elementy(gWlOzn, "3"), X
    If gOznWl(4) Then PrzesunCelki Elementy(gWlOzn, "4"), X, Z, 0, gOznPar(4)
    If gOznWl(5) Then PrzytnijLinieZOstatnimOdcinkiem Elementy(gWlOzn, "5"), X

    CadInputQueue.SendKeyin "ROTATE ACTIVEVIEW TOP "
    For i = 1 To gOzn2Ile
        WyciagnijPoSciezce Elementy(gWlOzn2, gOzn2(i))
        If gOzn2Y(i) <> 0 Then PrzesunOstatniElementY gOzn2Y(i)
    Next

    GenerujCele = ""
    Exit Function
obslugaBledu:
    GenerujCele = Err.Description
    If GenerujCele = "" Then GenerujCele = "b³¹d nr " & Err.Number
End Function

Private Function ZnajdzModel(nazwa As String) As ModelReference
    Dim m As ModelReference
    For Each m In gDf.Models
        If StrComp(m.Name, nazwa, vbTextCompare) = 0 Then
            Set ZnajdzModel = m
            Exit Function
        End If
    Next
End Function

Private Function Elementy(wlasciwosc As String, wartosc As String) As Collection
    Dim ee As ElementEnumerator, el As Element, wynik As New Collection
    Dim sc As ElementScanCriteria
    Set ee = gCurr.Scan(sc)
    Do While ee.MoveNext
        Set el = ee.Current
        If TekstWlasciwosci(el, wlasciwosc) = wartosc Then wynik.Add el
    Loop
    Set Elementy = wynik
End Function

Private Function TekstWlasciwosci(el As Element, nazwa As String) As String
    Dim ph As PropertyHandler, v As Variant
    On Error GoTo koniec
    Set ph = CreatePropertyHandler(el)
    If ph.SelectByAccessString(nazwa) Then
        v = ph.GetValue
        TekstWlasciwosci = Trim$(CStr(v))
    End If
koniec:
End Function

Private Function OdczytajOrigin(el As Element) As Point3d
    Dim ph As PropertyHandler
    Set ph = CreatePropertyHandler(el)
    If ph.SelectByAccessString("Origin") Then
        OdczytajOrigin = ph.GetValueAsPoint3d
    End If
End Function

' OZN 1, 2: usuñ elementy, których zakres koñczy siê dalej ni¿ granica.
Private Sub UsunDalejNiz(kol As Collection, granica As Double)
    Dim v As Variant, el As Element
    For Each v In kol
        Set el = v
        If el.Range.High.X > granica Then gCurr.RemoveElement el
    Next
End Sub

' OZN 3: przytnij linie do X.
Private Sub PrzytnijLinie(kol As Collection, maxX As Double)
    Dim v As Variant, el As Element, li As LineElement, ile As Long, i As Long, pt As Point3d
    Dim X0 As Double, Y0 As Double, Z0 As Double, X1 As Double, Y1 As Double, Z1 As Double

    For Each v In kol
        Set el = v
        If el.IsLineElement Then
            Set li = el.AsLineElement
            ile = li.VerticesCount
            For i = ile To 2 Step -1
                X1 = li.Vertex(i).X: Y1 = li.Vertex(i).Y: Z1 = li.Vertex(i).Z
                X0 = li.Vertex(i - 1).X: Y0 = li.Vertex(i - 1).Y: Z0 = li.Vertex(i - 1).Z
                ' usuniêcie niepotrzebnych wierzcho³ków
                If X0 > maxX Then
                    li.RemoveVertex (i - 1)
                End If
                ' zmiana wspó³rzêdnych ostatniego wierzcho³ka
                If X1 > maxX And X0 <= maxX Then
                    pt.X = maxX
                    pt.Y = Y0 + (Y1 - Y0) * (maxX - X0) / (X1 - X0)
                    pt.Z = Z0 + (Z1 - Z0) * (maxX - X0) / (X1 - X0)
                    li.ModifyVertex (i - 1), pt
                End If
            Next
            gCurr.ReplaceElement el, li
        End If
    Next
End Sub

' OZN 5: przytnij linie do X, zachowuj¹c kszta³t ostatniego odcinka.
Private Sub PrzytnijLinieZOstatnimOdcinkiem(kol As Collection, maxX As Double)
    Dim v As Variant, el As Element, li As LineElement, ile As Long, i As Long, pt As Point3d
    Dim X0 As Double, Y0 As Double, Z0 As Double, X1 As Double, Y1 As Double, Z1 As Double
    Dim ostatni As Point3d

    For Each v In kol
        Set el = v
        If el.IsLineElement Then
            Set li = el.AsLineElement
            ile = li.VerticesCount
            ostatni = Point3dSubtract(li.Vertex(ile), li.Vertex(ile - 1))
            For i = (ile - 1) To 2 Step -1
                X1 = li.Vertex(i).X: Y1 = li.Vertex(i).Y: Z1 = li.Vertex(i).Z
                X0 = li.Vertex(i - 1).X: Y0 = li.Vertex(i - 1).Y: Z0 = li.Vertex(i - 1).Z
                If X0 > maxX Then
                    li.RemoveVertex (i - 1)
                End If
                If X1 > maxX And X0 <= maxX Then
                    pt.X = maxX
                    pt.Y = Y0 + (Y1 - Y0) * (maxX - X0) / (X1 - X0)
                    pt.Z = Z0 + (Z1 - Z0) * (maxX - X0) / (X1 - X0)
                    li.ModifyVertex (i - 1), pt
                End If
            Next
            ile = li.VerticesCount
            pt = Point3dAdd(li.Vertex(ile - 1), ostatni)
            li.ModifyVertex (ile - 1), pt
            gCurr.ReplaceElement el, li
        End If
    Next
End Sub

' OZN 4: przesuñ celki (origin) do punktu X + dX, Z + dZ.
Private Sub PrzesunCelki(kol As Collection, X As Double, Z As Double, dX As Double, dZ As Double)
    Dim v As Variant, el As Element, origin As Point3d, wektor As Point3d
    For Each v In kol
        Set el = v
        If el.IsCellElement Then
            origin = OdczytajOrigin(el)
            wektor.X = X - origin.X + dX
            wektor.Y = 0
            wektor.Z = Z - origin.Z + dZ
            el.Move wektor
            gCurr.ReplaceElement el, el
        End If
    Next
End Sub

' OZN2: CONSTRUCT SOLID ALONG - œcie¿ka (linia) + profil (kszta³t / okr¹g / inny).
Private Sub WyciagnijPoSciezce(kol As Collection)
    Dim v As Variant, el As Element, li As LineElement, sh As ShapeElement, el2 As Element
    Dim pt1 As Point3d, pt2 As Point3d, wektor As Point3d

    If kol.Count = 0 Then Exit Sub
    gCurr.UnselectAllElements
    For Each v In kol
        Set el = v
        gCurr.SelectElement el
    Next
    CadInputQueue.SendKeyin "displayset set selection"
    For Each v In kol
        Set el = v
        If el.IsLineElement Then
            Set li = el.AsLineElement
        ElseIf el.IsShapeElement Then
            Set sh = el.AsShapeElement
        Else
            Set el2 = el
        End If
    Next

    If Not (li Is Nothing) And Not (sh Is Nothing) Then
        pt1 = li.Vertex(2)
        pt2 = sh.Vertex(1)
        WyciagnijLinie pt1, pt2
    ElseIf Not (li Is Nothing) And Not (el2 Is Nothing) Then
        pt1 = li.Vertex(2)
        If el2.IsEllipseElement Then
            pt2 = el2.AsEllipseElement.CenterPoint
            pt2.Z = pt2.Z + el2.AsEllipseElement.PrimaryRadius
        Else
            wektor = Point3dSubtract(el2.Range.High, el2.Range.Low)
            pt2 = Point3dAddScaled(el2.Range.Low, wektor, 0.5)
            pt2.Z = el2.Range.High.Z
        End If
        WyciagnijLinie pt1, pt2
    End If
    CadInputQueue.SendKeyin "Displayset clear"
End Sub

Private Sub WyciagnijLinie(pt1 As Point3d, pt2 As Point3d)
    Dim pt As Point3d
    CommandState.StartDefaultCommand
    CadInputQueue.SendKeyin "CONSTRUCT SOLID ALONG "
    CadInputQueue.SendDataPoint pt1, 1
    CadInputQueue.SendDataPoint pt2, 1
    pt.X = pt1.X + 1000
    pt.Y = pt1.Y + 1000
    pt.Z = pt1.Z + 1000
    CadInputQueue.SendDataPoint pt, 1
    CommandState.StartDefaultCommand
End Sub

Private Sub PrzesunOstatniElementY(dY As Double)
    Dim el As Element, pt As Point3d
    Set el = gCurr.GetLastValidGraphicalElement
    If el Is Nothing Then Exit Sub
    pt.X = 0: pt.Y = dY: pt.Z = 0
    el.Move pt
    gCurr.ReplaceElement el, el
End Sub
