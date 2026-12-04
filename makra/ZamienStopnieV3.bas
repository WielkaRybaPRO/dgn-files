Attribute VB_Name = "ZamienStopnieV3"
'==============================================================================
' ZamienStopnieV3 - MicroStation CONNECT (VBA)
'
' Zamienia stopnie w celach Schody_techniczne_v3_LK85.cel na stopieñ z biblioteki
' Schody_techniczne_LK86_spocznik150_skarpa.cel.
'
'   stary stopieñ v3:  bry³a 0.40 x 0.80 x 0.20 m, kolejne zachodz¹ na siebie
'                      o 0.10 m -> w rzucie z góry widaæ dwie krawêdzie
'   nowy stopieñ:      bry³a Parasolid 0.30 x 0.80 x 0.15 m (cela "Smart Solid"),
'                      kolejne stykaj¹ siê -> w rzucie jedna krawêdŸ
'
' Makro do uruchomienia: ZamienStopnie
'   1. zakres:  zaznaczone stopnie / wszystkie w aktywnej celi / wszystkie cele w pliku
'   2. punkt odniesienia: ten punkt starego stopnia i ten sam punkt nowego stopnia
'      zostan¹ na³o¿one (np. górna krawêdŸ przednia = nosek stopnia)
'   3. opcjonalne dodatkowe przesuniêcie dX dY dZ w metrach
'
' Ró¿ne punkty dla ró¿nych stopni: zaznacz wybrane stopnie, uruchom z zakresem 1
' i wybierz punkt; powtórz dla kolejnej grupy stopni.
'
' Raport: ZamienStopnieV3_log.txt w folderze otwartego pliku.
'==============================================================================
Option Explicit

' ---- Konfiguracja ------------------------------------------------------------
Private Const PLIK_ZRODLA As String = "Schody_techniczne_LK86_spocznik150_skarpa.cel"
Private Const MODEL_ZRODLA As String = "Schody techniczne 9.750 - 21.78"
Private Const PREFIKS_CEL As String = "Schody techniczne "
Private Const SZEROKOSC_M As Double = 0.8    ' szerokoœæ stopnia (Y) - do przeliczenia metrów
Private Const TOL_PROP As Double = 0.02

' ---- Stan --------------------------------------------------------------------
Private mLog As String
Private mKierunek As Long                      ' +1: bieg schodzi w +X, -1: w -X

'==============================================================================
' Makro publiczne
'==============================================================================
Public Sub ZamienStopnie()
    Dim zakres As String, punkt As String, tekst As String
    Dim nrPunktu As Long, przesM(2) As Double, t() As String, i As Long, j As Long
    Dim sciezka As String, plikZr As DesignFile, wzor As Element
    Dim m As ModelReference, modele As New Collection, v As Variant
    Dim razem As Long, ile As Long

    zakres = InputBox("Które stopnie zamieniæ?" & vbCrLf & vbCrLf & _
                      "1 - zaznaczone stopnie (w aktywnej celi)" & vbCrLf & _
                      "2 - wszystkie stopnie w aktywnej celi" & vbCrLf & _
                      "3 - wszystkie cele """ & Trim$(PREFIKS_CEL) & " ..."" w pliku", _
                      "Zamiana stopni - zakres", "2")
    If zakres = "" Then Exit Sub
    If zakres <> "1" And zakres <> "2" And zakres <> "3" Then
        MsgBox "Wpisz 1, 2 albo 3.", vbExclamation
        Exit Sub
    End If

    punkt = InputBox("Punkt odniesienia - ten punkt starego stopnia i ten sam punkt" & vbCrLf & _
                     "nowego stopnia zostan¹ na³o¿one:" & vbCrLf & vbCrLf & _
                     "1 - górna krawêdŸ przednia (nosek, strona w dó³ biegu)" & vbCrLf & _
                     "2 - górna krawêdŸ tylna (strona w górê biegu)" & vbCrLf & _
                     "3 - dolna krawêdŸ przednia" & vbCrLf & _
                     "4 - dolna krawêdŸ tylna" & vbCrLf & _
                     "5 - œrodek górnej powierzchni" & vbCrLf & _
                     "6 - œrodek bry³y", _
                     "Zamiana stopni - punkt odniesienia", "1")
    If punkt = "" Then Exit Sub
    nrPunktu = Val(punkt)
    If nrPunktu < 1 Or nrPunktu > 6 Then
        MsgBox "Wpisz liczbê od 1 do 6.", vbExclamation
        Exit Sub
    End If

    tekst = InputBox("Dodatkowe przesuniêcie nowego stopnia: dX dY dZ w metrach" & vbCrLf & _
                     "(X - w dó³ biegu, Y - w poprzek, Z - w górê)", _
                     "Zamiana stopni - przesuniêcie", "0 0 0")
    If tekst = "" Then Exit Sub
    tekst = Replace(Replace(tekst, ",", "."), ";", " ")
    Do While InStr(tekst, "  ") > 0
        tekst = Replace(tekst, "  ", " ")
    Loop
    t = Split(Trim$(tekst), " ")
    j = 0
    For i = LBound(t) To UBound(t)
        If j <= 2 And Len(t(i)) > 0 Then
            przesM(j) = Val(t(i))
            j = j + 1
        End If
    Next

    ' modele do przetworzenia
    If zakres = "3" Then
        For Each m In ActiveDesignFile.Models
            If Left$(m.Name, Len(PREFIKS_CEL)) = PREFIKS_CEL Then modele.Add m
        Next
        If modele.Count = 0 Then
            MsgBox "Nie znaleziono cel """ & PREFIKS_CEL & "..."".", vbExclamation
            Exit Sub
        End If
        If MsgBox("Zamieniæ stopnie we wszystkich celach: " & modele.Count & "?" & vbCrLf & _
                  "Zrób wczeœniej kopiê pliku.", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    Else
        modele.Add ActiveModelReference
    End If

    ' stopieñ wzorcowy z biblioteki ze spocznikiem
    sciezka = ActiveDesignFile.Path
    If Len(sciezka) > 0 And Right$(sciezka, 1) <> "\" Then sciezka = sciezka & "\"
    sciezka = sciezka & PLIK_ZRODLA
    If Dir(sciezka) = "" Then
        sciezka = InputBox("Nie znaleziono pliku ze stopniem wzorcowym. Podaj pe³n¹ œcie¿kê do:" & _
                           vbCrLf & PLIK_ZRODLA, "Zamiana stopni - plik wzorca", sciezka)
        If sciezka = "" Then Exit Sub
    End If

    mLog = "ZamienStopnieV3  " & Now & vbCrLf & "Plik: " & ActiveDesignFile.FullName & vbCrLf & _
           "Wzorzec: " & sciezka & " / " & MODEL_ZRODLA & vbCrLf & _
           "Punkt odniesienia: " & nrPunktu & ", przesuniêcie [m]: " & _
           przesM(0) & " " & przesM(1) & " " & przesM(2) & vbCrLf & vbCrLf

    On Error GoTo Blad
    Set plikZr = OpenDesignFileForProgram(sciezka, True)
    Set wzor = StopienWzorcowy(plikZr)
    If wzor Is Nothing Then
        MsgBox "W celi """ & MODEL_ZRODLA & """ pliku" & vbCrLf & sciezka & vbCrLf & _
               "nie znaleziono stopnia 0.30 x 0.80 x 0.15 m.", vbExclamation
        plikZr.Close
        Exit Sub
    End If

    For Each v In modele
        Set m = v
        ile = ZamienWModelu(m, zakres = "1", wzor, nrPunktu, przesM)
        razem = razem + ile
    Next
    plikZr.Close
    On Error GoTo 0

    ZapiszLog
    MsgBox "Zamieniono stopni: " & razem & vbCrLf & vbCrLf & "Szczegó³y: " & SciezkaLogu(), vbInformation
    Exit Sub

Blad:
    Loguj "B£¥D: " & Err.Description & " (nr " & Err.Number & ")"
    ZapiszLog
    MsgBox "B³¹d: " & Err.Description & vbCrLf & vbCrLf & "Szczegó³y: " & SciezkaLogu(), vbExclamation
    On Error Resume Next
    If Not plikZr Is Nothing Then plikZr.Close
End Sub

'==============================================================================
' Zamiana w jednym modelu (celi)
'==============================================================================
Private Function ZamienWModelu(m As ModelReference, ByVal tylkoZaznaczone As Boolean, _
                               wzor As Element, ByVal nrPunktu As Long, przesM() As Double) As Long
    Dim wszystkie As Collection, doZamiany As New Collection
    Dim v As Variant, e As Element, nowy As Element
    Dim r As Range3d, rn As Range3d, przes As Point3d, jm As Double
    Dim ile As Long, ee As ElementEnumerator

    Set wszystkie = StareStopnie(m)
    If wszystkie.Count = 0 Then
        Loguj m.Name & ": brak stopni v3 (0.40 x 0.80 x 0.20 m) - pominiêto"
        Exit Function
    End If
    UstalKierunek wszystkie

    If tylkoZaznaczone Then
        Set ee = m.GetSelectedElements
        Do While ee.MoveNext
            Set e = ee.Current
            If CzyStaryStopien(e) Then doZamiany.Add e
        Loop
        If doZamiany.Count = 0 Then
            Loguj m.Name & ": nie zaznaczono ¿adnego stopnia v3"
            Exit Function
        End If
    Else
        Set doZamiany = wszystkie
    End If

    ' jednostki robocze na metr - z szerokoœci stopnia
    Set e = doZamiany(1)
    r = e.Range
    jm = (r.High.Y - r.Low.Y) / SZEROKOSC_M
    przes = Point3dFromXYZ(przesM(0) * jm * mKierunek, przesM(1) * jm, przesM(2) * jm)

    For Each v In doZamiany
        Set e = v
        r = e.Range
        Set nowy = m.CopyElement(wzor)
        rn = nowy.Range
        If ile = 0 Then
            If Abs((rn.High.Y - rn.Low.Y) - (r.High.Y - r.Low.Y)) > 0.02 * (r.High.Y - r.Low.Y) Then
                m.RemoveElement nowy
                Loguj m.Name & ": UWAGA - szerokoœæ stopnia wzorcowego (" & _
                      Format((rn.High.Y - rn.Low.Y) / jm, "0.000") & " m) ró¿ni siê od stopnia v3 - pominiêto"
                Exit Function
            End If
        End If
        nowy.Move Point3dAdd(Point3dSubtract(Kotwica(r, nrPunktu), Kotwica(rn, nrPunktu)), przes)
        nowy.Rewrite
        m.RemoveElement e
        ile = ile + 1
    Next

    Loguj m.Name & ": zamieniono " & ile & " z " & wszystkie.Count & " stopni"
    ZamienWModelu = ile
End Function

' Punkt odniesienia na zakresie bry³y ("przód" = strona w dó³ biegu).
Private Function Kotwica(r As Range3d, ByVal nr As Long) As Point3d
    Dim p As Point3d, przod As Double, tyl As Double
    If mKierunek >= 0 Then
        przod = r.High.X: tyl = r.Low.X
    Else
        przod = r.Low.X: tyl = r.High.X
    End If
    p.Y = (r.Low.Y + r.High.Y) / 2
    Select Case nr
        Case 1: p.X = przod: p.Z = r.High.Z
        Case 2: p.X = tyl: p.Z = r.High.Z
        Case 3: p.X = przod: p.Z = r.Low.Z
        Case 4: p.X = tyl: p.Z = r.Low.Z
        Case 5: p.X = (r.Low.X + r.High.X) / 2: p.Z = r.High.Z
        Case Else: p.X = (r.Low.X + r.High.X) / 2: p.Z = (r.Low.Z + r.High.Z) / 2
    End Select
    Kotwica = p
End Function

' Kierunek biegu: w któr¹ stronê X schodz¹ stopnie.
Private Sub UstalKierunek(stopnie As Collection)
    Dim v As Variant, e As Element, r As Range3d
    Dim xMin As Double, xMax As Double, zPrzyMin As Double, zPrzyMax As Double
    xMin = 1E+300: xMax = -1E+300
    For Each v In stopnie
        Set e = v
        r = e.Range
        If r.Low.X < xMin Then xMin = r.Low.X: zPrzyMin = r.High.Z
        If r.Low.X > xMax Then xMax = r.Low.X: zPrzyMax = r.High.Z
    Next
    If zPrzyMax <= zPrzyMin Then mKierunek = 1 Else mKierunek = -1
End Sub

'==============================================================================
' Rozpoznawanie stopni
'==============================================================================
' Stary stopieñ v3: bry³a (typ 19) o proporcjach 4 : 8 : 2 (0.40 x 0.80 x 0.20 m).
Private Function CzyStaryStopien(e As Element) As Boolean
    Dim r As Range3d, dx As Double, dy As Double, dz As Double
    If e.Type <> msdElementTypeSolid Then Exit Function
    r = e.Range
    dx = r.High.X - r.Low.X: dy = r.High.Y - r.Low.Y: dz = r.High.Z - r.Low.Z
    If dy <= 0 Then Exit Function
    CzyStaryStopien = (Abs(dx / dy - 0.5) < TOL_PROP And Abs(dz / dy - 0.25) < TOL_PROP)
End Function

' Nowy stopieñ: cela o proporcjach 3 : 8 : 1.5 (0.30 x 0.80 x 0.15 m).
Private Function CzyNowyStopien(e As Element) As Boolean
    Dim r As Range3d, dx As Double, dy As Double, dz As Double
    If e.Type <> msdElementTypeCellHeader Then Exit Function
    r = e.Range
    dx = r.High.X - r.Low.X: dy = r.High.Y - r.Low.Y: dz = r.High.Z - r.Low.Z
    If dy <= 0 Then Exit Function
    CzyNowyStopien = (Abs(dx / dy - 0.375) < TOL_PROP And Abs(dz / dy - 0.1875) < TOL_PROP)
End Function

Private Function StareStopnie(m As ModelReference) As Collection
    Dim c As New Collection, ee As ElementEnumerator, e As Element
    Set ee = m.Scan
    Do While ee.MoveNext
        Set e = ee.Current
        If e.IsGraphical Then
            If CzyStaryStopien(e) Then c.Add e
        End If
    Loop
    Set StareStopnie = c
End Function

Private Function StopienWzorcowy(plik As DesignFile) As Element
    Dim m As ModelReference, ee As ElementEnumerator, e As Element
    For Each m In plik.Models
        If StrComp(m.Name, MODEL_ZRODLA, vbTextCompare) = 0 Then
            Set ee = m.Scan
            Do While ee.MoveNext
                Set e = ee.Current
                If e.IsGraphical Then
                    If CzyNowyStopien(e) Then
                        Set StopienWzorcowy = e
                        Exit Function
                    End If
                End If
            Loop
        End If
    Next
End Function

'==============================================================================
' Raport
'==============================================================================
Private Sub Loguj(ByVal tekst As String)
    mLog = mLog & tekst & vbCrLf
End Sub

Private Function SciezkaLogu() As String
    Dim p As String
    p = ActiveDesignFile.Path
    If Len(p) > 0 And Right$(p, 1) <> "\" Then p = p & "\"
    SciezkaLogu = p & "ZamienStopnieV3_log.txt"
End Function

Private Sub ZapiszLog()
    Dim f As Integer
    Debug.Print mLog
    On Error Resume Next
    f = FreeFile
    Open SciezkaLogu() For Output As #f
    Print #f, mLog
    Close #f
End Sub
