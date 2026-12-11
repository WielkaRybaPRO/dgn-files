# Makra do bibliotek schodów (MicroStation CONNECT)

| Plik | Do czego |
|---|---|
| `UzupelnijBiegi.bas` | dorabia brakujące biegi w bibliotece ze spocznikiem 150 |
| `ZamienStopnieV3.bas` | podmienia stopnie w v3, żeby w rzucie z góry była jedna krawędź stopnia |
| `GeneratorSchodow.bas` | panel w Excelu (`Kopiowanie celek_v3.xlsm`) do generowania cel schodów: wszystkie parametry w jednym arkuszu |

Wszystkie pliki importuje się tak samo: w edytorze VBA File > Import File…. Pliki są w
kodowaniu Windows-1250, żeby polskie znaki w komunikatach wyświetlały się poprawnie.
Jeśli makro nie działa, w edytorze VBA wybierz **Debug > Compile VBAProject**.
Pokaże komunikat i podświetli linię z błędem.

---

## GeneratorSchodow (Excel)

Nowy interfejs do makra z `Kopiowanie celek_v3.xlsm`. Nie trzeba już ręcznie
wpisywać listy Nazwa / Z / X ani szukać stałych w kodzie: wszystkie parametry
schodów ustawia się w jednym arkuszu **„Generator schodów”**. Stare makra
`schody_techniczne` i `schody_ewakuacyjne` (Module1) zostają bez zmian i nadal działają.

### Instalacja (raz)

1. Otwórz `Kopiowanie celek_v3.xlsm` w Excelu, naciśnij Alt+F11.
2. File > Import File… > `makra/GeneratorSchodow.bas`.
3. Debug > Compile VBAProject. Jeśli nie ma błędu, zamknij edytor.
4. Alt+F8 > **`UtworzPanelSchodow`** > Uruchom. Powstaje arkusz „Generator schodów”.
5. Zapisz skoroszyt (.xlsm).

### Panel

U góry są trzy przyciski: **Wczytaj ustawienia typu**, **Przelicz listę**, **Generuj cele**.
Po lewej są parametry (żółte pola, każde z opisem), po prawej lista cel do utworzenia.

| Sekcja | Pola |
|---|---|
| 1. Typ i celka startowa | typ schodów z listy (techniczne / techniczne skarpa 1:1.5 / ewakuacyjne / własne), nazwa celki startowej (puste = aktywna w MicroStation) |
| 2. Geometria biegu | wysokość i głębokość stopnia, liczba stopni od–do i co ile, X i Z przy 0 stopniach, spocznik co ile stopni i jego długość |
| 3. Nazwy cel | wzór nazwy z polami `{H}` (wysokość), `{L}` (długość po skosie), `{N}` (liczba stopni), format liczb dla `{H}` i `{L}`, długość stopnia po skosie, długość stała, zaokrąglenie L |
| 4. Akcje OZN 1–5 | parametr każdej akcji (np. +0.1 / −1 / przesunięcie Z celki o 1.05) i TAK/NIE |
| 5. Bryły OZN2 | do 8 brył wyciąganych po ścieżce: wartość OZN2, przesunięcie Y gotowej bryły, TAK/NIE |
| 6. Zaawansowane | nazwy właściwości (`OZN`, `OZN2`) |

Wzory: X = X₀ + n·głębokość + spoczniki·długość spocznika, Z = Z₀ − n·wysokość,
H = n·wysokość, L = długość stała + n·długość po skosie + spoczniki·długość spocznika.
Liczba spoczników = ⌊(n−1) / co ile⌋.

### Praca

1. Wybierz typ w polu C6 i kliknij **Wczytaj ustawienia typu**.
2. Popraw parametry i kliknij **Przelicz listę**.
3. Listę po prawej można poprawiać ręcznie: zmienić nazwę, Z albo X, dopisać wiersz.
   `NIE` w kolumnie „Generuj” oznacza, że wiersz zostanie pominięty.
4. W MicroStation otwórz plik `.cel` i celkę startową (albo wpisz jej nazwę w C7).
5. Kliknij **Generuj cele**. Makro pyta o potwierdzenie, a potem w kolumnie „Status”
   wpisuje wynik dla każdej celi: `OK`, `pominięto - już jest w pliku` albo `BŁĄD: …`.

Ustawienia typów są przepisane z arkuszy skoroszytu i dają dokładnie te same nazwy, Z i X
co obecne listy (techniczne 53, skarpa 36, ewakuacyjne 65 wierszy, zero różnic).
Typ „Własne ustawienia” niczego nie wpisuje. Parametry podajesz sam.

Zmiany względem Module1 (poza interfejsem):

- nowa cela jest aktywowana od razu po skopiowaniu, więc wszystkie zmiany trafiają do niej;
- przed każdą bryłą OZN2 zaznaczenie jest czyszczone, więc „displayset” zawiera tylko
  profil i ścieżkę tej bryły;
- cele, które już są w pliku, są pomijane, a błąd jednej celi nie przerywa pozostałych.

---

## ZamienStopnieV3

Stopnie w `Schody_techniczne_v3_LK85.cel` to bryły 0.40 × 0.80 × 0.20 m ustawione
co 0.30 m w poziomie i 0.15 m w pionie. Kolejne zachodzą na siebie o 0.10 m, więc
w rzucie z góry widać dwie krawędzie na stopień. Makro zamienia każdą taką bryłę na
stopień z biblioteki ze spocznikiem (cela Parasolid 0.30 × 0.80 × 0.15 m z celi
`Schody techniczne 9.750 - 21.78`). Nowe stopnie stykają się, więc w rzucie widać
jedną krawędź.

Uruchomienie:

1. Otwórz `Schody_techniczne_v3_LK85.cel`. Plik ze spocznikiem musi leżeć w tym samym
   folderze, inaczej makro zapyta o ścieżkę. Jest otwierany tylko do odczytu.
2. Uruchom **`ZamienStopnie`** i odpowiedz na trzy pytania:
   - **zakres**: 1 = zaznaczone stopnie w aktywnej celi, 2 = wszystkie stopnie
     w aktywnej celi, 3 = wszystkie cele `Schody techniczne …` w pliku;
   - **punkt odniesienia**: ten punkt starego i ten sam punkt nowego stopnia zostaną
     nałożone:
     1. górna krawędź przednia (nosek, strona w dół biegu)
     2. górna krawędź tylna
     3. dolna krawędź przednia
     4. dolna krawędź tylna
     5. środek górnej powierzchni
     6. środek bryły
   - **przesunięcie** dX dY dZ w metrach (X w dół biegu, Z w górę), domyślnie `0 0 0`.
3. Raport zapisuje się do `ZamienStopnieV3_log.txt` obok pliku.

Różne punkty dla różnych stopni: zaznacz wybrane stopnie, uruchom z zakresem 1
i wybierz punkt. Potem powtórz dla kolejnej grupy.

Przy punktach 1, 2 i 5 górne powierzchnie nowych stopni leżą na tej samej wysokości
co w v3. Przy punktach 3 i 4 są niżej o 0.05 m, bo nowy stopień ma 0.15 m wysokości,
a stary 0.20 m. Każdy stopień w v3 ma swój zamiennik, a w v3 brył jest o jedną więcej
niż stopni: bieg 0.900 ma 7 brył, w tym górną na poziomie wejścia.

---

## UzupelnijBiegi

Makro `UzupelnijBiegi.bas` uzupełnia bibliotekę
`Schody_techniczne_LK86_spocznik150_skarpa.cel` o biegi z listy w
`Schody_techniczne_v3_LK85.cel`. Brakuje 64 biegów (w bibliotece jest 9 z 73):

| Wysokości        | Liczba |
|------------------|-------:|
| 0.300 – 0.750    | 4      |
| 1.050 – 1.500    | 4      |
| 2.100 – 2.550    | 4      |
| 3.150 – 7.050    | 27     |
| 7.350 – 8.400    | 8      |
| 8.700 – 9.600    | 7      |
| 9.900 – 11.25    | 10     |

Nazwy cel są takie jak w v3: `Schody techniczne <wysokość> - <długość>`. Długość
w nazwie to długość biegu po skosie (n × 0.335 m), bez spocznika.

## Uruchomienie

1. Zrób kopię pliku `.cel` (albo upewnij się, że jest w repozytorium w aktualnej wersji).
2. Otwórz w MicroStation CONNECT plik `Schody_techniczne_LK86_spocznik150_skarpa.cel`
   (Plik > Otwórz, typ pliku *.cel).
3. Wybierz Narzędzia > Makra > Menedżer projektów (Project Manager), utwórz nowy projekt
   (np. `Schody`) i otwórz Edytor VBA.
4. W edytorze VBA: File > Import File… > `makra/UzupelnijBiegi.bas`.
5. Uruchom (Alt+F8 albo Narzędzia > Makra > Uruchom):
   - **`UtworzTestowe`**: tworzy 3 cele próbne: 0.300 (najkrótszy), 4.500 i 11.25
     (dłuższy niż wzorzec). Obejrzyj je.
   - **`UsunWygenerowane`**: usuwa wszystko, co utworzyło makro (po opisie celi
     `auto: UzupelnijBiegi`), jeśli trzeba coś poprawić.
   - **`UtworzWszystkie`**: tworzy wszystkie brakujące cele. Istniejących nie rusza.
   - **`ZrzutElementow`**: diagnostyka. Wypisuje wszystkie elementy aktywnej celi
     (typ, rozpoznana klasa, zakres w metrach, poziom) do `UzupelnijBiegi_zrzut.txt`.
6. Przejrzyj raport `UzupelnijBiegi_log.txt` (zapisuje się obok pliku `.cel`). Cele
   oznaczone „UWAGA” albo „sprawdź ręcznie” wymagają przejrzenia.

## Jak makro buduje celę

Wzorcem jest cela **`Schody techniczne 9.750 - 21.78`** (65 stopni). To jedyna z
istniejących, w której wszystkie elementy są spójne (patrz niżej). Makro kopiuje ją
pod nową nazwą i dopasowuje do n stopni:

| Element | Reguła |
|---|---|
| Stopnie (bryły Parasolid w celach) | n stopni co 0.30 m w poziomie i 0.15 m w pionie, od końca spocznika |
| Skarpa (segmenty 0.20 m po obu stronach) | ostatni segment kończy się nie dalej niż koniec biegu |
| Ostatni słupek + zakończenie balustrady | przesuwane razem z końcem biegu (jak we wzorcu: 0.223 m przed końcem) |
| Słupki pośrednie | rozstaw 1.252 m jak we wzorcu, nie bliżej niż 0.40 m przed ostatnim słupkiem |
| Pochwyty (dwie linie) | koniec 1.276 m przed końcem biegu, na tej samej pochyłej; przy bardzo krótkich biegach skos min. 0.15 m |
| Znaczniki na X = 3.104 m | 15 zdublowanych par linia + okrąg, które są tylko we wzorcu; makro je usuwa |
| Elementy stojące na słupku (np. rury, typ 106) | usuwane, przesuwane i kopiowane razem ze słupkiem |
| Policzki (2 szt., przekrój 0.10 × 0.40 m) i rury pochwytów (2 szt., Ø 5 cm) | budowane od nowa jako bryły wyciągnięte po ścieżce: poziomy odcinek nad spocznikiem + pochyły wzdłuż biegu; początek, przekrój i załamanie jak we wzorcu, koniec przesunięty o tyle stopni, o ile bieg jest krótszy lub dłuższy; stare bryły są usuwane |
| Inne elementy na biegu | w całości za końcem biegu: usuwane; przechodzące przez koniec biegu: wypisane w raporcie do ręcznej poprawki |
| Spocznik, słupki na spoczniku, opisy | bez zmian |

Makro samo ustala jednostki i położenie układu na podstawie 65 stopni wzorca. Jeśli ich
nie znajdzie, przerywa pracę i niczego nie zmienia.

Sprawdzone na danych: po przycięciu wzorca do wysokości istniejących cel stopnie,
skarpa i pochwyty zgadzają się z poprawnymi celami 1:1, a ostatni słupek różni się
o kilka milimetrów. Samego makra nie dało się uruchomić poza MicroStation, więc
pierwsze uruchomienie zrób na `UtworzTestowe`.

### Policzki i rury pochwytów

Makro Excel `Kopiowanie celek_v3.xlsm`, którym powstawały cele, tworzyło te bryły
poleceniem `CONSTRUCT SOLID ALONG` (profil + ścieżka; znaczniki `OZN2` = 21–27).
Takiej bryły nie da się przesunąć ani rozciągnąć bez zniekształcenia odcinka nad
spocznikiem, dlatego `UzupelnijBiegi` buduje ją od nowa:

- kształt odczytuje z zakresu bryły we wzorcu (spadek 0.15/0.30, koniec odcięty
  prostopadle do skosu). We wzorcu załamanie rur wypada na X = 1.50 m, a policzków
  na X = 1.29–1.30 m;
- koniec przesuwa razem z końcem biegu (we wzorcu policzki kończą się 0.02–0.03 m,
  a rury 0.09 m za końcem biegu);
- bryłę tworzy metodą `SmartSolid.SweepProfileAlongPath`. Gdyby była niedostępna,
  wysyła polecenie `CONSTRUCT SOLID ALONG`, tak jak makro Excel;
- nową bryłę dosuwa do miejsca starej, przypisuje jej poziom, kolor, styl i grubość
  linii starej bryły, a starą usuwa;
- jeśli koniec nowej bryły różni się od oczekiwanego o więcej niż 5 mm, wpisuje
  ostrzeżenie do raportu.

Reguły z makra Excel (znaczniki `OZN` 1–5 na elementach celi `Celka startowa`)
zgadzają się z regułami makra. Koniec pochwytów X = 0.224 + 2·H (H = wysokość) to
dokładnie „1.276 m przed końcem biegu”.

## Uwagi o istniejących plikach (makro ich nie poprawia)

W `Schody_techniczne_LK86_spocznik150_skarpa.cel`:

- **2.850 - 6.365**: ma 18 stopni zamiast 19, a skarpa, ostatni słupek i zakończenie
  balustrady kończą się za wcześnie (ostatni słupek ok. 0.42 m przed miejscem, w którym
  stoi w pozostałych celach).
- **0.900 - 2.010**: pochwyty kończą się na X = 3.524 m, czyli za końcem biegu
  (X = 3.300 m, licząc od początku spocznika). Są skopiowane z celi 1.650.
- **1.950 - 4.355**: pochwyty kończą się na X = 5.924 m, czyli za końcem biegu
  (X = 5.400 m). Są skopiowane z celi 2.850.
- **7.200 - 16.08 i 9.750 - 21.78**: skarpa wychodzi jeden segment (0.20 m) dalej niż
  w pozostałych celach.

W `Schody_techniczne_v3_LK85.cel`:

- brak biegu **2.700 - 6.030** (przeskok z 2.550 na 2.850),
- literówka w nazwie **„9.000 - 10.10”**, a powinno być „9.000 - 20.10”. Makro tworzy
  celę ze spocznikiem pod poprawną nazwą `9.000 - 20.10`. Jeśli ma być jak w v3,
  zmień ten wpis w funkcji `ListaBiegow`.
