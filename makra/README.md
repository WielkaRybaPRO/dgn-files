# Makro UzupelnijBiegi (MicroStation CONNECT)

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
| Spocznik, słupki na spoczniku, opisy | bez zmian |

Makro samo ustala jednostki i położenie układu na podstawie 65 stopni wzorca. Jeśli ich
nie znajdzie, przerywa pracę i niczego nie zmienia.

Sprawdzone na danych: po przycięciu wzorca do wysokości istniejących cel stopnie,
skarpa i pochwyty zgadzają się z poprawnymi celami 1:1, a ostatni słupek różni się
o kilka milimetrów. Samego makra nie dało się uruchomić poza MicroStation, więc
pierwsze uruchomienie zrób na `UtworzTestowe`.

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
