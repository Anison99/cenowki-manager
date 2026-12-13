# Cenówki Manager — wersja MVP 0.1.0

Projekt aplikacji desktopowej na Windows 11 (Tauri 2 + React + Vite). Aplikacja wczytuje wskazany przez sklep plik XLSX i przetwarza go lokalnie w komputerze.

## Funkcje w tej wersji
- wczytanie skoroszytu `.xlsx` z arkuszem `dane`;
- odczyt kolumn A–L zgodnie z przesłanym plikiem;
- wyszukiwanie po nazwie, indeksie, EAN, typie i grupie produktów;
- filtrowanie po marce / typie towaru;
- dodawanie, edycja i usuwanie produktów;
- zaznaczanie wybranych produktów;
- eksport zaktualizowanego skoroszytu do nowego pliku XLSX;
- zachowanie pozostałych arkuszy w skoroszycie i odtworzenie stylów w arkuszu `dane` na podstawie istniejących wierszy.

## Ważne ograniczenia MVP
- Eksport tworzy nowy plik z dopiskiem `_aktualizacja.xlsx`; oryginał nie jest nadpisywany.
- Zmiany wprowadzone w formularzu są tymczasowo przechowywane w pamięci aplikacji do czasu kliknięcia „Zapisz Excel”.
- Zaznaczanie produktów jest dostępne, ale generator cenówek nie jest jeszcze podłączony. To kolejny etap prac.
- ExcelJS zachowuje wiele standardowych elementów XLSX, ale nie gwarantuje idealnej zgodności każdego zaawansowanego elementu skoroszytu. Przed codziennym użyciem należy porównać arkusze cenówek i wydruk z oryginałem. Zachowaj oryginalny ODS/XLSX jako kopię bezpieczeństwa.
- Aplikacja przyjmuje plik `.xlsx`. ODS należy wcześniej otworzyć w Excelu/LibreOffice i zapisać jako XLSX.
- W tej wersji wybrany plik jest wczytywany przez użytkownika przy uruchomieniu. Aplikacja nie zapisuje po cichu w oryginalnym pliku.

## Co trzeba zainstalować na Windows 11
1. **Node.js LTS** (zawiera npm): https://nodejs.org/
2. **Rust** przez rustup: https://www.rust-lang.org/tools/install
3. **Microsoft C++ Build Tools** — podczas instalacji zaznacz workload „Desktop development with C++”: https://visualstudio.microsoft.com/visual-cpp-build-tools/
4. **Microsoft Edge WebView2 Runtime**: https://developer.microsoft.com/microsoft-edge/webview2/ (zwykle jest już w Windows 11).

Po instalacji zamknij i ponownie otwórz PowerShell.

## Jak uruchomić aplikację testowo
1. Rozpakuj ZIP, np. do `C:\CenowkiManager`.
2. Otwórz folder projektu w Eksploratorze plików.
3. Kliknij pasek adresu folderu, wpisz `powershell` i naciśnij Enter.
4. W oknie PowerShell wykonaj kolejno:

```powershell
npm install
npm run tauri:dev
```

Po chwili powinno otworzyć się okno aplikacji.

## Jak skompilować instalator Windows
W PowerShell, w głównym folderze projektu, wykonaj:

```powershell
npm install
npm run tauri:build
```

Pierwsza kompilacja może potrwać kilka minut, ponieważ pobierane i kompilowane są zależności Rust. Gotowe instalatory powinny pojawić się w:

`src-tauri\target\release\bundle\`

Szukaj pliku instalacyjnego `.exe` (NSIS) lub `.msi`. Możesz go potem przekazać innemu komputerowi z Windows 11.

## Wersja przeglądarkowa
Uruchom:

```powershell
npm install
npm run dev
```

Otwórz adres podany w terminalu (zwykle `http://localhost:1420`). Aby wygenerować statyczne pliki strony:

```powershell
npm run build
```

Pliki do publikacji znajdą się w folderze `dist`. Wersja przeglądarkowa nie wymaga Tauri, ale również działa na pliku wskazanym przez użytkownika.
