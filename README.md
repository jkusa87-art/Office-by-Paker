# Office by Paker

Pakiet biurowy z rodziny Paker: **Dokumenty**, **Tabele** i **Prezentacje** – wszystkie działają w przeglądarce, pliki są przetwarzane lokalnie.
Własny silnik plików – formaty ODF (ODT/ODS/ODP) i OOXML (DOCX/XLSX/PPTX) bez zewnętrznych silników copyleft.

## Uruchomienie
```
npm install
npm run dev        # tryb deweloperski
npm run build      # wersja webowa w dist/ (serwuj przez HTTP)
npm test           # testy round-trip DOCX/ODT + zgodność z plikami z LibreOffice
```

## Co działa (Dokumenty)
- Otwieranie: DOCX, ODT, HTML, TXT/MD. Zapis: DOCX, ODT, HTML, TXT oraz druk / PDF.
- Zachowuje: nagłówki, pogrubienie/pochylenie/podkreślenie/przekreślenie, kolor, zakreślenie, czcionkę i rozmiar,
  wyrównanie, listy (zagnieżdżone, numerowane), tabele ze scalaniem komórek, obrazy, hiperłącza, cytaty.
- Wersja robocza zapisuje się w przeglądarce i wraca po odświeżeniu.
- Na co dzień jak w LibreOffice i Dokumentach Google: klawisz Tab (tabulator), linijka z wcięciami do przeciągania, kopiowanie formatowania (pędzel),
  wielkość liter, A−/A+, lista zadań z polami wyboru, przenoszenie akapitów (Alt+Shift+↑/↓), Ctrl+L/E/R/J, znaki niedrukowane (Ctrl+F10),
  konspekt dokumentu, emoji i „Szukaj w menu” (Alt+/).

## Prywatność asystenta AI

Edytory plików działają lokalnie; opcjonalny asystent wysyła zapytania do wybranego dostawcy. Domyślnie panel nie dołącza dokumentu. Możesz jawnie wybrać zaznaczenie lub cały dokument (do 24 tys. znaków). Historia jest wysyłana tylko po osobnym zaznaczeniu dla danego zapytania. Wybór historii i kontekstu resetuje się po wysłaniu. Załączone zdjęcia kreatorów mogą być przesłane dostawcy. Transkrypcja nagrań wymaga osobnej zgody sesji na API OpenAI/Gemini. Domyślnie STT działa tylko przy potwierdzonym lokalnym pakiecie językowym; TTS wybiera jedynie lokalny głos w danym języku. Nie ma automatycznego pobierania kodu/modeli ani przełączania na API po błędzie. Gdy platforma nie obsługuje lokalnej mowy, pozostaje tekst lub świadomie wybrana transkrypcja API.

Klucz API i zgoda pozostają w pamięci bieżącej aplikacji i po ponownym uruchomieniu/odświeżeniu trzeba je podać ponownie. Starszy zapis klucza jest usuwany przy pierwszym załadowaniu ustawień. W przypadku wcześniej zapisanego klucza rozważ jego rotację. Adres API musi korzystać z HTTPS; HTTP działa tylko na adresie loopback (localhost, 127.0.0.1, ::1). Samo przechowywanie w pamięci nie zabezpiecza przed złośliwym kodem działającym w tym samym kontekście.

## Licencje
Formaty ODF (ISO/IEC 26300) i OOXML są otwarte i nie wymagają licencji na implementację.
Użyte biblioteki: TipTap/ProseMirror (MIT), docx (MIT), JSZip (MIT lub GPL – wybieramy MIT), Vite (MIT).

## Plan
1. Dokumenty ✔  2. Tabele ✔  3. Prezentacje ✔  4. Electron (Windows/Linux), Capacitor (Android), wpis w Menedżerze Paker.

## Standard

Program trzyma się [standardu programów Paker](https://jkusa87-art.github.io/STANDARD.md): instalator, ikona i animacja, 14 języków, motyw, pasek banerowy.
