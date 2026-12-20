# Office – pilotaż standardu asystenta Paker (20.12.2026)

Gałąź testowa, bez zmiany wersji produkcyjnej, podpisu, uprawnień, mechanizmu aktualizacji czy instalatora.

## Etap 1: dostosowanie istniejącego panelu

- Jeden panel dla Dokumentów, Tabel i Prezentacji. Zachowane istniejące akcje i dostawcy AI; nie dodano modelu ani drugiego panelu.
- Mikrofon w panelu uzupełnia pole polecenia, nie wysyła zapytania. Pomoc offline nie wywołuje API. Lokalny odczyt wybranej odpowiedzi na żądanie.
- Osobna sesyjna zgoda audio dla OpenAI/Gemini, domyślnie wyłączona. Włączenie wybiera API zamiast lokalnego STT; brak automatycznego przełączania. Usunięto dynamiczny import z CDN i automatyczny download modelu. STT lokalny wymaga dostępności processLocally i pakietu językowego. TTS wymaga localService i języka. Zatem dotychczasowe działanie mowy w Electron/Android może wymagać jawnej konfiguracji API; na razie nie ma natywnego mostu QR dla Office.
- Anulowanie nagrywania, zmiana sesji, zamknięcie panelu i przejście w tło; anulowanie oczekującej transkrypcji. Głosowe kreatory i dyktowanie zachowują własne interfejsy. Ich ręczny odbiór i klasyfikacja akcji pozostają do wykonania.
- Kontekst i historia są jednorazowymi wyborami per zapytanie. Domyślnie bez dokumentu i historii; usunięcie rozmowy anuluje oczekujące żądanie.

## Dalsze etapy przed produkcją

1. Testy automatyczne TypeScript, Vitest i Vite; testy mocków nie potwierdzają fizycznego mikrofonu.
2. Ręczne testy trzech edytorów, kreatorów głosowych i dyktowania na Windows/Android/Web, odmowy zgody, anulowania, braku pakietu, trybu samolotowego oraz ręcznego stosowania odpowiedzi.
3. Wspólny rejestr intencji i ryzyka, potwierdzenia akcji modyfikujących dane oraz matryca zgodności, lokalizacja panelu we wszystkich 14 językach, język STT zgodny z aplikacją. Pierwszy etap zachowuje istniejące polskie teksty i domyślny język PL. Nie deklarować pełnej zgodności.
4. Izolowany pakiet testowy, weryfikacja podpisu/identyfikatora oraz regresji aktualizacji. Bez publikacji przed odbiorem.

Standard: https://github.com/jkusa87-art/jkusa87-art.github.io/pull/2
