# Konwerter z wiersza poleceń

    npm run cli:build
    node tools/dist/cli.mjs wejście.docx wyjście.odt

Obsługiwane pary (w obrębie rodziny):
- dokumenty: docx, odt, html, txt
- tabele: xlsx, ods, csv
- prezentacje: pptx, odp

Zachowuje układ strony, nagłówki i stopki, przypisy, komentarze (docx/odt) oraz reguły i walidację (xlsx/ods).
Wiele plików naraz (bash): `for f in *.docx; do node tools/dist/cli.mjs "$f" "${f%.docx}.odt"; done`
