# Porównanie z LibreOffice

Sprawdza, czy plik po otwarciu i zapisie w Office by Paker wygląda tak samo jak oryginał. Oba rysuje LibreOffice.
Potrzebne: LibreOffice, pdftoppm, Python z pakietami python-docx, python-pptx, Pillow i numpy.

    npm run cli:build
    mkdir -p /tmp/p/docx /tmp/p/pptx
    python3 tools/porownanie/gen_docx.py /tmp/p/docx
    python3 tools/porownanie/gen_pptx.py /tmp/p/pptx /tmp/p/docx/img.png
    python3 tools/porownanie/porownaj.py /tmp/p/docx /tmp/p/wynik docx,odt docx
    python3 tools/porownanie/porownaj.py /tmp/p/pptx /tmp/p/wynik2 pptx,odp pptx

Ostatnie dwa parametry to formaty zapisu i formaty plików wejściowych. Obrazki `*.cmp.png` pokazują oryginał na górze, a wynik na dole.
Pliki ODT i ODP do porównania można zrobić z tych samych wzorów: `soffice --headless --convert-to odt`.
