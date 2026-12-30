import { readFileSync } from 'node:fs';
import { it, expect } from 'vitest';
it('P09 user-facing additions have nonempty translations in every supported language',()=>{
 const raw=JSON.parse(/var RAW = (".*");/.exec(readFileSync('public/i18n.js','utf8'))![1]) as string;
 const list=raw.split('\n').map(l=>l.split('|'));
 for(const key of ["Włącz w pokazie","Pomiń w pokazie","Pomiń slajd w pokazie","Wszystkie slajdy są pomijane w pokazie.","Rozmiar slajdów (punkty)","Szerokość (72–4032 pt)","Wysokość (72–4032 pt)","Rozmiar slajdów: 16:9","Rozmiar slajdów: pionowy","Własny rozmiar slajdów…","Jeden grot strzałki","Groty na obu końcach","Aby opisać linię lub strzałkę, wstaw pole tekstowe obok niej.","Nie rozpoznano formatu pliku.","Nieprawidłowa nazwa pliku.","Eksport zawiera więcej niż jeden plik. Zapisz je oddzielnie.","Przerwano odczyt pliku.","Dokument się zmienił. Otwórz ponownie kreator, aby wstawić dokument.","Notacja naukowa 1,23E+04","Czas 12-godzinny","Czas (z milisekundami)","Własny format liczby","bez zmian, np. 0.000 \"kg\"","Nieobsługiwany lub nieprawidłowy kod formatu liczby.","Nieobsługiwany wykres kombinowany PPTX: nie można bezpiecznie zachować wszystkich serii.","Zbyt wiele poziomów kategorii wykresu PPTX.","Rozmiar slajdów: 4:3","Liczba 0,000","Tysiące 1 234","Waluta €","Waluta $","Data ISO"]){
  const rows=list.filter(r=>r[0]===key);expect(rows,key).toHaveLength(1);expect(rows[0],key).toHaveLength(14);expect(rows[0].every(t=>t.trim().length>0),key).toBe(true);
 }
});
