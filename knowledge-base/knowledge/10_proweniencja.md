# Proweniencja i ograniczenia

## Mapowanie `Przepisy.docx` → baza

| Zapis w dokumencie | Jak wykorzystano |
|---|---|
| UPNPR, UOKiK, UZNK | Pełne PDF + PDF-y ISAP użytkownika (`D20071206L`, `D20070331Lj`, `D19930211Lj`); D20071206L = tekst ogłoszony, nie Lj |
| Dyrektywa 2024/825 | Pełny tekst PL, załącznik czarnej listy + FAQ 30.06.2026 + CPC old stock |
| Transpozycja PL | Druk 2799 (rząd, Art. 3 = 2026) → sprawozdanie 3043 (Art. 3 = 2027) → Senat 825 (Art. 3 = 27.09.2027); proces Senatu 2149 |
| UOKiK praktyka | Komunikaty + PDF zarzutów: InPost/Allegro/DHL/DPD (VII 2025); Bolt/Tchibo/Zara (I 2026) |
| „Projekt Dyrektywy Green Claims” (link SWD 52022SC0085) | Pobrano SWD **oraz** COM(2023) 166; status 2026: wniosek wstrzymany |
| 1169/2011, 834/2007, 2018/848, ustawa ekologiczna, EUDR | PDF-y; 834/2007 uchylone; ustawa PL = `D20221370L.pdf` z ISAP |
| SFDR, Taksonomia, KNF, ESMA | PDF-y + huby HTML; z huba KNF dociągnięto raporty ESA 2024 |
| CountEmissionsEU | Rozp. 2026/1030 PL i EN |
| Strategia tekstyliów | Strona + PDF przewodnika + COM(2022) 141 HTML |
| ESPR, CSDDD | PDF 2024/1781 i 2024/1760 + strona MRiT (Omnibus I) |
| CPR, BREEAM, LEED, EPBD | CPR i EPBD w całości; LEED v4.1 BD+C PDF publiczny; BREEAM — FAQ v7.1, manual za loginem |
| UCPD Guidance 2021 | `extracts/ucpd_guidance_2021.txt` (§ 4.1.1); EUR-Lex PDF bywał pusty |
| Orzecznictwo TSUE stosowane w Polsce | `knowledge/14_orzecznictwo_tsue.md` (21.10.2026). Sentencje z EUR-Lex, bez PDF w `originals/`. Poza bazą zostały sprawy bez obowiązku dla firmy: C-44/16 P, T-544/13 RENV, T-625/22, T-579/22, C-565/19 P, C-497/17, C-363/19, C-122/10 |
| Ustawa o ochronie sygnalistów (Dz.U. 2024 poz. 928) | Pełny urzędowy PDF z Dziennika Ustaw (RCL/ISAP): `D20240928L.pdf` (17 s.) = `sygnalisci.pdf`; wyciąg `extracts/D20240928L.txt`. Wdrożenie dyrektywy 2019/1937. Kluczowy filar detekcji wewnętrznej i zewnętrznej w sprawach greenwashingu (art. 3, 16, 19–20, 30–34, 51, 54–55). |

## Korekty względem brzmienia maila w docx

1. Art. 4 ust. 1 dyrektywy (UE) 2024/825 wyznacza **27 września 2026** jako datę stosowania krajowych przepisów transponujących. To nie jest data wejścia w życie ustawy polskiej. Ustawa z 4 września 2026 r. (**Dz.U. 2026 poz. 1353**, ogłoszona 19 października 2026 r.) wchodzi w życie **27 września 2027 r.** (art. 3). Do tej daty nowe zakazy krajowe nie są naruszeniem już stwierdzonym. Zdanie o braku ogłoszenia w Dz.U. jest nieaktualne. Raport: `INSTRUKCJA_GENEROWANIA_RAPORTOW.md`.
2. Link „Green Claims” prowadził do SWD(2022) 85, nie do projektu dyrektywy.
3. 834/2007 nie jest aktualnym reżimem „bio/eko”.
4. Manuale BREEAM NC v7.1 nie są publicznie pobieralne; jest FAQ + LEED v4.1 BD+C PDF.
5. `D20071206L.pdf` z ISAP to **tekst ogłoszony 2007**, nie ujednolicony — do stosowania UPNPR używać `upnpr_2.pdf`.
6. Wytyczne UOKiK o oświadczeniach środowiskowych (IX 2026) **nie są opublikowane** — nie wynajdywać ich treści.
7. Ustawa o ochronie sygnalistów (Dz.U. z 2024 r. poz. 928) weszła w życie **25 września 2024 r.** (przepisy ogólne, ochrona, procedury wewnętrzne, przepisy karne) oraz **25 grudnia 2024 r.** (procedury zgłoszeń zewnętrznych do organów publicznych, w tym Prezesa UOKiK, KNF, GIOŚ) — jest aktem w pełni obowiązującym.

## Licencje i cytowanie

Teksty aktów UE: EUR-Lex, publikacja w Dz.U. UE.  
Ustawy PL: ISAP / Dziennik Ustaw.  
Raporty ESA: copyright UE / ESA.  
Przewodnik Kampania 17 Celów: materiał organizacji; użyty jako źródło opisowe strategii, nie jako prawo.

Przy budowie narzędzia AI: cytować **artykuł + plik w `extracts/`**, nie parafrazować kar i definicji z pamięci modelu. Sygnaturę TSUE cytować tylko z `14_orzecznictwo_tsue.md`, razem z przepisem polskim albo rozporządzeniem UE, i tylko w granicach „kiedy cytować”.
