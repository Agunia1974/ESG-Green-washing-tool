'use strict';

const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { execFileSync } = require('node:child_process');
const P = require('./pricing.js');

const CHROME_PATH = '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
const ROOT_DIR = path.resolve(__dirname, '..');

const LOGO_SVG = `
<svg width="42" height="38" viewBox="0 0 64 58" fill="none" xmlns="http://www.w3.org/2000/svg">
  <polygon points="14,4 50,4 61,19 32,54 3,19" fill="#E6F2FA" stroke="#1E6B9E" stroke-width="2.5" stroke-linejoin="round"/>
  <polygon points="14,4 32,4 22,19 3,19" fill="#9BC8E4"/>
  <polygon points="32,4 50,4 61,19 42,19" fill="#4B97C7"/>
  <polygon points="22,19 42,19 32,4" fill="#6FB1DA"/>
  <polygon points="3,19 22,19 32,54" fill="#2A79AD"/>
  <polygon points="22,19 42,19 32,54" fill="#1E6B9E"/>
  <polygon points="42,19 61,19 32,54" fill="#12395B"/>
</svg>`;

function esc(val) {
  return String(val == null ? '' : val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildHtmlDocument(doc) {
  const meta = P.OFFER_DATA.meta;
  const hero = doc.hero;
  const lines = doc.primaryCalc.lineItems;

  return `<!DOCTYPE html>
<html lang="pl">
<head>
<meta charset="utf-8" />
<title>${esc(doc.title)}</title>
<style>
  @page {
    size: A4;
    margin: 13mm 14mm 15mm 14mm;
  }
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    color: #172330;
    background: #FFFFFF;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
    font-size: 9.5pt;
    line-height: 1.42;
  }
  .top-accent {
    height: 4px;
    background: linear-gradient(90deg, #12395B 0%, #1E6B9E 65%, #4EA1D3 100%);
    margin-bottom: 12px;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .doc-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-bottom: 1.5px solid #D5E0EA;
    padding-bottom: 10px;
    margin-bottom: 14px;
  }
  .brand {
    display: flex;
    align-items: center;
    gap: 10px;
  }
  .wordmark {
    display: flex;
    flex-direction: column;
    line-height: 1.05;
  }
  .wordmark strong {
    font-size: 16pt;
    letter-spacing: 0.22em;
    color: #12395B;
  }
  .wordmark span {
    font-size: 7.5pt;
    letter-spacing: 0.24em;
    color: #1E6B9E;
    font-weight: 700;
    margin-top: 2px;
  }
  .doc-tag {
    text-align: right;
    flex-shrink: 0;
  }
  .doc-tag .kicker {
    font-size: 8.5pt;
    font-weight: 700;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    color: #1E6B9E;
  }
  .doc-tag .date-line {
    font-size: 8.2pt;
    color: #5A6B7C;
    margin-top: 2px;
    line-height: 1.35;
  }
  h1.main-title {
    margin: 0 0 4px;
    font-size: 17pt;
    line-height: 1.2;
    color: #12395B;
  }
  p.subtitle {
    margin: 0 0 12px;
    font-size: 9.5pt;
    color: #4B5D6F;
  }
  .grid-2 {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
    margin-bottom: 12px;
  }
  .info-card {
    border: 1px solid #D5E0EA;
    border-radius: 8px;
    padding: 9px 11px;
    background: #FAFBFD;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .info-card h3 {
    margin: 0 0 5px;
    font-size: 8.5pt;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: #1E6B9E;
  }
  .info-card p, .info-card ul {
    margin: 0;
    font-size: 8.8pt;
    color: #1F2E3D;
  }
  .info-card ul {
    padding-left: 15px;
  }
  .info-card li { margin-bottom: 2px; }

  .hero-box {
    background: linear-gradient(135deg, #12395B 0%, #1E6B9E 100%);
    color: #FFFFFF;
    border-radius: 10px;
    padding: 13px 16px;
    margin-bottom: 12px;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .hero-top {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 12px;
  }
  .hero-kicker {
    font-size: 8pt;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    opacity: 0.85;
    font-weight: 700;
  }
  .hero-title {
    font-size: 13.5pt;
    font-weight: 700;
    margin: 2px 0 3px;
  }
  .hero-desc {
    font-size: 8.8pt;
    opacity: 0.92;
  }
  .hero-price {
    text-align: right;
    flex-shrink: 0;
    max-width: 245px;
  }
  .hero-price .netto {
    font-size: 18pt;
    font-weight: 800;
    line-height: 1.1;
    white-space: nowrap;
  }
  .hero-price .brutto {
    font-size: 8.4pt;
    opacity: 0.92;
    margin-top: 3px;
    line-height: 1.3;
  }
  .hero-pills {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 8px;
    margin-top: 10px;
    padding-top: 9px;
    border-top: 1px solid rgba(255,255,255,0.22);
  }
  .hero-pill span {
    display: block;
    font-size: 7.5pt;
    opacity: 0.82;
  }
  .hero-pill strong {
    display: block;
    font-size: 9pt;
    margin-top: 1px;
  }

  .section-block {
    margin-bottom: 12px;
    break-inside: avoid;
  }
  .section-heading {
    margin: 0 0 6px;
    font-size: 10.5pt;
    color: #12395B;
    border-left: 3px solid #1E6B9E;
    padding-left: 8px;
  }

  table.quote-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 8.8pt;
    margin-bottom: 8px;
  }
  table.quote-table th,
  table.quote-table td {
    padding: 6px 8px;
    border-bottom: 1px solid #D5E0EA;
    vertical-align: top;
    text-align: left;
  }
  table.quote-table th {
    background: #F0F6FA;
    color: #12395B;
    font-weight: 700;
    font-size: 8.2pt;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  table.quote-table td.num,
  table.quote-table th.num {
    text-align: right;
    white-space: nowrap;
  }
  table.quote-table tr.total-row td {
    background: #F4F9FD;
    font-weight: 700;
    color: #12395B;
    border-top: 1.5px solid #1E6B9E;
    border-bottom: 1.5px solid #1E6B9E;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  table.quote-table tr.highlight-row td {
    background: #EAF4FB;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .sub-detail {
    display: block;
    font-size: 7.8pt;
    color: #5A6B7C;
    margin-top: 1px;
  }

  .alert-box {
    border-radius: 8px;
    padding: 8px 11px;
    font-size: 8.6pt;
    margin-bottom: 10px;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .alert-box.warn {
    background: #FEF3C7;
    border: 1px solid #F59E0B;
    color: #78350F;
  }
  .alert-box.info {
    background: #F0F6FA;
    border: 1px solid #B6C7D8;
    color: #12395B;
  }
  .alert-box strong {
    display: block;
    margin-bottom: 2px;
  }

  .terms-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
    margin-bottom: 10px;
    break-inside: avoid;
  }
  .terms-box {
    border: 1px solid #D5E0EA;
    border-radius: 8px;
    padding: 8px 11px;
    font-size: 8.3pt;
  }
  .terms-box strong {
    display: block;
    color: #12395B;
    margin-bottom: 4px;
    font-size: 8.8pt;
  }
  .terms-box ul {
    margin: 0;
    padding-left: 15px;
  }
  .terms-box li { margin-bottom: 2px; }

  .contact-banner {
    background: #1E6B9E;
    color: #FFFFFF;
    border-radius: 8px;
    padding: 10px 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    font-size: 8.8pt;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .contact-banner strong { font-size: 9.5pt; }
  .contact-right { text-align: right; }

  .page-footer {
    margin-top: 8px;
    font-size: 7.8pt;
    color: #6B7B8C;
    display: flex;
    justify-content: space-between;
  }
</style>
</head>
<body>
  <div class="top-accent"></div>

  <header class="doc-header">
    <div class="brand">
      ${LOGO_SVG}
      <div class="wordmark">
        <strong>ESG</strong>
        <span>INSTITUTE</span>
      </div>
    </div>
    <div class="doc-tag">
      <div class="kicker">Wycena audytu greenwashingu</div>
      <div class="date-line">Data wyceny: 29 listopada 2026 r.<br/>Podstawa: oferta Wariant B z ${esc(meta.offerDate)} (ważna do ${esc(meta.validUntil)})</div>
    </div>
  </header>

  <h1 class="main-title">${esc(doc.title)}</h1>
  <p class="subtitle">${esc(doc.subtitle)}</p>

  <div class="grid-2">
    ${doc.metaCards.map(card => `
      <div class="info-card">
        <h3>${esc(card.heading)}</h3>
        ${card.bodyHtml}
      </div>
    `).join('')}
  </div>

  <div class="hero-box">
    <div class="hero-top">
      <div>
        <div class="hero-kicker">${esc(hero.kicker)}</div>
        <div class="hero-title">${esc(hero.title)}</div>
        <div class="hero-desc">${esc(hero.description)}</div>
      </div>
      <div class="hero-price">
        <div class="netto">${esc(P.formatPLN(doc.primaryCalc.totals.netto))} netto</div>
        <div class="brutto">${esc(hero.bruttoLabel)}</div>
      </div>
    </div>
    <div class="hero-pills">
      <div class="hero-pill"><span>Termin realizacji</span><strong>${esc(doc.primaryCalc.delivery.workingDaysLabel)}</strong></div>
      <div class="hero-pill"><span>Warsztat z ekspertem</span><strong>${esc(doc.primaryCalc.delivery.workshopLabel)}</strong></div>
      <div class="hero-pill"><span>Limit dowodów</span><strong>do ${doc.primaryCalc.delivery.evidenceLimitPages} stron</strong></div>
      <div class="hero-pill"><span>Zaliczka / po raporcie</span><strong>${esc(P.formatPLN(doc.primaryCalc.paymentSchedule.tranche1Netto))} / ${esc(P.formatPLN(doc.primaryCalc.paymentSchedule.tranche2Netto))} netto</strong></div>
    </div>
  </div>

  <div class="section-block">
    <h2 class="section-heading">Kalkulacja wariantu rekomendowanego (ceny netto i brutto)</h2>
    <table class="quote-table">
      <thead>
        <tr>
          <th>Pozycja wyceny</th>
          <th class="num">Netto</th>
          <th class="num">VAT (${Math.round(doc.primaryCalc.totals.vatRate * 100)}%)</th>
          <th class="num">Brutto</th>
        </tr>
      </thead>
      <tbody>
        ${lines.map(item => {
          const vat = Math.round((item.totalNetto * doc.primaryCalc.totals.vatRate + Number.EPSILON) * 100) / 100;
          const brutto = Math.round((item.totalNetto + vat + Number.EPSILON) * 100) / 100;
          return `
            <tr>
              <td><strong>${esc(item.label)}</strong><span class="sub-detail">${esc(item.detail)}</span></td>
              <td class="num">${esc(P.formatPLN(item.totalNetto))}</td>
              <td class="num">${esc(P.formatPLN(vat))}</td>
              <td class="num">${esc(P.formatPLN(brutto))}</td>
            </tr>`;
        }).join('')}
        <tr class="total-row">
          <td>RAZEM DO ZAPŁATY (2 równe transze po 50%: przed startem i po raporcie)</td>
          <td class="num">${esc(P.formatPLN(doc.primaryCalc.totals.netto))}</td>
          <td class="num">${esc(P.formatPLN(doc.primaryCalc.totals.vatAmount))}</td>
          <td class="num">${esc(P.formatPLN(doc.primaryCalc.totals.brutto))}</td>
        </tr>
      </tbody>
    </table>
  </div>

  ${doc.alerts.map(a => `
    <div class="alert-box ${esc(a.kind)}">
      <strong>${esc(a.title)}</strong>
      ${esc(a.text)}
    </div>
  `).join('')}

  <div class="section-block">
    <h2 class="section-heading">${esc(doc.variantsHeading)}</h2>
    <table class="quote-table">
      <thead>
        <tr>
          <th>Wariant / Opcja</th>
          <th>Zakres i założenia</th>
          <th class="num">Termin</th>
          <th class="num">Netto</th>
          <th class="num">Brutto (23%)</th>
        </tr>
      </thead>
      <tbody>
        ${doc.variants.map(v => `
          <tr${v.highlight ? ' class="highlight-row"' : ''}>
            <td><strong>${esc(v.name)}</strong></td>
            <td>${esc(v.scope)}</td>
            <td class="num">${esc(v.timeline)}</td>
            <td class="num"><strong>${esc(P.formatPLN(v.calc.totals.netto))}</strong></td>
            <td class="num">${esc(P.formatPLN(v.calc.totals.brutto))}</td>
          </tr>
        `).join('')}
      </tbody>
    </table>
    <div style="font-size:8.2pt; color:#5A6B7C;">${esc(doc.addonsFooterNote)}</div>
  </div>

  <div class="terms-grid">
    <div class="terms-box">
      <strong>Warunki realizacji i płatności</strong>
      <ul>
        <li>Rozliczenie: 50% zaliczki przed rozpoczęciem prac, 50% po dostarczeniu gotowego raportu.</li>
        <li>Bieg terminu liczony w dniach roboczych od przekazania kompletu materiałów i dowodów.</li>
        <li>W cenie 1 runda uwag redakcyjnych zgłoszonych w ciągu 5 dni rob. (kolejna: 500 zł netto/h).</li>
        <li>Raport wskazuje statusy Czerwony (do usunięcia/zastąpienia) i Pomarańczowy (do zawężenia) wraz z podstawą prawną.</li>
      </ul>
    </div>
    <div class="terms-box">
      <strong>Czego audyt nie obejmuje (wyłączenia z oferty)</strong>
      <ul>
        ${P.OFFER_DATA.EXCLUSIONS.map(e => `<li>${esc(e)}</li>`).join('')}
      </ul>
    </div>
  </div>

  <div class="contact-banner">
    <div>
      <strong>${esc(meta.company)}</strong><br/>
      ${esc(meta.address)} · ${esc(meta.website)}
    </div>
    <div class="contact-right">
      <strong>${esc(meta.contactName)}</strong><br/>
      ${esc(meta.contactEmail)} · ${esc(meta.contactPhone)}
    </div>
  </div>

  <div class="page-footer">
    <span>ESG Institute · Wycena audytu greenwashingu</span>
    <span>Dokument wygenerowany z cennika oferty Wariant B z 29 listopada 2026 r.</span>
  </div>
</body>
</html>`;
}

function renderPdf(html, outPdfPath) {
  const tmpHtml = path.join(os.tmpdir(), `esg_wycena_${Date.now()}_${Math.random().toString(36).slice(2)}.html`);
  fs.writeFileSync(tmpHtml, html, 'utf8');
  try {
    execFileSync(CHROME_PATH, [
      '--headless=new',
      '--disable-gpu',
      '--no-pdf-header-footer',
      `--print-to-pdf=${outPdfPath}`,
      `file://${tmpHtml}`
    ], { stdio: 'pipe' });
  } finally {
    if (fs.existsSync(tmpHtml)) fs.unlinkSync(tmpHtml);
  }
}

function generateAll() {
  // === 1. ERSTE LEASING S.A. (Wariant B) ===
  const ersteStandard = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, evidencePages: 120 });
  const ersteCompactPlus10 = P.calculateOneOff({ mode: 'manual', packageId: 'compact', extraSubpagesPacks10: 1, evidencePages: 80 });
  const ersteStandardDict = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, dictionary: true, evidencePages: 120 });
  const ersteStandardEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, english: true, evidencePages: 120 });
  const ersteExpress = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, express: true, evidencePages: 120 });
  const ersteShortReview = P.calculateOneOff({ mode: 'manual', packageId: 'przeglad', evidencePages: 50 });

  const ersteHtml = buildHtmlDocument({
    title: 'Wycena audytu regulacyjnego greenwashingu — Erste Leasing S.A.',
    subtitle: 'Wycena sporządzona wg oferty Wariant B (z 29 listopada 2026 r.) na podstawie przeglądu witryny https://www.erste.pl/erste-leasing z 24 listopada 2026 r.',
    metaCards: [
      {
        heading: 'Badany podmiot',
        bodyHtml: `<p><strong>Erste Leasing S.A.</strong> (grupa Erste Bank Polska S.A., poprzednio Santander Leasing S.A.)<br/>ul. Kolorowa 8, 60-198 Poznań · KRS 0000026084 · NIP 521-12-95-779<br/>Kanały: B2B oraz B2C (konsumenci).</p>`
      },
      {
        heading: 'Zbadany zakres materiału',
        bodyHtml: `<ul>
          <li><strong>1 serwis WWW</strong> (<code>erste.pl/erste-leasing</code>), łącznie <strong>24 unikalne podstrony</strong> (strona główna, hub <code>/zielone-rozwiazania</code> + 10 podstron ofertowych, 4 usługi cyfrowe, 4 karty PV/EBI, 4 podstrony informacyjne; bez regulaminów i RODO).</li>
          <li><strong>4 główne przypadki naruszeń</strong> oraz załączone PDF: ISO 14001:2015, Kodeks ESG dla dostawców, Skonsolidowane sprawozdanie zarządu za 2025 r., Sprawozdanie finansowe za 2025 r.</li>
        </ul>`
      }
    ],
    hero: {
      kicker: 'Rekomendowany pakiet dla pełnego zakresu (24 podstrony) — Wariant B',
      title: ersteStandard.selectedPackage.name,
      description: 'W ofercie Wariant B pakiet Standard obejmuje do 45 podstron (1 serwis) oraz do 120 stron dokumentacji dowodowej — mieści więc cały 24-podstronowy zakres Erste Leasing bez wyceny Enterprise.',
      bruttoLabel: `${P.formatPLN(ersteStandard.totals.brutto)} brutto (VAT 23%)`
    },
    primaryCalc: ersteStandard,
    alerts: [
      {
        kind: 'info',
        title: 'Korzystny limit dokumentacji dowodowej (120 stron) w pakiecie Standard',
        text: 'Pakiet Standard (Wariant B) obejmuje analizę do 120 stron dokumentacji dowodowej wskazanej przez Zamawiającego. Pozwala to ująć certyfikat ISO 14001:2015, Kodeks ESG dla dostawców oraz wybrane fragmenty Skonsolidowanego sprawozdania zarządu za 2025 r. (np. s. 201), bez potrzeby badania pełnego sprawozdania finansowego. Limit podstron nie obejmuje regulaminów, polityk RODO/cookies ani formularzy.'
      }
    ],
    variantsHeading: 'Warianty cenowe i opcje rozszerzenia dla Erste Leasing S.A.',
    variants: [
      {
        name: 'Strona www Standard (pełne 24 podstrony) — rekomendowany',
        scope: 'Cały zbadany zakres (24 podstrony, limit do 45), warsztat z ekspertem 90 min., do 120 str. dowodów.',
        timeline: ersteStandard.delivery.workingDaysLabel,
        calc: ersteStandard,
        highlight: true
      },
      {
        name: 'Strona www Compact + pakiet +10 podstron (wariant ekonomiczny)',
        scope: 'Compact (do 20 podstron, 16 500 zł) + 1 dodatkowy pakiet +10 podstron (+2 500 zł) = pokrycie 30 podstron, warsztat 60 min., dowody 80 str.',
        timeline: ersteCompactPlus10.delivery.workingDaysLabel,
        calc: ersteCompactPlus10
      },
      {
        name: 'Standard + Słownik dozwolonych twierdzeń (do 40 haseł)',
        scope: 'Pakiet Standard (24 podstrony, do 120 str. dowodów) + słownik gotowych bezpiecznych sformułowań (+8 000 zł).',
        timeline: ersteStandardDict.delivery.workingDaysLabel,
        calc: ersteStandardDict
      },
      {
        name: 'Standard z werdyktem i zdaniami po angielsku (+25%)',
        scope: 'Pełne 24 podstrony + werdykt i bezpieczne sformułowania w języku angielskim (np. dla centrali Erste Group).',
        timeline: ersteStandardEN.delivery.workingDaysLabel,
        calc: ersteStandardEN
      },
      {
        name: 'Standard w trybie Ekspres (+40%)',
        scope: 'Pełne 24 podstrony w skróconym o połowę czasie realizacji (bez warsztatu w cenie, po potwierdzeniu terminu).',
        timeline: ersteExpress.delivery.workingDaysLabel,
        calc: ersteExpress
      },
      {
        name: 'Audyt materiału przed publikacją (próbka)',
        scope: 'Wstępny audyt strony kampanii (do 3 podstron) albo do 10 haseł/kreacji (dowody do 50 str.).',
        timeline: ersteShortReview.delivery.workingDaysLabel,
        calc: ersteShortReview
      }
    ],
    addonsFooterNote: 'Opcje abonamentowe (umowa roczna): Starter (4 900 zł/mies., 15 jedn.) daje rabat -30% na audyt Standard (16 100 zł netto); Pro (11 900 zł/mies., 40 jedn., do 2 marek) daje rabat -40% na audyt Standard (13 800 zł netto) + 2 skany różnicowe do 45 podstron/rok. Dopłaty: +10 podstron +2 500 zł, warsztat +600 zł/h, poprawki +500 zł/h.'
  });

  const erstePdfPath = path.join(ROOT_DIR, 'ERSTE_LEASING', 'Wycena_Audytu_Greenwashingu_Erste_Leasing.pdf');
  renderPdf(ersteHtml, erstePdfPath);

  // === 2. MOWI ASA / Mowi Poland S.A. (Wariant B) ===
  const mowiComCompactEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 20, english: true, evidencePages: 80 });
  const mowiComStdPL = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, evidencePages: 120 });
  const mowiComStdEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, english: true, evidencePages: 120 });
  const mowiPolandCompactPL = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 19, evidencePages: 80 });
  const mowiBothEnterprisePL = P.calculateOneOff({ mode: 'manual', packageId: 'enterprise', evidencePages: 200 });
  const mowiBothEnterpriseEN = P.calculateOneOff({ mode: 'manual', packageId: 'enterprise', english: true, evidencePages: 200 });
  const mowiExpressEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, english: true, express: true, evidencePages: 120 });

  const mowiHtml = buildHtmlDocument({
    title: 'Wycena audytu regulacyjnego greenwashingu — MOWI ASA / Mowi Poland S.A.',
    subtitle: 'Wycena sporządzona wg oferty Wariant B (z 29 listopada 2026 r.) dla witryny globalnej https://mowi.com/ oraz polskiej https://mowi.com/pl/.',
    metaCards: [
      {
        heading: 'Mowi ASA — globalna witryna (mowi.com)',
        bodyHtml: `<ul>
          <li><strong>Podmiot:</strong> Mowi ASA, Bergen, Norwegia (OSE, 26 krajów).</li>
          <li><strong>Zakres:</strong> 1 serwis anglojęzyczny, <strong>20 podstron w raporcie</strong> (22 w materiale źródłowym), <strong>7 obszarów ryzyka</strong> (prawo żywnościowe UE: rozp. 1169/2011, 1924/2006, 432/2012, 2018/848 oraz UPNPR/UZNK).</li>
          <li>Bez badania Annual Report 2025 / ESG Library (dowody do 120 str. w pakiecie Standard).</li>
        </ul>`
      },
      {
        heading: 'Mowi Poland S.A. — witryna PL (mowi.com/pl/)',
        bodyHtml: `<ul>
          <li><strong>Podmiot:</strong> Mowi Poland S.A., zakład przetwórstwa w Ustce.</li>
          <li><strong>Zakres:</strong> 1 serwis polskojęzyczny, <strong>~19 unikalnych podstron</strong> (O nas, Produkty, Mowi Feed, Mowi Farming, Zrównoważony rozwój, Kariera), <strong>13 przypadków naruszeń</strong> (EmpCo/ECGT, UPNPR, UZNK, rozp. 1169/2011 i 2018/848).</li>
          <li>Bez badania raportu rocznego grupy (dowody do 80 str. w Compact).</li>
        </ul>`
      }
    ],
    hero: {
      kicker: 'Rekomendowany wariant dla mowi.com (22 podstrony, werdykt i zdania EN) — Wariant B',
      title: `${mowiComStdEN.selectedPackage.name} + język angielski (+25%)`,
      description: 'Pakiet Standard (do 45 podstron, do 120 str. dowodów) z zapasem obejmuje wszystkie 22 podstrony materiału źródłowego mowi.com oraz 7 obszarów ryzyka wraz z werdyktem i zdaniami zastępczymi po angielsku dla centrali Mowi ASA.',
      bruttoLabel: `${P.formatPLN(mowiComStdEN.totals.brutto)} brutto (VAT 23%) · przy fakturze na Norwegię (0%/NP): ${P.formatPLN(mowiComStdEN.totals.netto)}`
    },
    primaryCalc: mowiComStdEN,
    alerts: [
      {
        kind: 'info',
        title: 'Zakres łączny obu serwisów w Wariancie B (mowi.com + mowi.com/pl/ = ~39–41 podstron)',
        text: 'Pakiet Enterprise obejmuje obecnie do 3 serwisów albo 100 podstron oraz do 200 stron dowodów. Połączenie mowi.com (22 podstrony) i mowi.com/pl/ (~19 podstron) mieści się w całości w limicie Enterprise BEZ dopłaty za drugi serwis: 39 000 zł netto (PL) albo 48 750 zł netto (z EN +25%) — z rezerwą na 3. serwis lokalny (np. rynek niemiecki, gdzie EmpCo obowiązuje od 27.09.2026 r.).'
      }
    ],
    variantsHeading: 'Porównanie wszystkich wariantów wyceny dla MOWI',
    variants: [
      {
        name: 'Wariant S1: mowi.com Standard (22 podstrony, raport PL)',
        scope: '1 serwis (mowi.com), Standard (do 45 podstron), warsztat 90 min., do 120 str. dowodów.',
        timeline: mowiComStdPL.delivery.workingDaysLabel,
        calc: mowiComStdPL
      },
      {
        name: 'Wariant S2: mowi.com Standard + EN (+25%) — rekomendowany',
        scope: 'Jak S1 + werdykt i bezpieczne sformułowania po angielsku dla Mowi ASA (+25%).',
        timeline: mowiComStdEN.delivery.workingDaysLabel,
        calc: mowiComStdEN,
        highlight: true
      },
      {
        name: 'Wariant C1: mowi.com Compact + EN (ściśle 20 podstron)',
        scope: 'Compact (limit równo 20 podstron, 80 str. dowodów, warsztat 60 min.) + EN (+25%).',
        timeline: mowiComCompactEN.delivery.workingDaysLabel,
        calc: mowiComCompactEN
      },
      {
        name: 'Wariant PL: mowi.com/pl/ Compact (Mowi Poland, ~19 podstron, raport PL)',
        scope: '1 serwis (mowi.com/pl/), Compact (do 20 podstron), warsztat 60 min., do 80 str. dowodów.',
        timeline: mowiPolandCompactPL.delivery.workingDaysLabel,
        calc: mowiPolandCompactPL
      },
      {
        name: 'Wariant E1: Oba serwisy Enterprise (mowi.com + /pl/, ~41 podstron, PL)',
        scope: 'Enterprise (do 3 serwisów / 100 podstron), warsztat 3 godz., do 200 str. dowodów (bez dopłaty za 2. serwis).',
        timeline: mowiBothEnterprisePL.delivery.workingDaysLabel,
        calc: mowiBothEnterprisePL
      },
      {
        name: 'Wariant E2: Oba serwisy Enterprise + EN (+25%)',
        scope: 'Enterprise dla obu witryn (~41 podstron) + werdykt i propozycje zdań po angielsku (+25%).',
        timeline: mowiBothEnterpriseEN.delivery.workingDaysLabel,
        calc: mowiBothEnterpriseEN
      },
      {
        name: 'Wariant S2 Ekspres: mowi.com Standard z EN (+25%) i Ekspres (+40%)',
        scope: 'Połowa czasu realizacji (5 dni rob., bez warsztatu w cenie, po potwierdzeniu terminu).',
        timeline: mowiExpressEN.delivery.workingDaysLabel,
        calc: mowiExpressEN
      }
    ],
    addonsFooterNote: 'Opcja abonamentu Pro (11 900 zł netto/mies., 40 jedn., do 2 marek): pełny audyt strony z rabatem -40% (Standard 13 800 zł zamiast 23 000 zł; Enterprise 23 400 zł zamiast 39 000 zł) oraz 2 skany różnicowe do 45 podstron rocznie w cenie.'
  });

  const mowiPdfPath = path.join(ROOT_DIR, 'MOWI', 'Wycena_Audytu_Greenwashingu_MOWI.pdf');
  renderPdf(mowiHtml, mowiPdfPath);

  return { erstePdfPath, mowiPdfPath };
}

const out = generateAll();
for (const [k, p] of Object.entries(out)) {
  const st = fs.statSync(p);
  console.log(`${k}: ${p} (${st.size} bytes)`);
}
