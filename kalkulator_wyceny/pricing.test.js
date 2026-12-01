'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const pricing = require('./pricing.js');

const { calculateOneOff, calculateSubscription, formatQuoteText, OFFER_DATA } = pricing;

test('base prices, limits and timelines for all 5 one-off packages (manual mode, Variant B)', () => {
  const expected = [
    { id: 'przeglad', price: 6900, evidence: 50, days: 5, workshop: 0 },
    { id: 'kampania', price: 12500, evidence: 60, days: 7, workshop: 0 },
    { id: 'compact', price: 16500, evidence: 80, days: 7, workshop: 60 },
    { id: 'standard', price: 23000, evidence: 120, days: 10, workshop: 90 },
    { id: 'enterprise', price: 39000, evidence: 200, days: 15, workshop: 180 }
  ];

  for (const exp of expected) {
    const res = calculateOneOff({ mode: 'manual', packageId: exp.id });
    assert.equal(res.selectedPackage.id, exp.id);
    assert.equal(res.totals.netto, exp.price);
    assert.equal(res.delivery.evidenceLimitPages, exp.evidence);
    assert.equal(res.delivery.baseWorkingDays, exp.days);
    assert.equal(res.delivery.workshopMinutes, exp.workshop);
  }
});

test('auto-selection for materials chooses cheapest valid package (Variant B limits: 10/25 creatives, 1/6 packagings)', () => {
  // 10 creatives -> Przeglad (6 900)
  let res = calculateOneOff({ mode: 'scope', scopeType: 'material', creatives: 10, packagings: 0 });
  assert.equal(res.selectedPackage.id, 'przeglad');
  assert.equal(res.totals.netto, 6900);

  // 15 creatives -> Przeglad (6 900 + 5*700 = 10 400, cheaper than Kampania 12 500)
  res = calculateOneOff({ mode: 'scope', scopeType: 'material', creatives: 15, packagings: 0 });
  assert.equal(res.selectedPackage.id, 'przeglad');
  assert.equal(res.totals.netto, 10400);

  // 25 creatives -> Kampania (12 500, cheaper than Przeglad 6900 + 15*700 = 17 400)
  res = calculateOneOff({ mode: 'scope', scopeType: 'material', creatives: 25, packagings: 0 });
  assert.equal(res.selectedPackage.id, 'kampania');
  assert.equal(res.totals.netto, 12500);

  // 3 packagings -> Przeglad (6 900) + 2*2400 = 11 700
  res = calculateOneOff({ mode: 'scope', scopeType: 'material', creatives: 0, packagings: 3 });
  assert.equal(res.selectedPackage.id, 'przeglad');
  assert.equal(res.totals.netto, 11700);

  // 6 packagings -> Kampania (12 500, cheaper than Przeglad 6900 + 5*2400 = 18 900)
  res = calculateOneOff({ mode: 'scope', scopeType: 'material', creatives: 0, packagings: 6 });
  assert.equal(res.selectedPackage.id, 'kampania');
  assert.equal(res.totals.netto, 12500);

  // Campaign page + 10 creatives -> Kampania manual = 12 500 with 0 extras
  const manualKampania = calculateOneOff({ mode: 'manual', packageId: 'kampania' });
  assert.equal(manualKampania.totals.netto, 12500);
});

test('auto-selection for websites covers Compact (<=20), Standard (<=45), Enterprise (<=100, 3 sites), +10 pack and >100 warning', () => {
  // 20 subpages -> Compact (16 500)
  let res = calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 20 });
  assert.equal(res.selectedPackage.id, 'compact');
  assert.equal(res.totals.netto, 16500);

  // 24 subpages -> Standard (23 000)
  res = calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24 });
  assert.equal(res.selectedPackage.id, 'standard');
  assert.equal(res.totals.netto, 23000);

  // 45 subpages -> Standard (23 000)
  res = calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 45 });
  assert.equal(res.selectedPackage.id, 'standard');
  assert.equal(res.totals.netto, 23000);

  // 60 subpages -> Enterprise (39 000)
  res = calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 60 });
  assert.equal(res.selectedPackage.id, 'enterprise');
  assert.equal(res.totals.netto, 39000);

  // 3 sites, 41 subpages -> Enterprise (39 000, no extra site fee)
  res = calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 3, subpages: 41 });
  assert.equal(res.selectedPackage.id, 'enterprise');
  assert.equal(res.totals.netto, 39000);

  // 4 sites, 41 subpages -> Enterprise (39 000) + 1 extra site (14 000) = 53 000
  res = calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 4, subpages: 41 });
  assert.equal(res.selectedPackage.id, 'enterprise');
  assert.equal(res.totals.netto, 53000);

  // 110 subpages -> Enterprise + SUBPAGES_OVER_100 warning
  res = calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 110 });
  assert.equal(res.selectedPackage.id, 'enterprise');
  assert.ok(res.warnings.some((w) => w.code === 'SUBPAGES_OVER_100'));

  // Manual Compact + 1 extra +10 subpages pack = 16 500 + 2 500 = 19 000
  res = calculateOneOff({ mode: 'manual', packageId: 'compact', extraSubpagesPacks10: 1 });
  assert.equal(res.totals.netto, 19000);
});

test('percentage surcharges, flat addons, 50/50 payment split and VAT 23%', () => {
  // Standard (23 000) + English (+25% = 5 750) + Express (+40% = 9 200) + Dictionary (8 000) + 2h workshop (1 200) + 3h revision (1 500)
  const res = calculateOneOff({
    mode: 'scope',
    scopeType: 'website',
    sites: 1,
    subpages: 24,
    english: true,
    express: true,
    dictionary: true,
    extraWorkshopHours: 2,
    extraRevisionHours: 3,
    vatRate: 0.23
  });

  assert.equal(res.selectedPackage.id, 'standard');
  assert.equal(res.auditScopeNetto, 23000);
  // 23000 + 5750 + 9200 + 8000 + 1200 + 1500 = 48 650
  assert.equal(res.totals.netto, 48650);
  assert.equal(res.totals.vatAmount, 11189.5);
  assert.equal(res.totals.brutto, 59839.5);
  assert.equal(res.paymentSchedule.tranche1Netto, 24325);
  assert.equal(res.paymentSchedule.tranche2Netto, 24325);
  assert.equal(res.delivery.workingDaysNumeric, 5);
  assert.equal(res.delivery.workshopMinutes, 90 + 120);
  assert.ok(res.warnings.some((w) => w.code === 'EXPRESS_CONFIRMATION'));
});

test('evidence page limit warnings for 50/60/80/120/200 pages', () => {
  const matWarn = calculateOneOff({ mode: 'manual', packageId: 'kampania', evidencePages: 61 });
  assert.ok(matWarn.warnings.some((w) => w.code === 'EVIDENCE_LIMIT_EXCEEDED'));

  const matOk = calculateOneOff({ mode: 'manual', packageId: 'kampania', evidencePages: 60 });
  assert.equal(matOk.warnings.some((w) => w.code === 'EVIDENCE_LIMIT_EXCEEDED'), false);

  const webOk = calculateOneOff({ mode: 'manual', packageId: 'standard', evidencePages: 120 });
  assert.equal(webOk.warnings.some((w) => w.code === 'EVIDENCE_LIMIT_EXCEEDED'), false);

  const webWarn = calculateOneOff({ mode: 'manual', packageId: 'standard', evidencePages: 121 });
  assert.ok(webWarn.warnings.some((w) => w.code === 'EVIDENCE_LIMIT_EXCEEDED'));
});

test('subscription unit weights, rollover 30%, overage rates (390/350/290) and auto plan selection (Variant B pools: 15/40/75)', () => {
  // 2 posts (2) + 4 resizes (1) + 2 packagings (6) + 1 campaign (6) + 2 singleSubpage (4) = 19 units
  const res = calculateSubscription({
    planId: 'auto',
    contractType: 'annual_monthly',
    brandsCount: 1,
    units: {
      postBanner: 2,
      resizeVariant: 4,
      packagingArticle: 2,
      campaignPresentation: 1,
      singleSubpage: 2
    }
  });

  assert.equal(res.totalUnits, 19);
  // Starter: 4900 + (19 - 15)*390 = 6460; Pro: 11900; Agency: 17900 -> Starter is cheapest
  assert.equal(res.selectedPlan.planId, 'starter');
  assert.equal(res.totals.monthlyNetto, 6460);
  assert.equal(res.selectedPlan.maxRolloverUnits, 4.5);

  // High volume: 5 campaigns (30) + 25 posts (25) + 2 sections5to8 (20) = 75 units -> Agency (17 900)
  const highVol = calculateSubscription({
    planId: 'auto',
    contractType: 'annual_monthly',
    brandsCount: 1,
    units: { postBanner: 25, campaignPresentation: 5, siteSection5to8: 2 }
  });
  assert.equal(highVol.totalUnits, 75);
  assert.equal(highVol.selectedPlan.planId, 'agency');
  assert.equal(highVol.totals.monthlyNetto, 17900);
  assert.equal(highVol.selectedPlan.maxRolloverUnits, 22.5);
});

test('subscription contract variants: annual upfront (-8%), 3m pilot (+20% & credit), 3rd brand Pro and Agency urgent 6h', () => {
  // Pro with 3 brands (+3000 -> base 14 900) and annual_upfront (-8% -> 13 708/mies.)
  const proUpfront = calculateSubscription({
    planId: 'pro',
    contractType: 'annual_upfront',
    brandsCount: 3,
    units: { postBanner: 10 }
  });
  assert.equal(proUpfront.selectedPlan.extraBrandFee, 3000);
  assert.equal(proUpfront.selectedPlan.baseMonthlyRecurring, 14900);
  assert.equal(proUpfront.selectedPlan.adjustedMonthlyRecurring, 13708);
  assert.equal(proUpfront.selectedPlan.upfrontSavingsNetto, 14304);
  assert.equal(proUpfront.selectedPlan.maxRolloverUnits, 12); // 30% of 40
  assert.equal(proUpfront.selectedPlan.rolloverUnits, 12); // 30 unused capped at 12

  // Agency with urgent 6h (+6000 -> base 23 900) and pilot_3m (+20% -> 28 680/mies., credit 3 * 23900 * 0.2 = 14 340)
  const agencyPilot = calculateSubscription({
    planId: 'agency',
    contractType: 'pilot_3m',
    brandsCount: 5,
    urgent6h: true,
    units: { postBanner: 20 }
  });
  assert.equal(agencyPilot.selectedPlan.urgent6hFee, 6000);
  assert.equal(agencyPilot.selectedPlan.adjustedMonthlyRecurring, 28680);
  assert.equal(agencyPilot.selectedPlan.pilotConversionCreditNetto, 14340);
  assert.equal(agencyPilot.totals.contractNetto, 86040);
});

test('subscription website discounts (annual vs pilot), Pro extra diff scans and out-of-pool items', () => {
  // Pro annual + Standard website (23 000 * 0.6 = 13 800) + 1 extra diff scan (5 500) + 1 out-of-pool Compact (16 500)
  const proAnnualWeb = calculateSubscription({
    planId: 'pro',
    contractType: 'annual_monthly',
    brandsCount: 2,
    units: { postBanner: 20 },
    websiteAuditPackage: 'standard',
    extraDiffScans: 1,
    outOfPoolCompact: 1
  });
  assert.equal(proAnnualWeb.websiteDiscountPct, 0.40);
  assert.equal(proAnnualWeb.totals.oneOffExtrasNetto, 13800 + 5500 + 16500);

  // Starter pilot + Compact website -> no 30% discount in pilot
  const starterPilotWeb = calculateSubscription({
    planId: 'starter',
    contractType: 'pilot_3m',
    brandsCount: 1,
    units: { postBanner: 4 },
    websiteAuditPackage: 'compact'
  });
  assert.equal(starterPilotWeb.websiteDiscountPct, 0);
  assert.equal(starterPilotWeb.totals.oneOffExtrasNetto, 16500);

  // Agency pilot + Compact website -> 25% discount applies
  const agencyPilotWeb = calculateSubscription({
    planId: 'agency',
    contractType: 'pilot_3m',
    brandsCount: 4,
    units: { postBanner: 10 },
    websiteAuditPackage: 'compact'
  });
  assert.equal(agencyPilotWeb.websiteDiscountPct, 0.25);
  assert.equal(agencyPilotWeb.totals.oneOffExtrasNetto, 12375);
});

test('formatQuoteText renders Polish summary with client metadata', () => {
  const res = calculateOneOff({ mode: 'manual', packageId: 'przeglad' });
  const text = formatQuoteText(res, {
    clientName: 'Firma Testowa Sp. z o.o.',
    projectName: 'Kampania Wiosna',
    contactPerson: 'Jan Nowak'
  });
  assert.match(text, /Firma Testowa Sp\. z o\.o\./);
  assert.match(text, /Audyt materiału przed publikacją/);
  assert.match(text, /6\s?900 zł/);
  assert.match(text, /Agnieszka Orłowska/);
  assert.equal(OFFER_DATA.EXCLUSIONS.length, 4);
});
