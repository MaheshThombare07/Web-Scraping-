import { join, dirname } from 'path';
import { fileURLToPath } from 'url';
import { createPage, closeBrowser, safeNavigate } from './helpers/browser.js';
import {
  extractField,
  extractCardName,
  extractBankFromUrl,
  extractCategoryRewards,
} from './helpers/extractors.js';
import { writeExcel } from './helpers/excelWriter.js';
import { links } from './links.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
const OUTPUT_PATH = join(__dirname, 'output', 'cards_output.xlsx');

/* ================================================================== */
/*  Readable column headers                                            */
/* ================================================================== */
export const HEADER_MAP = {
  card_name:             'Card Name',
  bank:                  'Bank',
  network:               'Network',
  types:                 'Card Type',
  cardLevel:             'Card Level',
  material:              'Material',
  application:           'Application',
  bestFor:               'Best For',
  rating:                'Rating',

  joiningFee:            'Joining Fee',
  annualFee:             'Annual Fee',
  annualFeeGST:          'Annual Fee + GST',
  annualFeeWaiver:       'Annual Fee Waiver',
  minIncome:             'Minimum Income',
  minCreditScore:        'Min Credit Score',
  employment:            'Employment Type',
  minAge:                'Min Age',
  maxAge:                'Max Age',

  welcomePoints:         'Welcome Points',
  welcomeBenefit:        'Welcome Benefit',
  renewalPoints:         'Renewal Points',
  milestoneBenefit:      'Milestone Benefit',

  baseEarnRate:          'Base Earn Rate',
  baseReturnPct:         'Base Return %',
  maxReturnPct:          'Max Return %',
  separateOnlineOffline: 'Online/Offline Rates',
  upiRewards:            'UPI Rewards',
  maxBillViaPts:         'Max Bill via Points',

  accelCap:              'Acceleration Cap',
  emiRewards:            'EMI Rewards',
  railwayCharge:         'Railway Surcharge',
  rentCharge:            'Rent Charge',

  redemptionFlightsCap:  'Flight Redemption Cap',
  redemptionCashbackCap: 'Cashback Redemption Cap',
  redemptionOverallCap:  'Overall Redemption Cap',
  redemptionCharges:     'Redemption Charges',
  pointsExpiry:          'Points Expiry',

  transferPartners11:    '1:1 Transfer Partners',
  transferPartners05:    '0.5:1 Transfer Partners',
  hotelPartners:         'Hotel Partners',
  totalPartners:         'Total Partners',

  loungeD:               'Domestic Lounge',
  loungeDGuest:          'Domestic Lounge Guest',
  loungeI:               'International Lounge',
  loungeIGuest:          'Intl Lounge Guest',
  forexMarkup:           'Forex Markup',
  forexGVP:              'Forex GVP',

  golf:                  'Golf',
  golfCoaching:          'Golf Coaching',
  greenFeeWaiver:        'Green Fee Waiver',
  movieOffer:            'Movie Offer',
  diningProgram:         'Dining Program',
  concierge:             'Concierge',
  ottBenefit:            'OTT Benefit',

  marriottPartnership:   'Marriott Partnership',
  itcPartnership:        'ITC Partnership',
  tajPartnership:        'Taj Partnership',
  accorPartnership:      'Accor Partnership',

  airAccident:           'Air Accident Insurance',
  overseasHospital:      'Overseas Hospital Cover',
  creditShield:          'Credit Shield',
  zeroLiability:         'Zero Liability',
  roadside:              'Roadside Assistance',

  addOnCard:             'Add-on Card',
  addOnLounge:           'Add-on Lounge',
  cashWithdrawLimit:     'Cash Withdrawal Limit',
  interestFreePeriod:    'Interest Free Period',
  contactless:           'Contactless',
  mobileApp:             'Mobile App',

  interestRate:          'Interest Rate',
  cashWithdrawFee:       'Cash Withdrawal Fee',
  overLimitFee:          'Overlimit Fee',
  latePaymentFee:        'Late Payment Fee',
  railwaySurcharge:      'Railway Surcharge',
  rentFee:               'Rent Fee',
  cardReissue:           'Card Reissue Fee',

  special:               'Special Features',
};

/* ================================================================== */
/*  Strategy aliases                                                   */
/*   T = tableRow   D = dtPair   A = adjacentSibling                   */
/*   F = featureList   S = sectionSearch   X = textSearch              */
/* ================================================================== */
const T = 'tableRow', D = 'dtPair', A = 'adjacentSibling';
const F = 'featureList', S = 'sectionSearch', X = 'textSearch';

/* ------------------------------------------------------------------ */
/*  Field configuration                                                */
/* ------------------------------------------------------------------ */
const fieldConfigs = {

  /* ---- basic info ---- */
  network:       { labels: ['Card Network', 'Network', 'Card Scheme', 'Scheme'],
                   type: 'text',     strategies: [T, A, S], sectionKeywords: 'Features' },
  types:         { labels: ['Card Type', 'Type', 'Product Type'],
                   type: 'text',     strategies: [T, A, S], sectionKeywords: 'Features' },
  cardLevel:     { labels: ['Card Level', 'Level', 'Tier', 'Card Tier', 'Platinum', 'Infinite'],
                   type: 'text',     strategies: [T, A, S], sectionKeywords: 'Features' },
  material:      { labels: ['Card Material', 'Material', 'Card Make', 'Metal'],
                   type: 'text',     strategies: [T, S], sectionKeywords: 'Features' },
  application:   { labels: ['How to Apply', 'Application', 'Apply Process'],
                   type: 'text',     strategies: [X] },
  bestFor:       { labels: ['Best For', 'Best for', 'Ideal for', 'Recommended for'],
                   type: 'text',     strategies: [X] },
  rating:        { labels: ['Rating', 'Card Rating', 'Review Rating'],
                   type: 'text',     strategies: [T, X] },

  /* ---- fees (table + label pairs) ---- */
  joiningFee:    { labels: ['Joining Fee', 'Joining fee', 'Joining Fees', 'Joining Membership Fee'],
                   type: 'currency', strategies: [T, A, X] },
  annualFee:     { labels: ['Annual Fee', 'Annual fee', 'Annual Fees', 'Membership Fee', 'Renewal Fee'],
                   type: 'currency', strategies: [T, A, X] },
  annualFeeGST:  { labels: ['Annual Fee + GST', 'GST on Annual Fee', 'Annual Fee incl. GST'],
                   type: 'currency', strategies: [T] },
  annualFeeWaiver:{labels: ['Annual Fee Waiver', 'Fee Waiver', 'Annual fee reversal', 'Waiver on Annual Fee'],
                   type: 'text',     strategies: [T, A, S], sectionKeywords: 'Fee' },

  /* ---- eligibility (under Eligibility section) ---- */
  minIncome:     { labels: ['Minimum Income', 'Min Income', 'Income Required', 'Annual Income', 'net income'],
                   type: 'currency', strategies: [T, S, A], sectionKeywords: 'Eligibility' },
  minCreditScore:{ labels: ['CIBIL Score', 'Credit Score Required', 'Minimum CIBIL', 'Min Credit Score'],
                   type: 'number',   strategies: [T, S], sectionKeywords: 'Eligibility' },
  employment:    { labels: ['Employment Type', 'Employment', 'Employment Status'],
                   type: 'text',     strategies: [T, S], sectionKeywords: 'Eligibility' },
  minAge:        { labels: ['Minimum Age', 'Min Age', 'Min. Age', 'Age Requirement', '18'],
                   type: 'number',   strategies: [T, S, X], sectionKeywords: 'Eligibility' },
  maxAge:        { labels: ['Maximum Age', 'Max Age', 'Max. Age', '70'],
                   type: 'number',   strategies: [T, S, X], sectionKeywords: 'Eligibility' },

  /* ---- welcome / renewal ---- */
  welcomePoints: { labels: ['Welcome Points', 'Welcome Bonus Points', 'Welcome Benefit Points', 'Joining Points'],
                   type: 'number',   strategies: [T, A, F], sectionKeywords: ['Welcome', 'Joining', 'Benefit'] },
  welcomeBenefit:{ labels: ['Welcome Benefit', 'Welcome Offer', 'Welcome Gift', 'Complimentary', 'Joining Benefit'],
                   type: 'text',     strategies: [T, A, F, X], sectionKeywords: ['Welcome', 'Joining', 'Complimentary'] },
  renewalPoints: { labels: ['Renewal Points', 'Renewal Bonus Points', 'Annual Renewal Benefit'],
                   type: 'number',   strategies: [T, F], sectionKeywords: ['Renewal', 'Annual'] },
  milestoneBenefit:{labels:['Milestone Benefit', 'Milestone Reward', 'Spend Milestone', 'Milestone'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Milestone', 'Spend'] },

  /* ---- earn rates ---- */
  baseEarnRate:  { labels: ['Base Reward Rate', 'Base Earn Rate', 'Earn Rate', 'Reward Rate', 'Base Earning Rate', 'Maharaja Points'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Reward', 'Earn', 'Maharaja'] },
  baseReturnPct: { labels: ['Base Return', 'Base Return %', 'Base Reward %', 'Reward Value'],
                   type: 'percentage', strategies: [T, F], sectionKeywords: ['Reward', 'Return'] },
  maxReturnPct:  { labels: ['Max Return', 'Maximum Return %', 'Maximum Reward %', 'Best Return'],
                   type: 'percentage', strategies: [T, F], sectionKeywords: ['Reward', 'Return'] },
  separateOnlineOffline:{labels:['Online Offline Rate', 'Online vs Offline', 'Separate Online Offline', 'Online Offline Reward'],
                   type: 'text',     strategies: [T, A] },
  upiRewards:    { labels: ['UPI Rewards', 'UPI Reward Rate', 'Rewards on UPI'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['UPI', 'Reward'] },
  maxBillViaPts: { labels: ['Maximum Bill via Points', 'Max Bill via Points', 'Bill Payment via Points'],
                   type: 'text',     strategies: [T, A] },

  /* ---- caps & surcharges ---- */
  accelCap:      { labels: ['Acceleration Cap', 'Accel Cap', 'Accelerated Reward Cap', 'Cap on Accelerated Rewards'],
                   type: 'text',     strategies: [T, A] },
  emiRewards:    { labels: ['EMI Rewards', 'EMI Reward Rate', 'Rewards on EMI'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['EMI', 'Convert'] },
  railwayCharge: { labels: ['Railway Surcharge', 'Surcharge on Railway Tickets', 'Railway Ticket Surcharge', 'Railway Fee'],
                   type: 'currency', strategies: [T] },
  rentCharge:    { labels: ['Rent Transaction Fee', 'Rent Payment Fee', 'Rent Surcharge', 'Rent Charge'],
                   type: 'text',     strategies: [T, A] },

  /* ---- redemption ---- */
  redemptionFlightsCap:{labels:['Flight Redemption Cap', 'Flights Redemption Cap', 'Flight Reward Cap'],
                   type: 'text',     strategies: [T, A] },
  redemptionCashbackCap:{labels:['Cashback Redemption Cap', 'Redemption Cashback Cap'],
                   type: 'text',     strategies: [T] },
  redemptionOverallCap:{labels:['Overall Redemption Cap', 'Redemption Overall Cap', 'Maximum Redemption'],
                   type: 'text',     strategies: [T, A] },
  redemptionCharges:{labels:['Reward Redemption Fee', 'Redemption Charges', 'Redemption Fee', 'Redemption Processing Fee'],
                   type: 'text',     strategies: [T, A] },
  pointsExpiry:  { labels: ['Points Expiry', 'Reward Points Expiry', 'Point Expiry'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Point', 'Expiry'] },

  /* ---- transfer partners ---- */
  transferPartners11:{labels:['1:1 Transfer Partner', '1:1 Transfer', 'Airline Transfer 1:1'],
                   type: 'text',     strategies: [T, A] },
  transferPartners05:{labels:['0.5 Transfer Partner', '0.5:1 Transfer', '0.5 Transfer'],
                   type: 'text',     strategies: [T, A] },
  hotelPartners: { labels: ['Hotel Transfer', 'Hotel Partner', 'Hotel Loyalty', 'Hotel Reward'],
                   type: 'text',     strategies: [T, A] },
  totalPartners: { labels: ['Total Transfer Partners', 'Total Partners', 'Number of Partners'],
                   type: 'number',   strategies: [T] },

  /* ---- lounge ---- */
  loungeD:       { labels: ['Domestic Lounge', 'Lounge Access Domestic', 'Domestic Lounge Access', 'lounge access at select airport', 'Complimentary lounge access'],
                   type: 'number',   strategies: [T, A, F, S, X], sectionKeywords: ['Lounge', 'Lifestyle', 'Airport'] },
  loungeDGuest:  { labels: ['Domestic Lounge Guest', 'Domestic Guest', 'Guest Domestic'],
                   type: 'text',     strategies: [T] },
  loungeI:       { labels: ['International Lounge', 'Lounge Access International', 'International Lounge Access', 'Lounge (International)'],
                   type: 'number',   strategies: [T, A, F], sectionKeywords: ['Lounge', 'International'] },
  loungeIGuest:  { labels: ['International Lounge Guest', 'International Guest', 'Guest International'],
                   type: 'text',     strategies: [T] },

  /* ---- forex ---- */
  forexMarkup:   { labels: ['Foreign Currency Transaction Fee', 'Forex Markup', 'Foreign Currency Markup', 'International Transaction Fee', 'Forex Charge'],
                   type: 'percentage', strategies: [T, A, X] },
  forexGVP:      { labels: ['Global Value Program', 'Forex GVP', 'Global Value'],
                   type: 'text',     strategies: [T] },

  /* ---- lifestyle (under Features & Benefits) ---- */
  golf:          { labels: ['Golf Benefit', 'Golf Access', 'Golf', 'Golf Course'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Feature', 'Benefit', 'Lifestyle', 'Golf'] },
  golfCoaching:  { labels: ['Golf Coaching', 'Golf Lesson', 'Golf Training'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Feature', 'Benefit', 'Golf'] },
  greenFeeWaiver:{ labels: ['Green Fee Waiver', 'Green Fee', 'Golf Green Fee'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Feature', 'Benefit', 'Golf'] },
  movieOffer:    { labels: ['Movie Offer', 'Movie Benefit', 'Movie Discount', 'Movie', 'BookMyShow', 'Cinema'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Feature', 'Benefit', 'Movie', 'Entertainment'] },
  diningProgram: { labels: ['Dining Program', 'Dining Benefit', 'Dining Discount', 'Dining', 'Food', 'Restaurant', 'Swiggy', 'Wednesday Delight'],
                   type: 'text',     strategies: [T, A, F, S, X], sectionKeywords: ['Feature', 'Benefit', 'Dining', 'Wednesday', 'Food'] },
  concierge:     { labels: ['Concierge Service', 'Concierge', 'Personal Concierge'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Feature', 'Benefit', 'Concierge'] },
  ottBenefit:    { labels: ['OTT Benefit', 'OTT Subscription', 'OTT', 'Entertainment', 'Netflix', 'Prime', 'Hotstar', 'Sony LIV'],
                   type: 'text',     strategies: [T, A, F, S, X], sectionKeywords: ['Feature', 'Benefit', 'OTT', 'Entertainment', 'Wednesday'] },

  /* ---- hotel partnerships ---- */
  marriottPartnership:{labels:['Marriott Partnership', 'Marriott Bonvoy', 'Marriott'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Hotel', 'Partner'] },
  itcPartnership:{ labels: ['ITC Hotels', 'ITC Culinary', 'ITC Partnership', 'ITC'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Hotel', 'Partner'] },
  tajPartnership:{ labels: ['Taj Hotels', 'Taj Partnership', 'Taj InnerCircle', 'Taj'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Hotel', 'Partner'] },
  accorPartnership:{labels:['Accor Hotels', 'Accor Partnership', 'Accor', 'ALL Accor'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Hotel', 'Partner'] },

  /* ---- insurance ---- */
  airAccident:   { labels: ['Air Accident Insurance', 'Air Accident', 'Flight Insurance', 'Air Travel Insurance'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Insurance', 'Benefit'] },
  overseasHospital:{labels:['Overseas Hospital Cash', 'Hospital Cash', 'Hospitalization', 'Medical Insurance', 'Cover upto USD'],
                   type: 'text',     strategies: [T, A, F, S], sectionKeywords: ['Insurance', 'Cover'] },
  creditShield:  { labels: ['Credit Shield Insurance', 'Credit Shield', 'Payment Protection', 'Credit Protection'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Insurance', 'Protection'] },
  zeroLiability: { labels: ['Zero Liability Protection', 'Zero Liability', 'Fraud Liability', 'Liability Protection'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Insurance', 'Protection', 'Liability'] },
  roadside:      { labels: ['Roadside Assistance', 'Roadside', 'Road Assist'],
                   type: 'text',     strategies: [T, F], sectionKeywords: ['Roadside', 'Assistance'] },

  /* ---- card features ---- */
  addOnCard:     { labels: ['Add-on Card', 'Add on Card', 'Addon Card', 'Supplementary Card'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Feature', 'Card'] },
  addOnLounge:   { labels: ['Add-on Lounge Access', 'Addon Lounge', 'Supplementary Lounge Access'],
                   type: 'text',     strategies: [T] },
  cashWithdrawLimit:{labels:['Cash Withdrawal Limit', 'Cash Advance Limit', 'Cash Limit'],
                   type: 'currency', strategies: [T] },
  interestFreePeriod:{labels:['Interest Free Period', 'Interest-free Period', 'Free Credit Period', 'Grace Period'],
                   type: 'text',     strategies: [T] },
  contactless:   { labels: ['Contactless Payment', 'Contactless', 'Tap and Pay', 'Tap & Pay'],
                   type: 'text',     strategies: [T, A, F], sectionKeywords: ['Feature', 'Payment'] },
  mobileApp:     { labels: ['Mobile App', 'Mobile Banking', 'Mobile App Access'],
                   type: 'text',     strategies: [T, A, F, X], sectionKeywords: ['Mobile', 'App'] },

  /* ---- charges ---- */
  interestRate:  { labels: ['Finance Charges', 'Interest Rate', 'Purchase Interest Rate', 'Rate of Interest', 'Retail Interest'],
                   type: 'percentage', strategies: [T] },
  cashWithdrawFee:{labels:['Cash Withdrawal Fee', 'Cash Advance Fee', 'Cash Withdrawal Charges'],
                   type: 'text',     strategies: [T] },
  overLimitFee:  { labels: ['Over Limit Penalty', 'Overlimit Fee', 'Over Limit Fee', 'Overlimit Charge'],
                   type: 'number',   strategies: [T] },
  latePaymentFee:{ labels: ['Late Payment Fee', 'Late Fee', 'Late Payment Charge', 'OverDue Penalty', 'Late Payment Penalty'],
                   type: 'currency', strategies: [T, A] },
  railwaySurcharge:{labels:['Surcharge on Railway Tickets', 'Railway Surcharge', 'Railway Ticket Fee'],
                   type: 'text',     strategies: [T] },
  rentFee:       { labels: ['Rent Transaction Fee', 'Rent Payment Fee', 'Rent Surcharge', 'Rental Transaction Fee'],
                   type: 'text',     strategies: [T] },
  cardReissue:   { labels: ['Card Replacement', 'Card Reissue', 'Reissue Fee', 'Card Reissuance'],
                   type: 'text',     strategies: [T] },

  /* ---- special ---- */
  special:       { labels: ['Special Feature', 'Special Benefit', 'Special Offer', 'Unique Feature'],
                   type: 'text',     strategies: [X] },
};

/* ------------------------------------------------------------------ */
/*  Ordered list of field keys                                         */
/* ------------------------------------------------------------------ */
export const FIELD_ORDER = [
  'card_name', 'bank', 'network', 'types', 'cardLevel', 'material',
  'application', 'bestFor', 'rating',

  'joiningFee', 'annualFee', 'annualFeeGST', 'annualFeeWaiver',
  'minIncome', 'minCreditScore', 'employment', 'minAge', 'maxAge',

  'welcomePoints', 'welcomeBenefit', 'renewalPoints', 'milestoneBenefit',

  'baseEarnRate', 'baseReturnPct', 'maxReturnPct',
  'separateOnlineOffline', 'upiRewards', 'maxBillViaPts',

  'accelCap', 'emiRewards', 'railwayCharge', 'rentCharge',

  'redemptionFlightsCap', 'redemptionCashbackCap', 'redemptionOverallCap',
  'redemptionCharges', 'pointsExpiry',

  'transferPartners11', 'transferPartners05', 'hotelPartners', 'totalPartners',

  'loungeD', 'loungeDGuest', 'loungeI', 'loungeIGuest',
  'forexMarkup', 'forexGVP',

  'golf', 'golfCoaching', 'greenFeeWaiver', 'movieOffer',
  'diningProgram', 'concierge', 'ottBenefit',

  'marriottPartnership', 'itcPartnership', 'tajPartnership', 'accorPartnership',

  'airAccident', 'overseasHospital', 'creditShield', 'zeroLiability', 'roadside',

  'addOnCard', 'addOnLounge', 'cashWithdrawLimit', 'interestFreePeriod',
  'contactless', 'mobileApp',

  'interestRate', 'cashWithdrawFee', 'overLimitFee', 'latePaymentFee',
  'railwaySurcharge', 'rentFee', 'cardReissue',

  'special',
];

/* ------------------------------------------------------------------ */
/*  scrapeCard                                                         */
/* ------------------------------------------------------------------ */
async function scrapeCard(page, url) {
  const cardData = {};
  const categoryRewards = [];

  try {
    const name = await extractCardName(page);
    cardData.card_name = name;
    console.log(`  Card name: ${name}`);

    cardData.bank = extractBankFromUrl(url);
    console.log(`  Bank: ${cardData.bank}`);

    const fieldKeys = FIELD_ORDER.filter(k => k !== 'card_name' && k !== 'bank');

    for (const key of fieldKeys) {
      const config = fieldConfigs[key];
      if (!config) { cardData[key] = null; continue; }
      try {
        cardData[key] = await extractField(page, config);
      } catch {
        cardData[key] = null;
      }
    }

    const raw = await extractCategoryRewards(page);
    if (Array.isArray(raw) && raw.length > 0) {
      for (const item of raw) {
        categoryRewards.push({
          card_name: cardData.card_name,
          category: item.category,
          reward_rate: item.rate,
          reward_type: null,
          cap: null,
          extra_benefit: null,
          notes: null,
        });
      }
    }
  } catch (err) {
    console.error(`  [ERROR] scraping card: ${err.message}`);
  }

  return { cardData, categoryRewards };
}

/* ------------------------------------------------------------------ */
/*  main                                                               */
/* ------------------------------------------------------------------ */
async function main() {
  console.log('=== Card Scraper ===\n');

  if (!links || links.length === 0) {
    console.log('No URLs found in links.js. Add URLs and try again.');
    await closeBrowser();
    return;
  }

  const allCards = [];
  const allCategoryRewards = [];

  for (let i = 0; i < links.length; i++) {
    const url = links[i];
    console.log(`[${i + 1}/${links.length}] ${url}`);

    const page = await createPage();
    const ok = await safeNavigate(page, url);

    if (!ok) {
      console.log('  Skipping — could not load page.\n');
      const emptyCard = {};
      FIELD_ORDER.forEach(k => { emptyCard[k] = null; });
      emptyCard.card_name = url;
      emptyCard.bank = extractBankFromUrl(url);
      allCards.push(emptyCard);
      await page.close();
      continue;
    }

    const { cardData, categoryRewards } = await scrapeCard(page, url);
    allCards.push(cardData);
    allCategoryRewards.push(...categoryRewards);

    await page.close();
    console.log('');
  }

  console.log(`Scraped ${allCards.length} card(s).\n`);

  await writeExcel(allCards, allCategoryRewards, OUTPUT_PATH, FIELD_ORDER, HEADER_MAP);

  await closeBrowser();
  console.log('Done.');
}

main().catch(async (err) => {
  console.error('Fatal error:', err);
  await closeBrowser();
});
