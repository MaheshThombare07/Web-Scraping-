import { normalizeValue } from './normalizers.js';

/* ------------------------------------------------------------------ */
/*  Inline helpers injected into every page.evaluate()                 */
/* ------------------------------------------------------------------ */
const INLINE_HELPERS = `
function inNav(el) {
  var cur = el;
  while (cur && cur !== document.body) {
    var t = cur.tagName.toLowerCase();
    var c = (cur.className || '').toLowerCase();
    if (['nav','header','footer'].indexOf(t) !== -1 ||
        c.indexOf('nav-') !== -1 || c.indexOf('navigation') !== -1 ||
        c.indexOf('footer') !== -1 || c.indexOf('sidebar') !== -1 ||
        c.indexOf('breadcrumb') !== -1 || c.indexOf('menu') !== -1 ||
        c.indexOf('related-product') !== -1 || c.indexOf('learning-hub') !== -1 ||
        c.indexOf('get-in-touch') !== -1 ||
        c.indexOf('shareholder') !== -1 || c.indexOf('media-center') !== -1 ||
        c.indexOf('downloads') !== -1 || c.indexOf('other-link') !== -1 ||
        c.indexOf('cookie') !== -1) {
      return true;
    }
    cur = cur.parentElement;
  }
  return false;
}
function mainRoot() {
  return document.querySelector('main') ||
    document.querySelector('[role="main"]') ||
    document.querySelector('article') ||
    document.querySelector('[class*="content"],[class*="main-content"],[class*="page-content"]') ||
    document.querySelector('#content,#main') ||
    document.body;
}
function isNoise(v) {
  if (!v || v.length > 200) return true;
  var l = v.toLowerCase();
  var n = ['click','more','read','learn','faq','login','register','sign in','sign up',
    'subscribe','follow','connect with','get in touch','contact us','about us',
    'terms','privacy','download','share','print','back to','loading','search',
    'quick links','important','note:','disclaimer','savings account','current account',
    'fixed deposit','write to','principal nodal','grievance','complaint','redressal',
    'shareholder','media center'];
  for (var i = 0; i < n.length; i++) { if (l.indexOf(n[i]) !== -1) return true; }
  return false;
}
`;

/* ================================================================== */
/*  STRATEGY 1 – Table row                                             */
/* ================================================================== */
export async function extractByTableRow(page, labels) {
  return await page.evaluate(({ labels, inline }) => {
    eval(inline);
    for (const label of labels) {
      const lc = label.toLowerCase();
      const tables = document.querySelectorAll('table');
      for (const table of tables) {
        if (inNav(table)) continue;
        const rows = table.querySelectorAll('tr');
        for (const row of rows) {
          const cells = row.querySelectorAll('th, td');
          if (cells.length < 2) continue;
          const first = cells[0].textContent.trim().toLowerCase();
          const matchIdx = first.indexOf(lc);
          if (first.startsWith(lc) || (matchIdx !== -1 && matchIdx < 10)) {
            const last = cells[cells.length - 1];
            const val = last.textContent.trim();
            if (val && val !== cells[0].textContent.trim()) return val;
          }
        }
      }
    }
    return null;
  }, { labels, inline: INLINE_HELPERS });
}

/* ================================================================== */
/*  STRATEGY 2 – Definition-list pair                                  */
/* ================================================================== */
export async function extractByDTPair(page, labels) {
  return await page.evaluate(({ labels, inline }) => {
    eval(inline);
    for (const label of labels) {
      const lc = label.toLowerCase();
      const dts = document.querySelectorAll('dt');
      for (const dt of dts) {
        if (inNav(dt)) continue;
        if (dt.textContent.trim().toLowerCase().includes(lc)) {
          let dd = dt.nextElementSibling;
          while (dd && dd.tagName !== 'DD') dd = dd.nextElementSibling;
          if (dd) return dd.textContent.trim();
        }
      }
    }
    return null;
  }, { labels, inline: INLINE_HELPERS });
}

/* ================================================================== */
/*  STRATEGY 3 – Adjacent sibling (content-area-limited)               */
/* ================================================================== */
export async function extractByAdjacentSibling(page, labels) {
  return await page.evaluate(({ labels, inline }) => {
    eval(inline);
    const root = mainRoot();

    function findValue(label) {
      const lc = label.toLowerCase();
      const walker = document.createTreeWalker(
        root, NodeFilter.SHOW_TEXT,
        { acceptNode: n => n.textContent.trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT }
      );
      while (walker.nextNode()) {
        const node = walker.currentNode;
        const nodeText = node.textContent.trim().toLowerCase();
        if (!nodeText.includes(lc)) continue;

        const parent = node.parentElement;
        if (!parent || inNav(parent)) continue;

        const sib = parent.nextElementSibling;
        if (sib) {
          const val = sib.textContent.trim();
          if (val && val !== node.textContent.trim() && !isNoise(val)) return val;
        }

        const parentText = parent.textContent.trim();
        const idx = parentText.toLowerCase().indexOf(lc);
        if (idx !== -1) {
          const after = parentText.substring(idx + label.length).replace(/^[:.\s–\-—>\\/]+/, '').trim();
          if (after && after.length < 60 && !isNoise(after)) return after;
        }

        const gp = parent.parentElement;
        if (gp && !inNav(gp)) {
          const children = Array.from(gp.children);
          const pos = children.indexOf(parent);
          if (pos !== -1 && pos < children.length - 1) {
            const next = children[pos + 1];
            if (next && next.parentElement === gp && !inNav(next)) {
              const val = next.textContent.trim();
              if (!isNoise(val) && val !== node.textContent.trim()) return val;
            }
          }
        }
      }
      return null;
    }

    for (const label of labels) {
      const val = findValue(label);
      if (val) return val;
    }
    return null;
  }, { labels, inline: INLINE_HELPERS });
}

/* ================================================================== */
/*  STRATEGY 4 – Feature list (section-based)                          */
/* ================================================================== */
export async function extractByFeatureList(page, labels, sectionKeywords) {
  return await page.evaluate(({ labels, sectionKeywords, inline }) => {
    eval(inline);
    const root = mainRoot();

    function findSection() {
      const headings = root.querySelectorAll('h1, h2, h3, h4, h5, h6, strong, [class*="title"]');
      for (const h of headings) {
        const hText = h.textContent.trim().toLowerCase();
        if (sectionKeywords.some(k => hText.includes(k.toLowerCase()))) {
          return h.closest('section, div, [class*="section"]') || h.parentElement;
        }
      }
      return null;
    }

    const section = findSection();
    if (!section || inNav(section)) return null;

    for (const label of labels) {
      const lc = label.toLowerCase();
      const items = section.querySelectorAll('li, p, [class*="item"], [class*="feature"]');
      for (const item of items) {
        const itemText = item.textContent.trim().toLowerCase();
        if (itemText.includes(lc) && /\d/.test(itemText)) return item.textContent.trim();
      }
      const subs = section.querySelectorAll('h1, h2, h3, h4, h5, h6, strong, [class*="title"]');
      for (const sub of subs) {
        if (sub.textContent.trim().toLowerCase().includes(lc)) {
          const next = sub.nextElementSibling || sub.closest('li') || sub.parentElement;
          if (next) return next.textContent.trim().substring(0, 200);
        }
      }
    }
    return null;
  }, { labels, sectionKeywords, inline: INLINE_HELPERS });
}

/* ================================================================== */
/*  STRATEGY 5 – Section search (find label within heading section)    */
/* ================================================================== */
export async function extractBySectionSearch(page, label, sectionKeyword) {
  return await page.evaluate(({ label, sectionKeyword, inline }) => {
    eval(inline);
    const root = mainRoot();
    const lc = label.toLowerCase();
    const sk = sectionKeyword.toLowerCase();

    const headings = root.querySelectorAll('h1, h2, h3, h4, h5, h6');
    for (const h of headings) {
      if (!h.textContent.trim().toLowerCase().includes(sk)) continue;
      const section = h.closest('section, div, [class*="section"]') || h.parentElement;
      if (!section || inNav(section)) continue;

      const sectionText = section.textContent;
      const hIdx = sectionText.toLowerCase().indexOf(lc);
      if (hIdx === -1) continue;

      const after = sectionText.substring(hIdx + label.length, hIdx + label.length + 80)
        .replace(/^[:.\s–\-—>]+/, '').trim();

      const firstLine = after.split('\n')[0].trim();
      if (firstLine && firstLine.length < 80 && !isNoise(firstLine)) return firstLine;

      const curMatch = after.match(/[₹]?\s*[\d,]+(?:\.\d+)?/);
      if (curMatch) return curMatch[0];
    }
    return null;
  }, { label, sectionKeyword, inline: INLINE_HELPERS });
}

/* ================================================================== */
/*  STRATEGY 6 – Text search (conservative fallback)                   */
/* ================================================================== */
export async function extractByTextSearch(page, label, valueType) {
  return await page.evaluate(({ label, valueType, inline }) => {
    eval(inline);
    const r = mainRoot();
    const bodyText = r ? r.innerText : document.body.innerText;

    const idx = bodyText.toLowerCase().indexOf(label.toLowerCase());
    if (idx === -1) return null;

    const after = bodyText.substring(idx + label.length, idx + label.length + 70)
      .replace(/^[:.\s–\-—>\\/]+/, '').trim();
    if (!after || isNoise(after)) return null;

    if (valueType === 'currency') {
      const m = after.match(/^₹\s*[\d,]+(?:\.\d+)?/) || after.match(/^Rs\.?\s*[\d,]+(?:\.\d+)?/);
      return m ? m[0] : null;
    }
    if (valueType === 'percentage') {
      const m = after.match(/^[\d,]+(?:\.\d+)?\s*%/) || after.match(/^[\d.]+/);
      return m ? m[0] : null;
    }
    if (valueType === 'number') {
      const m = after.match(/^[\d,]+(?:\.\d+)?/);
      return m ? m[0] : null;
    }

    const firstLine = after.split('\n')[0].trim();
    if (firstLine && firstLine.length < 60 && !isNoise(firstLine)) return firstLine;
    return null;
  }, { label, valueType, inline: INLINE_HELPERS });
}

/* ------------------------------------------------------------------ */
/*  Category rewards                                                   */
/* ------------------------------------------------------------------ */
export async function extractCategoryRewards(page) {
  return await page.evaluate(({ inline }) => {
    eval(inline);
    const results = [];
    const keywords = ['reward', 'earning', 'accelerated', 'spend category'];
    const candidates = document.querySelectorAll(
      'section, div[class*="reward"], div[class*="benefit"], div[class*="feature"], table'
    );
    for (const el of candidates) {
      if (inNav(el)) continue;
      const text = el.textContent.toLowerCase();
      if (!keywords.some(k => text.includes(k))) continue;
      const rows = el.querySelectorAll('tr');
      for (const row of rows) {
        const cells = row.querySelectorAll('th, td');
        if (cells.length < 2) continue;
        const cat = cells[0].textContent.trim();
        const rate = cells[cells.length - 1].textContent.trim();
        const catLower = cat.toLowerCase();
        if (cat.length < 60 && /\d/.test(rate) &&
            !/^\d+$/.test(cat) &&
            !['category', 'spend', 'reward rate', 'transactions'].some(w => catLower.includes(w)) &&
            cat !== '') {
          results.push({ category: cat, rate });
        }
      }
      if (results.length > 0) break;
    }
    return results;
  }, { inline: INLINE_HELPERS });
}

/* ------------------------------------------------------------------ */
/*  Card name – prefer <h1>, then og:title, then <title>               */
/* ------------------------------------------------------------------ */
export async function extractCardName(page) {
  const raw = await page.evaluate(() => {
    const h1 = document.querySelector('h1');
    if (h1) return h1.textContent.trim();
    const og = document.querySelector('meta[property="og:title"]');
    if (og) return og.content;
    return document.title || null;
  });
  if (!raw) return null;
  let cleaned = raw.split('|')[0].split('–')[0].split('—')[0].trim();
  cleaned = cleaned.replace(/Apply\s+(for|online)\s*/i, '').trim();
  return cleaned || raw;
}

/* ------------------------------------------------------------------ */
/*  Bank name from URL                                                 */
/* ------------------------------------------------------------------ */
const BANK_MAP = {
  'axisbank': 'Axis Bank',
  'hdfcbank': 'HDFC Bank',
  'icicibank': 'ICICI Bank',
  'sbicard': 'SBI Card',
  'sbi': 'State Bank of India',
  'kotak': 'Kotak Mahindra Bank',
  'kotakmahindrabank': 'Kotak Mahindra Bank',
  'yesbank': 'Yes Bank',
  'indusind': 'IndusInd Bank',
  'idfcfirstbank': 'IDFC First Bank',
  'idfc': 'IDFC First Bank',
  'aurobindobank': 'AU Small Finance Bank',
  'federalbank': 'Federal Bank',
  'rblbank': 'RBL Bank',
  'standardchartered': 'Standard Chartered',
  'citi': 'Citi Bank',
  'amex': 'American Express',
  'americanexpress': 'American Express',
};

export function extractBankFromUrl(url) {
  try {
    const u = new URL(url);
    const domain = u.hostname.replace('www.', '').split('.')[0].toLowerCase();
    return BANK_MAP[domain] || domain.charAt(0).toUpperCase() + domain.slice(1);
  } catch { return null; }
}

/* ------------------------------------------------------------------ */
/*  extractField – tries strategies in order                           */
/* ------------------------------------------------------------------ */
export async function extractField(page, fieldConfig) {
  const { labels, type, strategies, sectionKeywords } = fieldConfig;
  let value = null;
  const sk = sectionKeywords || 'Features';

  for (const strategy of strategies) {
    try {
      switch (strategy) {
        case 'tableRow':        value = await extractByTableRow(page, labels); break;
        case 'dtPair':          value = await extractByDTPair(page, labels); break;
        case 'adjacentSibling': value = await extractByAdjacentSibling(page, labels); break;
        case 'featureList':     value = await extractByFeatureList(page, labels, sk); break;
        case 'sectionSearch':   value = await extractBySectionSearch(page, labels[0], sk); break;
        case 'textSearch':      value = await extractByTextSearch(page, labels[0], type); break;
        default: break;
      }
    } catch { continue; }

    if (value !== null && value !== undefined) {
      const normalized = normalizeValue(value, type);
      if (normalized !== null) return normalized;
    }
  }
  return null;
}
