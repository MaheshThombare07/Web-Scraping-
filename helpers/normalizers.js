export function normalizeCurrency(text) {
  if (!text) return null;
  const cleaned = text
    .replace(/[₹Rs.,\s]/g, '')
    .replace(/\/-.*$/, '')
    .trim();
  const num = parseFloat(cleaned);
  return isNaN(num) ? null : num;
}

export function normalizePercentage(text) {
  if (!text) return null;
  const match = text.match(/[\d]+(?:\.[\d]+)?/);
  if (match) {
    const num = parseFloat(match[0]);
    return isNaN(num) ? null : num;
  }
  return null;
}

export function normalizeNumber(text) {
  if (!text) return null;
  const cleaned = text.replace(/[,%\s]/g, '').trim();
  const match = cleaned.match(/[\d]+(?:\.[\d]+)?/);
  if (match) {
    const num = parseFloat(match[0]);
    return isNaN(num) ? null : num;
  }
  return null;
}

export function normalizeBoolean(text) {
  if (!text) return null;
  const lower = text.toLowerCase().trim();
  if (['yes', 'available', 'provided', 'included', 'applicable', '✓', '✔', '✅'].includes(lower)) return 'Yes';
  if (['no', 'not available', 'na', 'n/a', 'none', '✗'].includes(lower)) return 'No';
  return text.trim();
}

export function normalizeText(text) {
  if (!text) return null;
  return text.replace(/\s+/g, ' ').trim();
}

export function normalizeValue(value, type) {
  if (value === null || value === undefined) return null;
  const str = String(value);
  switch (type) {
    case 'currency': return normalizeCurrency(str);
    case 'percentage': return normalizePercentage(str);
    case 'number': return normalizeNumber(str);
    case 'boolean': return normalizeBoolean(str);
    case 'text': return normalizeText(str);
    default: return normalizeText(str);
  }
}
