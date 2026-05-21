import { chromium } from 'playwright';

let browser = null;

export async function getBrowser() {
  if (!browser) {
    browser = await chromium.launch({ headless: true });
  }
  return browser;
}

export async function createPage() {
  const b = await getBrowser();
  const page = await b.newPage();
  await page.setViewportSize({ width: 1920, height: 1080 });
  return page;
}

export async function closeBrowser() {
  if (browser) {
    await browser.close();
    browser = null;
  }
}

export async function safeNavigate(page, url) {
  try {
    await page.goto(url, { waitUntil: 'networkidle', timeout: 45000 });
    await page.waitForTimeout(2000);
    return true;
  } catch {
    try {
      await page.goto(url, { waitUntil: 'load', timeout: 30000 });
      await page.waitForTimeout(2000);
      return true;
    } catch {
      console.warn(`  [WARN] Failed to load: ${url}`);
      return false;
    }
  }
}
