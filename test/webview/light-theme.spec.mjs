import { expect, test } from '@playwright/test';
import { routeHostDetails } from './hostDetails.mjs';

// Every control here is a transparent button over a theme surface, so its
// contrast comes from the surface it inherits rather than a background of its
// own. Light themes are where that used to fail: Light+ paints
// button-secondaryForeground pure white, which vanished on the light toolbar.
const CONTRAST_TARGETS = [
  { selector: '#mode-text', label: 'toolbar text button', minimum: 4.5 },
  { selector: '#export-pdf-button', label: 'toolbar text button (Print / PDF)', minimum: 4.5 },
  { selector: '#outline-toggle .codicon', label: 'toolbar icon button (outline)', minimum: 3 },
  { selector: '#search-toggle .codicon', label: 'toolbar icon button (search)', minimum: 3 },
  { selector: '#search-input', label: 'search input text', minimum: 4.5 },
  { selector: '#search-count', label: 'search match count', minimum: 4.5 },
  { selector: '#search-prev .codicon', label: 'search icon button (previous)', minimum: 3 },
  { selector: '#search-next .codicon', label: 'search icon button (next)', minimum: 3 },
  { selector: '#search-close .codicon', label: 'search icon button (close)', minimum: 3 },
  { selector: '#outline-close .codicon', label: 'sidebar icon button (close)', minimum: 3 },
];

test.beforeEach(async ({ page }) => {
  await routeHostDetails(page);
});

async function openHarness(page, theme) {
  await page.goto(`/scripts/webview-harness.html?vscodeTheme=${theme}`);
  await expect(page.locator('#file-name')).toHaveText('simple.docx');
  await expect(page.locator('html')).toHaveAttribute('data-vscode-theme', theme);

  // Both surfaces have to be on screen before their buttons can be measured.
  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-sidebar')).toBeVisible();
  await page.locator('#search-toggle').click();
  await expect(page.locator('#search-bar')).toBeVisible();
  // Leave the pointer over the toolbar's padding, not over a hovered button.
  await page.mouse.move(4, 4);
}

async function contrastRatios(page) {
  return page.evaluate((targets) => {
    function parseColor(value) {
      const match = /^rgba?\(([^)]+)\)$/.exec(value.trim());
      if (!match) {
        return { r: 0, g: 0, b: 0, a: 0 };
      }
      const parts = match[1].split(/[,/\s]+/).filter(Boolean).map(Number);
      return { r: parts[0], g: parts[1], b: parts[2], a: parts.length > 3 ? parts[3] : 1 };
    }

    // A transparent control shows whatever its ancestors paint, so walk up
    // until an opaque surface is found and composite the translucent layers
    // in between onto it.
    function effectiveBackground(element) {
      const layers = [];
      for (let node = element; node; node = node.parentElement) {
        const color = parseColor(getComputedStyle(node).backgroundColor);
        if (color.a > 0) {
          layers.push(color);
          if (color.a >= 1) {
            break;
          }
        }
      }
      let base = { r: 255, g: 255, b: 255 };
      for (let index = layers.length - 1; index >= 0; index -= 1) {
        const layer = layers[index];
        base = {
          r: layer.r * layer.a + base.r * (1 - layer.a),
          g: layer.g * layer.a + base.g * (1 - layer.a),
          b: layer.b * layer.a + base.b * (1 - layer.a),
        };
      }
      return base;
    }

    function luminance({ r, g, b }) {
      const channel = (value) => {
        const scaled = value / 255;
        return scaled <= 0.03928 ? scaled / 12.92 : ((scaled + 0.055) / 1.055) ** 2.4;
      };
      return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b);
    }

    function contrast(foreground, background) {
      const first = luminance(foreground);
      const second = luminance(background);
      const lighter = Math.max(first, second);
      const darker = Math.min(first, second);
      return (lighter + 0.05) / (darker + 0.05);
    }

    return targets.map((target) => {
      const element = document.querySelector(target.selector);
      if (!element) {
        return { ...target, ratio: null };
      }
      return {
        ...target,
        ratio: contrast(parseColor(getComputedStyle(element).color), effectiveBackground(element)),
      };
    });
  }, CONTRAST_TARGETS);
}

for (const theme of ['light-plus', 'light-modern', 'dark-plus']) {
  test(`keeps ${theme} toolbar, search and sidebar controls readable`, async ({ page }) => {
    await openHarness(page, theme);
    const results = await contrastRatios(page);

    for (const result of results) {
      expect(result.ratio, `${result.label} has no rendered colour`).not.toBeNull();
      expect(
        result.ratio,
        `${result.label} contrast in ${theme} is ${result.ratio?.toFixed(2)}:1`,
      ).toBeGreaterThanOrEqual(result.minimum);
    }
  });
}

for (const theme of ['light-modern', 'dark-plus']) {
  test(`keeps ${theme} wrapped toolbar and right controls visible and readable at narrow width`, async ({ page }) => {
    await page.setViewportSize({ width: 480, height: 800 });
    await openHarness(page, theme);
    const results = await contrastRatios(page);

    for (const result of results) {
      expect(result.ratio, `${result.label} has no rendered colour`).not.toBeNull();
      expect(
        result.ratio,
        `${result.label} contrast in ${theme} at 480px is ${result.ratio?.toFixed(2)}:1`,
      ).toBeGreaterThanOrEqual(result.minimum);
    }

    for (const selector of ['#export-pdf-button', '#page-theme-button', '#page-indicator', '#fit-button', '#zoom-in']) {
      const box = await page.locator(selector).boundingBox();
      expect(box, `${selector} should be visible at 480px`).not.toBeNull();
      expect(box.width).toBeGreaterThan(0);
      expect(box.x).toBeGreaterThanOrEqual(0);
      expect(box.x + box.width).toBeLessThanOrEqual(480);
    }
  });
}
