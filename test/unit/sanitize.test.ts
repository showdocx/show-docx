import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { describe, it } from 'mocha';
import {
  STRICT_PURIFY_POLICY,
  createPurifyConfig,
  isExternalLink,
  neutralizeLinks,
  sanitizeVmlStyle,
  withoutExternalCssUrls,
} from '../../webview-src/sanitize';

describe('CSS and VML sanitization (O3)', () => {
  it('strips external url(), @import, src(), and image-set() including comment and backslash-escape bypasses', () => {
    const css = [
      '@import "https://evil.example/a.css";',
      '@/**/import url("https://evil.example/b.css");',
      '@\\69mport "https://evil.example/c.css";',
      '.a { background: u/**/rl(https://evil.example/1.png); }',
      '.b { background: \\75rl("https://evil.example/2.png"); }',
      '.c { background: \\75 rl(https://evil.example/3.png); }',
      '.d { background: u\\72l(\\68ttps://evil.example/4.png); }',
      '.e { background: url(/*comment*/"https://evil.example/5.png"); }',
      '.f { background: image-set("https://evil.example/6.png" 1x); }',
      '.g { background: -webkit-image-set("https://evil.example/7.png" 1x); }',
      '.h { background: src("https://evil.example/8.png"); }',
      '.safe-ref { clip-path: url(#clip-0); }',
      '.safe-img { background: url("data:image/png;base64,iVBORw0KGgo="); }',
      '@font-face { font-family: "evil;}#app{opacity:0}/*"; src: url("data:font/woff2;base64,AA=="); }',
    ].join('\n');

    const cleaned = withoutExternalCssUrls(css);

    assert.ok(!/evil\.example/i.test(cleaned), `expected no external URLs, got:\n${cleaned}`);
    assert.ok(!/@import/i.test(cleaned));
    assert.ok(!/image-set|src\(/i.test(cleaned));
    assert.ok(cleaned.includes('url(#clip-0)'));
    assert.ok(cleaned.includes('url("data:image/png;base64,iVBORw0KGgo=")'));
    assert.ok(cleaned.includes('url("data:font/woff2;base64,AA==")'));
    // Literal /* inside quoted font-family strings must stay intact.
    assert.ok(cleaned.includes('"evil;}#app{opacity:0}/*"'));
  });

  it('rejects unclosed or trailing-modifier url() constructs', () => {
    assert.equal(withoutExternalCssUrls('a{b:url("https://evil.example/a)b")}'), 'a{b:none}');
    assert.equal(withoutExternalCssUrls('a{b:url("data:image/png;base64,AA==" cross-origin)}'), 'a{b:none}');
    assert.equal(withoutExternalCssUrls('a{b:url(data:image/png;base64,AA=='), 'a{b:none');
  });

  it('keeps only safe geometric VML inline styles and drops UI-spoofing declarations', () => {
    const hostile = [
      'position: fixed',
      'inset: 0',
      'z-index: 2147483647',
      'width: 100vw',
      'height: 100vh',
      'background: url(https://evil.example/bg.png)',
      'pointer-events: all',
      'top: 999999px',
      'left: 12pt !important',
      'margin: 4pt 8pt',
      'display: inline-block',
      'opacity: 0.5',
    ].join('; ');

    const safe = sanitizeVmlStyle(hostile);
    assert.ok(!/fixed|inset|z-index|100vw|100vh|evil\.example|pointer-events|999999|!important/i.test(safe));
    assert.equal(safe, 'left: 12pt; margin: 4pt 8pt; display: inline-block; opacity: 0.5');

    assert.equal(
      sanitizeVmlStyle('position: absolute; width: 120pt; height: 60pt; left: 10pt; top: 20pt'),
      'position: absolute; width: 120pt; height: 60pt; left: 10pt; top: 20pt',
    );
    assert.equal(
      sanitizeVmlStyle('p/**/osition: \\66ixed; \\7a-index: 9999; width: 10pt'),
      'width: 10pt',
    );
  });

  it('keeps layout containment on .visual-container without swallowing zoomed horizontal overflow', () => {
    const cssPath = path.join(process.cwd(), 'webview-src', 'styles.css');
    const css = readFileSync(cssPath, 'utf8');
    const visualRule = /\.visual-container\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';

    assert.match(visualRule, /\bcontain\s*:\s*[^;]*\blayout\b[^;]*\bstyle\b/);
    assert.match(visualRule, /\bisolation\s*:\s*isolate\b/);
    // Without fit-content + min-width: 100%, contain: layout converts wide
    // zoomed pages into ink overflow instead of scrollable overflow.
    assert.match(visualRule, /\bmin-width\s*:\s*100%/);
    assert.match(visualRule, /\bwidth\s*:\s*fit-content\b/);
  });
});

describe('Unified strict DOMPurify policy (D1) and hyperlink neutralization/preview (O26)', () => {
  it('shares the same strict forbidden tags, forbidden attributes, and URI allowlist across Text and Visual modes', () => {
    const textConfig = createPurifyConfig('text');
    const visualConfig = createPurifyConfig('visual');

    assert.deepEqual(textConfig.FORBID_TAGS, STRICT_PURIFY_POLICY.FORBID_TAGS);
    assert.deepEqual(visualConfig.FORBID_TAGS, STRICT_PURIFY_POLICY.FORBID_TAGS);
    assert.deepEqual(textConfig.FORBID_ATTR, STRICT_PURIFY_POLICY.FORBID_ATTR);
    assert.deepEqual(visualConfig.FORBID_ATTR, STRICT_PURIFY_POLICY.FORBID_ATTR);
    assert.equal(textConfig.ALLOWED_URI_REGEXP, visualConfig.ALLOWED_URI_REGEXP);

    const uriRe = textConfig.ALLOWED_URI_REGEXP;
    for (const allowed of [
      '#bookmark',
      'https://example.com/spec',
      'http://example.com/',
      'mailto:team@example.com',
      'data:image/png;base64,iVBORw0KGgo=',
    ]) {
      assert.equal(uriRe.test(allowed), true, `expected ${allowed} to be allowed`);
    }
    for (const blocked of [
      'tel:+15551234567',
      'ftp://files.example.com/report.docx',
      'sms:+15551234567',
      'javascript:alert(1)',
      'file:///etc/passwd',
      'vscode://file/c:/secret.txt',
      'data:text/html;base64,PHNjcmlwdD4=',
    ]) {
      assert.equal(uriRe.test(blocked), false, `expected ${blocked} to be rejected`);
    }
  });

  it('neutralizes disallowed link schemes and assigns title URL previews to external links without overwriting existing titles', () => {
    const makeAnchor = (attrs: Record<string, string>) => {
      const map = new Map(Object.entries(attrs));
      return {
        getAttribute: (name: string) => map.get(name) ?? null,
        setAttribute: (name: string, value: string) => { map.set(name, value); },
        removeAttribute: (name: string) => { map.delete(name); },
      };
    };

    const web = makeAnchor({ href: 'https://example.com/spec' });
    const webWithTitle = makeAnchor({ href: 'https://example.com/docs', title: 'Specification' });
    const mail = makeAnchor({ href: 'mailto:team@example.com' });
    const fragment = makeAnchor({ href: '#section-2' });
    const tel = makeAnchor({ href: 'tel:+15551234567' });
    const ftp = makeAnchor({ href: 'ftp://example.com/file' });
    const sms = makeAnchor({ href: 'sms:+15551234567' });
    const dataHref = makeAnchor({ href: 'data:image/png;base64,AA==' });
    const svgBad = makeAnchor({ 'xlink:href': 'vscode://file/c:/secret' });

    const container = {
      querySelectorAll: () => [web, webWithTitle, mail, fragment, tel, ftp, sms, dataHref, svgBad],
    } as unknown as Element;

    neutralizeLinks(container);

    assert.equal(web.getAttribute('href'), 'https://example.com/spec');
    assert.equal(web.getAttribute('title'), 'https://example.com/spec');
    assert.equal(webWithTitle.getAttribute('title'), 'Specification');
    assert.equal(mail.getAttribute('title'), 'mailto:team@example.com');
    assert.equal(fragment.getAttribute('href'), '#section-2');
    assert.equal(fragment.getAttribute('title'), null);
    for (const removed of [tel, ftp, sms, dataHref, svgBad]) {
      assert.equal(removed.getAttribute('href'), null);
      assert.equal(removed.getAttribute('xlink:href'), null);
      assert.equal(removed.getAttribute('title'), null);
    }
    assert.equal(isExternalLink('https://example.com'), true);
    assert.equal(isExternalLink('tel:+1555'), false);
  });
});
