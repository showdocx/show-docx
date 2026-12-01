import { strict as assert } from 'node:assert';
import { describe, it } from 'mocha';
import { forNotification } from '../../src/utils/forNotification';

// Mirrors VS Code's linked-text matcher (`[label](target)`) used in notifications.
const VSCODE_LINK_REGEX = /\[([^\]]+)\]\(([^)]+)\)/g;

describe('forNotification', () => {
  it('leaves ordinary filenames unchanged', () => {
    assert.equal(forNotification('Quarterly Report 2026.docx'), 'Quarterly Report 2026.docx');
  });

  it('neutralizes markdown command links so VS Code LINK_REGEX never matches', () => {
    const payloads = [
      '[Click here](command:workbench.action.terminal.new).docx',
      'report [open](https://example.com).docx',
      '[[nested](command:vscode.open)].docx',
      'prefix [a](command:foo) and [b](command:bar).docx',
    ];

    for (const payload of payloads) {
      const sanitized = forNotification(payload);
      assert.equal(VSCODE_LINK_REGEX.test(sanitized), false, `expected no link match in: ${sanitized}`);
      VSCODE_LINK_REGEX.lastIndex = 0;
      assert.equal(sanitized.includes('['), false);
      assert.equal(sanitized.includes(']'), false);
    }
  });

  it('strips C0, DEL, and C1 control characters', () => {
    const dirty = 're\u0000port\r\n\t\u001b[31m\u007f\u009b.docx';
    const sanitized = forNotification(dirty);
    assert.equal(sanitized, 'report(31m.docx');
    // eslint-disable-next-line no-control-regex
    assert.equal(/[\u0000-\u001f\u007f-\u009f]/.test(sanitized), false);
  });

  it('truncates overly long names with an ellipsis', () => {
    const longName = `${'a'.repeat(200)}.docx`;
    const sanitized = forNotification(longName);
    assert.equal(sanitized.length, 120);
    assert.equal(sanitized.endsWith('…'), true);
    assert.equal(forNotification('abcdefghij', 6), 'abcde…');
  });
});
