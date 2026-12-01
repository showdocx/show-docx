import { strict as assert } from 'node:assert';
import { describe, it } from 'mocha';
import { ContextMenu, readSelection, sanitizeTsvCell, tableToMarkdown, tableToTsv, truncate } from '../../webview-src/contextMenu';

type FakeCell = string | { text: string; colspan?: number; rowspan?: number };

function fakeTable(rows: ReadonlyArray<ReadonlyArray<FakeCell>>): Element {
  const trNodes = rows.map((cells) => {
    const cellNodes = cells.map((cell) => {
      const text = typeof cell === 'string' ? cell : cell.text;
      const colspan = typeof cell === 'object' && cell.colspan ? String(cell.colspan) : null;
      const rowspan = typeof cell === 'object' && cell.rowspan ? String(cell.rowspan) : null;
      return {
        textContent: text,
        getAttribute: (name: string) => {
          if (name === 'colspan') {return colspan;}
          if (name === 'rowspan') {return rowspan;}
          return null;
        },
      };
    });
    return {
      querySelectorAll: (selector: string) => (selector === 'th, td' ? cellNodes : []),
    };
  });
  return {
    querySelectorAll: (selector: string) => (selector === 'tr' ? trNodes : []),
  } as unknown as Element;
}

describe('Context menu table formatting', () => {
  describe('tableToMarkdown', () => {
    it('formats a multi-row table as a Markdown pipe table', () => {
      const table = fakeTable([
        ['Feature', 'Status'],
        ['Visual mode', 'Ready'],
        ['Text mode', 'Ready'],
      ]);

      assert.equal(
        tableToMarkdown(table),
        [
          '| Feature | Status |',
          '| --- | --- |',
          '| Visual mode | Ready |',
          '| Text mode | Ready |',
          '',
        ].join('\n'),
      );
    });

    it('normalizes whitespace and escapes literal pipe characters', () => {
      const table = fakeTable([
        ['  Expression \n name ', 'Result'],
        ['a | b\t| c', '  true  '],
      ]);

      assert.equal(
        tableToMarkdown(table),
        [
          '| Expression name | Result |',
          '| --- | --- |',
          '| a \\| b \\| c | true |',
          '',
        ].join('\n'),
      );
    });

    it('pads shorter rows to match the widest row', () => {
      const table = fakeTable([
        ['Col 1'],
        ['A', 'B', 'C'],
        ['D', 'E'],
      ]);

      assert.equal(
        tableToMarkdown(table),
        [
          '| Col 1 |  |  |',
          '| --- | --- | --- |',
          '| A | B | C |',
          '| D | E |  |',
          '',
        ].join('\n'),
      );
    });

    it('formats a single-row table with a header and separator', () => {
      const table = fakeTable([['Only', 'Header']]);

      assert.equal(
        tableToMarkdown(table),
        '| Only | Header |\n| --- | --- |\n',
      );
    });

    it('returns an empty string for an empty table or rows with no cells', () => {
      assert.equal(tableToMarkdown(fakeTable([])), '');
      assert.equal(tableToMarkdown(fakeTable([[], []])), '');
    });

    it('escapes literal backslashes before escaping pipes', () => {
      const table = fakeTable([
        ['File path', 'Pattern'],
        ['C:\\Work\\file.txt', 'a | b \\| c'],
      ]);

      assert.equal(
        tableToMarkdown(table),
        [
          '| File path | Pattern |',
          '| --- | --- |',
          '| C:\\\\Work\\\\file.txt | a \\| b \\\\\\| c |',
          '',
        ].join('\n'),
      );
    });

    it('accounts for colspan and rowspan in markdown tables', () => {
      const table = fakeTable([
        [{ text: 'Header Spanning 2', colspan: 2 }, 'Col 3'],
        [{ text: 'Row 1-2 Spanning', rowspan: 2 }, 'R1C2', 'R1C3'],
        ['R2C2', 'R2C3'],
      ]);

      assert.equal(
        tableToMarkdown(table),
        [
          '| Header Spanning 2 |  | Col 3 |',
          '| --- | --- | --- |',
          '| Row 1-2 Spanning | R1C2 | R1C3 |',
          '|  | R2C2 | R2C3 |',
          '',
        ].join('\n'),
      );
    });

    it('ignores nested table rows and cells belonging to inner tables', () => {
      const innerTable = {} as Element;
      const outerTable = {} as Element;
      const innerRow = {
        closest: (selector: string) => (selector === 'table' ? innerTable : null),
        querySelectorAll: () => [],
      };
      const innerCell = {
        textContent: 'Inner cell',
        closest: (selector: string) => (selector === 'tr' ? innerRow : null),
      };
      let outerRow: unknown;
      const outerCellA = {
        textContent: 'Outer A',
        closest: (selector: string) => (selector === 'tr' ? outerRow : null),
      };
      const outerCellB = {
        textContent: 'Outer B',
        closest: (selector: string) => (selector === 'tr' ? outerRow : null),
      };
      outerRow = {
        closest: (selector: string) => (selector === 'table' ? outerTable : null),
        querySelectorAll: (selector: string) => (
          selector === 'th, td' ? [outerCellA, innerCell, outerCellB] : []
        ),
      };
      (outerTable as unknown as { querySelectorAll: (s: string) => unknown[] }).querySelectorAll = (
        selector: string,
      ) => (selector === 'tr' ? [outerRow, innerRow] : []);

      assert.equal(
        tableToMarkdown(outerTable),
        '| Outer A | Outer B |\n| --- | --- |\n',
      );
    });
  });

  describe('tableToTsv', () => {
    it('formats rows as tab-separated values and collapses cell whitespace', () => {
      const table = fakeTable([
        ['Metric', 'Q1', 'Q2'],
        ['Revenue\n(USD)', '100\t000', '  120 000 '],
      ]);

      assert.equal(
        tableToTsv(table),
        'Metric\tQ1\tQ2\nRevenue (USD)\t100 000\t120 000\n',
      );
    });

    it('returns an empty string for an empty table', () => {
      assert.equal(tableToTsv(fakeTable([])), '');
      assert.equal(tableToTsv(fakeTable([[]])), '');
    });

    it('neutralizes formula injection triggers in TSV export', () => {
      const table = fakeTable([
        ['Item', 'Formula Cell', 'Whitespace Formula', 'Other Triggers'],
        ['A', '=SUM(A1:A10)', '   =cmd|/c calc', '+12345'],
        ['B', '-50', '@HYPERLINK("http://attacker.com")', 'Normal Text'],
      ]);

      assert.equal(
        tableToTsv(table),
        [
          'Item\tFormula Cell\tWhitespace Formula\tOther Triggers',
          'A\t\'=SUM(A1:A10)\t\'=cmd|/c calc\t\'+12345',
          'B\t\'-50\t\'@HYPERLINK("http://attacker.com")\tNormal Text',
          '',
        ].join('\n'),
      );
    });

    it('accounts for colspan and rowspan in TSV export', () => {
      const table = fakeTable([
        [{ text: 'Merged', colspan: 2 }, 'Right'],
        [{ text: 'Tall', rowspan: 2 }, 'Data 1'],
        ['Data 2'],
      ]);

      assert.equal(
        tableToTsv(table),
        'Merged\t\tRight\nTall\tData 1\n\tData 2\n',
      );
    });

    it('clamps an absurd colspan instead of allocating it', () => {
      const table = fakeTable([[{ text: 'Wide', colspan: 2_000_000_000 }, 'B']]);
      const firstLine = tableToTsv(table).split('\n')[0] ?? '';

      assert.ok(firstLine.startsWith('Wide'));
      assert.ok(firstLine.split('\t').length <= 1001);
    });

    it('gives up on a table whose spans would need an enormous grid', () => {
      const table = fakeTable(
        Array.from({ length: 200 }, () => [{ text: 'x', colspan: 1000, rowspan: 1000 }]),
      );

      assert.equal(tableToTsv(table), '');
      assert.equal(tableToMarkdown(table), '');
    });
  });

  describe('sanitizeTsvCell', () => {
    it('neutralizes cells starting with =, +, -, @ including with leading whitespace', () => {
      assert.equal(sanitizeTsvCell('=1+1'), "'=1+1");
      assert.equal(sanitizeTsvCell('  =1+1  '), "'=1+1");
      assert.equal(sanitizeTsvCell('+44 1234'), "'+44 1234");
      assert.equal(sanitizeTsvCell('-100'), "'-100");
      assert.equal(sanitizeTsvCell('@SUM'), "'@SUM");
      assert.equal(sanitizeTsvCell('normal text'), 'normal text');
      assert.equal(sanitizeTsvCell(''), '');
    });

    it('collapses internal tabs, carriage returns, and newlines to spaces', () => {
      assert.equal(sanitizeTsvCell('line1\r\nline2\tline3'), 'line1 line2 line3');
      assert.equal(sanitizeTsvCell('  =SUM\t(1,\r\n2)  '), "'=SUM (1, 2)");
    });

    it('neutralizes formula triggers hidden behind leading double quotes', () => {
      assert.equal(sanitizeTsvCell('"=HYPERLINK(\\"https://evil.example\\")"'), '\'"=HYPERLINK(\\"https://evil.example\\")"');
      assert.equal(sanitizeTsvCell('"+1+1"'), '\'"+1+1"');
      assert.equal(sanitizeTsvCell('"-100"'), '\'"-100"');
      assert.equal(sanitizeTsvCell('"@SUM(A1:A2)"'), '\'"@SUM(A1:A2)"');
      assert.equal(sanitizeTsvCell('  ""  =1+1'), '\'"" =1+1');
      assert.equal(sanitizeTsvCell('"normal quoted text"'), '"normal quoted text"');
      assert.equal(sanitizeTsvCell('""'), '""');
    });

    it('replaces C0 and DEL control characters and neutralizes formulas after them', () => {
      assert.equal(sanitizeTsvCell('\u0000=1+1'), "'=1+1");
      assert.equal(sanitizeTsvCell('\u0001\u001f+1+1'), "'+1+1");
      assert.equal(sanitizeTsvCell('\u007f-50'), "'-50");
      assert.equal(sanitizeTsvCell('\t=1+1'), "'=1+1");
      assert.equal(sanitizeTsvCell('\r@SUM(1,2)'), "'@SUM(1,2)");
      assert.equal(sanitizeTsvCell('"\u0000\t=1+1"'), '\'" =1+1"');
    });
  });

  describe('truncate', () => {
    it('collapses whitespace and truncates long selections with an ellipsis', () => {
      assert.equal(truncate('  short\nphrase  ', 28), 'short phrase');
      assert.equal(truncate('abcdefghijklmnopqrstuvwxyz0123456789', 10), 'abcdefghi…');
    });
  });
});

describe('ContextMenu WAI-ARIA roles, roving tabindex, and keyboard navigation', () => {
  type Listener = (event: unknown) => void;

  class FakeClassList {
    private readonly values = new Set<string>();
    public constructor(initial: readonly string[] = []) {
      for (const name of initial) {
        this.values.add(name);
      }
    }
    public add(name: string): void { this.values.add(name); }
    public remove(name: string): void { this.values.delete(name); }
    public contains(name: string): boolean { return this.values.has(name); }
  }

  class FakeElement {
    public readonly tagName: string;
    public readonly classList: FakeClassList;
    public readonly children: FakeElement[] = [];
    public readonly attributes = new Map<string, string>();
    public readonly dataset: Record<string, string> = {};
    public readonly listeners = new Map<string, Listener[]>();
    public readonly style: Record<string, string> = {};
    public parentElement: FakeElement | null = null;
    public type = '';
    public title = '';
    public className = '';
    public textContent = '';
    public offsetWidth = 180;
    public offsetHeight = 120;
    public isConnected = true;

    public constructor(
      tagName: string,
      private readonly onFocus: (el: FakeElement) => void,
      initialClasses: readonly string[] = [],
    ) {
      this.tagName = tagName.toUpperCase();
      this.classList = new FakeClassList(initialClasses);
    }

    public get localName(): string {
      return this.tagName.toLowerCase();
    }

    public appendChild(child: FakeElement): FakeElement {
      child.parentElement = this;
      this.children.push(child);
      return child;
    }

    public setAttribute(name: string, value: string): void {
      this.attributes.set(name, value);
    }

    public getAttribute(name: string): string | null {
      return this.attributes.get(name) ?? null;
    }

    public replaceChildren(...nodes: FakeElement[]): void {
      this.children.length = 0;
      for (const node of nodes) {
        node.parentElement = this;
        this.children.push(node);
      }
    }

    public addEventListener(type: string, listener: Listener): void {
      const list = this.listeners.get(type) ?? [];
      list.push(listener);
      this.listeners.set(type, list);
    }

    public dispatch(type: string, event: Record<string, unknown> = {}): void {
      for (const listener of this.listeners.get(type) ?? []) {
        listener(event);
      }
    }

    public contains(target: unknown): boolean {
      if (target === this) {
        return true;
      }
      return this.children.some((child) => child.contains(target));
    }

    public closest(selector: string): FakeElement | null {
      const matches = (el: FakeElement): boolean => (
        (selector === '.hidden' && el.classList.contains('hidden'))
        || (selector === '[role="menuitem"]' && el.getAttribute('role') === 'menuitem')
        || (selector === '[data-action]' && Boolean(el.dataset.action))
        || (selector.includes('a[href]') && el.tagName === 'A' && (el.getAttribute('href') !== null || el.getAttribute('xlink:href') !== null))
      );
      if (matches(this)) {
        return this;
      }
      let current = this.parentElement;
      while (current) {
        if (matches(current)) {
          return current;
        }
        current = current.parentElement;
      }
      return null;
    }

    public querySelectorAll(selector: string): FakeElement[] {
      if (selector === '[role="menuitem"]') {
        return this.children.filter((child) => child.getAttribute('role') === 'menuitem');
      }
      return [];
    }

    public focus(): void {
      this.onFocus(this);
    }
  }

  function withFakeMenuDom(
    selectedText: string,
    run: (ctx: {
      menu: FakeElement;
      viewport: FakeElement;
      trigger: FakeElement;
      actions: { copied: string[]; copiedKinds: Array<string | undefined>; found: string[]; searched: string[]; markdown: number };
      getActiveElement(): FakeElement | null;
      setActiveElement(el: FakeElement | null): void;
      setSelectionAnchor(node: FakeElement | null): void;
      dispatchWindow(type: string): void;
      contextMenu: ContextMenu;
    }) => void,
  ): void {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
    };

    let activeElement: FakeElement | null = null;
    const setActive = (el: FakeElement | null) => {
      activeElement = el;
    };

    const menu = new FakeElement('div', setActive, ['hidden']);
    const viewport = new FakeElement('main', setActive);
    const trigger = new FakeElement('button', setActive);
    const docListeners = new Map<string, Listener[]>();
    const winListeners = new Map<string, Listener[]>();
    let selectionAnchor: FakeElement | null = viewport;

    globals.HTMLElement = FakeElement;
    globals.window = {
      innerWidth: 1024,
      innerHeight: 768,
      addEventListener: (type: string, listener: Listener) => {
        const list = winListeners.get(type) ?? [];
        list.push(listener);
        winListeners.set(type, list);
      },
      getSelection: () => ({
        toString: () => selectedText,
        rangeCount: 0,
        anchorNode: selectionAnchor,
        focusNode: selectionAnchor,
      }),
    };
    globals.document = {
      body: new FakeElement('body', setActive),
      documentElement: new FakeElement('html', setActive),
      get activeElement() {
        return activeElement;
      },
      getElementById: (id: string) => (id === 'context-menu' ? menu : null),
      createElement: (tag: string) => new FakeElement(tag, setActive),
      addEventListener: (type: string, listener: Listener) => {
        const list = docListeners.get(type) ?? [];
        list.push(listener);
        docListeners.set(type, list);
      },
    };

    const actions = {
      copied: [] as string[],
      copiedKinds: [] as Array<string | undefined>,
      found: [] as string[],
      searched: [] as string[],
      markdown: 0,
    };
    try {
      const contextMenu = new ContextMenu(viewport as unknown as HTMLElement, {
        copySelection: (text, kind) => {
          actions.copied.push(text);
          actions.copiedKinds.push(kind);
        },
        findInDocument: (text) => actions.found.push(text),
        searchWorkspace: (text) => actions.searched.push(text),
        copyDocumentAsMarkdown: () => { actions.markdown += 1; },
      });
      run({
        menu,
        viewport,
        trigger,
        actions,
        getActiveElement: () => activeElement,
        setActiveElement: setActive,
        setSelectionAnchor: (node) => { selectionAnchor = node; },
        dispatchWindow: (type) => {
          for (const listener of winListeners.get(type) ?? []) {
            listener({});
          }
        },
        contextMenu,
      });
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
    }
  }

  it('assigns menuitem and separator roles, uses roving tabindex, navigates with arrows/Home/End, and restores focus on Escape', () => {
    withFakeMenuDom('Architecture', ({ menu, viewport, trigger, getActiveElement, setActiveElement, contextMenu }) => {
      setActiveElement(trigger);
      viewport.dispatch('contextmenu', {
        clientX: 120,
        clientY: 80,
        target: viewport,
        preventDefault: () => undefined,
      });

      assert.equal(contextMenu.isOpen, true);
      assert.equal(menu.getAttribute('role'), 'menu');

      const menuitems = menu.children.filter((el) => el.getAttribute('role') === 'menuitem');
      const separators = menu.children.filter((el) => el.getAttribute('role') === 'separator');
      assert.equal(menuitems.length, 4);
      assert.equal(separators.length, 1);

      // Opening focuses the first menuitem with roving tabindex 0, others -1.
      assert.equal(getActiveElement(), menuitems[0]);
      assert.deepEqual(menuitems.map((el) => el.getAttribute('tabindex')), ['0', '-1', '-1', '-1']);

      const sendKey = (key: string) => {
        let prevented = false;
        menu.dispatch('keydown', {
          key,
          target: getActiveElement(),
          preventDefault: () => { prevented = true; },
          stopPropagation: () => undefined,
        });
        return prevented;
      };

      assert.equal(sendKey('ArrowDown'), true);
      assert.equal(getActiveElement(), menuitems[1]);
      assert.deepEqual(menuitems.map((el) => el.getAttribute('tabindex')), ['-1', '0', '-1', '-1']);

      assert.equal(sendKey('End'), true);
      assert.equal(getActiveElement(), menuitems[3]);
      assert.deepEqual(menuitems.map((el) => el.getAttribute('tabindex')), ['-1', '-1', '-1', '0']);

      // ArrowDown wraps from last back to first.
      assert.equal(sendKey('ArrowDown'), true);
      assert.equal(getActiveElement(), menuitems[0]);

      // ArrowUp wraps from first to last.
      assert.equal(sendKey('ArrowUp'), true);
      assert.equal(getActiveElement(), menuitems[3]);

      assert.equal(sendKey('Home'), true);
      assert.equal(getActiveElement(), menuitems[0]);

      // Escape closes the menu and restores focus to the trigger.
      assert.equal(sendKey('Escape'), true);
      assert.equal(contextMenu.isOpen, false);
      assert.equal(getActiveElement(), trigger);
    });
  });

  it('activates the focused item on Enter and falls back to viewport focus when opened from body', () => {
    withFakeMenuDom('Clause', ({ menu, viewport, actions, getActiveElement, setActiveElement, contextMenu }) => {
      setActiveElement(null);
      viewport.dispatch('contextmenu', {
        clientX: 40,
        clientY: 40,
        target: viewport,
        preventDefault: () => undefined,
      });

      menu.dispatch('keydown', {
        key: 'Enter',
        target: getActiveElement(),
        preventDefault: () => undefined,
        stopPropagation: () => undefined,
      });

      assert.equal(contextMenu.isOpen, false);
      assert.deepEqual(actions.copied, ['Clause']);
      assert.equal(getActiveElement(), viewport);
    });
  });

  it('ignores selections outside viewport, dismisses on blur/resize/scroll, and offers Copy link address on external links (O26)', () => {
    withFakeMenuDom('Sidebar text', ({ menu, viewport, trigger, actions, setSelectionAnchor, dispatchWindow, contextMenu }) => {
      // Selection anchored outside viewport (e.g. toolbar/sidebar) must be ignored.
      setSelectionAnchor(trigger);
      assert.equal(readSelection(viewport as unknown as Node), '');
      viewport.dispatch('contextmenu', {
        clientX: 40,
        clientY: 40,
        target: viewport,
        preventDefault: () => undefined,
      });
      assert.equal(contextMenu.isOpen, false);

      // Right-clicking an external link inside viewport opens menu with Copy link address.
      const link = new FakeElement('a', () => undefined);
      link.setAttribute('href', 'https://example.com/spec');
      viewport.appendChild(link);
      viewport.dispatch('contextmenu', {
        clientX: 40,
        clientY: 40,
        target: link,
        preventDefault: () => undefined,
      });
      assert.equal(contextMenu.isOpen, true);
      const copyLinkItem = menu.children.find((el) => el.dataset.action === 'copy-link');
      assert.ok(copyLinkItem);
      assert.equal(copyLinkItem.textContent, 'Copy link address');
      assert.equal(copyLinkItem.title, 'https://example.com/spec');

      // Dismisses on window blur and resize as well as viewport scroll.
      dispatchWindow('blur');
      assert.equal(contextMenu.isOpen, false);

      viewport.dispatch('contextmenu', { clientX: 40, clientY: 40, target: link, preventDefault: () => undefined });
      assert.equal(contextMenu.isOpen, true);
      dispatchWindow('resize');
      assert.equal(contextMenu.isOpen, false);

      viewport.dispatch('contextmenu', { clientX: 40, clientY: 40, target: link, preventDefault: () => undefined });
      assert.equal(contextMenu.isOpen, true);
      viewport.dispatch('scroll');
      assert.equal(contextMenu.isOpen, false);

      // Activating Copy link address copies the URL with kind 'link'.
      viewport.dispatch('contextmenu', { clientX: 40, clientY: 40, target: link, preventDefault: () => undefined });
      const activeCopyLink = menu.children.find((el) => el.dataset.action === 'copy-link')!;
      menu.dispatch('click', { target: activeCopyLink });
      assert.deepEqual(actions.copied, ['https://example.com/spec']);
      assert.deepEqual(actions.copiedKinds, ['link']);
    });
  });
});
