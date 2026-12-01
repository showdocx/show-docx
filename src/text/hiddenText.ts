import { parseOnOff, resolveAlternateContent, scanCurrentXmlTags } from './xmlScanner';
import type { ScopedXmlTag } from './xmlScanner';

/**
 * WordprocessingML hidden-text (`w:vanish` / `w:specVanish`) style inheritance
 * and run-stripping engine. Separated from the generic XML tag scanner so
 * style-chain and table conditional formatting logic lives in one module.
 */

interface HiddenRunProperties {
  vanish?: boolean;
  specVanish?: boolean;
}

export interface HiddenStyleInfo {
  readonly byId: ReadonlyMap<string, boolean>;
  /** Styles that declare or inherit any vanish/specVanish markup, including inside tblStylePr. */
  readonly touchedIds?: ReadonlySet<string>;
  readonly defaultHidden?: boolean;
  /** vanish is a style-chain toggle parity; specVanish is an inherited absolute value. */
  readonly propertiesById?: ReadonlyMap<string, HiddenRunProperties>;
  readonly conditionalPropertiesById?: ReadonlyMap<string, ReadonlyMap<string, HiddenRunProperties>>;
  readonly defaultProperties?: HiddenRunProperties;
  readonly defaultParagraphStyle?: string;
  readonly defaultCharacterStyle?: string;
  readonly defaultTableStyle?: string;
}

interface StyleRecord extends HiddenRunProperties {
  basedOn?: string;
  touchesHidden?: boolean;
  conditionalProperties?: Map<string, HiddenRunProperties>;
}

/** Fast substring check before scanning XML tags for hidden-run properties. */
function hasHiddenPropertyMarkup(xml: string): boolean {
  return xml.includes('vanish') || xml.includes('specVanish');
}

/** Whether parsed styles or document defaults can hide runs without direct run markup. */
function hasHiddenStyleDeclarations(styles: HiddenStyleInfo | undefined): boolean {
  if (!styles) {return false;}
  return styles.byId.size > 0
    || (styles.conditionalPropertiesById !== undefined && styles.conditionalPropertiesById.size > 0)
    || styles.defaultHidden === true
    || styles.defaultProperties?.vanish !== undefined
    || styles.defaultProperties?.specVanish !== undefined;
}

/**
 * Memoized `w:basedOn` chain resolver with deterministic cycle handling.
 * Walks from each style up to its root (or cycle), then folds back down.
 */
function resolveBasedOnChain<T>(
  records: ReadonlyMap<string, StyleRecord>,
  initialValue: T,
  resolveCycle: (cycle: readonly string[], inherited: T) => T,
  applyStep: (record: StyleRecord | undefined, inherited: T) => T,
): Map<string, T> {
  const cache = new Map<string, T>();
  for (const id of records.keys()) {
    const chain: string[] = [];
    const seen = new Map<string, number>();
    let current: string | undefined = id;
    let value = initialValue;
    while (current !== undefined) {
      if (cache.has(current)) {
        value = cache.get(current) as T;
        break;
      }
      const cycleStart = seen.get(current);
      if (cycleStart !== undefined) {
        const cycle = chain.splice(cycleStart);
        value = resolveCycle(cycle, value);
        for (const styleId of cycle) {
          cache.set(styleId, value);
        }
        break;
      }
      const record = records.get(current);
      if (!record) {break;}
      seen.set(current, chain.length);
      chain.push(current);
      current = record.basedOn;
    }
    for (let index = chain.length - 1; index >= 0; index -= 1) {
      const styleId = chain[index];
      if (styleId === undefined) {continue;}
      value = applyStep(records.get(styleId), value);
      cache.set(styleId, value);
    }
  }
  return cache;
}

function resolveHiddenProperty(
  records: ReadonlyMap<string, StyleRecord>,
  property: keyof HiddenRunProperties,
  readDeclared: (record: StyleRecord | undefined) => boolean | undefined,
): Map<string, boolean | undefined> {
  return resolveBasedOnChain<boolean | undefined>(
    records,
    undefined,
    (cycle, inherited) => {
      // Invalid cyclic styles have no well-defined toggle order. Keep any
      // hidden declaration in the cycle instead of making visibility depend on lookup order.
      let value = inherited;
      for (const styleId of cycle) {
        const declared = readDeclared(records.get(styleId));
        if (declared !== undefined) {value = value === true || declared;}
      }
      return value;
    },
    (record, inherited) => {
      const declared = readDeclared(record);
      if (declared === undefined) {return inherited;}
      return property === 'vanish' ? (inherited ?? false) !== declared : declared;
    },
  );
}

/** Resolves vanish toggles (ISO 29500 §17.7.3) separately from absolute specVanish. */
export function readHiddenStyleInfo(stylesXml: string): HiddenStyleInfo {
  const resolvedStylesXml = resolveAlternateContent(stylesXml);
  if (!hasHiddenPropertyMarkup(resolvedStylesXml)) {
    return {
      byId: new Map(),
      touchedIds: new Set(),
      propertiesById: new Map(),
      defaultProperties: {},
      defaultHidden: false,
    };
  }
  const records = new Map<string, StyleRecord>();
  const defaults: HiddenRunProperties = {};
  const parents: Array<string | undefined> = [];
  let defaultParagraphStyle: string | undefined;
  let defaultCharacterStyle: string | undefined;
  let defaultTableStyle: string | undefined;
  let currentStyle: StyleRecord | undefined;
  let currentTblStylePrType: string | undefined;

  for (const tag of scanCurrentXmlTags(resolvedStylesXml)) {
    if (tag.closing) {
      if (tag.isWord && tag.localName === 'style') {currentStyle = undefined;}
      if (tag.isWord && tag.localName === 'tblStylePr') {currentTblStylePrType = undefined;}
      parents.pop();
      continue;
    }
    const parent = parents[parents.length - 1];
    if (tag.isWord && tag.localName === 'style') {
      const id = tag.wordAttr('styleId');
      currentStyle = {};
      if (id) {
        records.set(id, currentStyle);
        const isDefault = tag.wordAttr('default');
        if (isDefault !== undefined && parseOnOff(isDefault)) {
          // `w:type` is optional, and a style that omits it is a paragraph style.
          const type = tag.wordAttr('type') ?? 'paragraph';
          if (type === 'paragraph') {defaultParagraphStyle = id;}
          if (type === 'character') {defaultCharacterStyle = id;}
          if (type === 'table') {defaultTableStyle = id;}
        }
      }
    } else if (tag.isWord && tag.localName === 'tblStylePr') {
      currentTblStylePrType = tag.wordAttr('type');
    } else if (tag.isWord && tag.localName === 'basedOn' && parent === 'style' && currentStyle) {
      currentStyle.basedOn = tag.wordAttr('val');
    } else if (tag.isWord && (tag.localName === 'vanish' || tag.localName === 'specVanish')) {
      if (currentStyle) {
        currentStyle.touchesHidden = true;
      }
      if (parent === 'rPr') {
        const owner = parents[parents.length - 2];
        const propKey = tag.localName === 'vanish' ? 'vanish' : 'specVanish';
        const propVal = parseOnOff(tag.wordAttr('val'));
        if (owner === 'style' && currentStyle) {
          currentStyle[propKey] = propVal;
        } else if (owner === 'rPrDefault') {
          defaults[propKey] = propVal;
        } else if (owner === 'tblStylePr' && currentStyle && currentTblStylePrType) {
          if (!currentStyle.conditionalProperties) {
            currentStyle.conditionalProperties = new Map<string, HiddenRunProperties>();
          }
          let cond = currentStyle.conditionalProperties.get(currentTblStylePrType);
          if (!cond) {
            cond = {};
            currentStyle.conditionalProperties.set(currentTblStylePrType, cond);
          }
          cond[propKey] = propVal;
        }
      }
    }
    if (!tag.selfClosing) {parents.push(tag.isWord ? tag.localName : undefined);}
    else if (tag.isWord && tag.localName === 'style') {currentStyle = undefined;}
    else if (tag.isWord && tag.localName === 'tblStylePr') {currentTblStylePrType = undefined;}
  }

  const vanish = resolveHiddenProperty(records, 'vanish', (record) => record?.vanish);
  const specVanish = resolveHiddenProperty(records, 'specVanish', (record) => record?.specVanish);
  const conditionalPropertiesById = resolveConditionalProperties(records);
  const touchedIds = resolveTouchedStyles(records);
  const byId = new Map<string, boolean>();
  const propertiesById = new Map<string, HiddenRunProperties>();
  for (const id of records.keys()) {
    const properties: HiddenRunProperties = {};
    if (vanish.get(id) !== undefined) {properties.vanish = vanish.get(id);}
    if (specVanish.get(id) !== undefined) {properties.specVanish = specVanish.get(id);}
    propertiesById.set(id, properties);
    if (properties.vanish !== undefined || properties.specVanish !== undefined) {
      byId.set(id, properties.vanish === true || properties.specVanish === true);
    }
  }
  return {
    byId,
    touchedIds,
    propertiesById,
    conditionalPropertiesById,
    defaultProperties: defaults,
    defaultParagraphStyle,
    defaultCharacterStyle,
    defaultTableStyle,
    defaultHidden: defaults.vanish === true || defaults.specVanish === true,
  };
}

function resolveConditionalProperties(
  records: ReadonlyMap<string, StyleRecord>,
): Map<string, Map<string, HiddenRunProperties>> {
  const condTypes = new Set<string>();
  for (const record of records.values()) {
    if (record.conditionalProperties) {
      for (const type of record.conditionalProperties.keys()) {
        condTypes.add(type);
      }
    }
  }
  const result = new Map<string, Map<string, HiddenRunProperties>>();
  if (condTypes.size === 0) {
    return result;
  }
  for (const type of condTypes) {
    const vanishCache = resolveHiddenProperty(
      records,
      'vanish',
      (record) => record?.conditionalProperties?.get(type)?.vanish,
    );
    const specVanishCache = resolveHiddenProperty(
      records,
      'specVanish',
      (record) => record?.conditionalProperties?.get(type)?.specVanish,
    );
    for (const id of records.keys()) {
      const v = vanishCache.get(id);
      const sv = specVanishCache.get(id);
      if (v !== undefined || sv !== undefined) {
        let styleCond = result.get(id);
        if (!styleCond) {
          styleCond = new Map<string, HiddenRunProperties>();
          result.set(id, styleCond);
        }
        const props: HiddenRunProperties = {};
        if (v !== undefined) {props.vanish = v;}
        if (sv !== undefined) {props.specVanish = sv;}
        styleCond.set(type, props);
      }
    }
  }
  return result;
}

/** Propagates style-level hidden-property presence across basedOn inheritance chains. */
function resolveTouchedStyles(records: ReadonlyMap<string, StyleRecord>): Set<string> {
  const cache = resolveBasedOnChain<boolean>(
    records,
    false,
    (cycle, inherited) => {
      let value = inherited;
      for (const styleId of cycle) {
        if (records.get(styleId)?.touchesHidden) {value = true;}
      }
      return value;
    },
    (record, inherited) => inherited || Boolean(record?.touchesHidden),
  );
  const touched = new Set<string>();
  for (const [id, isTouched] of cache) {
    if (isTouched) {touched.add(id);}
  }
  return touched;
}

/** Whether any style definition in styles.xml declares or inherits hidden-run markup. */
export function hasTouchedHiddenStyles(styles: HiddenStyleInfo | undefined): boolean {
  if (!styles) {return false;}
  return (styles.touchedIds ?? styles.byId).size > 0;
}

/** Whether any default or referenced style in the given XML parts touches hidden run properties. */
export function hasReferencedHiddenStyles(xmlParts: readonly string[], styles: HiddenStyleInfo | undefined): boolean {
  if (!styles) {return false;}
  const touched = styles.touchedIds ?? styles.byId;
  if (
    styles.defaultHidden === true
    || styles.defaultProperties?.vanish !== undefined
    || styles.defaultProperties?.specVanish !== undefined
    || (styles.defaultParagraphStyle !== undefined && touched.has(styles.defaultParagraphStyle))
    || (styles.defaultCharacterStyle !== undefined && touched.has(styles.defaultCharacterStyle))
    || (styles.defaultTableStyle !== undefined && touched.has(styles.defaultTableStyle))
  ) {
    return true;
  }
  if (touched.size === 0) {return false;}
  for (const xml of xmlParts) {
    if (!xml.includes('pStyle') && !xml.includes('rStyle') && !xml.includes('tblStyle')) {
      continue;
    }
    for (const tag of scanCurrentXmlTags(xml)) {
      if (tag.closing || !tag.isWord) {continue;}
      if (tag.localName === 'pStyle' || tag.localName === 'rStyle' || tag.localName === 'tblStyle') {
        const id = tag.wordAttr('val');
        if (id !== undefined && touched.has(id)) {
          return true;
        }
      }
    }
  }
  return false;
}

interface TblLookRecord {
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  hBand: boolean;
  vBand: boolean;
}

function parseTblLook(tag: ScopedXmlTag): TblLookRecord {
  let firstRow = true;
  let lastRow = false;
  let firstCol = false;
  let lastCol = false;
  let hBand = true;
  let vBand = false;

  const valAttr = tag.wordAttr('val');
  if (valAttr !== undefined) {
    const mask = Number.parseInt(valAttr, 16);
    if (!Number.isNaN(mask)) {
      firstRow = (mask & 0x0020) !== 0;
      lastRow = (mask & 0x0040) !== 0;
      firstCol = (mask & 0x0080) !== 0;
      lastCol = (mask & 0x0100) !== 0;
      hBand = (mask & 0x0200) === 0;
      vBand = (mask & 0x0400) === 0;
    }
  }

  const attrFirstRow = tag.wordAttr('firstRow');
  if (attrFirstRow !== undefined) {firstRow = parseOnOff(attrFirstRow);}
  const attrLastRow = tag.wordAttr('lastRow');
  if (attrLastRow !== undefined) {lastRow = parseOnOff(attrLastRow);}
  const attrFirstCol = tag.wordAttr('firstColumn');
  if (attrFirstCol !== undefined) {firstCol = parseOnOff(attrFirstCol);}
  const attrLastCol = tag.wordAttr('lastColumn');
  if (attrLastCol !== undefined) {lastCol = parseOnOff(attrLastCol);}
  const attrNoHBand = tag.wordAttr('noHBand');
  if (attrNoHBand !== undefined) {hBand = !parseOnOff(attrNoHBand);}
  const attrNoVBand = tag.wordAttr('noVBand');
  if (attrNoVBand !== undefined) {vBand = !parseOnOff(attrNoVBand);}

  return { firstRow, lastRow, firstCol, lastCol, hBand, vBand };
}

interface CnfStyleRecord {
  firstRow?: boolean;
  lastRow?: boolean;
  firstCol?: boolean;
  lastCol?: boolean;
  band1V?: boolean;
  band2V?: boolean;
  band1H?: boolean;
  band2H?: boolean;
  neCell?: boolean;
  nwCell?: boolean;
  seCell?: boolean;
  swCell?: boolean;
}

function parseCnfStyle(tag: ScopedXmlTag): CnfStyleRecord {
  const result: CnfStyleRecord = {};
  const val = tag.wordAttr('val');
  if (val !== undefined && val.length >= 12) {
    result.firstRow = val[0] === '1';
    result.lastRow = val[1] === '1';
    result.firstCol = val[2] === '1';
    result.lastCol = val[3] === '1';
    result.band1V = val[4] === '1';
    result.band2V = val[5] === '1';
    result.band1H = val[6] === '1';
    result.band2H = val[7] === '1';
    result.neCell = val[8] === '1';
    result.nwCell = val[9] === '1';
    result.seCell = val[10] === '1';
    result.swCell = val[11] === '1';
  }
  const check = (attrLocal: string, prop: keyof CnfStyleRecord) => {
    const raw = tag.wordAttr(attrLocal);
    if (raw !== undefined) {
      result[prop] = parseOnOff(raw);
    }
  };
  check('firstRow', 'firstRow');
  check('lastRow', 'lastRow');
  check('firstColumn', 'firstCol');
  check('lastColumn', 'lastCol');
  check('oddVBand', 'band1V');
  check('evenVBand', 'band2V');
  check('oddHBand', 'band1H');
  check('evenHBand', 'band2H');
  check('firstRowLastColumn', 'neCell');
  check('firstRowFirstColumn', 'nwCell');
  check('lastRowLastColumn', 'seCell');
  check('lastRowFirstColumn', 'swCell');
  return result;
}

const TABLE_CONDITIONAL_ORDER = [
  'band1V',
  'band2V',
  'band1H',
  'band2H',
  'firstCol',
  'lastCol',
  'firstRow',
  'lastRow',
  'neCell',
  'nwCell',
  'seCell',
  'swCell',
] as const;

/** Removes hidden runs using current direct formatting, styles and document defaults. */
export function removeHiddenRuns(xml: string, styles?: HiddenStyleInfo): string {
  if (!hasHiddenPropertyMarkup(xml) && !hasHiddenStyleDeclarations(styles)) {
    return xml;
  }
  interface Run extends HiddenRunProperties {
    start: number;
    end?: number;
    hidden?: boolean;
    characterStyle?: string;
    paragraphStyle?: string;
  }
  interface TableCellState {
    cnfStyle?: CnfStyleRecord;
    runs: Run[];
    gridSpan: number;
  }
  interface TableRowState {
    cnfStyle?: CnfStyleRecord;
    cells: TableCellState[];
    runs: Run[];
    gridBefore: number;
    gridAfter: number;
  }
  interface TableState {
    tableStyle?: string;
    tblLook: TblLookRecord;
    rows: TableRowState[];
    runs: Run[];
    declaredGridColumns: number;
    activeRow?: TableRowState;
    activeCell?: TableCellState;
  }
  const runs: Run[] = [];
  // Opening order keeps ranges sorted, including overlapping nested runs, in O(n).
  const ranges: Run[] = [];
  const paragraphStyles: Array<string | undefined> = [];
  const tableStack: TableState[] = [];
  const parents: Array<string | undefined> = [];
  const styleProperties = (id: string | undefined): HiddenRunProperties | undefined => {
    if (id === undefined) {return undefined;}
    return styles?.propertiesById?.get(id) ?? { vanish: styles?.byId.get(id) };
  };

  const evaluateRun = (
    run: Run,
    condInfo?: { vanish: boolean; specVanish: boolean | undefined; tableStyleId?: string },
  ) => {
    const character = styleProperties(run.characterStyle ?? styles?.defaultCharacterStyle);
    const paragraph = styleProperties(run.paragraphStyle ?? styles?.defaultParagraphStyle);
    const defaults = styles?.defaultProperties ?? { vanish: styles?.defaultHidden };

    let tableVanish = false;
    let tableSpecVanish: boolean | undefined;
    if (condInfo?.tableStyleId) {
      const tableProps = styleProperties(condInfo.tableStyleId);
      tableVanish = tableProps?.vanish ?? false;
      tableSpecVanish = tableProps?.specVanish;
    }

    const defaultVanish = defaults.vanish ?? false;
    const effectiveTableVanish = defaultVanish !== tableVanish;
    const condVanish = condInfo?.vanish ?? false;
    const combinedCondVanish = effectiveTableVanish !== condVanish;
    const paragraphVanish = combinedCondVanish !== (paragraph?.vanish ?? false);
    const vanish = run.vanish ?? (paragraphVanish !== (character?.vanish ?? false));

    const specVanish = run.specVanish
      ?? character?.specVanish
      ?? paragraph?.specVanish
      ?? condInfo?.specVanish
      ?? tableSpecVanish
      ?? defaults.specVanish
      ?? false;

    run.hidden = vanish || specVanish;
  };

  const evaluateTableRuns = (table: TableState) => {
    const tableStyleId = table.tableStyle ?? styles?.defaultTableStyle;
    const condMap = tableStyleId ? styles?.conditionalPropertiesById?.get(tableStyleId) : undefined;
    const rowCount = table.rows.length;
    const tblLook = table.tblLook;
    const inferredGridColumns = table.rows.reduce((widest, row) => (
      Math.max(widest, row.gridBefore + row.gridAfter + row.cells.reduce((width, cell) => width + cell.gridSpan, 0))
    ), 0);
    const gridColumnCount = Math.max(table.declaredGridColumns, inferredGridColumns);

    for (let r = 0; r < rowCount; r += 1) {
      const row = table.rows[r];
      if (!row) {continue;}

      const isFirstRow = row.cnfStyle?.firstRow ?? (r === 0 && tblLook.firstRow);
      const isLastRow = row.cnfStyle?.lastRow ?? (r === rowCount - 1 && tblLook.lastRow);
      const isBand1H = row.cnfStyle?.band1H ?? (tblLook.hBand && (tblLook.firstRow ? (r % 2 === 1) : (r % 2 === 0)));
      const isBand2H = row.cnfStyle?.band2H ?? (tblLook.hBand && (tblLook.firstRow ? (r > 0 && r % 2 === 0) : (r % 2 === 1)));

      let gridColumn = row.gridBefore;
      for (const cell of row.cells) {
        if (!cell) {continue;}
        const cellStart = gridColumn;
        const cellEnd = cellStart + cell.gridSpan;
        gridColumn = cellEnd;

        const cellFirstRow = cell.cnfStyle?.firstRow ?? isFirstRow;
        const cellLastRow = cell.cnfStyle?.lastRow ?? isLastRow;
        const cellBand1H = cell.cnfStyle?.band1H ?? isBand1H;
        const cellBand2H = cell.cnfStyle?.band2H ?? isBand2H;

        const cellFirstCol = cell.cnfStyle?.firstCol ?? (cellStart === 0 && tblLook.firstCol);
        const cellLastCol = cell.cnfStyle?.lastCol ?? (cellEnd === gridColumnCount && tblLook.lastCol);
        const firstBandedColumn = tblLook.firstCol ? 1 : 0;
        const cellBand1V = cell.cnfStyle?.band1V
          ?? (tblLook.vBand && rangeHasBand(cellStart, cellEnd, firstBandedColumn, 0));
        const cellBand2V = cell.cnfStyle?.band2V
          ?? (tblLook.vBand && rangeHasBand(cellStart, cellEnd, firstBandedColumn, 1));

        const cellNw = cell.cnfStyle?.nwCell ?? (cellFirstRow && cellFirstCol);
        const cellNe = cell.cnfStyle?.neCell ?? (cellFirstRow && cellLastCol);
        const cellSw = cell.cnfStyle?.swCell ?? (cellLastRow && cellFirstCol);
        const cellSe = cell.cnfStyle?.seCell ?? (cellLastRow && cellLastCol);

        const applies: Record<string, boolean> = {
          band1V: cellBand1V,
          band2V: cellBand2V,
          band1H: cellBand1H,
          band2H: cellBand2H,
          firstCol: cellFirstCol,
          lastCol: cellLastCol,
          firstRow: cellFirstRow,
          lastRow: cellLastRow,
          neCell: cellNe,
          nwCell: cellNw,
          seCell: cellSe,
          swCell: cellSw,
        };

        let condVanish = false;
        let condSpecVanish: boolean | undefined;

        if (condMap) {
          for (const type of TABLE_CONDITIONAL_ORDER) {
            if (applies[type]) {
              const cond = condMap.get(type);
              if (cond?.vanish !== undefined) {
                condVanish = condVanish !== cond.vanish;
              }
              if (cond?.specVanish !== undefined) {
                condSpecVanish = cond.specVanish;
              }
            }
          }
        }

        const condInfo = { vanish: condVanish, specVanish: condSpecVanish, tableStyleId };
        for (const run of cell.runs) {
          evaluateRun(run, condInfo);
        }
      }

      if (row.runs.length > 0) {
        let rowVanish = false;
        let rowSpecVanish: boolean | undefined;
        if (condMap) {
          const rowApplies: Record<string, boolean> = {
            band1H: isBand1H,
            band2H: isBand2H,
            firstRow: isFirstRow,
            lastRow: isLastRow,
          };
          for (const type of TABLE_CONDITIONAL_ORDER) {
            if (rowApplies[type]) {
              const cond = condMap.get(type);
              if (cond?.vanish !== undefined) {rowVanish = rowVanish !== cond.vanish;}
              if (cond?.specVanish !== undefined) {rowSpecVanish = cond.specVanish;}
            }
          }
        }
        const rowCondInfo = { vanish: rowVanish, specVanish: rowSpecVanish, tableStyleId };
        for (const run of row.runs) {
          evaluateRun(run, rowCondInfo);
        }
      }
    }

    for (const run of table.runs) {
      evaluateRun(run, { vanish: false, specVanish: undefined, tableStyleId });
    }
  };

  for (const tag of scanCurrentXmlTags(xml)) {
    if (tag.closing) {
      if (tag.isWord) {
        if (tag.localName === 'p') {
          paragraphStyles.pop();
        } else if (tag.localName === 'tc') {
          const curTable = tableStack[tableStack.length - 1];
          if (curTable) {
            curTable.activeCell = undefined;
          }
        } else if (tag.localName === 'tr') {
          const curTable = tableStack[tableStack.length - 1];
          if (curTable) {
            curTable.activeRow = undefined;
          }
        } else if (tag.localName === 'tbl') {
          const closed = tableStack.pop();
          if (closed) {
            evaluateTableRuns(closed);
          }
        } else if (tag.localName === 'r') {
          const run = runs.pop();
          if (run) {
            run.end = tag.end;
            if (tableStack.length === 0) {
              evaluateRun(run, undefined);
            }
          }
        }
      }
      parents.pop();
      continue;
    }
    const parent = parents[parents.length - 1];
    const owner = parents[parents.length - 2];
    if (tag.isWord) {
      if (tag.localName === 'tbl' && !tag.selfClosing) {
        tableStack.push({
          tblLook: {
            firstRow: true,
            lastRow: false,
            firstCol: false,
            lastCol: false,
            hBand: true,
            vBand: false,
          },
          rows: [],
          runs: [],
          declaredGridColumns: 0,
        });
      } else if (tag.localName === 'tblStyle' && parent === 'tblPr') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable) {
          curTable.tableStyle = tag.wordAttr('val');
        }
      } else if (tag.localName === 'tblLook' && parent === 'tblPr') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable) {
          curTable.tblLook = parseTblLook(tag);
        }
      } else if (tag.localName === 'gridCol' && parent === 'tblGrid') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable) {
          curTable.declaredGridColumns += 1;
        }
      } else if (tag.localName === 'tr' && !tag.selfClosing) {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable) {
          const newRow: TableRowState = { cells: [], runs: [], gridBefore: 0, gridAfter: 0 };
          curTable.activeRow = newRow;
          curTable.rows.push(newRow);
        }
      } else if (tag.localName === 'gridBefore' && parent === 'trPr') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable?.activeRow) {
          curTable.activeRow.gridBefore = gridWidth(tag, 0);
        }
      } else if (tag.localName === 'gridAfter' && parent === 'trPr') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable?.activeRow) {
          curTable.activeRow.gridAfter = gridWidth(tag, 0);
        }
      } else if (tag.localName === 'cnfStyle' && parent === 'trPr') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable?.activeRow) {
          curTable.activeRow.cnfStyle = parseCnfStyle(tag);
        }
      } else if (tag.localName === 'tc' && !tag.selfClosing) {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable?.activeRow) {
          const newCell: TableCellState = { runs: [], gridSpan: 1 };
          curTable.activeCell = newCell;
          curTable.activeRow.cells.push(newCell);
        }
      } else if (tag.localName === 'gridSpan' && parent === 'tcPr') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable?.activeCell) {
          curTable.activeCell.gridSpan = gridWidth(tag, 1, 1);
        }
      } else if (tag.localName === 'cnfStyle' && parent === 'tcPr') {
        const curTable = tableStack[tableStack.length - 1];
        if (curTable?.activeCell) {
          curTable.activeCell.cnfStyle = parseCnfStyle(tag);
        }
      } else if (tag.localName === 'p' && !tag.selfClosing) {
        paragraphStyles.push(undefined);
      } else if (tag.localName === 'pStyle' && parent === 'pPr' && owner === 'p') {
        if (paragraphStyles.length > 0) {
          paragraphStyles[paragraphStyles.length - 1] = tag.wordAttr('val');
        }
      } else if (tag.localName === 'r' && !tag.selfClosing) {
        const run: Run = {
          start: tag.start,
          paragraphStyle: paragraphStyles[paragraphStyles.length - 1],
        };
        runs.push(run);
        ranges.push(run);
        const curTable = tableStack[tableStack.length - 1];
        if (curTable) {
          if (curTable.activeCell) {
            curTable.activeCell.runs.push(run);
          } else if (curTable.activeRow) {
            curTable.activeRow.runs.push(run);
          } else {
            curTable.runs.push(run);
          }
        }
      } else if (parent === 'rPr' && owner === 'r') {
        const run = runs[runs.length - 1];
        if (run) {
          if (tag.localName === 'rStyle') {run.characterStyle = tag.wordAttr('val');}
          else if (tag.localName === 'vanish' || tag.localName === 'specVanish') {
            run[tag.localName === 'vanish' ? 'vanish' : 'specVanish'] = parseOnOff(tag.wordAttr('val'));
          }
        }
      }
    }
    if (!tag.selfClosing) {parents.push(tag.isWord ? tag.localName : undefined);}
  }
  while (tableStack.length > 0) {
    const closed = tableStack.pop();
    if (closed) {
      evaluateTableRuns(closed);
    }
  }
  let hasHiddenRange = false;
  for (const range of ranges) {
    if (range.hidden && range.end !== undefined) {
      hasHiddenRange = true;
      break;
    }
  }
  if (!hasHiddenRange) {return xml;}
  const output: string[] = [];
  let cursor = 0;
  for (const range of ranges) {
    if (!range.hidden || range.end === undefined) {continue;}
    if (range.start >= cursor) {output.push(xml.slice(cursor, range.start));}
    cursor = Math.max(cursor, range.end);
  }
  output.push(xml.slice(cursor));
  return output.join('');
}

/** Reads a logical-table-grid width without trusting malformed XML values. */
function gridWidth(tag: ScopedXmlTag, fallback: number, minimum = 0): number {
  const value = tag.wordAttr('val');
  if (value === undefined || !/^\d+$/.test(value)) {
    return fallback;
  }
  const width = Number(value);
  return Number.isSafeInteger(width) && width >= minimum ? width : fallback;
}

/** Whether [start, end) covers a vertical table-style band of the requested parity. */
function rangeHasBand(start: number, end: number, firstBandedColumn: number, parity: 0 | 1): boolean {
  const first = Math.max(start, firstBandedColumn);
  return first < end && (((first - firstBandedColumn) % 2 === parity) || end - first >= 2);
}
