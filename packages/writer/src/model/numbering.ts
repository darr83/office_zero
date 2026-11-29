/**
 * List numbering: which paragraphs are numbered, and the marker each shows.
 */
import type { El, Level, Numbering } from '@office-zero/engine-client';
import { attr, child, numberAttr, val } from './props';

export type ListKind = 'bullet' | 'decimal';

/** Word's private-use bullet characters from Symbol and Wingdings, as Unicode. */
const BULLETS: Record<number, string> = {
  0xf0b7: '•',
  0xf0a7: '▪',
  0xf0a8: '◦',
  0xf0d8: '➢',
  0xf076: '❖',
  0xf0fc: '✓',
  0xf06e: '■',
  0xf071: '❑',
  0xf075: '◆',
  0xf0e8: '➔',
  0xf0f0: '⇨',
  0xf0de: '→',
  0xf02d: '–',
};

export function bulletText(text: string): string {
  return [...text].map((ch) => BULLETS[ch.codePointAt(0) ?? 0] ?? ch).join('');
}

function roman(value: number): string {
  const table: [number, string][] = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ];
  let rest = Math.max(1, Math.min(value, 3999));
  let out = '';
  for (const [size, letters] of table) {
    while (rest >= size) {
      out += letters;
      rest -= size;
    }
  }
  return out;
}

function letters(value: number): string {
  // Word repeats the letter: a, b, ... z, aa, bb, ...
  const n = Math.max(1, value);
  const letter = String.fromCharCode(97 + ((n - 1) % 26));
  return letter.repeat(Math.floor((n - 1) / 26) + 1);
}

/** A counter value in a number format such as `lowerRoman`. */
export function formatNumber(value: number, format: string): string {
  switch (format) {
    case 'lowerLetter':
      return letters(value);
    case 'upperLetter':
      return letters(value).toUpperCase();
    case 'lowerRoman':
      return roman(value);
    case 'upperRoman':
      return roman(value).toUpperCase();
    case 'decimalZero':
      return value < 10 ? `0${value}` : String(value);
    case 'ordinal': {
      const tens = value % 100;
      const suffix =
        tens >= 11 && tens <= 13 ? 'th' : (['th', 'st', 'nd', 'rd'][value % 10] ?? 'th');
      return `${value}${suffix}`;
    }
    case 'none':
      return '';
    default:
      return String(value);
  }
}

/** The definition Office Zero gives a new list. It matches what the core writes on save. */
export function newListLevels(kind: ListKind): Level[] {
  return Array.from({ length: 9 }, (_, ilvl) => ({
    ilvl,
    start: 1,
    fmt:
      kind === 'decimal'
        ? (['decimal', 'lowerLetter', 'lowerRoman'][ilvl % 3] ?? 'decimal')
        : 'bullet',
    text: kind === 'decimal' ? `%${ilvl + 1}.` : (['•', '◦', '▪'][ilvl % 3] ?? '•'),
    jc: 'left',
    ppr: [
      {
        n: 'w:ind',
        a: [
          ['w:left', String(720 * (ilvl + 1))],
          ['w:hanging', '360'],
        ],
      },
    ],
  }));
}

export interface ListMarker {
  text: string;
  /** Run properties for the marker, from the level. */
  rpr: El[];
  /** What follows the marker: a tab, a space or nothing. */
  suffix: 'tab' | 'space' | 'nothing';
  /** Paragraph properties from the level, mostly the indent. */
  ppr: El[];
  jc: string;
}

/** The numbering definitions of a document, plus lists made in the editor. */
export class NumberingTable {
  private readonly levels = new Map<number, Map<number, Level>>();
  private readonly starts = new Map<number, Map<number, number>>();
  private readonly kinds = new Map<number, ListKind>();

  constructor(numbering: Numbering) {
    const abstracts = new Map(numbering.abstracts.map((a) => [a.id, a.levels]));
    for (const num of numbering.nums) {
      const levels = new Map<number, Level>();
      for (const level of abstracts.get(num.abstractId) ?? []) levels.set(level.ilvl, level);
      const starts = new Map<number, number>();
      for (const override of num.overrides ?? []) {
        if (override.level) levels.set(override.ilvl, override.level);
        if (override.start !== undefined) starts.set(override.ilvl, override.start);
      }
      this.levels.set(num.id, levels);
      this.starts.set(num.id, starts);
    }
  }

  /** Registers a list made in the editor under its placeholder number. */
  addNewList(placeholder: number, kind: ListKind): void {
    const levels = new Map<number, Level>();
    for (const level of newListLevels(kind)) levels.set(level.ilvl, level);
    this.levels.set(placeholder, levels);
    this.starts.set(placeholder, new Map());
    this.kinds.set(placeholder, kind);
  }

  level(numId: number, ilvl: number): Level | undefined {
    return this.levels.get(numId)?.get(ilvl);
  }

  has(numId: number): boolean {
    return this.levels.has(numId);
  }

  /** Whether a list shows bullets or numbers, judged by its first level. */
  kindOf(numId: number): ListKind | undefined {
    const known = this.kinds.get(numId);
    if (known) return known;
    const level = this.level(numId, 0);
    if (!level) return undefined;
    return level.fmt === 'bullet' ? 'bullet' : 'decimal';
  }

  start(numId: number, ilvl: number): number {
    return this.starts.get(numId)?.get(ilvl) ?? this.level(numId, ilvl)?.start ?? 1;
  }
}

/** The list a paragraph belongs to, from its own properties or its style's. */
export function numberingOf(
  ppr: readonly El[],
  stylePpr: readonly El[],
): { numId: number; ilvl: number } | null {
  const own = child(ppr, 'w:numPr');
  const style = child(stylePpr, 'w:numPr');
  const numId =
    numberAttr(child(own?.c, 'w:numId'), 'w:val') ??
    numberAttr(child(style?.c, 'w:numId'), 'w:val');
  if (numId === undefined || numId === 0) return null;
  const ilvl =
    numberAttr(child(own?.c, 'w:ilvl'), 'w:val') ??
    numberAttr(child(style?.c, 'w:ilvl'), 'w:val') ??
    0;
  return { numId, ilvl: Math.max(0, Math.min(8, ilvl)) };
}

/** Counts list items in document order and makes each paragraph's marker. */
export class ListCounter {
  private readonly counters = new Map<number, number[]>();

  constructor(private readonly table: NumberingTable) {}

  next(numId: number, ilvl: number): ListMarker | null {
    const level = this.table.level(numId, ilvl);
    if (!level) return null;
    let counts = this.counters.get(numId);
    if (!counts) {
      counts = [];
      this.counters.set(numId, counts);
    }
    for (let lower = 0; lower < ilvl; lower += 1) {
      counts[lower] ??= this.table.start(numId, lower);
    }
    counts[ilvl] = counts[ilvl] === undefined ? this.table.start(numId, ilvl) : counts[ilvl] + 1;
    counts.length = ilvl + 1;
    let text: string;
    if (level.fmt === 'bullet') {
      text = bulletText(level.text);
    } else {
      text = level.text.replace(/%([1-9])/g, (_, digit: string) => {
        const at = Number(digit) - 1;
        const value = counts![at] ?? this.table.start(numId, at);
        const format = at === ilvl ? level.fmt : (this.table.level(numId, at)?.fmt ?? 'decimal');
        return formatNumber(value, format);
      });
    }
    const suffix = val(level.ppr, 'w:suff') ?? attr(child(level.ppr, 'w:suff'), 'w:val');
    return {
      text,
      rpr: level.rpr ?? [],
      ppr: level.ppr ?? [],
      jc: level.jc ?? 'left',
      suffix: suffix === 'space' ? 'space' : suffix === 'nothing' ? 'nothing' : 'tab',
    };
  }
}
