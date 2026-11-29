/**
 * Helpers for the generic property trees (`El`) that carry Word properties
 * such as `w:pPr` and `w:rPr` children.
 *
 * Every helper returns new arrays and leaves its input alone, so a property
 * list that is not changed stays the very same object and compares equal.
 */
import type { Attrs, El } from '@office-zero/engine-client';

export function child(list: readonly El[] | undefined, name: string): El | undefined {
  return list?.find((el) => el.n === name);
}

export function attr(el: El | undefined, name: string): string | undefined {
  return el?.a?.find(([key]) => key === name)?.[1];
}

/** The `w:val` of a child, such as the size in `w:sz`. */
export function val(list: readonly El[] | undefined, name: string): string | undefined {
  return attr(child(list, name), 'w:val');
}

export function numberAttr(el: El | undefined, name: string): number | undefined {
  const raw = attr(el, name);
  if (raw === undefined) return undefined;
  const value = Number.parseFloat(raw);
  return Number.isFinite(value) ? value : undefined;
}

const OFF = new Set(['0', 'false', 'off', 'none']);

/**
 * Whether an on/off property such as `w:b` is on: present with no value or
 * a true value. Undefined when it is not set at all.
 */
export function onOff(list: readonly El[] | undefined, name: string): boolean | undefined {
  const el = child(list, name);
  if (!el) return undefined;
  const value = attr(el, 'w:val');
  return value === undefined || !OFF.has(value);
}

export function withAttr(attrs: Attrs | undefined, name: string, value: string | null): Attrs {
  const rest = (attrs ?? []).filter(([key]) => key !== name);
  if (value === null) return rest;
  const index = (attrs ?? []).findIndex(([key]) => key === name);
  if (index < 0) return [...rest, [name, value]];
  const next = [...(attrs ?? [])];
  next[index] = [name, value];
  return next;
}

/** Replaces, adds or (with `null`) removes the child named `el.n` or `name`. */
export function setChild(list: readonly El[] | undefined, name: string, el: El | null): El[] {
  const current = list ?? [];
  const index = current.findIndex((candidate) => candidate.n === name);
  if (el === null) return index < 0 ? [...current] : current.filter((_, i) => i !== index);
  if (index < 0) return [...current, el];
  const next = [...current];
  next[index] = el;
  return next;
}

/** Sets one attribute of a child, creating the child if needed. */
export function setChildAttr(
  list: readonly El[] | undefined,
  name: string,
  key: string,
  value: string | null,
): El[] {
  const existing = child(list, name);
  const attrs = withAttr(existing?.a, key, value);
  if (attrs.length === 0 && !existing?.c?.length) return setChild(list, name, null);
  return setChild(list, name, { ...existing, n: name, a: attrs });
}

export function el(name: string, attrs?: Record<string, string | number>, children?: El[]): El {
  const out: El = { n: name };
  if (attrs) out.a = Object.entries(attrs).map(([key, value]) => [key, String(value)]);
  if (children) out.c = children;
  return out;
}

/** Deep equality for the plain data that travels to and from the core. */
export function same(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return false;
  if (Array.isArray(a)) {
    if (!Array.isArray(b) || a.length !== b.length) return false;
    return a.every((item, index) => same(item, b[index]));
  }
  if (Array.isArray(b)) return false;
  const left = Object.entries(a).filter(([, value]) => value !== undefined);
  const right = Object.entries(b).filter(([, value]) => value !== undefined);
  if (left.length !== right.length) return false;
  const lookup = b as Record<string, unknown>;
  return left.every(([key, value]) => same(value, lookup[key]));
}

/** Twentieths of a point to CSS pixels. */
export const twipsToPx = (twips: number) => twips / 15;
export const pxToTwips = (px: number) => Math.round(px * 15);
/** English Metric Units (914,400 per inch) to CSS pixels. */
export const emuToPx = (emu: number) => emu / 9525;
export const pxToEmu = (px: number) => Math.round(px * 9525);
