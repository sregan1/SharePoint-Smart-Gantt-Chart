import { format } from 'date-fns';

/**
 * How dates are shown across the web part (set by the page owner in the
 * property pane). The default keeps the historical English "Jan 5, 2026" style
 * so existing pages look the same after an upgrade.
 */
export type DateFormatKey = 'mdy-text' | 'dmy-text' | 'mdy' | 'dmy' | 'ymd' | 'site';

export const DATE_FORMAT_KEYS: DateFormatKey[] = ['mdy-text', 'dmy-text', 'mdy', 'dmy', 'ymd', 'site'];
export const DEFAULT_DATE_FORMAT: DateFormatKey = 'mdy-text';

// date-fns patterns for a full date (with year) and a short one (day and month only).
const FULL: Record<Exclude<DateFormatKey, 'site'>, string> = {
  'mdy-text': 'MMM d, yyyy',
  'dmy-text': 'd MMM yyyy',
  mdy: 'MM/dd/yyyy',
  dmy: 'dd/MM/yyyy',
  ymd: 'yyyy-MM-dd',
};
const SHORT: Record<Exclude<DateFormatKey, 'site'>, string> = {
  'mdy-text': 'MMM d',
  'dmy-text': 'd MMM',
  mdy: 'MM/dd',
  dmy: 'dd/MM',
  ymd: 'MM-dd',
};

let current: DateFormatKey = DEFAULT_DATE_FORMAT;

export function normalizeDateFormat(value: unknown): DateFormatKey {
  return DATE_FORMAT_KEYS.indexOf(value as DateFormatKey) !== -1 ? (value as DateFormatKey) : DEFAULT_DATE_FORMAT;
}

export function setDateFormat(value: unknown): void {
  current = normalizeDateFormat(value);
}

export function getDateFormat(): DateFormatKey {
  return current;
}

// "Match page language": Intl formatting in the page's language (cached per language + shape).
const intlCache: Record<string, Intl.DateTimeFormat> = {};
function siteFormat(d: Date, withYear: boolean): string {
  const lang = typeof document !== 'undefined' && document.documentElement ? document.documentElement.lang : '';
  const key = `${lang}|${withYear ? 'f' : 's'}`;
  let f = intlCache[key];
  if (!f) {
    const options: Intl.DateTimeFormatOptions = withYear
      ? { year: 'numeric', month: 'short', day: 'numeric' }
      : { month: 'short', day: 'numeric' };
    try {
      f = new Intl.DateTimeFormat(lang || undefined, options);
    } catch {
      f = new Intl.DateTimeFormat(undefined, options);
    }
    intlCache[key] = f;
  }
  return f.format(d);
}

/** A date with its year, in the configured style. */
export function formatFullDate(d: Date): string {
  return current === 'site' ? siteFormat(d, true) : format(d, FULL[current]);
}

/** A date without the year (axis labels, compact cards), in the configured style. */
export function formatShortDate(d: Date): string {
  return current === 'site' ? siteFormat(d, false) : format(d, SHORT[current]);
}

/**
 * Dates in spreadsheet exports. Excel exports have always used MM/dd/yyyy, so the default
 * style keeps that; any other configured style is used as chosen.
 */
export function formatDataDate(d: Date): string {
  return current === 'mdy-text' ? format(d, 'MM/dd/yyyy') : formatFullDate(d);
}
