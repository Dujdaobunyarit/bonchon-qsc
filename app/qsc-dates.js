const INVALID_DATE = () => new Date(0);

const normalizeYear = (year) => (year >= 2400 ? year - 543 : year);

const localCalendarDate = (year, month, day) => {
  const y = normalizeYear(Number(year));
  const m = Number(month);
  const d = Number(day);
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d))
    return INVALID_DATE();
  const value = new Date(y, m - 1, d, 12, 0, 0, 0);
  return value.getFullYear() === y &&
    value.getMonth() === m - 1 &&
    value.getDate() === d
    ? value
    : INVALID_DATE();
};

export function dateVal(value) {
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return INVALID_DATE();
    // SheetJS Date cells represent Excel's calendar value in UTC. Rebuild the
    // same calendar day locally so a midnight value never slips a day/month.
    return localCalendarDate(
      value.getUTCFullYear(),
      value.getUTCMonth() + 1,
      value.getUTCDate(),
    );
  }

  if (typeof value === "number" && Number.isFinite(value)) {
    const utc = new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000);
    return localCalendarDate(
      utc.getUTCFullYear(),
      utc.getUTCMonth() + 1,
      utc.getUTCDate(),
    );
  }

  const text = String(value ?? "").trim();
  if (!text) return INVALID_DATE();

  if (/^\d+(?:\.\d+)?$/.test(text)) return dateVal(Number(text));

  let match = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\D.*)?$/);
  if (match) return localCalendarDate(match[1], match[2], match[3]);

  match = text.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})(?:\D.*)?$/);
  if (match) {
    let first = Number(match[1]);
    let second = Number(match[2]);
    let year = Number(match[3]);
    if (year < 100) year += 2000;
    // Thai files are day/month/year. Still accept an unambiguous US month/day
    // string when the second number is greater than 12.
    const month = second > 12 && first <= 12 ? first : second;
    const day = second > 12 && first <= 12 ? second : first;
    return localCalendarDate(year, month, day);
  }

  const parsed = new Date(text);
  return Number.isNaN(parsed.getTime())
    ? INVALID_DATE()
    : localCalendarDate(
        parsed.getFullYear(),
        parsed.getMonth() + 1,
        parsed.getDate(),
      );
}

export function dateKey(date) {
  if (!(date instanceof Date) || date.getTime() <= 0) return "";
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

export function inDateRange(date, start, end) {
  const value = dateKey(date);
  return Boolean(value && value >= start && value <= end);
}
