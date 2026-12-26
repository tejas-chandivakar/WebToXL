// Excel date systems.
//
// 1900 system (default): serial 1 = 1900-01-01. Excel wrongly treats 1900 as a
// leap year (serial 60 = the non-existent 1900-02-29), so serials from 61 on are
// days since 1899-12-30 and earlier ones are days since 1899-12-31.
//
// 1904 system (old Mac files): serial 0 = 1904-01-01, no leap-year bug.
//
// The wall-clock time of the Date (local time) is written, which matches what
// the user saw on the page.

const MS_PER_DAY = 86_400_000;
const EPOCH_1899_12_30 = Date.UTC(1899, 11, 30);
const EPOCH_1904_01_01 = Date.UTC(1904, 0, 1);
export const MIN_DATE_SERIAL = 1; // 1900-01-01
export const MAX_DATE_SERIAL = 2_958_465; // 9999-12-31 in the 1900 system
const MAX_DATE_SERIAL_1904 = MAX_DATE_SERIAL - 1462;

/**
 * @param {Date} date
 * @param {{ date1904?: boolean }} [options]
 * @returns {number | null} serial number, or null if Excel cannot represent it
 */
export function dateToSerial(date, { date1904 = false } = {}) {
  const t = date.getTime();
  if (Number.isNaN(t)) return null;
  const wallClock = Date.UTC(
    date.getFullYear(), date.getMonth(), date.getDate(),
    date.getHours(), date.getMinutes(), date.getSeconds(), date.getMilliseconds(),
  );
  if (date1904) {
    const serial = (wallClock - EPOCH_1904_01_01) / MS_PER_DAY;
    return serial < 0 || serial >= MAX_DATE_SERIAL_1904 + 1 ? null : serial;
  }
  let serial = (wallClock - EPOCH_1899_12_30) / MS_PER_DAY;
  if (serial < 61) serial -= 1;
  if (serial < MIN_DATE_SERIAL || serial >= MAX_DATE_SERIAL + 1) return null;
  return serial;
}

/** true when the Date has no time-of-day part */
export function isDateOnly(date) {
  return date.getHours() === 0 && date.getMinutes() === 0
    && date.getSeconds() === 0 && date.getMilliseconds() === 0;
}
