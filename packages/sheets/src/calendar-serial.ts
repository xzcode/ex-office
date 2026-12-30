// SPDX-License-Identifier: MIT
/** Calendar/serial primitives without formula or renderer dependencies. */
import {assert} from '@office-ex/contracts';
export const dayMilliseconds = 864e5;
export function utcDate(year:number, month:number, day:number): Date {
  const date = /* @__PURE__ */ new Date(0);
  date.setUTCFullYear(year, month - 1, day);
  date.setUTCHours(0, 0, 0, 0);
  return date;
}
export function dateToSerial(year:number, month:number, day:number, dateSystem: "1900"|"1904" = "1900"):number {
  assert([year, month, day].every(Number.isInteger) && year >= 1 && year <= 9999 && month >= 1 && month <= 12 && day >= 1 && day <= 31, "invalid", "Invalid calendar date");
  if (dateSystem === "1900" && year === 1900 && month === 2 && day === 29) return 60;
  const date = utcDate(year, month, day);
  assert(date.getUTCFullYear() === year && date.getUTCMonth() + 1 === month && date.getUTCDate() === day, "invalid", "Invalid calendar date");
  if (dateSystem === "1904") return (date.getTime() - utcDate(1904, 1, 1).getTime()) / dayMilliseconds;
  const serial = (date.getTime() - utcDate(1899, 12, 31).getTime()) / dayMilliseconds;
  return serial >= 60 ? serial + 1 : serial;
}
