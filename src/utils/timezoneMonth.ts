/**
 * Timezone-aware evaluation month helpers.
 * Automatically derives YYYY-MM using the user's local IANA timezone.
 */

export function getLocalTimeZone(): string {
  try {
    return Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC';
  } catch {
    return 'UTC';
  }
}

export function getCurrentMonthInTimeZone(timeZone?: string, date: Date = new Date()): string {
  const tz = timeZone || getLocalTimeZone();
  try {
    const formatter = new Intl.DateTimeFormat('en-CA', {
      timeZone: tz,
      year: 'numeric',
      month: '2-digit',
    });
    const parts = formatter.formatToParts(date);
    const year = parts.find((p) => p.type === 'year')?.value;
    const month = parts.find((p) => p.type === 'month')?.value;
    if (year && month && /^\d{4}$/.test(year) && /^\d{2}$/.test(month)) {
      return `${year}-${month}`;
    }
  } catch {
    // Fallback to local clock if IANA timezone string is unsupported
  }

  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  return `${y}-${m}`;
}
