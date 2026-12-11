import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import {
  addDays,
  daysFromToday,
  describeDue,
  formatDate,
  fromSharePointDate,
  parseDateOnly,
  todayDateOnly,
  toSharePointDate,
} from '../src/webparts/smartOnboarding/utils/dateUtils';

describe('fromSharePointDate', () => {
  it('reads local midnight for a US Pacific site (UTC-8)', () => {
    assert.equal(fromSharePointDate('2026-12-15T08:00:00Z'), '2026-12-15');
  });
  it('reads midnight UTC', () => {
    assert.equal(fromSharePointDate('2026-12-15T00:00:00Z'), '2026-12-15');
  });
  it('reads local midnight for a site ahead of UTC (UTC+10 is the previous day at 14:00Z)', () => {
    assert.equal(fromSharePointDate('2026-12-14T14:00:00Z'), '2026-12-15');
  });
  it('returns an empty string for blank or invalid input', () => {
    assert.equal(fromSharePointDate(''), '');
    assert.equal(fromSharePointDate(null), '');
    assert.equal(fromSharePointDate(undefined), '');
    assert.equal(fromSharePointDate('not a date'), '');
  });
});

describe('toSharePointDate', () => {
  it('writes midday UTC so the calendar date survives time zones', () => {
    assert.equal(toSharePointDate('2026-12-15'), '2026-12-15T12:00:00Z');
  });
  it('rejects anything that is not YYYY-MM-DD', () => {
    assert.equal(toSharePointDate(''), null);
    assert.equal(toSharePointDate('12/15/2026'), null);
    assert.equal(toSharePointDate('2026-12-15T00:00:00Z'), null);
  });
});

describe('addDays', () => {
  it('adds and subtracts across month and year boundaries', () => {
    assert.equal(addDays('2026-12-30', 3), '2027-01-02');
    assert.equal(addDays('2027-01-02', -3), '2026-12-30');
    assert.equal(addDays('2026-03-01', -1), '2026-02-28');
  });
  it('handles leap years', () => {
    assert.equal(addDays('2028-02-28', 1), '2028-02-29');
    assert.equal(addDays('2027-02-28', 1), '2027-03-01');
  });
  it('is stable across daylight saving changes', () => {
    assert.equal(addDays('2026-03-07', 2), '2026-03-09');
    assert.equal(addDays('2026-10-31', 2), '2026-11-02');
    assert.equal(addDays('2026-11-01', 0), '2026-11-01');
  });
  it('returns empty for an invalid date', () => {
    assert.equal(addDays('', 5), '');
    assert.equal(addDays('soon', 5), '');
  });
});

describe('parseDateOnly', () => {
  it('parses a valid date and rejects others', () => {
    assert.ok(parseDateOnly('2026-12-15') instanceof Date);
    assert.equal(parseDateOnly('2026-12'), null);
    assert.equal(parseDateOnly(''), null);
  });
});

describe('daysFromToday and describeDue', () => {
  const today = todayDateOnly();
  it('counts whole days from today', () => {
    assert.equal(daysFromToday(today), 0);
    assert.equal(daysFromToday(addDays(today, 5)), 5);
    assert.equal(daysFromToday(addDays(today, -2)), -2);
    assert.equal(daysFromToday('bad'), null);
  });
  it('words the due date', () => {
    assert.equal(describeDue(today), 'Due today');
    assert.equal(describeDue(addDays(today, 1)), 'Due tomorrow');
    assert.equal(describeDue(addDays(today, 4)), 'Due in 4 days');
    assert.equal(describeDue(addDays(today, -1)), 'Overdue by 1 day');
    assert.equal(describeDue(addDays(today, -3)), 'Overdue by 3 days');
    assert.equal(describeDue('bad'), '');
  });
});

describe('formatDate', () => {
  it('formats a date and returns empty for invalid input', () => {
    assert.match(formatDate('2026-12-15'), /2026/);
    assert.equal(formatDate(''), '');
  });
});
