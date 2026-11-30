/**
 * An Outlook / Microsoft 365 "published calendar" feed, end to end through the
 * iCal subscription sync (fork addition; see docs/features/OUTLOOK-ICS.md).
 *
 * Outlook writes Windows time zone names (`TZID=Eastern Standard Time`) and its
 * own VTIMEZONE blocks rather than IANA names, and it marks free/busy with
 * X-MICROSOFT-CDO-BUSYSTATUS. The feed is parsed by the real node-ical; only
 * the fetch and the database are mocked, as in ical-edited-occurrences.test.ts.
 */
const mockFindFirst = jest.fn();
const mockFindMany = jest.fn().mockResolvedValue([]);
const mockOnConflictDoUpdate = jest.fn().mockResolvedValue(undefined);
const mockInsertValues = jest.fn().mockReturnValue({ onConflictDoUpdate: mockOnConflictDoUpdate });
const mockUpdateSet = jest.fn().mockReturnValue({ where: jest.fn().mockResolvedValue(undefined) });
const mockFromURL = jest.fn();

jest.mock('@/lib/db/client', () => ({
  db: {
    query: {
      calendarSources: { findFirst: (...a: unknown[]) => mockFindFirst(...a), findMany: jest.fn() },
      events: { findMany: (...a: unknown[]) => mockFindMany(...a), findFirst: jest.fn() },
    },
    select: () => ({ from: () => ({ where: jest.fn().mockResolvedValue([]) }) }),
    insert: () => ({ values: mockInsertValues }),
    update: () => ({ set: mockUpdateSet }),
    delete: () => ({ where: jest.fn().mockResolvedValue(undefined) }),
  },
}));
jest.mock('@/lib/db/schema', () => ({
  calendarSources: { id: 'id', provider: 'provider', enabled: 'enabled' },
  events: { calendarSourceId: 'calendarSourceId', externalEventId: 'externalEventId', startTime: 'startTime', id: 'id', pendingDeletion: 'pendingDeletion' },
  dismissedEvents: { calendarSourceId: 'calendarSourceId', externalEventId: 'externalEventId' },
}));
jest.mock('@/lib/integrations/google-calendar', () => ({}));
jest.mock('@/lib/integrations/caldav', () => ({}));
jest.mock('@/lib/utils/crypto', () => ({ decrypt: (v: string) => v, encrypt: (v: string) => v }));
jest.mock('@/lib/householdTimezone', () => ({ getHouseholdTimezone: jest.fn().mockResolvedValue('America/New_York') }));
jest.mock('@/lib/services/fetchIcal', () => ({ fetchIcal: (...a: unknown[]) => mockFromURL(...a) }));
jest.spyOn(console, 'log').mockImplementation(() => {});
jest.spyOn(console, 'error').mockImplementation(() => {});

import ical from 'node-ical';
import { zonedWallTimeToUtc } from '@/lib/utils/zonedDate';
import { syncIcalCalendarSource } from '../calendar-sync';

const DAY = 86_400_000;
// A Monday one to two weeks out, so events stay inside the sync window.
const base = new Date(Date.now() + 7 * DAY);
base.setUTCDate(base.getUTCDate() + ((8 - base.getUTCDay()) % 7));
const at = (days: number) => new Date(base.getTime() + days * DAY);
const ymd = (d: Date) => d.toISOString().slice(0, 10);
const compact = (d: Date) => ymd(d).replace(/-/g, '');

// The VTIMEZONE block Outlook emits for Eastern time, abridged.
const EASTERN_VTIMEZONE = [
  'BEGIN:VTIMEZONE',
  'TZID:Eastern Standard Time',
  'BEGIN:STANDARD',
  'DTSTART:16010101T020000',
  'TZOFFSETFROM:-0400',
  'TZOFFSETTO:-0500',
  'RRULE:FREQ=YEARLY;INTERVAL=1;BYDAY=1SU;BYMONTH=11',
  'END:STANDARD',
  'BEGIN:DAYLIGHT',
  'DTSTART:16010101T020000',
  'TZOFFSETFROM:-0500',
  'TZOFFSETTO:-0400',
  'RRULE:FREQ=YEARLY;INTERVAL=1;BYDAY=2SU;BYMONTH=3',
  'END:DAYLIGHT',
  'END:VTIMEZONE',
];

function outlookFeed(...vevents: string[][]): string {
  return [
    'BEGIN:VCALENDAR',
    'PRODID:Microsoft Exchange Server 2010',
    'VERSION:2.0',
    'METHOD:PUBLISH',
    'X-WR-CALNAME:Calendar',
    ...EASTERN_VTIMEZONE,
    ...vevents.flatMap((v) => ['BEGIN:VEVENT', ...v, 'END:VEVENT']),
    'END:VCALENDAR',
  ].join('\r\n');
}

async function sync(ics: string) {
  mockFindFirst.mockResolvedValue({ id: 'ical-1', provider: 'ical', icalUrl: 'https://outlook.live.com/owa/calendar/x/y/calendar.ics', enabled: true });
  mockFromURL.mockResolvedValue(ical.sync.parseICS(ics));
  await syncIcalCalendarSource('ical-1');
  return mockInsertValues.mock.calls.map(([row]) => row as {
    externalEventId: string; title: string; startTime: Date; endTime: Date; allDay: boolean | null;
  });
}

beforeEach(() => jest.clearAllMocks());

describe('Outlook published-calendar feed', () => {
  it('reads a single event in a Windows-named zone at the right instant', async () => {
    const rows = await sync(outlookFeed([
      'UID:040000008200E00074C5B7101A82E008-single',
      `DTSTART;TZID=Eastern Standard Time:${compact(at(1))}T090000`,
      `DTEND;TZID=Eastern Standard Time:${compact(at(1))}T100000`,
      'SUMMARY:Dentist',
      'X-MICROSOFT-CDO-BUSYSTATUS:BUSY',
    ]));
    expect(rows).toHaveLength(1);
    expect(rows[0].title).toBe('Dentist');
    expect(rows[0].startTime.toISOString()).toBe(zonedWallTimeToUtc(ymd(at(1)), '09:00', 'America/New_York').toISOString());
    expect(rows[0].endTime.toISOString()).toBe(zonedWallTimeToUtc(ymd(at(1)), '10:00', 'America/New_York').toISOString());
  });

  it('reads UTC events as they are', async () => {
    const rows = await sync(outlookFeed([
      'UID:utc-1', `DTSTART:${compact(at(2))}T150000Z`, `DTEND:${compact(at(2))}T160000Z`, 'SUMMARY:Call',
    ]));
    expect(rows).toHaveLength(1);
    expect(rows[0].startTime.toISOString()).toBe(`${ymd(at(2))}T15:00:00.000Z`);
  });

  it('expands a weekly series in a Windows-named zone, keeping the wall-clock time', async () => {
    const rows = await sync(outlookFeed([
      'UID:weekly-1',
      `DTSTART;TZID=Eastern Standard Time:${compact(at(0))}T130000`,
      `DTEND;TZID=Eastern Standard Time:${compact(at(0))}T140000`,
      'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Staff meeting',
    ]));
    expect(rows).toHaveLength(3);
    [0, 7, 14].forEach((offset, i) => {
      const expected = zonedWallTimeToUtc(ymd(at(offset)), '13:00', 'America/New_York').toISOString();
      expect(rows.map((r) => r.startTime.toISOString())).toContain(expected);
      expect(rows[i].title).toBe('Staff meeting');
    });
  });

  it('reads an all-day event as all-day', async () => {
    const rows = await sync(outlookFeed([
      'UID:allday-1', `DTSTART;VALUE=DATE:${compact(at(3))}`, `DTEND;VALUE=DATE:${compact(at(4))}`, 'SUMMARY:Conference',
    ]));
    expect(rows).toHaveLength(1);
    expect(rows[0].allDay).toBe(true);
  });
});
