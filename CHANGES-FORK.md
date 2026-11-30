# Changes in this fork versus upstream

Upstream: https://github.com/sandydargoport/prism (remote `upstream`).
Keep this list current so upstream merges stay easy.

## Added

- `docs/features/OUTLOOK-ICS.md` - how to show an Outlook / Microsoft 365 calendar through a published ICS link, and what that route cannot do.
- `src/lib/services/__tests__/ical-outlook-feed.test.ts` - tests an Outlook-shaped feed (Windows time zone names, UTC, weekly series, all-day) through the existing iCal sync.
- `CHANGES-FORK.md` - this file.

## Modified

- `mkdocs.yml` - one nav line for the Outlook page.

## Not changed

No application code, schema or migrations yet.

## Decisions

- Everything is read-only except chores.
- Paprika is set aside for now.
- A Microsoft Graph calendar adapter is only built if ICS proves insufficient.
