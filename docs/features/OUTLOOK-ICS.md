# Outlook calendars (published ICS link)

Show an Outlook.com, Microsoft 365 or Exchange calendar in Prism with no app registration and no sign-in. Outlook publishes the calendar as an `.ics` link, and Prism subscribes to it like any [iCal subscription](CALENDAR.md#ical-subscriptions-read-only).

This is the simple route. It is read-only, and it has limits, listed below.

## Set it up

### 1. Publish the calendar in Outlook

**Outlook.com or Microsoft 365 on the web**

1. Open Outlook on the web, click the gear icon, then **View all Outlook settings > Calendar > Shared calendars**.
2. Under **Publish a calendar**, choose the calendar and set the permission to **Can view all details** (or **Can view when I'm busy** if you only want blocks of time).
3. Click **Publish**, then copy the **ICS** link. Do not use the HTML link.

If **Publish a calendar** is missing, your organisation has turned it off. Only your administrator can change that. In that case ask them to allow calendar publishing for your mailbox, or use the Graph route described at the end of this page once it exists.

### 2. Subscribe in Prism

1. On the Calendar page, open **View > Manage calendars**.
2. Under **Subscribe to a calendar**, paste the ICS link, give it a name and click **Add**.
3. Assign the calendar to a family member and pick a color.
4. For a work calendar on a shared screen, turn on **Show its events only as "Busy"** for that calendar. Titles, notes and places then never reach the screen.

The link is also private data. Anyone who has the URL can read the calendar. Treat it like a password, and in Outlook choose **Cancel publishing** and publish again to get a new link if it leaks.

Prism stores the link in its database and does not log it.

## What to expect

- **Time zones.** Outlook uses Windows zone names such as `Eastern Standard Time`. Prism reads these correctly, including for repeating events across daylight-saving changes. This is covered by an automated test (`src/lib/services/__tests__/ical-outlook-feed.test.ts`).
- **Repeating events, all-day events and edited occurrences** show as they do for any iCal feed.
- **Read-only.** Nothing you do in Prism reaches Outlook, and Prism offers no edit controls on these events.

## What it cannot do

- **Refresh lag.** Prism checks the feed every 10 minutes, but Outlook refreshes the published feed on its own schedule, which is often slow (hours is common). A new meeting can take hours to appear.
- **No private details control.** The feed carries whatever level of detail you chose when publishing. Events marked private in Outlook can still show their titles depending on that choice. Using **Can view when I'm busy** at publish time hides details at the source.
- **One calendar per link.** Each calendar is published separately, so each needs its own link and its own subscription in Prism.
- **No invitations or responses.** Accepting, declining and attendee lists are not available.
- **Admin-controlled.** Many work and school tenants block publishing.
- **Link rotation.** If you cancel and re-publish, the old link stops working and the Prism source goes stale until you replace it.

If lag or blocked publishing is a problem, the next step is a Microsoft Graph calendar connection (sign-in, incremental sync, choose which calendars to show). It is not built yet.
