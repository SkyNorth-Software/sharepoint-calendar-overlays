---
title: SharePoint Calendar Overlays
description: A read-only SPFx React web part that combines current-site SharePoint event lists in a color-coded month view.
---

## Overview

Calendar Overlays is a prototype modern SharePoint web part for viewing multiple
Events lists from the current site and other sites in the same tenant. Each
configured list view is an overlay with its own color and can be shown or hidden
independently. You can add the same list multiple times with distinct views.
Events use a subtle tint derived from the calendar color, in addition to the
colored left band. Selecting an event opens its SharePoint display form in an
on-page dialog. The web part does not modify list data.

## Example

The screenshot shows a month view with multiple color-coded calendars and the
calendar configuration panel.

![Calendar Overlays month view with color-coded events and the configuration panel](docs/images/calendar-overlay-example.png)

## Configure calendars

Open the web-part property pane. The site address defaults to the current site;
select **Load Events lists**, choose a list, choose a view in **List view**,
choose a color, and select **Add calendar**. To add a calendar from
another site, enter its URL in **Site address** and load its Events lists. The
site must be in the same tenant, and
the configuring user must have read access. Use the hex color field to enter a
custom six-digit value such as `#176B59`; the color picker and preset swatches
are also available. Added calendars are listed below the picker, where each
color can be adjusted or the calendar removed.

Choose **Default view** to follow the list's current default view whenever
events load, rather than pinning the view that was default when you configured
the overlay. Legacy configurations without a selected view also use this
behavior. Select any named public view, including the current default, to pin
that specific view instead. Personal and hidden views are not offered. To show
distinct subsets of one list, add it again with a different view. Each overlay
retains its own color and visibility toggle.

The picker identifies Events lists by SharePoint list template ID 106. Their
GUIDs, names, colors, site URLs, and view selections are stored in the web-part
configuration; authors do not need to edit that JSON directly. The picker and
calendar use the list's SharePoint display title; internal names are used only for REST field
access and are not shown as calendar labels. Existing calendar titles are
refreshed from SharePoint when events load and when the property pane opens.

## View behavior

SharePoint evaluates the selected view's filters on the server, including
dynamic **Me** and **Today** filters. Event access uses the signed-in user's
SharePoint permissions. The web part displays matching events in its own month
calendar; it does not copy the SharePoint view's layout, grouping, formatting,
or row limit, and it does not expand recurring series into occurrences.
Classic calendar-layout date predicates are replaced by the displayed month's
range; ordinary owner-defined date filters remain in effect.

If views overlap, a matching event intentionally appears once per overlay,
using each overlay's color and visibility setting. Events are not deduplicated
across overlays. A deleted or unavailable selected view produces an error for
that overlay; the web part does not fall back to another view or unfiltered
list data. As with other source failures, this stops event loading for the web
part until the unavailable source is removed or repaired.

## View event details

Select an event to open its existing SharePoint display form in a Fluent UI
dialog without leaving the calendar page. The form is embedded in an iframe
with `IsDlg=1`; it is not a recreation of SharePoint's modern list details panel.
SharePoint continues to enforce the signed-in user's item permissions.

Close the dialog with **Close**, its close icon, or Escape. **Open in new tab**
opens the original display-form URL if embedding is blocked or the form needs
a full page. Ctrl/Cmd-click and other modified clicks retain normal link
behavior. Customized forms, iframe restrictions, cross-site form loading, and
keyboard focus behavior remain unverified until tested in a development tenant.

## Add events

Select **Add event** beside **Today** to open the configured list's native
SharePoint new-event form in a new tab. When multiple writable lists are
configured, choose a list from the menu. Multiple views of the same list
produce one destination, regardless of which overlays are visible. Every menu
entry includes the site's SharePoint display name in parentheses, for example
**Events (Team workspace)**. Site titles are refreshed with events; if a title
cannot be retrieved, the entry shows **Site name unavailable** instead of a URL
path.

Destinations use each list's `DefaultNewFormUrl` and appear only when its
`EffectiveBasePermissions` includes **Add Items** for the signed-in user.
Missing permissions or form metadata do not produce a link. SharePoint enforces
permissions and validation when you open and submit the form; the web part
does not create or update events itself. Links appear after events load
successfully and are disabled during reloads.

After saving an event, return to the overlay and select **Refresh events**.
Refresh preserves the displayed month and visibility selections. The form does
not prefill values from an overlay's view filters, so a new event appears only
when it matches the selected view and displayed month. Native form behavior,
including customized forms, remains unverified until tested in a tenant.

## Development

Use Node.js 22 LTS. Install dependencies and build the production package:

```powershell
npm ci
npm run build
```

The SharePoint package is written to
`sharepoint/solution/sharepoint-calendar-overlays.sppkg`. To run the local
SPFx development server, set the tenant domain in `config/serve.json` (or set
`SPFX_SERVE_TENANT_DOMAIN`) and run:

```powershell
npm run start
```

Use the SharePoint hosted workbench in a development tenant to verify list
permissions, event fields, and item links. This prototype has not been deployed
to a tenant.

## Tenant validation checklist

Tenant-dependent behavior remains unverified. The following checks still need
to be performed in a development tenant; they are not completed live tests.

* [ ] Verify **Default view** uses the current list default, then change the
	default and reload events. Repeat with a legacy configuration that has no
	selected view and a named view pinned before the default changes.
* [ ] Compare explicit filtered views with SharePoint results, including
	**Me** under different signed-in users and **Today** at date boundaries.
* [ ] Verify month navigation for classic calendar views preserves category
	filters without retaining the classic layout's current-month constraint.
* [ ] Verify matching events load across multiple result pages, including
	results beyond the SharePoint view's row limit.
* [ ] Add the same list with distinct views and verify independent colors and
	visibility toggles, including intentional duplicates for overlapping views.
* [ ] Delete a selected view or make it unavailable and verify that its overlay
	reports an error without falling back to another view or unfiltered data.
* [ ] Verify list, view, and item access with users who have different
	permissions, including cross-site lists and denied access.
* [ ] Verify standard modern Events list fields, event display-form links,
	all-day and multi-day placement, and time-zone variations.
* [ ] Open current-site and cross-site events in the dialog; verify the native
	display form, item permissions, and customized forms. Check **Open in new
	tab** when tenant policies or form customizations prevent embedding.
* [ ] Verify the event dialog at desktop and mobile widths, Escape and close
	controls, keyboard focus containment, and focus returning to the event link.
* [ ] Verify **Add event** opens the native form in a new tab for current-site
	and cross-site lists, including lists with customized new forms.
* [ ] Verify read-only users are not offered destinations and SharePoint
	enforces permissions if access changes after links load.
* [ ] Configure multiple views of one list and lists with matching titles on
	different sites; verify one destination per list and distinct menu labels.
* [ ] Save an event, return and refresh; verify month and visibility selections
	remain unchanged and only events matching the selected views appear.

## Prototype scope

The implementation discovers list fields at runtime and accepts only
Date/Time fields with these exact internal names: `EventDate`, `StartDate`, or
`Start` for the start, and `EndDate`, `FinishDate`, or `End` for the end. If
those names are not found, it also accepts the exact display names `Start date`,
`Event date`, `End date`, or `Finish date`. Other field names are not guessed;
the error lists the available Date/Time fields. Location is optional. The
web part supports month navigation, per-calendar visibility, multi-day
placement, and links to event display forms. It does not expand recurring
series into occurrences and has not yet been tenant-verified against the
standard modern Events list or for time-zone variations.
All-day events are placed by calendar date rather than timestamp overlap to
avoid spilling into the previous day at timezone boundaries.