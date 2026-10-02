---
title: SharePoint Calendar Overlays
description: A read-only SPFx React web part that combines current-site SharePoint event lists in a color-coded month view.
---

## Overview

Calendar Overlays is a prototype modern SharePoint web part for viewing multiple
Events lists from the current site and other sites in the same tenant. Each
configured list has its own color and can be shown or hidden independently.
Events use a subtle tint derived from the calendar color, in addition to the
colored left band. Selecting an event opens its SharePoint display form. The
web part does not modify list data.

## Example

The screenshot shows a month view with multiple color-coded calendars and the
calendar configuration panel.

![Calendar Overlays month view with color-coded events and the configuration panel](docs/images/calendar-overlay-example.png)

## Configure calendars

Open the web-part property pane. The site address defaults to the current site;
select **Load Events lists**, choose a list, choose a color, and select **Add
calendar**. To add a calendar from another site, enter its URL in **Site
address** and load its Events lists. The site must be in the same tenant, and
the configuring user must have read access. Use the hex color field to enter a
custom six-digit value such as `#176B59`; the color picker and preset swatches
are also available. Added calendars are listed below the picker, where each
color can be adjusted or the calendar removed.

The picker identifies Events lists by SharePoint list template ID 106. Their
GUIDs, names, colors, and site URLs are stored in the web-part configuration;
authors do not need to edit that JSON directly. The picker and calendar use the
list's SharePoint display title; internal names are used only for REST field
access and are not shown as calendar labels. Existing calendar titles are
refreshed from SharePoint when events load and when the property pane opens.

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