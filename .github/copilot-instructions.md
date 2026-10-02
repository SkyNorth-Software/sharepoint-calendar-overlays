---
title: SharePoint Calendar Overlays Project Instructions
description: Project-specific guidance for the SharePoint Framework calendar overlay prototype.
---

# Project Instructions

This project is a SharePoint Framework 1.23 React web part targeting SharePoint
Online. Use Node.js 22 LTS and the SPFx Heft toolchain.

The web part is read-only. It combines owner-configured Events lists from the
current site or another site in the same tenant using the signed-in user's
SharePoint permissions. Configure lists with the property-pane picker rather
than asking users to edit stored JSON. Preserve per-calendar color and
visibility, month navigation, and event display-form links.

Event access should use SPFx `SPHttpClient`; do not introduce app-only
credentials or cross-tenant access. The picker uses Events list template 106.
Recurrence expansion and list-template compatibility require deliberate design
and tests.

Run `npm run build` after implementation changes. Keep tenant-dependent
behavior documented as unverified until tested in a development tenant.