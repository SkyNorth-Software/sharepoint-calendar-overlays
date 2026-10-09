export interface ICalendarNewEventLink {
  key: string;
  title: string;
  url: string;
  siteUrl: string;
  siteTitle: string;
}

export interface ICalendarListMetadata {
  Title: string;
  DefaultNewFormUrl?: string;
  EffectiveBasePermissions?: { Low: string | number; High: string | number };
  RootFolder: { ServerRelativeUrl: string };
}

export function buildCalendarEventLinks(
  calendars: Array<{ id: string; siteUrl: string; siteTitle?: string; list: ICalendarListMetadata }>,
  currentSiteUrl: string
): ICalendarNewEventLink[] {
  const links = new Map<string, ICalendarNewEventLink>();
  calendars.forEach(calendar => {
    const low = Number(calendar.list.EffectiveBasePermissions?.Low);
    if (!Number.isSafeInteger(low) || low < 0 || low > 0xffffffff || (low & 2) === 0 ||
      !calendar.list.DefaultNewFormUrl) {
      return;
    }
    try {
      const site = new URL(calendar.siteUrl);
      const form = new URL(calendar.list.DefaultNewFormUrl, `${site.toString().replace(/\/$/, '')}/`);
      const origin = new URL(currentSiteUrl).origin;
      if (site.origin !== origin || form.origin !== origin || form.protocol !== 'https:') {
        return;
      }
      const siteUrl = site.toString().replace(/\/$/, '');
      const key = `${siteUrl}|${calendar.id}`.toLowerCase();
      links.set(key, {
        key, title: calendar.list.Title, url: form.toString(), siteUrl,
        siteTitle: calendar.siteTitle?.trim() || 'Site name unavailable'
      });
    } catch {
      return;
    }
  });
  return Array.from(links.values());
}