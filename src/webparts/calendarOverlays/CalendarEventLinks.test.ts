import { buildCalendarEventLinks, type ICalendarListMetadata } from './CalendarEventLinks';

const siteUrl = 'https://contoso.sharepoint.com/sites/team';
const list: ICalendarListMetadata = {
  Title: 'Team events', DefaultNewFormUrl: '/sites/team/Lists/Events/CustomNew.aspx',
  EffectiveBasePermissions: { Low: '3', High: '0' },
  RootFolder: { ServerRelativeUrl: '/sites/team/Lists/Events' }
};

describe('native event form links', () => {
  it('uses the supplied form and deduplicates list IDs and trailing site slashes', () => {
    const links = buildCalendarEventLinks([
      { id: 'ABC', siteUrl, siteTitle: 'Team workspace', list },
      { id: 'abc', siteUrl: `${siteUrl}/`, siteTitle: 'Team workspace', list }
    ], siteUrl);
    expect(links).toHaveLength(1);
    expect(links[0].url).toBe('https://contoso.sharepoint.com/sites/team/Lists/Events/CustomNew.aspx');
    expect(links[0].title).toBe('Team events');
    expect(links[0].siteTitle).toBe('Team workspace');
  });

  it.each([undefined, '', '  '])('uses a friendly fallback when the site title is unavailable (%s)', siteTitle => {
    const links = buildCalendarEventLinks([{ id: 'abc', siteUrl, siteTitle, list }], siteUrl);
    expect(links[0].siteTitle).toBe('Site name unavailable');
  });

  it('supports another site in the tenant and web-relative forms', () => {
    const links = buildCalendarEventLinks([
      { id: 'abc', siteUrl: 'https://contoso.sharepoint.com/sites/other', list: { ...list, DefaultNewFormUrl: 'Lists/Events/New.aspx' } }
    ], siteUrl);
    expect(links[0].url).toBe('https://contoso.sharepoint.com/sites/other/Lists/Events/New.aspx');
  });

  it.each(['1', '0', 'invalid', undefined])('omits lists without verified Add Items permission (%s)', low => {
    expect(buildCalendarEventLinks([{ id: 'abc', siteUrl, list: {
      ...list, EffectiveBasePermissions: low === undefined ? undefined : { Low: low, High: '0' }
    } }], siteUrl)).toEqual([]);
  });

  it.each(['https://other.sharepoint.com/New.aspx', 'data:text/html,invalid', '', 'http://contoso.sharepoint.com/New.aspx'])
    ('omits unsafe or missing form URLs (%s)', url => {
      expect(buildCalendarEventLinks([{ id: 'abc', siteUrl, list: { ...list, DefaultNewFormUrl: url } }], siteUrl)).toEqual([]);
    });

  it('rejects a source from another tenant even when its form points to this tenant', () => {
    expect(buildCalendarEventLinks([{ id: 'abc', siteUrl: 'https://other.sharepoint.com', list: {
      ...list, DefaultNewFormUrl: `${siteUrl}/New.aspx`
    } }], siteUrl)).toEqual([]);
  });
});