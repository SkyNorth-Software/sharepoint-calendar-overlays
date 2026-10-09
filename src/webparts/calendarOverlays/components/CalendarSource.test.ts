import { calendarSourceKey, type ICalendarSource } from './ICalendarOverlaysProps';

const source: ICalendarSource = {
  id: 'e4306abd-dce1-4472-b537-c20bf8204fa2',
  displayName: 'Events',
  color: '#176B59',
  siteUrl: 'https://contoso.sharepoint.com/sites/team'
};

describe('calendar source identity', () => {
  it('separates views of the same list', () => {
    expect(calendarSourceKey(source)).not.toBe(calendarSourceKey({ ...source, viewId: 'view-a' }));
    expect(calendarSourceKey({ ...source, viewId: 'view-a' }))
      .not.toBe(calendarSourceKey({ ...source, viewId: 'view-b' }));
  });

  it('normalizes URL trailing slashes and GUID casing', () => {
    expect(calendarSourceKey(source)).toBe(calendarSourceKey({
      ...source, siteUrl: `${source.siteUrl}/`, id: source.id.toUpperCase()
    }));
  });

  it('separates sites and accepts legacy configurations without a view', () => {
    expect(calendarSourceKey(source)).not.toBe(calendarSourceKey({ ...source, siteUrl: 'https://contoso.sharepoint.com/sites/other' }));
    expect(calendarSourceKey({ ...source, siteUrl: undefined })).toContain('|default');
  });
});