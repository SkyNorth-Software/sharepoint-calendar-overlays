/** @jest-environment jsdom */
import { buildCalendarViewXml, loadCalendarViewItems } from './CalendarViewItems';

const start = new Date('2026-10-01T00:00:00Z');
const end = new Date('2026-11-01T00:00:00Z');
const endpoint = "https://contoso.sharepoint.com/sites/team/_api/web/lists(guid'list')";

describe('calendar view queries', () => {
  it('intersects existing filters with the month and preserves dynamic tokens and scope', () => {
    const xml = buildCalendarViewXml('<View Scope="RecursiveAll"><Query><Where><And><Eq><FieldRef Name="Author"/><Value Type="Integer"><UserID/></Value></Eq><Geq><FieldRef Name="Created"/><Value Type="DateTime"><Today OffsetDays="-7"/></Value></Geq></And></Where><GroupBy><FieldRef Name="Category"/></GroupBy></Query><RowLimit>1</RowLimit></View>', 'EventDate', 'EndDate', start, end);
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    expect(document.querySelector('Where > And > And UserID')).not.toBeNull();
    expect(document.querySelector('Today')?.getAttribute('OffsetDays')).toBe('-7');
    expect(document.documentElement.getAttribute('Scope')).toBe('RecursiveAll');
    expect(document.querySelector('Where > And > And > Lt Value')?.textContent).toBe(end.toISOString());
    expect(document.querySelector('GroupBy')).toBeNull();
    expect(document.querySelector('RowLimit')?.textContent).toBe('500');
  });

  it('supports unfiltered defaults and escapes field names structurally', () => {
    const xml = buildCalendarViewXml('<View/>', 'Start&Date', 'EndDate', start, end);
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    expect(document.querySelector('Where > And > Lt FieldRef')?.getAttribute('Name')).toBe('Start&Date');
    expect(document.querySelector('Where > And > Geq Value')?.textContent).toBe(start.toISOString());
  });

  it('rejects malformed XML', () => {
    expect(() => buildCalendarViewXml('<View>', 'EventDate', 'EndDate', start, end)).toThrow('invalid');
  });

  it('replaces classic calendar layout dates without dropping category or owner Today filters', () => {
    const xml = buildCalendarViewXml('<View Type="CALENDAR"><Query><Where><And><DateRangesOverlap><FieldRef Name="EventDate"/><FieldRef Name="EndDate"/><FieldRef Name="RecurrenceID"/><Value Type="DateTime"><Month/></Value></DateRangesOverlap><And><Eq><FieldRef Name="Category"/><Value Type="Text">Business</Value></Eq><Geq><FieldRef Name="Created"/><Value Type="DateTime"><Today/></Value></Geq></And></And></Where></Query><QueryOptions><ExpandRecurrence>TRUE</ExpandRecurrence></QueryOptions><ViewData/></View>', 'EventDate', 'EndDate', start, end);
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    expect(document.querySelector('DateRangesOverlap')).toBeNull();
    expect(document.querySelector('Eq Value')?.textContent).toBe('Business');
    expect(document.querySelector('Geq Value Today')).not.toBeNull();
    expect(document.querySelector('ExpandRecurrence')?.textContent).toBe('FALSE');
    expect(document.documentElement.getAttribute('Type')).toBe('HTML');
  });
});

describe('calendar view paging', () => {
  it('follows rendering pages and hydrates only matching IDs with raw date values', async () => {
    const post = jest.fn().mockResolvedValueOnce({ Row: [{ ID: '1' }], NextHref: '?Paged=TRUE&p_ID=1' })
      .mockResolvedValueOnce({ Row: [{ ID: '2' }, { ID: '1' }] });
    const get = jest.fn().mockResolvedValueOnce({ value: [{ Id: 1, EventDate: start.toISOString() }], 'odata.nextLink': `${endpoint}/items?next` })
      .mockResolvedValueOnce({ d: { results: [{ Id: 2 }] } });
    const items = await loadCalendarViewItems(endpoint, '<View/>', ['Id', 'EventDate'], get, post);
    expect(post.mock.calls[1][1].parameters.Paging).toBe('Paged=TRUE&p_ID=1');
    expect(decodeURIComponent(get.mock.calls[0][0])).toContain('$filter=Id eq 1 or Id eq 2');
    expect(items).toEqual([{ Id: 1, EventDate: start.toISOString() }, { Id: 2 }]);
  });

  it('does not hydrate an empty view', async () => {
    const get = jest.fn();
    expect(await loadCalendarViewItems(endpoint, '<View/>', ['Id'], get, jest.fn().mockResolvedValue({ Row: [] }))).toEqual([]);
    expect(get).not.toHaveBeenCalled();
  });

  it('rejects repeated page tokens instead of hanging', async () => {
    await expect(loadCalendarViewItems(endpoint, '<View/>', ['Id'], jest.fn(),
      jest.fn().mockResolvedValue({ Row: [], NextHref: '?same' }))).rejects.toThrow('repeated');
  });

  it('propagates view failures without falling back to all items', async () => {
    const get = jest.fn();
    await expect(loadCalendarViewItems(endpoint, '<View/>', ['Id'], get,
      jest.fn().mockRejectedValue(new Error('Forbidden')))).rejects.toThrow('Forbidden');
    expect(get).not.toHaveBeenCalled();
  });
});