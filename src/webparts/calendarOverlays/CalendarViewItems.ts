export interface ICalendarView {
  Id: string;
  Title: string;
  ListViewXml: string;
}

interface IRenderData {
  Row?: Array<{ ID: string }>;
  NextHref?: string;
}

interface IItemsData {
  value?: Array<Record<string, unknown>>;
  'odata.nextLink'?: string;
  '@odata.nextLink'?: string;
  d?: { results: Array<Record<string, unknown>>; __next?: string };
}

export function buildCalendarViewXml(xml: string, startField: string, endField: string, start: Date, end: Date): string {
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  if (document.getElementsByTagName('parsererror').length || document.documentElement.tagName !== 'View') {
    throw new Error('SharePoint returned invalid calendar view XML.');
  }
  const view = document.documentElement;
  let query = Array.from(view.children).find(child => child.tagName === 'Query');
  if (!query) {
    query = document.createElement('Query');
    view.appendChild(query);
  }
  let where = Array.from(query.children).find(child => child.tagName === 'Where');
  if (!where) {
    where = document.createElement('Where');
    query.appendChild(where);
  }
  const range = document.createElement('And');
  [{ operator: 'Lt', field: startField, date: end }, { operator: 'Geq', field: endField, date: start }].forEach(condition => {
    const comparison = document.createElement(condition.operator);
    const field = document.createElement('FieldRef');
    field.setAttribute('Name', condition.field);
    const value = document.createElement('Value');
    value.setAttribute('Type', 'DateTime');
    value.setAttribute('IncludeTimeValue', 'TRUE');
    value.setAttribute('StorageTZ', 'TRUE');
    value.textContent = condition.date.toISOString();
    comparison.appendChild(field);
    comparison.appendChild(value);
    range.appendChild(comparison);
  });
  if (view.getAttribute('Type')?.toUpperCase() === 'CALENDAR') {
    Array.from(where.getElementsByTagName('DateRangesOverlap')).forEach(overlap => {
      const fields = overlap.getElementsByTagName('FieldRef');
      const value = overlap.getElementsByTagName('Value')[0];
      if (fields[0]?.getAttribute('Name') === startField && fields[1]?.getAttribute('Name') === endField &&
        value?.firstElementChild && ['Month', 'Week', 'Day', 'Year', 'Today', 'Now'].indexOf(value.firstElementChild.tagName) >= 0) {
        overlap.parentNode?.replaceChild(range.cloneNode(true), overlap);
      }
    });
    view.setAttribute('Type', 'HTML');
    Array.from(view.children).filter(child => ['Query', 'ViewFields', 'RowLimit', 'Joins', 'ProjectedFields', 'QueryOptions'].indexOf(child.tagName) < 0)
      .forEach(child => view.removeChild(child));
  }
  Array.from(view.getElementsByTagName('ExpandRecurrence')).forEach(option => { option.textContent = 'FALSE'; });
  const predicate = where.firstElementChild;
  if (predicate) {
    const combined = document.createElement('And');
    combined.appendChild(predicate);
    combined.appendChild(range);
    where.appendChild(combined);
  } else {
    where.appendChild(range);
  }
  Array.from(query.children).filter(child => child.tagName === 'GroupBy' || child.tagName === 'OrderBy')
    .forEach(child => query?.removeChild(child));
  const order = document.createElement('OrderBy');
  const idField = document.createElement('FieldRef');
  idField.setAttribute('Name', 'ID');
  idField.setAttribute('Ascending', 'TRUE');
  order.appendChild(idField);
  query.appendChild(order);
  Array.from(view.children).filter(child => ['ViewFields', 'RowLimit', 'Aggregations'].indexOf(child.tagName) >= 0)
    .forEach(child => view.removeChild(child));
  const fields = document.createElement('ViewFields');
  fields.appendChild(idField.cloneNode(true));
  view.appendChild(fields);
  const limit = document.createElement('RowLimit');
  limit.setAttribute('Paged', 'TRUE');
  limit.textContent = '500';
  view.appendChild(limit);
  return new XMLSerializer().serializeToString(view);
}

export async function loadCalendarViewItems(
  endpoint: string,
  viewXml: string,
  selectFields: string[],
  getJson: (url: string) => Promise<IItemsData>,
  postJson: (url: string, body: unknown) => Promise<IRenderData>
): Promise<Array<Record<string, unknown>>> {
  const ids = new Set<number>();
  const pages = new Set<string>();
  let paging: string | undefined;
  do {
    const data = await postJson(`${endpoint}/RenderListDataAsStream`, {
      parameters: { RenderOptions: 2, DatesInUtc: true, ViewXml: viewXml, ...(paging ? { Paging: paging } : {}) }
    });
    if (!Array.isArray(data.Row)) {
      throw new Error('SharePoint did not return calendar view rows.');
    }
    data.Row.forEach(row => {
      const id = Number(row.ID);
      if (!Number.isSafeInteger(id) || id <= 0) {
        throw new Error('SharePoint returned an invalid event ID in the calendar view.');
      }
      ids.add(id);
    });
    paging = data.NextHref ? data.NextHref.replace(/^\?/, '') : undefined;
    if (paging && pages.has(paging)) {
      throw new Error('SharePoint repeated a calendar view paging token.');
    }
    if (paging) {
      pages.add(paging);
    }
  } while (paging);

  const items: Array<Record<string, unknown>> = [];
  const itemIds = Array.from(ids);
  for (let offset = 0; offset < itemIds.length; offset += 50) {
    const filter = itemIds.slice(offset, offset + 50).map(id => `Id eq ${id}`).join(' or ');
    let url: string | undefined = `${endpoint}/items?$select=${selectFields.join(',')}&$filter=${encodeURIComponent(filter)}&$orderby=Id&$top=500`;
    const itemPages = new Set<string>();
    while (url) {
      if (itemPages.has(url) || new URL(url).origin !== new URL(endpoint).origin) {
        throw new Error('SharePoint returned an invalid event paging URL.');
      }
      itemPages.add(url);
      const data: IItemsData = await getJson(url);
      items.push(...(data.value || data.d?.results || []));
      url = data['odata.nextLink'] || data['@odata.nextLink'] || data.d?.__next;
    }
  }
  return items;
}