/** @jest-environment jsdom */
jest.mock('@fluentui/react', () => ({
  DefaultButton: jest.requireActual('@fluentui/react').DefaultButton,
  Dialog: jest.requireActual('@fluentui/react').Dialog,
  DialogFooter: jest.requireActual('@fluentui/react').DialogFooter,
  DialogType: jest.requireActual('@fluentui/react').DialogType,
  IconButton: (props: { ariaLabel: string; disabled?: boolean; onClick: () => void }): React.ReactElement =>
    jest.requireActual('react').createElement('button', { 'aria-label': props.ariaLabel, disabled: props.disabled, onClick: props.onClick })
}));
jest.mock('./CalendarOverlays.module.scss', () => ({}));

import * as React from 'react';
import * as ReactDom from 'react-dom';
import { act, Simulate } from 'react-dom/test-utils';
import CalendarOverlays from './CalendarOverlays';
import { calendarSourceKey, type ICalendarSource, type ICalendarEvent } from './ICalendarOverlaysProps';
import type { ICalendarNewEventLink } from '../CalendarEventLinks';

jest.requireActual('@fluentui/react').registerIcons({ icons: { Add: '+', ChevronDown: 'v', Cancel: 'x', OpenInNewWindow: '>' } });

describe('event display dialog', () => {
  let container: HTMLDivElement;
  const source: ICalendarSource = { id: 'e4306abd-dce1-4472-b537-c20bf8204fa2', displayName: 'Events', color: '#176B59' };
  const now = new Date();
  const day = new Date(now.getFullYear(), now.getMonth(), 15, 12);
  const event: ICalendarEvent = {
    id: 'event-1', title: 'Team meeting', start: day, end: day,
    location: '', calendarId: calendarSourceKey(source), calendarDisplayName: 'Events', color: source.color,
    itemUrl: 'https://contoso.sharepoint.com/sites/other/Lists/Events/DispForm.aspx?ID=1&Source=calendar', isAllDay: false
  };

  beforeEach(async () => {
    container = document.createElement('div');
    document.body.appendChild(container);
    await act(async () => {
      ReactDom.render(<CalendarOverlays calendarsJson={JSON.stringify([source])}
        loadEvents={jest.fn().mockResolvedValue({ events: [event], displayNames: {}, newEventLinks: [] })}/>, container);
    });
  });

  afterEach(() => {
    act(() => { ReactDom.unmountComponentAtNode(container); });
    container.remove();
  });

  it('opens the existing form without navigating and keeps an unmodified fallback link', () => {
    const preventDefault = jest.fn();
    act(() => { Simulate.click(container.querySelector('a') as HTMLAnchorElement, { button: 0, preventDefault }); });
    expect(preventDefault).toHaveBeenCalled();
    const dialog = document.querySelector('[role="dialog"]') as HTMLElement;
    expect(dialog).not.toBeNull();
    const frame = dialog.querySelector('iframe') as HTMLIFrameElement;
    const url = new URL(frame.src);
    expect(url.pathname).toBe('/sites/other/Lists/Events/DispForm.aspx');
    expect(url.searchParams.get('ID')).toBe('1');
    expect(url.searchParams.get('Source')).toBe('calendar');
    expect(url.searchParams.get('IsDlg')).toBe('1');
    expect(frame.title).toBe('Event display form: Team meeting');
    const fallback = dialog.querySelector('a') as HTMLAnchorElement;
    expect(fallback.href).toBe(event.itemUrl);
    expect(fallback.target).toBe('_blank');
    expect(fallback.rel).toBe('noopener noreferrer');
    act(() => { Simulate.click(dialog.querySelector('button[aria-label="Close event"]') as HTMLButtonElement); });
    expect(document.querySelector('iframe')).toBeNull();
    expect(container.querySelector('a')?.href).toBe(event.itemUrl);
  });

  it('leaves new-tab navigation to the browser without page-level interception', () => {
    act(() => { Simulate.click(container.querySelector('a') as HTMLAnchorElement, { button: 0 }); });
    const fallback = document.querySelector('[role="dialog"] a') as HTMLAnchorElement;
    expect(fallback.getAttribute('data-interception')).toBe('off');
    expect(fallback.href).toBe(event.itemUrl);
    expect(fallback.target).toBe('_blank');
    expect(fallback.rel).toBe('noopener noreferrer');
    const pageNavigation = jest.fn();
    document.addEventListener('click', pageNavigation);
    try {
      const click = new MouseEvent('click', { bubbles: true, cancelable: true, button: 0 });
      act(() => { fallback.querySelector('.ms-Button-label')?.dispatchEvent(click); });
      expect(pageNavigation).not.toHaveBeenCalled();
      expect(click.defaultPrevented).toBe(false);
      expect(document.querySelector('[role="dialog"] iframe')).not.toBeNull();
    } finally {
      document.removeEventListener('click', pageNavigation);
    }
  });

  it('uses a wide viewport-constrained dialog at both base and desktop breakpoints', () => {
    act(() => { Simulate.click(container.querySelector('a') as HTMLAnchorElement, { button: 0 }); });
    const dialog = document.querySelector('[role="dialog"]') as HTMLElement;
    const main = dialog.querySelector('.ms-Modal-scrollableContent')?.parentElement as HTMLElement;
    const computed = window.getComputedStyle(main);
    expect(computed.width).toBe('calc(100vw - 32px)');
    expect(computed.minWidth).toBe('0px');
    expect(computed.maxWidth).toBe('960px');
    const mediaRules = Array.from(document.styleSheets).reduce<CSSMediaRule[]>((rules, sheet) =>
      rules.concat(Array.from(sheet.cssRules).filter(rule => rule.type === CSSRule.MEDIA_RULE) as CSSMediaRule[]), []);
    const desktopRules = mediaRules.filter(rule => rule.conditionText === '(min-width: 480px)')
      .reduce<CSSStyleRule[]>((rules, media) => rules.concat(Array.from(media.cssRules) as CSSStyleRule[]), [])
      .filter(rule => main.matches(rule.selectorText));
    expect(desktopRules[desktopRules.length - 1].style.width).toBe('calc(100vw - 32px)');
    expect(desktopRules[desktopRules.length - 1].style.getPropertyValue('max-width')).toBe('960px');
  });

  it('opens from title text without allowing page-level link navigation', () => {
    const anchor = container.querySelector('a') as HTMLAnchorElement;
    expect(anchor.getAttribute('data-interception')).toBe('off');
    const pageNavigation = jest.fn();
    document.addEventListener('click', pageNavigation);
    try {
      const click = new MouseEvent('click', { bubbles: true, cancelable: true, button: 0 });
      act(() => { anchor.firstChild?.dispatchEvent(click); });
      expect(click.defaultPrevented).toBe(true);
      expect(pageNavigation).not.toHaveBeenCalled();
      expect(document.querySelector('[role="dialog"] iframe')).not.toBeNull();
    } finally {
      document.removeEventListener('click', pageNavigation);
    }
  });

  it.each([{ ctrlKey: true }, { metaKey: true }, { shiftKey: true }, { altKey: true }, { button: 1 }])
    ('preserves browser link behavior for modified clicks (%s)', modifiers => {
      const preventDefault = jest.fn();
      act(() => { Simulate.click(container.querySelector('a') as HTMLAnchorElement, { button: 0, ...modifiers, preventDefault }); });
      expect(preventDefault).not.toHaveBeenCalled();
      expect(document.querySelector('iframe')).toBeNull();
    });
});

describe('view overlay visibility', () => {
  it('hides one view without hiding another view of the same item and list', async () => {
    const container = document.createElement('div');
    document.body.appendChild(container);
    const source: ICalendarSource = {
      id: 'e4306abd-dce1-4472-b537-c20bf8204fa2', displayName: 'Events', color: '#176B59',
      viewId: '11111111-1111-1111-1111-111111111111', viewTitle: 'Business'
    };
    const other = { ...source, viewId: '22222222-2222-2222-2222-222222222222', viewTitle: 'Social', color: '#175CD3' };
    const now = new Date();
    const day = new Date(now.getFullYear(), now.getMonth(), 15, 12);
    const events: ICalendarEvent[] = [source, other].map(calendar => ({
      id: `${calendarSourceKey(calendar)}-1`, title: 'Shared event', start: day, end: day,
      location: '', calendarId: calendarSourceKey(calendar), calendarDisplayName: calendar.viewTitle || '',
      color: calendar.color, itemUrl: 'https://contoso.sharepoint.com/DispForm.aspx?ID=1', isAllDay: false
    }));
    const loadEvents = jest.fn().mockResolvedValue({ events, displayNames: {}, newEventLinks: [] });
    try {
      await act(async () => {
        ReactDom.render(<CalendarOverlays calendarsJson={JSON.stringify([source, other])} loadEvents={loadEvents}/>, container);
      });
      expect(container.querySelectorAll('a')).toHaveLength(2);
      const toggles = container.querySelectorAll('nav button');
      expect(toggles[0].textContent).toContain('Business');
      expect(toggles[1].textContent).toContain('Social');
      act(() => { Simulate.click(toggles[0]); });
      expect(container.querySelectorAll('a')).toHaveLength(1);
      expect(container.querySelector('a')?.title).toContain('Social');
      expect(toggles[0].getAttribute('aria-pressed')).toBe('false');
      expect(toggles[1].getAttribute('aria-pressed')).toBe('true');
      act(() => { Simulate.click(toggles[0]); });
      expect(container.querySelectorAll('a')).toHaveLength(2);
    } finally {
      act(() => { ReactDom.unmountComponentAtNode(container); });
      container.remove();
    }
  });
});

describe('native event creation controls', () => {
  let container: HTMLDivElement;
  const source: ICalendarSource = { id: 'e4306abd-dce1-4472-b537-c20bf8204fa2', displayName: 'Events', color: '#176B59' };
  const link: ICalendarNewEventLink = {
    key: 'team', title: 'Events', url: 'https://contoso.sharepoint.com/sites/team/Lists/Events/NewForm.aspx',
    siteUrl: 'https://contoso.sharepoint.com/sites/team', siteTitle: 'Team workspace'
  };

  beforeEach(() => {
    container = document.createElement('div');
    document.body.appendChild(container);
  });

  afterEach(() => {
    act(() => { ReactDom.unmountComponentAtNode(container); });
    container.remove();
  });

  async function mount(links: ICalendarNewEventLink[]): Promise<jest.Mock> {
    const loadEvents = jest.fn().mockResolvedValue({ events: [], displayNames: {}, newEventLinks: links });
    await act(async () => {
      ReactDom.render(<CalendarOverlays calendarsJson={JSON.stringify([source])} loadEvents={loadEvents}/>, container);
    });
    return loadEvents;
  }

  it('opens a single native form in a separate tab', async () => {
    await mount([link]);
    const anchor = container.querySelector('header a') as HTMLAnchorElement;
    expect(anchor.textContent).toContain('Add event');
    expect(anchor.href).toBe(link.url);
    expect(anchor.target).toBe('_blank');
    expect(anchor.rel).toBe('noopener noreferrer');
    verifyNewTabClick(anchor);
  });

  it.each(['Events', 'Company holidays'])('shows friendly site titles for every destination, including %s', title => {
    return verifyMenuLabels(title);
  });

  async function verifyMenuLabels(title: string): Promise<void> {
    const other = { ...link, key: 'other', siteUrl: 'https://contoso.sharepoint.com/sites/other',
      title, siteTitle: 'People and Culture', url: 'https://contoso.sharepoint.com/sites/other/Lists/Events/NewForm.aspx' };
    await mount([link, other]);
    const button = Array.from(container.querySelectorAll('header button')).find(element => element.textContent?.includes('Add event'));
    act(() => { Simulate.click(button as HTMLButtonElement); });
    const items = document.querySelectorAll('a[role="menuitem"]');
    expect(items).toHaveLength(2);
    expect(items[0].textContent).toBe('Events (Team workspace)');
    expect(items[1].textContent).toBe(`${title} (People and Culture)`);
    expect(items[1].getAttribute('href')).toBe(other.url);
    expect(items[1].getAttribute('target')).toBe('_blank');
    expect(items[1].getAttribute('rel')).toBe('noopener noreferrer');
    verifyNewTabClick(items[1] as HTMLAnchorElement);
  }

  function verifyNewTabClick(anchor: HTMLAnchorElement): void {
    expect(anchor.getAttribute('data-interception')).toBe('off');
    const pageNavigation = jest.fn();
    document.addEventListener('click', pageNavigation);
    try {
      const click = new MouseEvent('click', { bubbles: true, cancelable: true, button: 0 });
      act(() => { (anchor.querySelector('span') || anchor).dispatchEvent(click); });
      expect(pageNavigation).not.toHaveBeenCalled();
      expect(click.defaultPrevented).toBe(false);
    } finally {
      document.removeEventListener('click', pageNavigation);
    }
  }

  it('omits Add event for read-only lists and refreshes without resetting month or visibility', async () => {
    const loadEvents = await mount([]);
    expect(container.textContent).not.toContain('Add event');
    await act(async () => { Simulate.click(container.querySelector('button[aria-label="Next month"]') as HTMLButtonElement); });
    const toggle = container.querySelector('nav button') as HTMLButtonElement;
    act(() => { Simulate.click(toggle); });
    const month = container.querySelector('h2')?.textContent;
    await act(async () => { Simulate.click(container.querySelector('button[aria-label="Refresh events"]') as HTMLButtonElement); });
    expect(loadEvents).toHaveBeenCalledTimes(3);
    expect(loadEvents.mock.calls[2][1]).toEqual(loadEvents.mock.calls[1][1]);
    expect(container.querySelector('h2')?.textContent).toBe(month);
    expect(toggle.getAttribute('aria-pressed')).toBe('false');
  });

  it('clears destinations after a failed reload', async () => {
    const loadEvents = await mount([link]);
    loadEvents.mockRejectedValueOnce(new Error('Access denied'));
    await act(async () => { Simulate.click(container.querySelector('button[aria-label="Refresh events"]') as HTMLButtonElement); });
    expect(container.textContent).not.toContain('Add event');
    expect(container.textContent).toContain('Access denied');
  });

  it('disables refresh and creation while a reload is pending', async () => {
    const loadEvents = await mount([link]);
    let finish: () => void = () => undefined;
    loadEvents.mockImplementationOnce(() => new Promise(resolve => {
      finish = () => resolve({ events: [], displayNames: {}, newEventLinks: [link] });
    }));
    act(() => { Simulate.click(container.querySelector('button[aria-label="Refresh events"]') as HTMLButtonElement); });
    expect((container.querySelector('button[aria-label="Refresh events"]') as HTMLButtonElement).disabled).toBe(true);
    const addButton = Array.from(container.querySelectorAll('header button')).find(element => element.textContent?.includes('Add event'));
    expect((addButton as HTMLButtonElement).disabled).toBe(true);
    expect(container.querySelector('header a')).toBeNull();
    await act(async () => { finish(); });
    expect((container.querySelector('button[aria-label="Refresh events"]') as HTMLButtonElement).disabled).toBe(false);
  });

  it('removes form links when the calendar configuration is cleared', async () => {
    const loadEvents = await mount([link]);
    await act(async () => {
      ReactDom.render(<CalendarOverlays calendarsJson="[]" loadEvents={loadEvents}/>, container);
    });
    expect(container.textContent).not.toContain('Add event');
    expect(container.querySelector('button[aria-label="Refresh events"]')).toBeNull();
  });
});