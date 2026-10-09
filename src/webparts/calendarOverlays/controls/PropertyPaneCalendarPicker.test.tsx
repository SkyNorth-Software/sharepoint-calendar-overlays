/** @jest-environment jsdom */
jest.mock('@microsoft/sp-property-pane', () => ({ PropertyPaneFieldType: { Custom: 1 } }));
jest.mock('@fluentui/react', () => {
  const ReactLibrary = jest.requireActual('react');
  const button = (props: { text: string; disabled?: boolean; onClick: () => void }): React.ReactElement =>
    ReactLibrary.createElement('button', { disabled: props.disabled, onClick: props.onClick }, props.text);
  const container = (props: { children?: React.ReactNode }): React.ReactElement => ReactLibrary.createElement('div', undefined, props.children);
  return {
    DefaultButton: button, PrimaryButton: button, Stack: container, Text: container, Label: container,
    MessageBar: container, Separator: container, MessageBarType: { error: 1, success: 2 },
    TextField: (props: { label: string; value: string; onChange: (event: unknown, value: string) => void }): React.ReactElement =>
      ReactLibrary.createElement('input', { 'aria-label': props.label, value: props.value, onChange: (event: React.ChangeEvent<HTMLInputElement>) => props.onChange(event, event.target.value) }),
    Dropdown: (props: { label: string; selectedKey: string; disabled: boolean; options: Array<{ key: string; text: string }>; onChange: (event: unknown, option: { key: string }) => void }): React.ReactElement =>
      ReactLibrary.createElement('select', { 'aria-label': props.label, value: props.selectedKey || '', disabled: props.disabled, onChange: (event: React.ChangeEvent<HTMLSelectElement>) => props.onChange(event, { key: event.target.value }) },
        props.options.map(option => ReactLibrary.createElement('option', { key: option.key, value: option.key }, option.text)))
  };
});

import * as React from 'react';
import * as ReactDom from 'react-dom';
import { act, Simulate } from 'react-dom/test-utils';
import { CalendarPicker, type IPropertyPaneCalendarPickerProps } from './PropertyPaneCalendarPicker';

describe('calendar view picker', () => {
  let container: HTMLDivElement;
  let props: IPropertyPaneCalendarPickerProps;
  const viewA = '11111111-1111-1111-1111-111111111111';
  const viewB = '22222222-2222-2222-2222-222222222222';

  beforeEach(() => {
    container = document.createElement('div');
    document.body.appendChild(container);
    props = {
      currentSiteUrl: 'https://contoso.sharepoint.com/sites/team', selectedValue: '[]',
      loadEventLists: jest.fn().mockResolvedValue([{ id: 'e4306abd-dce1-4472-b537-c20bf8204fa2', title: 'Events' }]),
      loadListViews: jest.fn().mockResolvedValue([{ id: viewA, title: 'Business', isDefault: true }, { id: viewB, title: 'Social', isDefault: false }]),
      loadCalendarDisplayName: jest.fn().mockResolvedValue('Events'), onChanged: jest.fn()
    };
  });

  afterEach(() => {
    act(() => { ReactDom.unmountComponentAtNode(container); });
    container.remove();
  });

  async function mount(): Promise<void> {
    await act(async () => { ReactDom.render(<CalendarPicker {...props}/>, container); });
  }

  function add(): void {
    const button = Array.from(container.querySelectorAll('button')).find(element => element.textContent === 'Add calendar');
    act(() => { Simulate.click(button as HTMLButtonElement); });
  }

  function selectView(id: string): void {
    const select = container.querySelector('select[aria-label="List view"]') as HTMLSelectElement;
    act(() => { select.value = id; Simulate.change(select); });
  }

  it('defaults to following the default view and can pin its named view', async () => {
    await mount();
    expect((container.querySelector('select[aria-label="List view"]') as HTMLSelectElement).value).toBe('');
    add();
    selectView(viewA);
    add();
    const calls = (props.onChanged as jest.Mock).mock.calls;
    const calendars = JSON.parse(calls[calls.length - 1][1]);
    expect(calendars).toHaveLength(2);
    expect(calendars[0].viewId).toBeUndefined();
    expect(calendars[1].viewId).toBe(viewA);
    expect(calendars[1].viewTitle).toBe('Business');
  });

  it('adds different views of one list, blocks exact duplicates, and edits colors independently', async () => {
    await mount();
    selectView(viewA);
    add();
    selectView(viewB);
    add();
    add();
    expect(props.onChanged).toHaveBeenCalledTimes(2);
    const colors = container.querySelectorAll('input[type="color"]');
    act(() => { (colors[1] as HTMLInputElement).value = '#175cd3'; Simulate.change(colors[1]); });
    const calls = (props.onChanged as jest.Mock).mock.calls;
    const calendars = JSON.parse(calls[calls.length - 1][1]);
    expect(calendars[0].color.toLowerCase()).toBe('#175cd3');
    expect(calendars[1].color).toBe('#176B59');
  });

  it('blocks adding when views fail to load', async () => {
    props.loadListViews = jest.fn().mockRejectedValue(new Error('View access denied'));
    await mount();
    expect(container.textContent).toContain('View access denied');
    add();
    expect(props.onChanged).not.toHaveBeenCalled();
  });

  it('ignores stale view responses after the site address changes', async () => {
    let finish: (views: []) => void = () => undefined;
    props.loadListViews = jest.fn().mockImplementation(() => new Promise(resolve => { finish = resolve; }));
    await mount();
    const input = container.querySelector('input[aria-label="Site address"]') as HTMLInputElement;
    act(() => { input.value = 'https://contoso.sharepoint.com/sites/other'; Simulate.change(input); });
    await act(async () => { finish([]); });
    add();
    expect(props.onChanged).not.toHaveBeenCalled();
    expect((container.querySelector('select[aria-label="List view"]') as HTMLSelectElement).disabled).toBe(true);
  });
});