import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  IPropertyPaneCustomFieldProps,
  IPropertyPaneField,
  PropertyPaneFieldType
} from '@microsoft/sp-property-pane';

export interface ICalendarListOption {
  id: string;
  title: string;
}

export interface IPropertyPaneCalendarPickerProps {
  currentSiteUrl: string;
  selectedValue: string;
  loadEventLists: (siteUrl: string) => Promise<ICalendarListOption[]>;
  loadCalendarDisplayName: (siteUrl: string, listId: string) => Promise<string>;
  onChanged: (propertyPath: string, value: string) => void;
}

interface IPropertyPaneCalendarPickerInternalProps extends IPropertyPaneCalendarPickerProps, IPropertyPaneCustomFieldProps {}

interface IPropertyPaneCalendarPickerState {
  siteUrl: string;
  lists: ICalendarListOption[];
  calendars: IConfiguredCalendar[];
  calendarHexValues: { [key: string]: string };
  selectedListId: string;
  color: string;
  colorHex: string;
  colorHexError: string;
  loading: boolean;
  error: string;
  message: string;
}

interface IConfiguredCalendar {
  id: string;
  displayName: string;
  color: string;
  siteUrl?: string;
}

const palette = ['#176B59', '#B54708', '#175CD3', '#B42318', '#6941C6', '#0E7090', '#A15C07'];

class CalendarPicker extends React.Component<IPropertyPaneCalendarPickerProps, IPropertyPaneCalendarPickerState> {
  public constructor(props: IPropertyPaneCalendarPickerProps) {
    super(props);
    const calendars = this._parseValue(props.selectedValue);
    const calendarHexValues = calendars.reduce((values, calendar) => {
      values[this._calendarKey(calendar)] = calendar.color.toUpperCase();
      return values;
    }, {} as { [key: string]: string });
    this.state = {
      siteUrl: props.currentSiteUrl,
      lists: [],
      calendars,
      calendarHexValues,
      selectedListId: '',
      color: palette[0],
      colorHex: palette[0],
      colorHexError: '',
      loading: false,
      error: '',
      message: ''
    };
  }

  public componentDidMount(): void {
    this._loadLists(this.props.currentSiteUrl).catch(() => undefined);
    this._refreshCalendarDisplayNames().catch(() => undefined);
  }

  public componentDidUpdate(previousProps: IPropertyPaneCalendarPickerProps): void {
    if (previousProps.selectedValue !== this.props.selectedValue) {
      this.setState({ calendars: this._parseValue(this.props.selectedValue) });
    }
  }

  private _parseValue(value: string): IConfiguredCalendar[] {
    try {
      const parsed: unknown = JSON.parse(value || '[]');
      if (!Array.isArray(parsed)) {
        return [];
      }
      return parsed.filter((calendar): calendar is { id: string; name?: string; displayName?: string; color: string; siteUrl?: string } =>
        !!calendar && typeof calendar.id === 'string' &&
        (typeof calendar.displayName === 'string' || typeof calendar.name === 'string') &&
        typeof calendar.color === 'string'
      ).map(calendar => ({
        id: calendar.id,
        displayName: (calendar.displayName || calendar.name || '').trim(),
        color: calendar.color,
        siteUrl: calendar.siteUrl
      }));
    } catch {
      return [];
    }
  }

  private _refreshCalendarDisplayNames = async (): Promise<void> => {
    const calendars = this._parseValue(this.props.selectedValue);
    if (calendars.length === 0) {
      return;
    }

    const refreshed = await Promise.all(calendars.map(async calendar => {
      try {
        const displayName = await this.props.loadCalendarDisplayName(
          calendar.siteUrl || this.props.currentSiteUrl,
          calendar.id
        );
        return { ...calendar, displayName };
      } catch {
        return calendar;
      }
    }));

    if (refreshed.some((calendar, index) => calendar.displayName !== calendars[index].displayName)) {
      this._saveCalendars(refreshed);
      this.setState({ calendars: refreshed });
    }
  };

  private _canonicalSiteUrl(siteUrl: string): string {
    return new URL(siteUrl.trim()).toString().replace(/\/$/, '');
  }

  private _loadLists = async (siteUrl: string): Promise<void> => {
    let canonicalUrl: string;
    try {
      canonicalUrl = this._canonicalSiteUrl(siteUrl);
      if (new URL(canonicalUrl).origin !== new URL(this.props.currentSiteUrl).origin) {
        throw new Error('Only sites in this SharePoint tenant can be selected.');
      }
    } catch (error) {
      this.setState({ siteUrl, lists: [], selectedListId: '', loading: false, error: error instanceof Error ? error.message : 'Enter a valid site URL.' });
      return;
    }

    this.setState({ siteUrl: canonicalUrl, lists: [], selectedListId: '', loading: true, error: '', message: '' });
    try {
      const lists = await this.props.loadEventLists(canonicalUrl);
      this.setState({
        lists,
        selectedListId: lists.length > 0 ? lists[0].id : '',
        loading: false,
        message: lists.length > 0 ? '' : 'No accessible Events lists (template 106) were found on this site.'
      });
    } catch (error) {
      this.setState({
        loading: false,
        error: error instanceof Error ? error.message : 'Could not load Events lists from this site.'
      });
    }
  };

  private _addCalendar = (): void => {
    const selectedList = this.state.lists.find(list => list.id === this.state.selectedListId);
    if (!selectedList) {
      return;
    }

    const duplicate = this.state.calendars.some(calendar =>
      calendar.id.toLowerCase() === selectedList.id.toLowerCase() &&
      (calendar.siteUrl || this.props.currentSiteUrl).toLowerCase() === this.state.siteUrl.toLowerCase()
    );
    if (duplicate) {
      this.setState({ message: 'That calendar is already added.' });
      return;
    }

    const calendars = this.state.calendars.concat({
      id: selectedList.id,
      displayName: selectedList.title,
      color: this.state.color,
      siteUrl: this.state.siteUrl
    });
    this._saveCalendars(calendars);
    this.setState({ calendars, message: `${selectedList.title} added.`, error: '' });
  };

  private _removeCalendar = (index: number): void => {
    const calendars = this.state.calendars.filter((_, calendarIndex) => calendarIndex !== index);
    this._saveCalendars(calendars);
    this.setState({ calendars, message: 'Calendar removed.', error: '' });
  };
  
  private _setCalendarColor = (index: number, color: string): void => {
    const calendars = this.state.calendars.map((calendar, calendarIndex) =>
      calendarIndex === index ? { ...calendar, color } : calendar
    );
    const calendarHexValues = {
      ...this.state.calendarHexValues,
      [this._calendarKey(calendars[index])]: color.toUpperCase()
    };
    this._saveCalendars(calendars);
    this.setState({ calendars, calendarHexValues, message: '', error: '' });
  };

  private _calendarKey(calendar: IConfiguredCalendar): string {
    return `${calendar.siteUrl || this.props.currentSiteUrl}|${calendar.id}`.toLowerCase();
  }

  private _setNewColorHex = (value: string): void => {
    const colorHex = value.toUpperCase();
    const valid = /^#[0-9A-F]{6}$/.test(colorHex);
    this.setState({
      colorHex,
      color: valid ? colorHex : this.state.color,
      colorHexError: ''
    });
  };

  private _validateNewColorHex = (): void => {
    this.setState({
      colorHexError: /^#[0-9A-F]{6}$/i.test(this.state.colorHex) ? '' : 'Enter a hex color such as #176B59.'
    });
  };

  private _setExistingColorFromHex = (index: number): void => {
    const calendar = this.state.calendars[index];
    const color = (this.state.calendarHexValues[this._calendarKey(calendar)] || calendar.color).trim().toUpperCase();
    if (/^#[0-9A-F]{6}$/.test(color)) {
      this._setCalendarColor(index, color);
    } else {
      this.setState({
        calendarHexValues: { ...this.state.calendarHexValues, [this._calendarKey(calendar)]: calendar.color.toUpperCase() },
        message: 'Enter a six-digit hex color such as #176B59.'
      });
    }
  };

  private _updateExistingColorDraft = (calendar: IConfiguredCalendar, value: string): void => {
    this.setState({
      calendarHexValues: { ...this.state.calendarHexValues, [this._calendarKey(calendar)]: value.toUpperCase() }
    });
  };

  private _saveCalendars(calendars: IConfiguredCalendar[]): void {
    this.props.onChanged('calendarsJson', JSON.stringify(calendars));
  }

  private _siteLabel(siteUrl?: string): string {
    try {
      const url = new URL(siteUrl || this.props.currentSiteUrl);
      return `${url.hostname}${url.pathname.replace(/\/$/, '')}`;
    } catch {
      return siteUrl || '';
    }
  }

  public render(): React.ReactElement<IPropertyPaneCalendarPickerProps> {
    const controlStyle: React.CSSProperties = { boxSizing: 'border-box', display: 'block', marginBottom: 12, width: '100%' };
    const inputStyle: React.CSSProperties = { ...controlStyle, minHeight: 32, padding: '4px 8px' };
    const labelStyle: React.CSSProperties = { display: 'block', fontSize: 12, fontWeight: 600, marginBottom: 4 };
    const buttonStyle: React.CSSProperties = { cursor: 'pointer', minHeight: 32, padding: '4px 10px' };

    return (
      <div>
        <p style={{ fontSize: 12, lineHeight: 1.45, margin: '0 0 12px' }}>
          Choose Events lists on this site or another site in your tenant. You need at least read access to each list.
        </p>

        <label htmlFor="calendar-site-url" style={labelStyle}>Site address</label>
        <input
          id="calendar-site-url"
          type="url"
          value={this.state.siteUrl}
          onChange={event => this.setState({ siteUrl: event.currentTarget.value, lists: [], selectedListId: '', message: '', error: '' })}
          style={inputStyle}
          placeholder="https://contoso.sharepoint.com/sites/team"
        />
        <button type="button" onClick={() => this._loadLists(this.state.siteUrl)} disabled={this.state.loading} style={{ ...buttonStyle, marginBottom: 12 }}>
          {this.state.loading ? 'Loading lists...' : 'Load Events lists'}
        </button>

        <label htmlFor="calendar-list" style={labelStyle}>Events list</label>
        <select
          id="calendar-list"
          value={this.state.selectedListId}
          onChange={event => this.setState({ selectedListId: event.currentTarget.value })}
          disabled={this.state.loading || this.state.lists.length === 0}
          style={inputStyle}
        >
          {this.state.lists.length === 0 && <option value="">No Events lists loaded</option>}
          {this.state.lists.map(list => <option key={list.id} value={list.id}>{list.title}</option>)}
        </select>

        <label htmlFor="calendar-color" style={labelStyle}>Calendar color</label>
        <div style={{ alignItems: 'center', display: 'flex', gap: 8, marginBottom: 12 }}>
          <input
            id="calendar-color"
            type="color"
            value={this.state.color}
            onChange={event => this.setState({ color: event.currentTarget.value.toUpperCase(), colorHex: event.currentTarget.value.toUpperCase(), colorHexError: '' })}
            aria-label="Choose calendar color"
            style={{ height: 32, padding: 2, width: 48 }}
          />
          {palette.map(color => (
            <button
              key={color}
              type="button"
              onClick={() => this.setState({ color, colorHex: color, colorHexError: '' })}
              aria-label={`Use color ${color}`}
              aria-pressed={this.state.color.toLowerCase() === color.toLowerCase()}
              style={{ backgroundColor: color, border: this.state.color.toLowerCase() === color.toLowerCase() ? '2px solid #202927' : '1px solid #cbd5d1', borderRadius: 2, cursor: 'pointer', height: 22, padding: 0, width: 22 }}
            />
          ))}
        </div>
        <label htmlFor="calendar-color-hex" style={labelStyle}>Hex color</label>
        <input
          id="calendar-color-hex"
          type="text"
          value={this.state.colorHex}
          onChange={event => this._setNewColorHex(event.currentTarget.value)}
          onBlur={this._validateNewColorHex}
          aria-invalid={!!this.state.colorHexError}
          placeholder="#176B59"
          maxLength={7}
          style={inputStyle}
        />
        {this.state.colorHexError && <div role="alert" style={{ color: '#7a271a', fontSize: 11, margin: '-8px 0 12px' }}>{this.state.colorHexError}</div>}

        <button type="button" onClick={this._addCalendar} disabled={!this.state.selectedListId || !/^#[0-9A-F]{6}$/i.test(this.state.colorHex)} style={{ ...buttonStyle, marginBottom: 16 }}>
          Add calendar
        </button>

        {this.state.error && <div role="alert" style={{ borderLeft: '3px solid #b42318', color: '#7a271a', fontSize: 12, marginBottom: 12, padding: '6px 8px' }}>{this.state.error}</div>}
        {this.state.message && <div aria-live="polite" style={{ color: '#176b59', fontSize: 12, marginBottom: 12 }}>{this.state.message}</div>}

        <div style={{ borderTop: '1px solid #d6ddda', paddingTop: 10 }}>
          <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 8 }}>Calendars on this web part ({this.state.calendars.length})</div>
          {this.state.calendars.length === 0 && <div style={{ color: '#5c6b66', fontSize: 12 }}>No calendars added yet.</div>}
          {this.state.calendars.map((calendar, index) => (
            <div key={`${calendar.siteUrl || this.props.currentSiteUrl}-${calendar.id}`} style={{ alignItems: 'center', borderBottom: '1px solid #edf0ee', display: 'flex', gap: 8, padding: '8px 0' }}>
              <input
                type="color"
                value={calendar.color}
                onChange={event => this._setCalendarColor(index, event.currentTarget.value)}
                aria-label={`Change ${calendar.displayName} color`}
                style={{ border: 0, flex: '0 0 28px', height: 28, padding: 1, width: 28 }}
              />
              <input
                type="text"
                value={this.state.calendarHexValues[this._calendarKey(calendar)] || calendar.color.toUpperCase()}
                aria-label={`${calendar.displayName} hex color`}
                maxLength={7}
                onChange={event => this._updateExistingColorDraft(calendar, event.currentTarget.value)}
                onBlur={() => this._setExistingColorFromHex(index)}
                onKeyDown={event => {
                  if (event.key === 'Enter') {
                    this._setExistingColorFromHex(index);
                    event.currentTarget.blur();
                  }
                }}
                style={{ flex: '0 0 78px', minHeight: 28, padding: '2px 4px', width: 78 }}
              />
              <span style={{ flex: '1 1 auto', fontSize: 12, minWidth: 0, overflowWrap: 'anywhere' }}>
                <strong>{calendar.displayName}</strong>
                <span style={{ color: '#5c6b66', display: 'block', fontSize: 10 }}>{this._siteLabel(calendar.siteUrl)}</span>
              </span>
              <button type="button" onClick={() => this._removeCalendar(index)} aria-label={`Remove ${calendar.displayName}`} style={{ ...buttonStyle, minHeight: 28, padding: '2px 7px' }}>Remove</button>
            </div>
          ))}
        </div>
      </div>
    );
  }
}

export class PropertyPaneCalendarPicker implements IPropertyPaneField<IPropertyPaneCalendarPickerProps> {
  public type: PropertyPaneFieldType = PropertyPaneFieldType.Custom;
  public targetProperty: string;
  public properties: IPropertyPaneCalendarPickerInternalProps;
  private element?: HTMLElement;

  public constructor(targetProperty: string, properties: IPropertyPaneCalendarPickerProps) {
    this.targetProperty = targetProperty;
    this.properties = {
      ...properties,
      key: targetProperty,
      onRender: this._onRender.bind(this),
      onDispose: this._onDispose.bind(this)
    };
  }

  public render(): void {
    if (this.element) {
      this._onRender(this.element);
    }
  }

  private _onRender(element: HTMLElement): void {
    this.element = element;
    const picker = React.createElement(CalendarPicker, {
      currentSiteUrl: this.properties.currentSiteUrl,
      selectedValue: this.properties.selectedValue,
      loadEventLists: this.properties.loadEventLists,
      loadCalendarDisplayName: this.properties.loadCalendarDisplayName,
      onChanged: this.properties.onChanged
    });
    ReactDom.render(picker, element);
  }

  private _onDispose(element: HTMLElement): void {
    ReactDom.unmountComponentAtNode(element);
    this.element = undefined;
  }
}