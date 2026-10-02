import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  DefaultButton,
  Dropdown,
  Label,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Separator,
  Stack,
  Text,
  TextField
} from '@fluentui/react';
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
    return (
      <Stack tokens={{ childrenGap: 12 }}>
        <Text variant="small">
          Choose Events lists on this site or another site in your tenant. You need at least read access to each list.
        </Text>

        <TextField
          label="Site address"
          type="url"
          value={this.state.siteUrl}
          onChange={(_event, value) => this.setState({ siteUrl: value || '', lists: [], selectedListId: '', message: '', error: '' })}
          placeholder="https://contoso.sharepoint.com/sites/team"
          styles={{ fieldGroup: { borderRadius: 4 } }}
        />
        <DefaultButton
          text={this.state.loading ? 'Loading lists...' : 'Load Events lists'}
          onClick={() => this._loadLists(this.state.siteUrl)}
          disabled={this.state.loading}
          styles={{ root: { borderRadius: 4 } }}
        />

        <Dropdown
          label="Events list"
          selectedKey={this.state.selectedListId || undefined}
          onChange={(_event, option) => this.setState({ selectedListId: option ? String(option.key) : '' })}
          disabled={this.state.loading || this.state.lists.length === 0}
          options={this.state.lists.length > 0
            ? this.state.lists.map(list => ({ key: list.id, text: list.title }))
            : [{ key: '', text: 'No Events lists loaded' }]}
          styles={{ dropdown: { borderRadius: 4 }, title: { borderRadius: 4 } }}
        />

        <div>
          <Label>Calendar color</Label>
          <Stack horizontal wrap verticalAlign="center" tokens={{ childrenGap: 8 }}>
          <input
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
          </Stack>
        </div>
        <TextField
          label="Hex color"
          value={this.state.colorHex}
          onChange={(_event, value) => this._setNewColorHex(value || '')}
          onBlur={this._validateNewColorHex}
          placeholder="#176B59"
          maxLength={7}
          errorMessage={this.state.colorHexError}
          styles={{ fieldGroup: { borderRadius: 4 } }}
        />

        <PrimaryButton
          text="Add calendar"
          onClick={this._addCalendar}
          disabled={!this.state.selectedListId || !/^#[0-9A-F]{6}$/i.test(this.state.colorHex)}
          styles={{ root: { borderRadius: 4 } }}
        />

        {this.state.error && <MessageBar messageBarType={MessageBarType.error}>{this.state.error}</MessageBar>}
        {this.state.message && <MessageBar messageBarType={MessageBarType.success}>{this.state.message}</MessageBar>}

        <Separator><Text variant="mediumPlus">Calendars on this web part ({this.state.calendars.length})</Text></Separator>
        {this.state.calendars.length === 0 && <Text variant="small">No calendars added yet.</Text>}
        <Stack tokens={{ childrenGap: 4 }}>
          {this.state.calendars.map((calendar, index) => (
            <Stack
              horizontal
              verticalAlign="center"
              tokens={{ childrenGap: 8 }}
              key={`${calendar.siteUrl || this.props.currentSiteUrl}-${calendar.id}`}
              styles={{ root: { borderBottom: '1px solid #edf0ee', padding: '8px 0' } }}
            >
              <input
                type="color"
                value={calendar.color}
                onChange={event => this._setCalendarColor(index, event.currentTarget.value)}
                aria-label={`Change ${calendar.displayName} color`}
                style={{ border: 0, flex: '0 0 28px', height: 28, padding: 1, width: 28 }}
              />
              <TextField
                value={this.state.calendarHexValues[this._calendarKey(calendar)] || calendar.color.toUpperCase()}
                ariaLabel={`${calendar.displayName} hex color`}
                maxLength={7}
                onChange={(_event, value) => this._updateExistingColorDraft(calendar, value || '')}
                onBlur={() => this._setExistingColorFromHex(index)}
                onKeyDown={event => {
                  if (event.key === 'Enter') {
                    this._setExistingColorFromHex(index);
                    event.currentTarget.blur();
                  }
                }}
                styles={{ root: { flex: '0 0 78px', width: 78 }, fieldGroup: { borderRadius: 4, height: 28 }, field: { padding: '2px 4px' } }}
              />
              <Stack styles={{ root: { flex: '1 1 auto', minWidth: 0, overflowWrap: 'anywhere' } }}>
                <Text variant="small" block>{calendar.displayName}</Text>
                <Text variant="tiny" block>{this._siteLabel(calendar.siteUrl)}</Text>
              </Stack>
              <DefaultButton
                text="Remove"
                ariaLabel={`Remove ${calendar.displayName}`}
                onClick={() => this._removeCalendar(index)}
                styles={{ root: { borderRadius: 4, minWidth: 0, padding: '0 7px' } }}
              />
            </Stack>
          ))}
        </Stack>
      </Stack>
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