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
import { ICalendarSource, calendarSourceKey, calendarSourceLabel } from '../components/ICalendarOverlaysProps';

export interface ICalendarListOption {
  id: string;
  title: string;
}

export interface ICalendarViewOption {
  id: string;
  title: string;
  isDefault: boolean;
}

export interface IPropertyPaneCalendarPickerProps {
  currentSiteUrl: string;
  selectedValue: string;
  loadEventLists: (siteUrl: string) => Promise<ICalendarListOption[]>;
  loadListViews: (siteUrl: string, listId: string) => Promise<ICalendarViewOption[]>;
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
  views: ICalendarViewOption[];
  selectedViewId: string;
  loadingViews: boolean;
  viewsLoaded: boolean;
  color: string;
  colorHex: string;
  colorHexError: string;
  loading: boolean;
  error: string;
  message: string;
}

interface IConfiguredCalendar extends ICalendarSource {
  displayName: string;
}

const palette = ['#176B59', '#B54708', '#175CD3', '#B42318', '#6941C6', '#0E7090', '#A15C07'];

export class CalendarPicker extends React.Component<IPropertyPaneCalendarPickerProps, IPropertyPaneCalendarPickerState> {
  private _mounted: boolean = false;
  private _listRequest: number = 0;
  private _viewRequest: number = 0;
  private _calendarRevision: number = 0;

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
      views: [],
      selectedViewId: '',
      loadingViews: false,
      viewsLoaded: false,
      color: palette[0],
      colorHex: palette[0],
      colorHexError: '',
      loading: false,
      error: '',
      message: ''
    };
  }

  public componentDidMount(): void {
    this._mounted = true;
    this._loadLists(this.props.currentSiteUrl).catch(() => undefined);
    this._refreshCalendarDisplayNames().catch(() => undefined);
  }

  public componentDidUpdate(previousProps: IPropertyPaneCalendarPickerProps): void {
    if (previousProps.selectedValue !== this.props.selectedValue) {
      this._calendarRevision++;
      const calendars = this._parseValue(this.props.selectedValue);
      const calendarHexValues = calendars.reduce((values, calendar) => {
        values[this._calendarKey(calendar)] = calendar.color.toUpperCase();
        return values;
      }, {} as { [key: string]: string });
      this.setState({ calendars, calendarHexValues });
    }
    if (previousProps.currentSiteUrl !== this.props.currentSiteUrl) {
      this._calendarRevision++;
      this._loadLists(this.props.currentSiteUrl).catch(() => undefined);
    }
  }

  public componentWillUnmount(): void {
    this._mounted = false;
    this._listRequest++;
    this._viewRequest++;
    this._calendarRevision++;
  }

  private _parseValue(value: string): IConfiguredCalendar[] {
    try {
      const parsed: unknown = JSON.parse(value || '[]');
      if (!Array.isArray(parsed)) {
        return [];
      }
      return parsed.filter((calendar): calendar is ICalendarSource & { name?: string } =>
        !!calendar && typeof calendar.id === 'string' &&
        (typeof calendar.displayName === 'string' || typeof calendar.name === 'string') &&
        typeof calendar.color === 'string'
      ).map(calendar => ({
        id: calendar.id,
        displayName: (calendar.displayName || calendar.name || '').trim(),
        color: calendar.color,
        siteUrl: typeof calendar.siteUrl === 'string' ? calendar.siteUrl : undefined,
        viewId: typeof calendar.viewId === 'string' && calendar.viewId ? calendar.viewId : undefined,
        viewTitle: typeof calendar.viewTitle === 'string' ? calendar.viewTitle : undefined
      }));
    } catch {
      return [];
    }
  }

  private _refreshCalendarDisplayNames = async (): Promise<void> => {
    const selectedValue = this.props.selectedValue;
    const currentSiteUrl = this.props.currentSiteUrl;
    const revision = this._calendarRevision;
    const stateValue = JSON.stringify(this.state.calendars);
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

    if (!this._mounted || revision !== this._calendarRevision ||
      selectedValue !== this.props.selectedValue || currentSiteUrl !== this.props.currentSiteUrl ||
      stateValue !== JSON.stringify(this.state.calendars)) {
      return;
    }

    if (refreshed.some((calendar, index) => calendar.displayName !== calendars[index].displayName)) {
      this._saveCalendars(refreshed);
      this.setState({ calendars: refreshed });
    }
  };

  private _canonicalSiteUrl(siteUrl: string): string {
    return new URL(siteUrl.trim()).toString().replace(/\/$/, '');
  }

  private _loadLists = async (siteUrl: string): Promise<void> => {
    const request = ++this._listRequest;
    this._viewRequest++;
    let canonicalUrl: string;
    try {
      canonicalUrl = this._canonicalSiteUrl(siteUrl);
      if (new URL(canonicalUrl).origin !== new URL(this.props.currentSiteUrl).origin) {
        throw new Error('Only sites in this SharePoint tenant can be selected.');
      }
    } catch (error) {
      this.setState({ siteUrl, lists: [], selectedListId: '', views: [], selectedViewId: '', loadingViews: false, viewsLoaded: false, loading: false, error: error instanceof Error ? error.message : 'Enter a valid site URL.' });
      return;
    }

    this.setState({ siteUrl: canonicalUrl, lists: [], selectedListId: '', views: [], selectedViewId: '', loadingViews: false, viewsLoaded: false, loading: true, error: '', message: '' });
    try {
      const lists = await this.props.loadEventLists(canonicalUrl);
      if (!this._mounted || request !== this._listRequest) {
        return;
      }
      this.setState({
        lists,
        selectedListId: lists.length > 0 ? lists[0].id : '',
        loading: false,
        message: lists.length > 0 ? '' : 'No accessible Events lists (template 106) were found on this site.'
      }, () => {
        if (this._mounted && request === this._listRequest && lists.length > 0) {
          this._loadViews(canonicalUrl, lists[0].id).catch(() => undefined);
        }
      });
    } catch (error) {
      if (!this._mounted || request !== this._listRequest) {
        return;
      }
      this.setState({
        loading: false,
        error: error instanceof Error ? error.message : 'Could not load Events lists from this site.'
      });
    }
  };

  private _loadViews = async (siteUrl: string, listId: string): Promise<void> => {
    const request = ++this._viewRequest;
    const listRequest = this._listRequest;
    this.setState({ selectedListId: listId, selectedViewId: '', views: [], viewsLoaded: false, loadingViews: !!listId, error: '', message: '' });
    if (!listId) {
      return;
    }
    try {
      const views = await this.props.loadListViews(siteUrl, listId);
      if (!this._mounted || request !== this._viewRequest || listRequest !== this._listRequest) {
        return;
      }
      this.setState({ views, loadingViews: false, viewsLoaded: true });
    } catch (error) {
      if (!this._mounted || request !== this._viewRequest || listRequest !== this._listRequest) {
        return;
      }
      this.setState({ loadingViews: false, viewsLoaded: false, error: error instanceof Error ? error.message : 'Could not load views for this Events list.' });
    }
  };

  private _setSiteUrl = (siteUrl: string): void => {
    this._listRequest++;
    this._viewRequest++;
    this.setState({ siteUrl, lists: [], selectedListId: '', views: [], selectedViewId: '', loading: false, loadingViews: false, viewsLoaded: false, message: '', error: '' });
  };

  private _addCalendar = (): void => {
    const selectedList = this.state.lists.find(list => list.id === this.state.selectedListId);
    const selectedView = this.state.views.find(view => view.id === this.state.selectedViewId);
    if (!selectedList || this.state.loading || this.state.loadingViews || !this.state.viewsLoaded || this.state.error ||
      (this.state.selectedViewId && !selectedView) || !/^#[0-9A-F]{6}$/i.test(this.state.colorHex)) {
      return;
    }

    const source: IConfiguredCalendar = {
      id: selectedList.id,
      displayName: selectedList.title,
      color: this.state.color,
      siteUrl: this.state.siteUrl,
      viewId: selectedView ? selectedView.id : undefined,
      viewTitle: selectedView ? selectedView.title : undefined
    };
    const duplicate = this.state.calendars.some(calendar => this._calendarKey(calendar) === this._calendarKey(source));
    if (duplicate) {
      this.setState({ message: 'That calendar is already added.' });
      return;
    }

    const calendars = this.state.calendars.concat(source);
    this._saveCalendars(calendars);
    this.setState({ calendars, message: `${calendarSourceLabel(source)} added.`, error: '' });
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
    return calendarSourceKey({
      ...calendar,
      siteUrl: (calendar.siteUrl || this.props.currentSiteUrl).trim().replace(/\/+$/, ''),
      id: calendar.id.trim().replace(/[{}]/g, ''),
      viewId: calendar.viewId ? calendar.viewId.trim().replace(/[{}]/g, '') : undefined
    });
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
    this._calendarRevision++;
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
    const defaultView = this.state.views.find(view => view.isDefault);
    return (
      <Stack tokens={{ childrenGap: 12 }}>
        <Text variant="small">
          Choose Events lists on this site or another site in your tenant. You need at least read access to each list.
        </Text>

        <TextField
          label="Site address"
          type="url"
          value={this.state.siteUrl}
          onChange={(_event, value) => this._setSiteUrl(value || '')}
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
          onChange={(_event, option) => this._loadViews(this.state.siteUrl, option ? String(option.key) : '')}
          disabled={this.state.loading || this.state.lists.length === 0}
          options={this.state.lists.length > 0
            ? this.state.lists.map(list => ({ key: list.id, text: list.title }))
            : [{ key: '', text: 'No Events lists loaded' }]}
          styles={{ dropdown: { borderRadius: 4 }, title: { borderRadius: 4 } }}
        />

        <Dropdown
          label="List view"
          selectedKey={this.state.selectedViewId}
          onChange={(_event, option) => {
            this._viewRequest++;
            this.setState({ selectedViewId: option ? String(option.key) : '', message: '' });
          }}
          disabled={this.state.loading || this.state.loadingViews || !this.state.viewsLoaded}
          options={[
            { key: '', text: defaultView ? `Default view (${defaultView.title})` : 'Default view' },
            ...this.state.views.map(view => ({ key: view.id, text: view.title }))
          ]}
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
          disabled={this.state.loading || this.state.loadingViews || !this.state.viewsLoaded || !!this.state.error || !this.state.selectedListId || !/^#[0-9A-F]{6}$/i.test(this.state.colorHex)}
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
              key={this._calendarKey(calendar)}
              styles={{ root: { borderBottom: '1px solid #edf0ee', padding: '8px 0' } }}
            >
              <input
                type="color"
                value={calendar.color}
                onChange={event => this._setCalendarColor(index, event.currentTarget.value)}
                aria-label={`Change ${calendarSourceLabel(calendar)} color`}
                style={{ border: 0, flex: '0 0 28px', height: 28, padding: 1, width: 28 }}
              />
              <TextField
                value={this.state.calendarHexValues[this._calendarKey(calendar)] || calendar.color.toUpperCase()}
                ariaLabel={`${calendarSourceLabel(calendar)} hex color`}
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
                <Text variant="small" block>{calendarSourceLabel(calendar)}</Text>
                <Text variant="tiny" block>{this._siteLabel(calendar.siteUrl)}</Text>
              </Stack>
              <DefaultButton
                text="Remove"
                ariaLabel={`Remove ${calendarSourceLabel(calendar)}`}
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
      loadListViews: this.properties.loadListViews,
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