import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { ThemeChangedEventArgs, ThemeProvider, IReadonlyTheme } from '@microsoft/sp-component-base';
import {
  type IPropertyPaneConfiguration,
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';

import CalendarOverlays from './components/CalendarOverlays';
import type { ICalendarData, ICalendarEvent, ICalendarOverlaysProps, ICalendarSource } from './components/ICalendarOverlaysProps';
import { calendarSourceKey } from './components/ICalendarOverlaysProps';
import { PropertyPaneCalendarPicker, type ICalendarListOption, type ICalendarViewOption } from './controls/PropertyPaneCalendarPicker';
import { buildCalendarViewXml, loadCalendarViewItems, type ICalendarView } from './CalendarViewItems';
import { buildCalendarEventLinks, type ICalendarListMetadata } from './CalendarEventLinks';

export interface ICalendarOverlaysWebPartProps {
  calendarsJson: string;
}

export default class CalendarOverlaysWebPart extends BaseClientSideWebPart<ICalendarOverlaysWebPartProps> {
  private _themeProvider?: ThemeProvider;
  private _themeVariant?: IReadonlyTheme;

  protected onInit(): Promise<void> {
    this._themeProvider = this.context.serviceScope.consume(ThemeProvider.serviceKey);
    this._themeVariant = this._themeProvider.tryGetTheme();
    this._themeProvider.themeChangedEvent.add(this, this._handleThemeChangedEvent);
    return super.onInit();
  }

  public render(): void {
    this._applyThemeColors();
    const element: React.ReactElement<ICalendarOverlaysProps> = React.createElement(
      CalendarOverlays,
      {
        calendarsJson: this.properties.calendarsJson || '[]',
        loadEvents: (sources, start, end) => this._loadEvents(sources, start, end)
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    this._themeProvider?.themeChangedEvent.remove(this, this._handleThemeChangedEvent);
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  private _handleThemeChangedEvent = (args: ThemeChangedEventArgs): void => {
    this._themeVariant = args.theme;
    this.render();
  };

  private _applyThemeColors(): void {
    const semanticColors = this._themeVariant?.semanticColors;
    const colors: { [property: string]: string | undefined } = {
      '--calendar-overlays-body-background': semanticColors?.bodyBackground,
      '--calendar-overlays-body-text': semanticColors?.bodyText,
      '--calendar-overlays-body-subtext': semanticColors?.bodySubtext,
      '--calendar-overlays-disabled-text': semanticColors?.disabledText,
      '--calendar-overlays-weekday-background': this._themeVariant?.palette?.themeLighter,
      '--calendar-overlays-outside-day-background': this._themeVariant?.palette?.neutralLighter,
      '--calendar-overlays-primary-button-text': semanticColors?.primaryButtonText,
      '--calendar-overlays-primary-button-background': semanticColors?.primaryButtonBackground,
      '--calendar-overlays-link': semanticColors?.link,
      '--calendar-overlays-link-hovered': semanticColors?.linkHovered,
      '--calendar-overlays-error-background': semanticColors?.errorBackground,
      '--calendar-overlays-error-text': semanticColors?.errorText
    };

    Object.keys(colors).forEach(property => {
      const color = colors[property];
      if (color) {
        this.domElement.style.setProperty(property, color);
      } else {
        this.domElement.style.removeProperty(property);
      }
    });
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
                description: 'Choose Events lists from this site or another site in your tenant.'
          },
          groups: [
            {
              groupName: 'Calendars',
              groupFields: [
                new PropertyPaneCalendarPicker('calendarsJson', {
                  currentSiteUrl: this.context.pageContext.web.absoluteUrl,
                  selectedValue: this.properties.calendarsJson || '[]',
                  loadEventLists: siteUrl => this._loadEventLists(siteUrl),
                  loadListViews: (siteUrl, listId) => this._loadListViews(siteUrl, listId),
                  loadCalendarDisplayName: (siteUrl, listId) => this._loadCalendarDisplayName(siteUrl, listId),
                  onChanged: (propertyPath, value) => this._onCalendarPickerChanged(propertyPath, value)
                })
              ]
            }
          ]
        }
      ]
    };
  }

  private async _loadEvents(sources: ICalendarSource[], start: Date, end: Date): Promise<ICalendarData> {
    const siteTitles = new Map<string, Promise<string>>();
    const responses = await Promise.all(sources.map(async source => {
      const siteUrl = source.siteUrl || this.context.pageContext.web.absoluteUrl;
      if (new URL(siteUrl).origin !== new URL(this.context.pageContext.web.absoluteUrl).origin) {
        throw new Error('Only sites in this SharePoint tenant can be selected.');
      }
      const canonicalSiteUrl = new URL(siteUrl).toString().replace(/\/$/, '');
      const siteKey = canonicalSiteUrl.toLowerCase();
      let siteTitle = siteTitles.get(siteKey);
      if (!siteTitle) {
        siteTitle = this._getCalendarJson<{ Title: string }>(`${canonicalSiteUrl}/_api/web?$select=Title`)
          .then(web => web.Title)
          .catch(() => 'Site name unavailable');
        siteTitles.set(siteKey, siteTitle);
      }
      const listEndpoint = `${siteUrl}/_api/web/lists(guid'${source.id}')`;
      const listResponse = await this.context.spHttpClient.get(
        `${listEndpoint}?$select=Title,DefaultNewFormUrl,EffectiveBasePermissions,RootFolder/ServerRelativeUrl&$expand=RootFolder`,
        SPHttpClient.configurations.v1
      );
      if (!listResponse.ok) {
        throw new Error(`Could not read calendar "${source.displayName}" (${listResponse.status}): ${await listResponse.text()}`);
      }

      const listInfo = await listResponse.json() as ICalendarListMetadata;
      const fieldsResponse = await this.context.spHttpClient.get(
        `${listEndpoint}/fields?$select=Title,InternalName,TypeAsString,Hidden&$filter=Hidden eq false`,
        SPHttpClient.configurations.v1
      );
      if (!fieldsResponse.ok) {
        throw new Error(
          `Could not inspect fields in calendar "${listInfo.Title}" (${fieldsResponse.status}): ` +
          `${await fieldsResponse.text()}`
        );
      }

      const fieldsPayload = await fieldsResponse.json() as { value?: ISharePointField[]; d?: { results: ISharePointField[] } };
      const fields = fieldsPayload.value || fieldsPayload.d?.results || [];
      const startField = this._findField(fields, ['EventDate', 'StartDate', 'Start'], ['start date', 'event date', 'start']);
      const endField = this._findField(fields, ['EndDate', 'FinishDate', 'End'], ['end date', 'finish date', 'end']);
      const locationField = this._findField(fields, ['Location'], ['location']);
      const allDayField = fields.find(field =>
        field.TypeAsString === 'Boolean' &&
        (['fAllDayEvent', 'AllDayEvent'].some(name => field.InternalName.toLowerCase() === name.toLowerCase()) ||
          ['all day event', 'all day'].some(title => field.Title.trim().toLowerCase() === title))
      );

      if (!startField || !endField) {
        const availableDateFields = fields
          .filter(field => field.TypeAsString === 'DateTime')
          .map(field => field.Title)
          .join(', ');
        throw new Error(
          `Calendar "${listInfo.Title}" is missing a supported Date/Time start or end field. ` +
          `Supported start fields: EventDate, StartDate, Start (or display name Start date/Event date). ` +
          `Supported end fields: EndDate, FinishDate, End (or display name End date/Finish date). ` +
          `Available Date/Time fields: ${availableDateFields || 'none'}.`
        );
      }

      const startName = this._odataFieldName(startField.InternalName);
      const endName = this._odataFieldName(endField.InternalName);
      const selectFields = ['Id', 'Title', startName, endName];
      if (locationField) {
        selectFields.push(this._odataFieldName(locationField.InternalName));
      }
      if (allDayField) {
        selectFields.push(this._odataFieldName(allDayField.InternalName));
      }
      const viewPath = source.viewId ? `views(guid'${source.viewId}')` : 'DefaultView';
      const view = await this._getCalendarJson<ICalendarView>(`${listEndpoint}/${viewPath}?$select=Id,Title,ListViewXml`);
      const displayName = `${listInfo.Title} - ${view.Title}`;
      const viewXml = buildCalendarViewXml(view.ListViewXml, startField.InternalName, endField.InternalName, start, end);
      const items = await loadCalendarViewItems(listEndpoint, viewXml, selectFields,
        url => this._getCalendarJson(url),
        async (url, body) => {
          const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
            headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'OData-Version': '' },
            body: JSON.stringify(body)
          });
          if (!response.ok) {
            throw new Error(`Could not load view "${displayName}" (${response.status}): ${await response.text()}`);
          }
          return response.json();
        });
      items.sort((left, right) => new Date(String(left[startField.InternalName])).getTime() - new Date(String(right[startField.InternalName])).getTime());
      const events = items.map(item => {
        const rawStart = String(item[startField.InternalName]);
        const rawEnd = String(item[endField.InternalName]);
        const eventStart = new Date(rawStart);
        const eventEnd = new Date(rawEnd);
        const allDayValue = allDayField ? item[allDayField.InternalName] : false;
        const hasAllDayFlag = allDayValue === true || allDayValue === 1 ||
          ['true', '1', 'yes'].indexOf(String(allDayValue).toLowerCase()) >= 0;
        const isAllDay = hasAllDayFlag || eventEnd.getTime() - eventStart.getTime() >= 20 * 60 * 60 * 1000;
        const rawStartDate = rawStart.match(/^(\d{4}-\d{2}-\d{2})/);
        const allDayStartDate = isAllDay
          ? rawStartDate ? rawStartDate[1] : eventStart.toISOString().slice(0, 10)
          : undefined;
        const allDayDurationDays = isAllDay
          ? Math.max(1, Math.round((eventEnd.getTime() - eventStart.getTime()) / 86400000))
          : 0;
        const allDayStartParts = allDayStartDate ? allDayStartDate.split('-').map(Number) : [];
        const allDayEndDate = isAllDay
          ? new Date(Date.UTC(allDayStartParts[0], allDayStartParts[1] - 1, allDayStartParts[2] + allDayDurationDays - 1))
            .toISOString().slice(0, 10)
          : undefined;
        return {
          id: `${calendarSourceKey(source)}-${item.Id}`,
          title: String(item.Title || '(untitled event)'),
          start: eventStart,
          end: eventEnd,
          location: locationField ? String(item[locationField.InternalName] || '') : '',
          calendarId: calendarSourceKey(source),
          calendarDisplayName: displayName,
          color: source.color,
          itemUrl: `${new URL(listInfo.RootFolder.ServerRelativeUrl + '/DispForm.aspx?ID=' + item.Id, siteUrl).toString()}`,
          isAllDay,
          allDayStartDate,
          allDayEndDate
        };
      });

      return { displayName, events, id: source.id, siteUrl, siteTitle: await siteTitle, list: listInfo };
    }));

    const events: ICalendarEvent[] = [];
    const displayNames: { [calendarId: string]: string } = {};
    responses.forEach((calendar, index) => {
      events.push(...calendar.events);
      displayNames[calendarSourceKey(sources[index])] = calendar.displayName;
    });
    return {
      events,
      displayNames,
      newEventLinks: buildCalendarEventLinks(responses, this.context.pageContext.web.absoluteUrl)
    };
  }

  private async _loadCalendarDisplayName(siteUrl: string, listId: string): Promise<string> {
    const endpoint = `${siteUrl}/_api/web/lists(guid'${listId}')?$select=Title`;
    const response = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error(`Could not refresh the calendar display name (${response.status}).`);
    }
    const list = await response.json() as { Title: string };
    return list.Title;
  }

  private async _getCalendarJson<T>(url: string): Promise<T> {
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata', 'OData-Version': '' }
    });
    if (!response.ok) {
      throw new Error(`Could not read calendar view or events (${response.status}). The selected view may be unavailable: ${await response.text()}`);
    }
    return response.json();
  }

  private async _loadListViews(siteUrl: string, listId: string): Promise<ICalendarViewOption[]> {
    const payload = await this._getCalendarJson<{ value: Array<{ Id: string; Title: string; DefaultView: boolean; Hidden: boolean; PersonalView: boolean }> }>(
      `${siteUrl}/_api/web/lists(guid'${listId}')/views?$select=Id,Title,DefaultView,Hidden,PersonalView`
    );
    return payload.value.filter(view => !view.Hidden && !view.PersonalView)
      .map(view => ({ id: view.Id, title: view.Title, isDefault: view.DefaultView }))
      .sort((left, right) => left.title.localeCompare(right.title));
  }

  private async _loadEventLists(siteUrl: string): Promise<ICalendarListOption[]> {
    const currentSite = new URL(this.context.pageContext.web.absoluteUrl);
    const selectedSite = new URL(siteUrl);
    if (selectedSite.origin !== currentSite.origin) {
      throw new Error('Only sites in this SharePoint tenant can be selected.');
    }

    const filter = encodeURIComponent('Hidden eq false and BaseTemplate eq 106');
    const endpoint = `${siteUrl}/_api/web/lists?$select=Id,Title,BaseTemplate,Hidden&$filter=${filter}`;
    const response = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error(`Could not load Events lists from ${siteUrl} (${response.status}): ${await response.text()}`);
    }

    const payload = await response.json() as { value?: ISharePointList[]; d?: { results: ISharePointList[] } };
    const lists = payload.value || payload.d?.results || [];
    return lists
      .filter(list => !list.Hidden && list.BaseTemplate === 106)
      .map(list => ({ id: list.Id, title: list.Title }))
      .sort((left, right) => left.title.localeCompare(right.title));
  }

  private _onCalendarPickerChanged(propertyPath: string, value: string): void {
    if (propertyPath === 'calendarsJson') {
      this.properties.calendarsJson = value;
      this.render();
    }
  }

  private _findField(fields: ISharePointField[], internalNames: string[], titles: string[]): ISharePointField | undefined {
    const dateFields = fields.filter(field => field.TypeAsString === 'DateTime');
    for (const name of internalNames) {
      const byInternalName = dateFields.find(field => field.InternalName.toLowerCase() === name.toLowerCase());
      if (byInternalName) {
        return byInternalName;
      }
    }

    for (const title of titles) {
      const byTitle = dateFields.find(field => field.Title.trim().toLowerCase() === title);
      if (byTitle) {
        return byTitle;
      }
    }

    return undefined;
  }

  private _odataFieldName(fieldName: string): string {
    return fieldName.replace(/'/g, "''");
  }
}

interface ISharePointField {
  Title: string;
  InternalName: string;
  TypeAsString: string;
  Hidden: boolean;
}

interface ISharePointList {
  Id: string;
  Title: string;
  BaseTemplate: number;
  Hidden: boolean;
}
