import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, IconButton } from '@fluentui/react';
import styles from './CalendarOverlays.module.scss';
import type { ICalendarNewEventLink } from '../CalendarEventLinks';
import type { ICalendarEvent, ICalendarOverlaysProps, ICalendarSource } from './ICalendarOverlaysProps';
import { calendarSourceKey, calendarSourceLabel } from './ICalendarOverlaysProps';

interface ICalendarOverlaysState {
  month: Date;
  events: ICalendarEvent[];
  displayNames: { [calendarId: string]: string };
  newEventLinks: ICalendarNewEventLink[];
  visibleCalendarIds: string[];
  loading: boolean;
  error: string;
  selectedEvent?: ICalendarEvent;
}

const weekdays = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const listIdPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const colorPattern = /^#[0-9a-f]{6}$/i;

export default class CalendarOverlays extends React.Component<ICalendarOverlaysProps, ICalendarOverlaysState> {
  private _requestId: number = 0;

  private _eventTint(color: string): string {
    const match = color.match(/^#([0-9a-f]{6})$/i);
    if (!match) {
      return 'rgba(243, 247, 245, 0.9)';
    }
    const value = parseInt(match[1], 16);
    return `rgba(${(value >> 16) & 255}, ${(value >> 8) & 255}, ${value & 255}, 0.12)`;
  }

  public constructor(props: ICalendarOverlaysProps) {
    super(props);
    const parsed = this._parseCalendars(props.calendarsJson);
    const now = new Date();
    this.state = {
      month: new Date(now.getFullYear(), now.getMonth(), 1),
      events: [],
      displayNames: this._displayNames(parsed.sources),
      newEventLinks: [],
      visibleCalendarIds: parsed.sources.map(calendarSourceKey),
      loading: false,
      error: parsed.error
    };
  }

  public componentDidMount(): void {
    this._loadMonth().catch(() => undefined);
  }

  public componentDidUpdate(previousProps: ICalendarOverlaysProps): void {
    if (previousProps.calendarsJson !== this.props.calendarsJson) {
      const parsed = this._parseCalendars(this.props.calendarsJson);
      this.setState({
        displayNames: this._displayNames(parsed.sources),
        newEventLinks: [],
        selectedEvent: undefined,
        visibleCalendarIds: parsed.sources.map(calendarSourceKey),
        error: parsed.error
      }, () => this._loadMonth());
    }
  }

  private _parseCalendars(json: string): { sources: ICalendarSource[]; error: string } {
    if (!json.trim() || json.trim() === '[]') {
      return { sources: [], error: '' };
    }

    try {
      const parsed: unknown = JSON.parse(json);
      if (!Array.isArray(parsed)) {
        throw new Error('Calendar configuration must be a JSON array.');
      }

      const sources = parsed.map((entry: { id?: unknown; name?: unknown; displayName?: unknown; color?: unknown; siteUrl?: unknown; viewId?: unknown; viewTitle?: unknown }) => {
        if (typeof entry.id !== 'string' || !listIdPattern.test(entry.id)) {
          throw new Error('Every calendar needs a valid SharePoint list GUID in "id".');
        }
        const displayName = typeof entry.displayName === 'string' ? entry.displayName : entry.name;
        if (typeof displayName !== 'string' || !displayName.trim()) {
          throw new Error('Every calendar needs a display "name".');
        }
        if (typeof entry.color !== 'string' || !colorPattern.test(entry.color)) {
          throw new Error('Every calendar color must be a six-digit hex value such as #1976D2.');
        }
        if (entry.siteUrl !== undefined && typeof entry.siteUrl !== 'string') {
          throw new Error('Calendar "siteUrl" must be a SharePoint site URL.');
        }
        if (entry.viewId !== undefined && (typeof entry.viewId !== 'string' || !listIdPattern.test(entry.viewId))) {
          throw new Error('Calendar "viewId" must be a valid SharePoint view GUID.');
        }
        if (entry.viewTitle !== undefined && typeof entry.viewTitle !== 'string') {
          throw new Error('Calendar "viewTitle" must be text.');
        }
        return {
          id: entry.id,
          displayName: displayName.trim(),
          color: entry.color,
          siteUrl: entry.siteUrl,
          viewId: entry.viewId,
          viewTitle: entry.viewTitle
        };
      });

      return { sources, error: '' };
    } catch (error) {
      return { sources: [], error: error instanceof Error ? error.message : 'Calendar configuration is invalid.' };
    }
  }

  private _displayNames(sources: ICalendarSource[]): { [calendarId: string]: string } {
    return sources.reduce((names, source) => {
      names[calendarSourceKey(source)] = calendarSourceLabel(source);
      return names;
    }, {} as { [calendarId: string]: string });
  }

  private _loadMonth = async (): Promise<void> => {
    const parsed = this._parseCalendars(this.props.calendarsJson);
    const requestId = ++this._requestId;
    if (parsed.error || parsed.sources.length === 0) {
      this.setState({ events: [], displayNames: this._displayNames(parsed.sources), newEventLinks: [], error: parsed.error, loading: false });
      return;
    }

    const monthStart = new Date(this.state.month.getFullYear(), this.state.month.getMonth(), 1);
    const monthEnd = new Date(this.state.month.getFullYear(), this.state.month.getMonth() + 1, 1);
    this.setState({ loading: true, error: '' });

    try {
      const calendarData = await this.props.loadEvents(parsed.sources, monthStart, monthEnd);
      if (requestId === this._requestId) {
        this.setState({ events: calendarData.events, displayNames: calendarData.displayNames, newEventLinks: calendarData.newEventLinks || [], loading: false });
      }
    } catch (error) {
      if (requestId === this._requestId) {
        this.setState({
          events: [],
          newEventLinks: [],
          loading: false,
          error: error instanceof Error ? error.message : 'Events could not be loaded.'
        });
      }
    }
  };

  private _changeMonth = (offset: number): void => {
    this.setState(previous => ({
      month: new Date(previous.month.getFullYear(), previous.month.getMonth() + offset, 1)
    }), () => this._loadMonth());
  };

  private _toggleCalendar = (calendarId: string): void => {
    this.setState(previous => ({
      visibleCalendarIds: previous.visibleCalendarIds.indexOf(calendarId) >= 0
        ? previous.visibleCalendarIds.filter(id => id !== calendarId)
        : previous.visibleCalendarIds.concat(calendarId)
    }));
  };

  private _dayKey(date: Date): string {
    return `${date.getFullYear()}-${('0' + (date.getMonth() + 1)).slice(-2)}-${('0' + date.getDate()).slice(-2)}`;
  }

  private _openEvent = (click: React.MouseEvent<HTMLAnchorElement>, event: ICalendarEvent): void => {
    if (click.button !== 0 || click.ctrlKey || click.metaKey || click.shiftKey || click.altKey) {
      return;
    }
    click.preventDefault();
    click.stopPropagation();
    this.setState({ selectedEvent: event });
  };

  private _dismissEvent = (): void => {
    this.setState({ selectedEvent: undefined });
  };

  public render(): React.ReactElement<ICalendarOverlaysProps> {
    const parsed = this._parseCalendars(this.props.calendarsJson);
    const firstDay = new Date(this.state.month.getFullYear(), this.state.month.getMonth(), 1);
    const gridStart = new Date(firstDay.getFullYear(), firstDay.getMonth(), 1 - firstDay.getDay());
    const days = Array.from({ length: 42 }, (_, index) => new Date(
      gridStart.getFullYear(), gridStart.getMonth(), gridStart.getDate() + index
    ));
    const visibleEvents = this.state.events.filter(event => this.state.visibleCalendarIds.indexOf(event.calendarId) >= 0);
    const now = new Date();
    const selectedEvent = this.state.selectedEvent;
    const formUrl = selectedEvent ? new URL(selectedEvent.itemUrl) : undefined;
    formUrl?.searchParams.set('IsDlg', '1');

    return (
      <section className={styles.calendarOverlays} aria-label="SharePoint calendar overlays">
        <header className={styles.header}>
          <div className={styles.monthControls}>
            <IconButton
              className={styles.navigationButton}
              ariaLabel="Previous month"
              title="Previous month"
              iconProps={{ iconName: 'ChevronLeft' }}
              onClick={() => this._changeMonth(-1)}
            />
            <h2>{this.state.month.toLocaleDateString(undefined, { month: 'long', year: 'numeric' })}</h2>
            <IconButton
              className={styles.navigationButton}
              ariaLabel="Next month"
              title="Next month"
              iconProps={{ iconName: 'ChevronRight' }}
              onClick={() => this._changeMonth(1)}
            />
          </div>
          <div className={styles.headerActions}>
            <button type="button" className={styles.todayButton} onClick={() => this.setState({ month: new Date(now.getFullYear(), now.getMonth(), 1) }, () => this._loadMonth())}>Today</button>
            {parsed.sources.length > 0 && (
              <IconButton
                className={styles.navigationButton}
                ariaLabel="Refresh events"
                title="Refresh events"
                iconProps={{ iconName: 'Refresh' }}
                disabled={this.state.loading}
                onClick={() => this._loadMonth()}
              />
            )}
            {this.state.newEventLinks.length === 1 && (
              <DefaultButton
                text="Add event"
                iconProps={{ iconName: 'Add' }}
                href={this.state.newEventLinks[0].url}
                target="_blank"
                rel="noopener noreferrer"
                data-interception="off"
                onClick={click => click.stopPropagation()}
                title={`Add event to ${this.state.newEventLinks[0].title} (${this.state.newEventLinks[0].siteTitle}) (opens in a new tab)`}
                disabled={this.state.loading}
              />
            )}
            {this.state.newEventLinks.length > 1 && (
              <DefaultButton
                text="Add event"
                iconProps={{ iconName: 'Add' }}
                disabled={this.state.loading}
                menuProps={{ items: this.state.newEventLinks.map(link => ({
                  key: link.key,
                  text: `${link.title} (${link.siteTitle})`,
                  href: link.url,
                  target: '_blank',
                  rel: 'noopener noreferrer',
                  'data-interception': 'off',
                  onClick: click => click?.stopPropagation(),
                  title: `Add event to ${link.title} (${link.siteTitle}) (opens in a new tab)`
                })) }}
              />
            )}
          </div>
        </header>

        {parsed.error && <div className={styles.messageError} role="alert">{parsed.error}</div>}
        {!parsed.error && parsed.sources.length === 0 && (
          <div className={styles.message}>Add one or more SharePoint Events lists in the web-part properties.</div>
        )}

        {parsed.sources.length > 0 && (
          <nav className={styles.calendarFilters} aria-label="Show or hide calendars">
            {parsed.sources.map(source => {
              const sourceKey = calendarSourceKey(source);
              const visible = this.state.visibleCalendarIds.indexOf(sourceKey) >= 0;
              return (
                <button
                  key={sourceKey}
                  type="button"
                  className={visible ? styles.calendarFilter : styles.calendarFilterHidden}
                  aria-pressed={visible}
                  onClick={() => this._toggleCalendar(sourceKey)}
                >
                  <span className={styles.swatch} style={{ backgroundColor: source.color }} />
                  {this.state.displayNames[sourceKey] || calendarSourceLabel(source)}
                </button>
              );
            })}
          </nav>
        )}

        {this.state.error && !parsed.error && <div className={styles.messageError} role="alert">{this.state.error}</div>}
        {this.state.loading && <div className={styles.loading} role="status">Loading events...</div>}

        {parsed.sources.length > 0 && !parsed.error && (
          <div className={styles.grid} role="grid" aria-label={this.state.month.toLocaleDateString(undefined, { month: 'long', year: 'numeric' })}>
            {weekdays.map(day => <div className={styles.weekday} role="columnheader" key={day}>{day}</div>)}
            {days.map(day => {
              const dayStart = new Date(day.getFullYear(), day.getMonth(), day.getDate());
              const nextDay = new Date(day.getFullYear(), day.getMonth(), day.getDate() + 1);
              const dayKey = this._dayKey(day);
              const dayEvents = visibleEvents.filter(event => event.isAllDay
                ? !!event.allDayStartDate && !!event.allDayEndDate &&
                  event.allDayStartDate <= dayKey && event.allDayEndDate >= dayKey
                : event.start < nextDay && event.end >= dayStart);
              const inMonth = day.getMonth() === this.state.month.getMonth();
              return (
                <div className={inMonth ? styles.dayCell : styles.dayCellOutside} role="gridcell" key={this._dayKey(day)}>
                  <time className={styles.dayNumber} dateTime={`${day.getFullYear()}-${('0' + (day.getMonth() + 1)).slice(-2)}-${('0' + day.getDate()).slice(-2)}`}>
                    {day.getDate()}
                  </time>
                  <div className={styles.dayEvents}>
                    {dayEvents.slice(0, 3).map(event => (
                      <a
                        key={event.id}
                        className={styles.event}
                        href={event.itemUrl}
                        target="_blank"
                        rel="noopener noreferrer"
                        aria-haspopup="dialog"
                        data-interception="off"
                        onClick={click => this._openEvent(click, event)}
                        title={`${event.title}${event.location ? ` - ${event.location}` : ''} (${event.calendarDisplayName})`}
                        style={{ backgroundColor: this._eventTint(event.color), borderLeftColor: event.color }}
                      >
                        {event.title}
                      </a>
                    ))}
                    {dayEvents.length > 3 && <span className={styles.moreEvents}>+{dayEvents.length - 3} more</span>}
                  </div>
                </div>
              );
            })}
          </div>
        )}
        <Dialog
          hidden={!selectedEvent}
          onDismiss={this._dismissEvent}
          minWidth={0}
          maxWidth={960}
          styles={{
            main: {
              width: 'calc(100vw - 32px)',
              minWidth: 0,
              maxWidth: 960,
              selectors: {
                '@media (min-width: 480px)': {
                  width: 'calc(100vw - 32px)',
                  minWidth: 0,
                  maxWidth: 960
                }
              }
            }
          }}
          dialogContentProps={{
            type: DialogType.close,
            title: selectedEvent?.title,
            closeButtonAriaLabel: 'Close event'
          }}
          modalProps={{ isBlocking: false }}
        >
          {selectedEvent && (
            <>
              <iframe className={styles.eventForm} src={formUrl?.toString()} title={`Event display form: ${selectedEvent.title}`} />
              <DialogFooter>
                <DefaultButton
                  text="Open in new tab"
                  iconProps={{ iconName: 'OpenInNewWindow' }}
                  href={selectedEvent.itemUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  data-interception="off"
                  onClick={click => click.stopPropagation()}
                />
                <DefaultButton text="Close" onClick={this._dismissEvent} />
              </DialogFooter>
            </>
          )}
        </Dialog>
      </section>
    );
  }
}
