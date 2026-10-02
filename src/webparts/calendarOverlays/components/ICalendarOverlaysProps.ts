export interface ICalendarOverlaysProps {
  calendarsJson: string;
  loadEvents: (sources: ICalendarSource[], start: Date, end: Date) => Promise<ICalendarData>;
}

export interface ICalendarData {
  events: ICalendarEvent[];
  displayNames: { [calendarId: string]: string };
}

export interface ICalendarSource {
  id: string;
  displayName: string;
  color: string;
  siteUrl?: string;
}

export interface ICalendarEvent {
  id: string;
  title: string;
  start: Date;
  end: Date;
  location: string;
  calendarId: string;
  calendarDisplayName: string;
  color: string;
  itemUrl: string;
  isAllDay: boolean;
  allDayStartDate?: string;
  allDayEndDate?: string;
}
