import type { ICalendarNewEventLink } from '../CalendarEventLinks';

export interface ICalendarOverlaysProps {
  calendarsJson: string;
  loadEvents: (sources: ICalendarSource[], start: Date, end: Date) => Promise<ICalendarData>;
}

export interface ICalendarData {
  events: ICalendarEvent[];
  displayNames: { [calendarId: string]: string };
  newEventLinks: ICalendarNewEventLink[];
}

export interface ICalendarSource {
  id: string;
  displayName: string;
  color: string;
  siteUrl?: string;
  viewId?: string;
  viewTitle?: string;
}

export function calendarSourceKey(source: ICalendarSource): string {
  return `${(source.siteUrl || '').replace(/\/$/, '')}|${source.id}|${source.viewId || 'default'}`.toLowerCase();
}

export function calendarSourceLabel(source: ICalendarSource): string {
  return `${source.displayName} - ${source.viewTitle || 'Default view'}`;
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
