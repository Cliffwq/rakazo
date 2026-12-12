import type { HospitalDoctor, LeaveRequest } from "@rakazo/contracts";
import { latestLeave, leaveDateRange, leaveDayPart, leaveMonthDates } from "@rakazo/contracts";

export type CalendarInterval = {
  start: number;
  end: number;
  label: string;
  description: string;
  doctor: string;
  from: string;
  to: string;
  type: string;
  id: string;
};
export type CalendarBand = { title: string; lanes: CalendarInterval[][]; misc: boolean };
export type LeaveCalendar = { month: string; dates: string[]; bands: CalendarBand[] };

function bandFor(doctor: HospitalDoctor) {
  const grade = doctor.position
    .trim()
    .toUpperCase()
    .replace(/[.\s_-]+/g, " ");
  if (
    /^(JUNIOR AC|JR AC|J AC|JAC|JUNIOR ASSOCIATE CONSULTANT|RS|RT|RESIDENT|RESIDENT TRAINEE)$/.test(
      grade,
    )
  )
    return 2;
  if (/^(CON|CONSULTANT|SMO|SENIOR MEDICAL OFFICER|AC|ASSOCIATE CONSULTANT)$/.test(grade)) return 0;
  return doctor.senior ? 1 : 3;
}

export function buildLeaveCalendar(
  month: string,
  doctors: HospitalDoctor[],
  requests: LeaveRequest[],
  annualOnly = false,
): LeaveCalendar {
  const dates = leaveMonthDates(month);
  const directory = new Map(doctors.map((d) => [d.id, d]));
  const names = new Map<string, number>();
  for (const { name } of doctors) names.set(name, (names.get(name) ?? 0) + 1);
  const bands: CalendarBand[] = ["CON / SMO / AC", "Misc", "Junior AC / RS / RT", "Misc"].map(
    (title) => ({ title, lanes: [], misc: title === "Misc" }),
  );
  const list: { band: CalendarBand; item: CalendarInterval }[] = [];
  for (const request of requests) {
    const doctor = directory.get(request.doctorId);
    const entry = latestLeave(request, true);
    if (!doctor || !entry || (annualOnly && entry.type !== "L6")) continue;
    const ranges: { first: string; last: string }[] = [];
    let range: (typeof ranges)[number] | undefined;
    for (const date of leaveDateRange(entry.start, entry.end)) {
      if (!leaveDayPart(entry, date)) range = undefined;
      else if (range) range.last = date;
      else {
        range = { first: date, last: date };
        ranges.push(range);
      }
    }
    for (const segment of ranges) {
      const start = dates.findIndex((d) => d >= segment.first);
      const end = dates.findLastIndex((d) => d <= segment.last);
      if (start < 0 || end < start) continue;
      const part = (date: string) => {
        const half = leaveDayPart(entry, date);
        return half && half !== "FULL" ? ` ${half}` : "";
      };
      const from = segment.first + part(segment.first);
      const to = segment.last + part(segment.last);
      const name = doctor.name || doctor.corpId;
      const band = bands[bandFor(doctor)];
      if (!band) continue;
      const first = part(dates[start] ?? "");
      const last = end === start ? "" : part(dates[end] ?? "");
      const displayName = (names.get(name) ?? 0) > 1 ? `${name} (${doctor.corpId})` : name;
      const label = displayName + first + (last ? ` –${last}` : "");
      list.push({
        band,
        item: {
          start,
          end,
          label,
          doctor: `${name} (${doctor.corpId})`,
          from,
          to,
          type: entry.type,
          id: ranges.length === 1 ? request.id : request.id + "/" + segment.first,
          description: [
            name,
            doctor.corpId,
            entry.type,
            from === to ? from : `${from} – ${to}`,
          ].join(" / "),
        },
      });
    }
  }
  list.sort(
    (a, b) =>
      a.item.start - b.item.start ||
      b.item.end - a.item.end ||
      a.item.doctor.localeCompare(b.item.doctor),
  );
  for (const { band, item } of list) {
    const row = band.lanes.find((lane) => (lane.at(-1)?.end ?? -1) < item.start);
    if (row) row.push(item);
    else band.lanes.push([item]);
  }
  for (const band of bands) if (!band.lanes.length) band.lanes.push([]);
  return { month, dates, bands };
}

export function leaveWeekday(date: string) {
  return ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"][new Date(date).getUTCDay()] ?? "";
}
