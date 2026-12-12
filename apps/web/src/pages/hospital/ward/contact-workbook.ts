import type { HospitalWardDoctor } from "@rakazo/contracts";
import { strToU8, zipSync } from "fflate";
import type { WardMonth } from "../../ward-assignment/model";
import type { LeaveDays } from "../../ward-assignment/planned-leave";
import {
  daysInMonth,
  formatPlannedLeave,
  parsePlannedLeave,
} from "../../ward-assignment/planned-leave";
import type { ReviewAnalysis, ReviewCell } from "../../ward-assignment/review/review-types";
import { plannedLeaveAttribute } from "../../ward-assignment/review/review-types";
import { excelColumnName } from "../../ward-assignment/ward-xlsx";

export const workbookMime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export function approvedWardLeave(month: string, doctors: readonly HospitalWardDoctor[]) {
  const result = new Map<string, string>();
  const lastDay = daysInMonth(month);
  for (const { corpId, leave } of doctors) {
    // A withdrawal produces an explicit empty list. Null means the workbook is still the source.
    if (leave === null) continue;
    const days: LeaveDays = {};
    for (const { date, part } of leave) {
      const day = Number(date.slice(8));
      if (!date.startsWith(`${month}-`) || !Number.isInteger(day) || day < 1 || day > lastDay)
        throw new Error("Approved leave is outside the selected month.");
      const period = part === "FULL" ? "full" : part;
      days[day] = days[day] && days[day] !== period ? "full" : period;
    }
    result.set(corpId, formatPlannedLeave(days));
  }
  return result;
}

function contactRows(
  month: string,
  doctors: readonly HospitalWardDoctor[],
  workbook: WardMonth,
  analysis: ReviewAnalysis,
) {
  const approved = approvedWardLeave(month, doctors);
  const byDoctor = new Map(
    doctors.map((d) => [
      d.corpId,
      { names: [] as string[], cells: [] as string[], values: new Set<string>() },
    ]),
  );
  const sheets = new Map(
    workbook.sheets.map((sheet, i) => [sheet.source?.native?.index ?? i, sheet.name]),
  );
  function address({ sheetIndex, row, column }: ReviewCell) {
    const name = sheets.get(sheetIndex);
    if (!name) throw new Error("Could not locate a reviewed worksheet.");
    return `'${name.replaceAll("'", "''")}'!${excelColumnName(column)}${row + 1}`;
  }
  if (!analysis.assignments.length)
    throw new Error("Confirm which doctors appear in the workbook before sharing it.");
  for (const { corpId, cell } of analysis.assignments) {
    const entry = byDoctor.get(corpId);
    if (!entry) throw new Error("A linked doctor is no longer in the shared directory.");
    entry.names.push(address(cell));
  }
  for (const { corpId, attributeId, cell, value } of analysis.observedAttributes) {
    if (attributeId !== plannedLeaveAttribute.id) continue;
    const entry = byDoctor.get(corpId);
    if (!entry) throw new Error("A leave entry refers to a doctor outside the shared directory.");
    entry.cells.push(address(cell));
    const parsed = parsePlannedLeave(value.normalize("NFKC"), month);
    if (!parsed) throw new Error(`Check Planned Leave at ${address(cell)}.`);
    const text = formatPlannedLeave(parsed);
    if (approved.has(corpId) && approved.get(corpId) !== text)
      throw new Error(`Check approved leave at ${address(cell)}.`);
    if (text) entry.values.add(text);
    if (entry.values.size > 1)
      throw new Error(`Resolve the leave differences for ${corpId} before sharing.`);
  }
  return [
    [
      "Month",
      "Corp ID",
      "Name",
      "Team",
      "Priority",
      "Eligible call",
      "Participation",
      "Position",
      "Specialty",
      "Senior",
      "Ward Assignment locations",
      "Planned Leave",
      "Full day",
      "AM",
      "PM",
      "Leave source",
      "Leave locations",
    ],
    ...doctors.map((doctor) => {
      const {
        corpId,
        name,
        team,
        priority,
        eligibleCall,
        participation,
        position,
        specialty,
        senior,
      } = doctor;
      const { names, cells, values } = byDoctor.get(corpId)!;
      const leave = approved.get(corpId) ?? [...values][0] ?? "";
      const days = Object.entries(parsePlannedLeave(leave, month) ?? {});
      const dates = (period: string) =>
        days
          .filter(([, part]) => part === period)
          .map(([day]) => day)
          .join(", ");
      return [
        month,
        corpId,
        name,
        team,
        priority,
        eligibleCall,
        participation,
        position,
        specialty,
        senior ? "Yes" : "No",
        names.join(", "),
        leave,
        dates("full"),
        dates("AM"),
        dates("PM"),
        approved.has(corpId) ? "Approved leave" : cells.length ? "Ward Assignment" : "Not supplied",
        cells.join(", "),
      ];
    }),
  ];
}

function inlineCell(value: string, address: string) {
  if (!value) return "";
  if (
    value.length > 32767 ||
    !/^[\t\n\r\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]*$/u.test(value)
  )
    throw new Error(`Doctor Contact List cell ${address} cannot be saved in Excel.`);
  const text = value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
  return `<c r="${address}" t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`;
}

export function contactWorkbook(
  month: string,
  doctors: readonly HospitalWardDoctor[],
  workbook: WardMonth,
  analysis: ReviewAnalysis,
) {
  const rows = contactRows(month, doctors, workbook, analysis);
  const body = rows
    .map(
      (row, i) =>
        `<row r="${i + 1}">${row.map((value, j) => inlineCell(value, excelColumnName(j) + (i + 1))).join("")}</row>`,
    )
    .join("");
  const cols = [13, 17, 28, 12, 12, 20, 16, 18, 20, 12, 48, 28, 22, 16, 16, 22, 48]
    .map((width, i) => `<col min="${i + 1}" max="${i + 1}" width="${width}" customWidth="1"/>`)
    .join("");
  const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const pkg = "http://schemas.openxmlformats.org/package/2006";
  const relationship = (type: string, target: string) =>
    strToU8(
      `<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/${type}" Target="${target}"/></Relationships>`,
    );
  return zipSync({
    "[Content_Types].xml": strToU8(
      `<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    ),
    "_rels/.rels": relationship("officeDocument", "xl/workbook.xml"),
    "xl/workbook.xml": strToU8(
      `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="Doctor Contact List" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": relationship("worksheet", "worksheets/sheet1.xml"),
    "xl/worksheets/sheet1.xml": strToU8(
      `<worksheet xmlns="${ns}"><sheetViews><sheetView workbookViewId="0"><pane xSplit="3" ySplit="1" topLeftCell="D2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><cols>${cols}</cols><sheetData>${body}</sheetData><autoFilter ref="A1:Q${rows.length}"/></worksheet>`,
    ),
  });
}
