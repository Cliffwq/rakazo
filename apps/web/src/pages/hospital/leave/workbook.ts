import { strToU8, zipSync } from "fflate";
import type { LeaveCalendar } from "./calendar";
import { leaveWeekday } from "./calendar";

const spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
function column(n: number): string {
  return (
    (n > 26 ? column(Math.floor((n - 1) / 26)) : "") + String.fromCharCode(65 + ((n - 1) % 26))
  );
}
function escapeXml(value: string) {
  return value
    .replace(/[^\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/gu, " ")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}
function cell(col: number, row: number, value: string, style = 0) {
  return (
    '<c r="' +
    column(col) +
    row +
    '" s="' +
    style +
    '" t="inlineStr"><is><t xml:space="preserve">' +
    escapeXml(value) +
    "</t></is></c>"
  );
}
const styles =
  '<styleSheet xmlns="' +
  spreadsheet +
  '">' +
  '<fonts count="2"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="10"/><name val="Calibri"/></font></fonts>' +
  '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
  [22, 43]
    .map(
      (index) =>
        '<fill><patternFill patternType="solid"><fgColor indexed="' +
        index +
        '"/><bgColor indexed="64"/></patternFill></fill>',
    )
    .join("") +
  "</fills>" +
  '<borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="4">' +
  [0, 2, 3, 0]
    .map(
      (fill, index) =>
        '<xf numFmtId="0" fontId="' +
        (index === 1 ? 1 : 0) +
        '" fillId="' +
        fill +
        '" borderId="1" xfId="0" applyAlignment="1" applyFill="1" applyBorder="1"><alignment horizontal="' +
        (index === 3 ? "left" : "center") +
        '" vertical="center" wrapText="1"/></xf>',
    )
    .join("") +
  '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

export function leaveWorkbook(calendar: LeaveCalendar) {
  const { dates, bands, month } = calendar;
  const rows: string[] = [];
  const merges: string[] = [];
  function row(cells: string, height = 24) {
    rows.push(`<row r="${rows.length + 1}" ht="${height}" customHeight="1">${cells}</row>`);
  }
  row(cell(1, 1, month, 1) + dates.map((date, i) => cell(i + 2, 1, date.slice(-2), 1)).join(""));
  row(
    cell(1, 2, "Grade", 1) +
      dates
        .map((date, i) =>
          cell(i + 2, 2, leaveWeekday(date), [0, 6].includes(new Date(date).getUTCDay()) ? 1 : 0),
        )
        .join(""),
  );
  for (const band of bands) {
    for (const [index, lane] of band.lanes.entries()) {
      const n = rows.length + 1;
      let cells = cell(1, n, index === 0 ? band.title : "", band.misc ? 0 : 1);
      const byStart = new Map(lane.map((item) => [item.start, item]));
      for (let i = 0; i < dates.length; i++) {
        const item = byStart.get(i);
        cells += cell(i + 2, n, item?.label ?? "", item ? 2 : 0);
        if (item && item.end > i) {
          merges.push(`<mergeCell ref="${column(i + 2)}${n}:${column(item.end + 2)}${n}"/>`);
          i = item.end;
        }
      }
      row(cells, 48);
    }
  }
  const sheet =
    '<worksheet xmlns="' +
    spreadsheet +
    '"><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>' +
    '<cols><col min="1" max="1" width="23" customWidth="1"/><col min="2" max="' +
    (dates.length + 1) +
    '" width="12" customWidth="1"/></cols><sheetData>' +
    rows.join("") +
    "</sheetData>" +
    (merges.length ? `<mergeCells count="${merges.length}">${merges.join("")}</mergeCells>` : "") +
    '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>';
  const details = [
    ["Grade", "Doctor (Corp ID)", "Leave type", "From", "To"],
    ...bands.flatMap((band, i) =>
      band.lanes.flatMap((lane) =>
        lane.map((item) => [
          band.misc ? `${bands[i - 1]?.title ?? ""} / Misc` : band.title,
          item.doctor,
          item.type,
          item.from,
          item.to,
        ]),
      ),
    ),
  ];
  const list =
    '<worksheet xmlns="' +
    spreadsheet +
    '"><cols><col min="1" max="5" width="30" customWidth="1"/></cols><sheetData>' +
    details
      .map(
        (data, i) =>
          '<row r="' +
          (i + 1) +
          '">' +
          data.map((value, j) => cell(j + 1, i + 1, value, i ? 3 : 1)).join("") +
          "</row>",
      )
      .join("") +
    "</sheetData></worksheet>";
  const parts: Record<string, string> = {
    "[Content_Types].xml":
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      ["workbook", "styles", "worksheets/sheet1", "worksheets/sheet2"]
        .map(
          (part, i) =>
            '<Override PartName="/xl/' +
            part +
            '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.' +
            (i === 0 ? "sheet.main" : i === 1 ? "styles" : "worksheet") +
            '+xml"/>',
        )
        .join("") +
      "</Types>",
    "_rels/.rels":
      '<Relationships xmlns="' +
      relationships +
      '"><Relationship Id="rId1" Type="' +
      office +
      '/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    "xl/workbook.xml":
      '<workbook xmlns="' +
      spreadsheet +
      '" xmlns:r="' +
      office +
      '"><sheets><sheet name="Leave calendar" sheetId="1" r:id="rId1"/><sheet name="Approved leave" sheetId="2" r:id="rId2"/></sheets></workbook>',
    "xl/_rels/workbook.xml.rels":
      '<Relationships xmlns="' +
      relationships +
      '">' +
      ["worksheets/sheet1.xml", "worksheets/sheet2.xml", "styles.xml"]
        .map(
          (path, i) =>
            '<Relationship Id="rId' +
            (i + 1) +
            '" Type="' +
            office +
            "/" +
            (i === 2 ? "styles" : "worksheet") +
            '" Target="' +
            path +
            '"/>',
        )
        .join("") +
      "</Relationships>",
    "xl/styles.xml": styles,
    "xl/worksheets/sheet1.xml": sheet,
    "xl/worksheets/sheet2.xml": list,
  };
  return zipSync(
    Object.fromEntries(Object.entries(parts).map(([path, xml]) => [path, strToU8(xml)])),
  );
}

export function downloadLeaveWorkbook(calendar: LeaveCalendar) {
  const file = new Blob([new Uint8Array(leaveWorkbook(calendar))], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(file);
  try {
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `Approved-leave-${calendar.month}.xlsx`;
    anchor.click();
  } finally {
    URL.revokeObjectURL(url);
  }
}
