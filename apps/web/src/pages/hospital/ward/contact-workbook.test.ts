// @vitest-environment jsdom
import type { HospitalWardDoctor } from "@rakazo/contracts";
import { describe, expect, it } from "vitest";
import type { WardMonth } from "../../ward-assignment/model";
import { analyzeWardReview } from "../../ward-assignment/review/review-analysis";
import { emptyDraft } from "../../ward-assignment/review/review-session";
import { plannedLeaveAttribute } from "../../ward-assignment/review/review-types";
import { importWardXlsx } from "../../ward-assignment/ward-xlsx";
import { approvedWardLeave, contactWorkbook } from "./contact-workbook";

const month = "2031-06";
const primary: HospitalWardDoctor = {
  corpId: "A",
  name: "River Lee",
  aliases: ["R. Lee"],
  leave: [
    { date: "2031-06-03", part: "AM" },
    { date: "2031-06-05", part: "PM" },
  ],
  team: "Team B",
  priority: "2",
  eligibleCall: "A & B",
  participation: "Out2",
  position: "MO",
  specialty: "Medicine",
  senior: false,
};
const second: HospitalWardDoctor = {
  ...primary,
  corpId: "B",
  name: "Alex Tan",
  aliases: [],
  leave: null,
};
const staff = [primary, second];
function book(...sheets: string[][]): WardMonth {
  return {
    special: [],
    sheets: sheets.map((lines, index) => ({
      id: `page-${index}`,
      name: index === 0 ? "Sun's ward" : "Cover",
      source: {
        titleLines: [],
        native: {
          index,
          columns: [
            { key: "A", width: 40 },
            { key: "B", width: 40 },
          ],
          dailyColumns: [],
          frozenRows: 0,
          leavePartners: {},
        },
      },
      rows: ["Doctor|Planned Leave", ...lines].map((line, i) => {
        const [A = "", B = ""] = line.split("|");
        return { id: String(i), corpId: null, cells: { A, B } };
      }),
    })),
  };
}
function inspect(workbook: WardMonth, doctors = staff, draft = emptyDraft()) {
  return analyzeWardReview(workbook, {
    ...draft,
    month,
    doctors,
    attributes: [plannedLeaveAttribute],
    approvedLeave: approvedWardLeave(month, doctors),
  });
}

describe("official Ward Assignment", () => {
  it("fills only vacant confirmed leave cells in every tab, preserving equivalent text and Excel-only leave", () => {
    const source = book(
      ["River Lee", "Alex Tan|4AM"],
      ["R. Lee", "Alex Tan|4 AM"],
      ["River Lee|03 AM, 05 PM"],
    );
    const result = inspect(source);
    expect(result.issues).toEqual([]);
    expect(result.attributePatches).toEqual(
      [0, 1].map((sheetIndex) => ({ sheetIndex, row: 1, column: 1, value: "3AM, 5PM" })),
    );
    expect(source.sheets[0]!.rows[1]!.cells.B).toBe("");
  });
  it("never guesses between doctors sharing a name or alias, even when they are the only row", () => {
    const source = book(["River Lee"]);
    const doctors = [primary, { ...second, aliases: [primary.name] }];
    const ambiguous = inspect(source, doctors);
    expect(ambiguous.issues).toContainEqual(
      expect.objectContaining({ kind: "name", reason: "ambiguous" }),
    );
    expect(ambiguous.assignments).toHaveLength(0);
    expect(ambiguous.attributePatches).toHaveLength(0);
    const draft = emptyDraft();
    draft.nameDecisions.set("0:1:0", { corpId: "B", replace: false });
    expect(inspect(source, doctors, draft).attributePatches).toHaveLength(0);
    draft.nameDecisions.set("0:1:0", { corpId: "A", replace: false });
    expect(inspect(source, doctors, draft).attributePatches[0]?.value).toBe("3AM, 5PM");
  });
  it("requires review to clear a withdrawn leave and ignores a stale correction when approval changes", () => {
    const source = book(["River Lee|3-5"]);
    const cleared = [{ ...primary, leave: [] }];
    const result = inspect(source, cleared);
    expect(result.issues[0]).toMatchObject({ approvedValue: "", kind: "value-conflict" });
    expect(result.attributePatches).toHaveLength(0);
    const draft = emptyDraft();
    draft.attributeEdits.set("0:1:1", {
      sheetIndex: 0,
      row: 1,
      column: 1,
      attributeId: "planned-leave",
      corpId: "A",
      value: "",
    });
    expect(inspect(source, cleared, draft).attributePatches[0]?.value).toBe("");
    expect(inspect(source, staff, draft).issues[0]).toMatchObject({ approvedValue: "3AM, 5PM" });
  });
  it("reopens the separate handoff with cell references, leave provenance, and literal text", () => {
    const source = book(["River Lee", "Alex Tan|5, 6PM"], ["R. Lee"]);
    const doctors = [...staff, { ...second, corpId: "C", name: "=not a formula" }];
    const result = inspect(source, doctors);
    const contacts = importWardXlsx(
      contactWorkbook(month, doctors, source, result),
      "contacts.xlsx",
    );
    const rows = contacts.sheets[0]!.rows;
    expect(rows[1]!.cells).toMatchObject({
      A: month,
      B: "A",
      F: "A & B",
      G: "Out2",
      K: "'Sun''s ward'!A2, 'Cover'!A2",
      L: "3AM, 5PM",
      N: "3",
      O: "5",
      P: "Approved leave",
    });
    expect(rows[2]!.cells).toMatchObject({
      B: "B",
      M: "5",
      O: "6",
      P: "Ward Assignment",
      Q: "'Sun''s ward'!B3",
    });
    expect(rows[3]!.cells.C).toBe("=not a formula");
  });
  it("does not choose one conflicting or unparseable leave for the roster manager", () => {
    for (const value of ["4PM", "unknown"]) {
      const source = book(["Alex Tan|4AM"], [`Alex Tan|${value}`]);
      expect(() => contactWorkbook(month, staff, source, inspect(source))).toThrow(/leave/i);
    }
  });
});
