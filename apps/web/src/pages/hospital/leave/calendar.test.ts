import type { HospitalDoctor, LeaveRequest, LeaveVersion } from "@rakazo/contracts";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { buildLeaveCalendar } from "./calendar";
import { leaveWorkbook } from "./workbook";

function person(id: string, position: string, senior = false): HospitalDoctor {
  return {
    id,
    corpId: `D${id}`,
    position,
    senior,
    name: "=A & B",
    verified: true,
    specialty: "",
    aliases: [],
    active: true,
    email: "",
    employee: true,
  };
}
function leave(doctorId: string, changes: Partial<LeaveVersion> = {}): LeaveRequest {
  return {
    id: `leave-${doctorId}`,
    doctorId,
    versions: [
      {
        start: "2026-12-29",
        end: "2026-12-31",
        startHalf: "PM",
        endHalf: "AM",
        type: "L6",
        version: 1,
        status: "approved",
        submittedAt: "2026-11-01T00:00:00Z",
        notes: "Private reason",
        ...changes,
      },
    ],
  };
}

describe("Approved leave calendar", () => {
  it("puts overlapping staff on separate lanes and places unknown grades in the right Misc band", () => {
    const doctors = [
      person("1", "CON"),
      person("2", "SMO"),
      person("3", "Other", true),
      person("4", "Junior AC"),
      person("5", ""),
      person("6", "RT"),
    ];
    const calendar = buildLeaveCalendar(
      "2026-12",
      doctors,
      doctors.map((d) => leave(d.id)),
    );
    expect(calendar.bands.map((b) => b.lanes.length)).toEqual([2, 1, 2, 1]);
    expect(calendar.bands[1]?.lanes[0]?.[0]?.id).toBe("leave-3");
    expect(calendar.bands[3]?.lanes[0]?.[0]?.id).toBe("leave-5");
  });
  it("clips overnight periods, keeps the old approval and excludes unapproved and non-annual requests", () => {
    const doctors = [person("1", "AC"), person("2", "AC"), person("3", "AC")];
    const amended = leave("1", { end: "2027-01-01" });
    amended.versions.push({
      ...amended.versions[0]!,
      start: "2026-12-30",
      version: 2,
      status: "pending",
    });
    const requests = [amended, leave("2", { status: "pending" }), leave("3", { type: "L3" })];
    const calendar = buildLeaveCalendar("2026-12", doctors, requests, true);
    const entries = calendar.bands.flatMap((b) => b.lanes.flat());
    expect(entries).toHaveLength(1);
    expect(entries[0]).toMatchObject({
      start: 28,
      end: 30,
      label: "=A & B (D1) PM",
      from: "2026-12-29 PM",
      to: "2027-01-01 AM",
    });
  });
  it("splits a leave period around removed days and omits cancellations", () => {
    const calendar = buildLeaveCalendar(
      "2026-12",
      [person("1", "CON"), person("2", "RS")],
      [
        leave("1", { excludedDates: ["2026-12-30"] }),
        leave("2", { excludedDates: ["2026-12-29", "2026-12-30", "2026-12-31"] }),
      ],
    );
    expect(calendar.bands.flatMap((b) => b.lanes.flat()).map((i) => [i.from, i.to])).toEqual([
      ["2026-12-29 PM", "2026-12-29 PM"],
      ["2026-12-31 AM", "2026-12-31 AM"],
    ]);
  });
  it("exports full dates and half days with safe literal names and no application notes", () => {
    const bytes = leaveWorkbook(buildLeaveCalendar("2026-12", [person("1", "RS")], [leave("1")]));
    const parts = unzipSync(bytes);
    const grid = strFromU8(parts["xl/worksheets/sheet1.xml"]!);
    const details = strFromU8(parts["xl/worksheets/sheet2.xml"]!);
    expect(grid).toContain('<mergeCell ref="AD5:AF5"/>');
    expect(grid).toContain("=A &amp; B PM – AM");
    expect(details).toContain("2026-12-31 AM");
    expect(details).toContain("2026-12-29 PM");
    expect(details).not.toContain("Private reason");
    expect(details).not.toContain("<f>");
  });
});
