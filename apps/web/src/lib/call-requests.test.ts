import type { CallRequestRow } from "@rakazo/contracts";
import { afterEach, expect, it, vi } from "vitest";
import {
  CallRequestApiError,
  callMonthText,
  callRequestApi,
  groupCallRequests,
} from "./call-requests";

vi.mock("./query/rpc", () => ({
  withSpaceHeaders: (headers: Headers, spaceId = "selected-space") => {
    const next = new Headers(headers);
    if (spaceId) next.set("x-rakazo-space-id", spaceId);
    return next;
  },
}));

afterEach(() => vi.unstubAllGlobals());

it("keeps public requests independent from Rakazo session credentials and Space", async () => {
  const fetch = vi.fn().mockImplementation(async () => Response.json({ ok: true }));
  vi.stubGlobal("fetch", fetch);
  await callRequestApi("/clinic/requests", {
    body: { corpId: "LEE-01", date: "2026-12-25", kind: "prefer_round" },
    sessionToken: "doctor-session",
  });
  await callRequestApi("/manage?month=2026-12", { manager: true });

  const publicOptions = fetch.mock.calls[0]![1] as RequestInit;
  const managerOptions = fetch.mock.calls[1]![1] as RequestInit;
  expect(new Headers(publicOptions.headers).has("x-rakazo-space-id")).toBe(false);
  expect(new Headers(publicOptions.headers).get("authorization")).toBe("Bearer doctor-session");
  expect(new Headers(managerOptions.headers).get("x-rakazo-space-id")).toBe("selected-space");
  expect(new Headers(managerOptions.headers).has("authorization")).toBe(false);
  expect(publicOptions).toMatchObject({ credentials: "omit", cache: "no-store", method: "POST" });
  expect(managerOptions).toMatchObject({
    credentials: "include",
    cache: "no-store",
    method: "GET",
  });
});

it("sends a manager write to its captured Space", async () => {
  const fetch = vi.fn().mockImplementation(async () => Response.json({ ok: true }));
  vi.stubGlobal("fetch", fetch);
  await callRequestApi("/manage/requests/one/delete", {
    manager: true,
    body: {},
    spaceId: "original-space",
  });
  const options = fetch.mock.calls[0]![1] as RequestInit;
  expect(new Headers(options.headers).get("x-rakazo-space-id")).toBe("original-space");
});

it("preserves HTTP error status and rejects non-JSON proxy responses", async () => {
  vi.stubGlobal(
    "fetch",
    vi
      .fn()
      .mockResolvedValueOnce(Response.json({ error: "No requests left" }, { status: 409 }))
      .mockResolvedValueOnce(new Response("<html>Proxy failed</html>", { status: 502 })),
  );
  await expect(callRequestApi("/clinic")).rejects.toMatchObject({
    status: 409,
    message: "No requests left",
  });
  await expect(callRequestApi("/clinic")).rejects.toBeInstanceOf(CallRequestApiError);
});

it("copies only identified duty requests, grouping namesakes independently by Corp ID", () => {
  const row: CallRequestRow = {
    id: "request",
    corpId: "LEE-01",
    name: "Dr Lee",
    date: "2026-12-21",
    kind: "prefer_call",
    submittedAt: "2026-11-30T12:30:00.000Z",
  };
  const rows: CallRequestRow[] = [
    row,
    { ...row, id: "second", date: "2026-12-02", kind: "no_round" },
    {
      ...row,
      id: "third",
      corpId: "CHAN-01",
      name: "Dr Chan",
      date: "2026-12-25",
      kind: "no_duty",
    },
    { ...row, id: "fourth", corpId: "LEE-02", date: "2026-12-05", kind: "no_call" },
  ];
  const groups = groupCallRequests(rows);
  expect(groups.map(({ requests }) => requests.map(({ id }) => id))).toEqual([
    ["third"],
    ["second", "request"],
    ["fourth"],
  ]);
  expect(callMonthText(groups)).toBe(
    [
      "Corp ID\tName\tTarget date\tRequest category",
      "CHAN-01\tDr Chan\t2026-12-25\tNo duty",
      "LEE-01\tDr Lee\t2026-12-02\tNo round",
      "LEE-01\tDr Lee\t2026-12-21\tPrefer call",
      "LEE-02\tDr Lee\t2026-12-05\tNo call",
    ].join("\n"),
  );
  expect(
    callMonthText(
      groupCallRequests([
        ...rows,
        { ...row, corpId: null },
        { ...row, kind: "other" },
        { ...row, kind: "leave" } as unknown as CallRequestRow,
      ]),
    ),
  ).toBe(callMonthText(groups));
  expect(callMonthText(groupCallRequests([{ ...row, name: " =ONE()\t " }]))).toContain(
    "'=ONE()\t2026-12-21\tPrefer call",
  );
});
