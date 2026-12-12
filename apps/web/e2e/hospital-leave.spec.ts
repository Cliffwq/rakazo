import { readFile } from "node:fs/promises";
import type { Page } from "@playwright/test";
import { expect, test } from "@playwright/test";
import type { HospitalDoctor, LeaveRequest, LeaveSettings } from "@rakazo/contracts";
import { strFromU8, unzipSync } from "fflate";
import { captureScreenshot } from "./helpers/helpers";

async function signIn(page: Page, userId: string) {
  const me = {
    userId,
    spaceId: "clinic",
    name: userId,
    email: `${userId}@example.test`,
    managedServices: true,
    billingEnabled: false,
    ticketBoardEnabled: false,
    labs: [],
    labsAvailable: [],
    sandboxProvider: "none",
    avatarStyle: "organic",
  };
  const space = {
    id: me.spaceId,
    name: "Clinic",
    hasContent: true,
    bots: [],
    groups: [],
    botSections: [],
  };
  await page.route("**/api/auth/**", (route) =>
    route.fulfill({
      json: route.request().url().includes("get-session")
        ? {
            user: { id: userId, name: userId, email: me.email, emailVerified: true },
            session: {
              id: `session-${userId}`,
              userId,
              token: "fixture",
              expiresAt: "2099-01-01T00:00:00.000Z",
            },
          }
        : { billing: false, registrationEnabled: false },
    }),
  );
  await page.route(
    (url) => url.pathname.startsWith("/rpc/"),
    (route) => {
      const procedure = new URL(route.request().url()).pathname.slice(5);
      const fixtures: Record<string, unknown> = {
        me,
        bootstrap: {
          me,
          ...space,
          spaces: [space],
          archivedBots: [],
          archivedGroups: [],
          thread: null,
          routines: [],
          firstBotDue: false,
        },
        "spaces/list": { spaces: [space], firstBotDue: false, current: space },
      };
      return route.fulfill({ json: { json: fixtures[procedure] ?? [] } });
    },
  );
}

async function choose(page: Page, name: string, option: string) {
  await page.getByRole("combobox", { name, exact: true }).click();
  await page.getByRole("option", { name: option, exact: true }).click();
}

test("a doctor can amend approved leave and only the reapproved dates reach the calendar and Excel", async ({
  page,
  browser,
}, testInfo) => {
  const manager = await browser.newPage();
  await signIn(manager, "reviewer");
  const month = "2031-03";
  const doctor: HospitalDoctor = {
    id: "staff",
    corpId: "DR-01",
    name: "Jamie Park",
    verified: false,
    aliases: [],
    position: "RS",
    active: true,
    senior: false,
    specialty: "Medicine",
    employee: true,
    email: "jamie@example.test",
  };
  const requests: LeaveRequest[] = [];
  let settings: LeaveSettings = {
    dailyJunior: 6,
    dailySenior: 6,
    totalDays: 60,
    limits: Object.fromEntries(Array.from({ length: 12 }, (_, index) => [`L${index + 1}`, 30])),
    holidays: [],
    majorHolidays: [],
  };
  for (const actor of [page, manager]) {
    await actor.clock.setFixedTime(new Date("2031-03-01T02:00:00Z"));
    await actor.route("**/api/monitoring/config", (route) =>
      route.fulfill({ json: { enabled: false } }),
    );
    await actor.route("**/api/hospital/**", (route) => {
      const input = route.request().postDataJSON();
      const action = new URL(route.request().url()).pathname.split("/").at(-1);
      if (["sendCode", "verifyCode", "register", "mine", "apply"].includes(action ?? "")) {
        expect(actor).toBe(page);
        expect(input.spaceId).toBe("clinic");
      } else expect(actor).toBe(manager);
      switch (action) {
        case "sendCode":
          expect(input.email).toBe(doctor.email);
          expect(input.corpId).toBe(doctor.verified ? undefined : doctor.corpId);
          break;
        case "verifyCode":
          expect(input.code).toBe("123456");
          return route.fulfill({ json: { ok: true, needsRegistration: !doctor.verified } });
        case "register":
          expect(input).toMatchObject({
            corpId: doctor.corpId,
            alias: doctor.name,
            employee: true,
          });
          break;
        case "mine":
          return route.fulfill({ json: { doctor, requests } });
        case "leave":
          expect(input.month).toBe(month);
          return route.fulfill({
            json: { spaceId: "clinic", doctors: [doctor], requests, settings },
          });
        case "apply":
        case "proxy": {
          if (action === "proxy") expect(input.corpId).toBe(doctor.corpId);
          const request: LeaveRequest = input.requestId
            ? requests.find((r) => r.id === input.requestId)!
            : { id: `request-${requests.length}`, doctorId: doctor.id, versions: [] };
          if (!input.requestId) requests.push(request);
          request.versions.push({
            ...input.entry,
            version: request.versions.length + 1,
            status: "pending",
            submittedAt: "2031-02-01T04:00:00Z",
          });
          break;
        }
        case "review": {
          const entry = requests.find((r) => r.id === input.id)?.versions.at(-1);
          if (!entry) throw new Error("No request to review");
          expect(input.version).toBe(entry.version);
          expect(entry.status).toBe("pending");
          if (input.decision === "approved") expect(doctor.verified).toBeTruthy();
          entry.status = input.decision;
          entry.reason = input.reason;
          entry.reviewedAt = "2031-02-02T05:00:00Z";
          break;
        }
        case "settings":
          settings = input.settings;
          break;
        default:
          throw new Error("Unexpected hospital action");
      }
      return route.fulfill({ json: { ok: true } });
    });
  }
  await page.setViewportSize({ width: 430, height: 890 });
  await page.goto("/leave/clinic");
  await page.getByLabel("HA email", { exact: true }).fill(doctor.email);
  await page.getByLabel("Corp ID (first sign-in)").fill(doctor.corpId);
  await page.getByRole("button", { name: "Send code" }).click();
  await page.getByLabel(/Six-digit code/).fill("123456");
  await page.getByRole("button", { name: "Verify code" }).click();
  await page.getByLabel("Name used on the roster").fill(doctor.name);
  await choose(page, "Employed by this hospital?", "Yes");
  await page.getByRole("button", { name: "Save profile" }).click();
  await page.getByRole("button", { name: "Apply for leave" }).click();
  await page.getByLabel("From", { exact: true }).fill("2031-03-03");
  await page.getByLabel("To", { exact: true }).fill("2031-03-05");
  await page.getByRole("button", { name: "Submit for approval" }).click();
  await expect(page.getByText(/Pending review/)).toBeVisible();
  await manager.goto("/app/leave");
  await expect(manager.getByRole("button", { name: /^Approve/ })).toBeDisabled();
  doctor.verified = true;
  await manager.reload();
  const approve = manager.getByRole("button", { name: "Approve", exact: true });
  await approve.click();
  await expect(manager.getByText("Decision saved.")).toBeVisible();
  await page.reload();
  await page.getByLabel("HA email", { exact: true }).fill(doctor.email);
  await page.getByRole("button", { name: "Send code" }).click();
  await page.getByLabel(/Six-digit code/).fill("123456");
  await page.getByRole("button", { name: "Verify code" }).click();
  await expect(page.getByText(/^Approved \//)).toBeVisible();
  await page.getByRole("button", { name: "Amend", exact: true }).click();
  await choose(page, "Last day", "AM");
  await page.getByText("Remove dates or cancel leave").click();
  await page.getByRole("button", { name: "2031-03-04", exact: true }).click();
  await expect(page.getByText(/1.5 calendar days/)).toBeVisible();
  await page.getByRole("button", { name: "Removed 2031-03-04", exact: true }).click();
  await page.getByText("Remove dates or cancel leave").click();
  await captureScreenshot(page, testInfo, "doctor-amendment");
  await page.getByRole("button", { name: "Submit change" }).click();
  await expect(page.getByText(/Proposed/)).toContainText("2.5 d");
  await manager.reload();
  await expect(manager.getByText(/In effect/)).toContainText("3 d");
  await expect(manager.getByText(/Proposed/)).toContainText("2.5 d");
  await captureScreenshot(manager, testInfo, "leave-review");
  const calendar = manager.getByRole("tab", { name: "Calendar" });
  const list = manager.getByRole("tab", { name: "Requests" });
  await calendar.click();
  await expect(manager.getByRole("button", { name: /Jamie Park/ })).not.toContainText("AM");
  await list.click();
  await approve.click();
  await expect(manager.getByText("Decision saved.")).toBeVisible();
  await calendar.click();
  await choose(manager, "Show leave", "Annual leave only");
  await expect(manager.getByRole("button", { name: /Jamie Park/ })).toContainText("AM");
  await captureScreenshot(manager, testInfo, "approved-leave");
  const download = manager.waitForEvent("download");
  await manager.getByRole("button", { name: "Export Excel" }).click();
  const file = await download;
  const parts = unzipSync(await readFile(await file.path()));
  expect(strFromU8(parts["xl/worksheets/sheet2.xml"]!)).toContain("2031-03-05 AM");
  await manager.getByRole("tab", { name: "Rules" }).click();
  await manager.getByLabel("Juniors per day").fill("4");
  await manager.getByRole("button", { name: "Save rules" }).click();
  await expect(manager.getByText("Rules saved")).toBeVisible();
  expect(settings.dailyJunior).toBe(4);
  await list.click();
  await manager.getByRole("button", { name: "Enter leave" }).click();
  await choose(manager, "Doctor", "Jamie Park / DR-01");
  await manager.getByRole("button", { name: "Submit for approval" }).click();
  await manager.getByRole("button", { name: "Decline", exact: true }).click();
  await manager.getByLabel("Reason for declining").fill("Check the date");
  await manager.getByRole("button", { name: "Confirm decline" }).click();
  await expect(manager.getByText("Decision / Check the date").first()).toBeVisible();
  await manager.close();
});
