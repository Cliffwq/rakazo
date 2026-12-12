import { readFile } from "node:fs/promises";
import { expect, test } from "@playwright/test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { captureScreenshot, completeOnboarding, rpc, signup } from "./helpers/helpers";

const spreadsheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const documentRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageNs = "http://schemas.openxmlformats.org/package/2006";

function workbook(
  filename: string,
  sheets: Record<string, Record<number, Record<string, string>>>,
) {
  const names = Object.keys(sheets);
  const entries = names.map((name, index) => ({
    name,
    id: index + 1,
    path: `worksheets/sheet${index + 1}.xml`,
  }));
  const parts = {
    "[Content_Types].xml": strToU8(
      `<Types xmlns="${packageNs}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${entries.map(({ path }) => `<Override PartName="/xl/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`,
    ),
    "_rels/.rels": strToU8(
      `<Relationships xmlns="${packageNs}/relationships"><Relationship Id="rId1" Type="${documentRel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    ),
    "xl/workbook.xml": strToU8(
      `<workbook xmlns="${spreadsheetNs}" xmlns:r="${documentRel}"><sheets>${entries.map(({ name, id }) => `<sheet name="${name}" sheetId="${id}" r:id="rId${id}"/>`).join("")}</sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      `<Relationships xmlns="${packageNs}/relationships">${entries.map(({ id, path }) => `<Relationship Id="rId${id}" Type="${documentRel}/worksheet" Target="${path}"/>`).join("")}</Relationships>`,
    ),
  };
  const worksheets = Object.fromEntries(
    entries.map(({ name, path }) => {
      const rows = Object.entries(sheets[name]!).map(([number, values]) => {
        const cells = Object.entries(values).map(
          ([column, value]) =>
            `<c r="${column}${number}" t="inlineStr"><is><t>${value}</t></is></c>`,
        );
        return `<row r="${number}">${cells.join("")}</row>`;
      });
      return [
        `xl/${path}`,
        strToU8(
          `<worksheet xmlns="${spreadsheetNs}"><sheetFormatPr defaultColWidth="14"/><sheetData>${rows.join("")}</sheetData></worksheet>`,
        ),
      ];
    }),
  );
  return {
    name: filename,
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer: Buffer.from(zipSync({ ...parts, ...worksheets })),
  };
}

test("a secretary can correct a detected column and keep the original workbook", async ({
  page,
}, testInfo) => {
  await signup(page, `ward-review-${Date.now()}@rakazo.test`, "password12", "Ward Reviewer");
  await completeOnboarding(page);
  await page.goto("/app/ward-assignment?month=2031-06");
  await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  const contactPicker = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Import contact list" }).click();
  await (await contactPicker).setFiles(
    workbook("contacts.xlsx", {
      Doctors: {
        1: { A: "Corp ID", B: "Name" },
        2: { A: "ALICIA", B: "Alicia Chong" },
        3: { A: "MALCOLM", B: "Malcolm Verne" },
      },
    }),
  );
  await expect(page.getByText("Saved 2 doctor records.")).toBeVisible();
  await page.getByRole("link", { name: "Back to Ward Assignment" }).click();

  const workbookPicker = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Upload Ward Assignment" }).click();
  await (await workbookPicker).setFiles(
    workbook("june-ward-assignment.xlsx", {
      Primary: {
        1: { A: "Ward assignments" },
        11: { A: "Ward", C: "Doctors", E: "Planned Leave" },
        12: { A: "Ward 1", C: "Alicia Chong", E: "2–4" },
        13: { A: "Ward 2", C: "Malcolm Verne", E: "8 PM" },
      },
      Cover: {
        1: { A: "Cover assignments" },
        17: { A: "Ward", G: "Cover Doctors", H: "Holiday" },
        18: { A: "Ward 1", G: "Alicia Chong", H: "2, 3, 4" },
        19: { A: "Ward 2", G: "Malcolm Verne", H: "8PM" },
      },
    }),
  );
  await expect(page.getByRole("tab", { name: "Primary" })).toHaveAttribute("aria-selected", "true");
  await expect(page.getByRole("region", { name: "Worksheet editing tools" })).toHaveCount(0);
  await page.getByRole("button", { name: /Planned Leave column not found/ }).click();
  await expect(page.getByRole("tab", { name: "Cover" })).toHaveAttribute("aria-selected", "true");
  const worksheet = page.getByRole("tabpanel", { name: "Cover", exact: true });
  await expect(worksheet.getByRole("cell", { name: /^Alicia Chong/ })).toHaveAttribute(
    "data-review-focus",
    "true",
  );
  await worksheet.getByRole("button", { name: /^Column H\./ }).click({ button: "right" });
  const dialog = page.getByRole("dialog", { name: "Review column H in Cover" });
  await dialog.getByLabel("Column contains").selectOption({ label: "Planned Leave" });
  await dialog.getByLabel("Applies to doctors in").selectOption({ label: "Column G" });
  await dialog.getByRole("button", { name: "Apply and recheck" }).click();
  await expect(
    page.getByText("No corrections needed. Keep using the original workbook."),
  ).toBeVisible();
  await expect(page.getByRole("button", { name: "Download corrected Excel" })).toHaveCount(0);
  await expect(
    worksheet.getByRole("button", { name: /Column H, Planned Leave for doctors in column G/ }),
  ).toBeVisible();
  await captureScreenshot(page, testInfo, "ward-assignment-review");
});

test("a secretary can search for a doctor, link a name and edit a name in the sheet", async ({
  page,
}, testInfo) => {
  await signup(page, `ward-edit-${Date.now()}@rakazo.test`, "password12", "Ward Reviewer");
  await completeOnboarding(page);
  await page.goto("/app/ward-assignment?month=2031-06");
  await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  const contacts = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Import contact list" }).click();
  await (await contacts).setFiles(
    workbook("contacts.xlsx", {
      Doctors: {
        1: { A: "Corp ID", B: "Name" },
        2: { A: "ALICIA", B: "Alicia Chong" },
        3: { A: "MALCOLM", B: "Malcolm Verne" },
      },
    }),
  );
  await expect(page.getByText("Saved 2 doctor records.")).toBeVisible();
  await page.getByRole("button", { name: "Edit Planned Leave attribute" }).click();
  const plannedLeave = page.getByRole("dialog", { name: "Edit attribute" });
  await expect(plannedLeave.getByLabel("Attribute type")).toContainText("Text");
  await expect(plannedLeave.getByLabel("Frequency")).toContainText("Monthly");
  await expect(plannedLeave.getByLabel("Position")).toBeDisabled();
  await expect(plannedLeave.getByText("Add a second attribute to change the order.")).toBeVisible();
  await plannedLeave.getByRole("button", { name: "Cancel" }).click();
  await page.getByRole("button", { name: "Add attribute", exact: true }).click();
  const settings = page.getByRole("dialog", { name: "Add attribute" });
  await settings.getByLabel("Attribute name").fill("Priority");
  await expect(settings.getByLabel("Attribute type")).toContainText("Text");
  await expect(settings.getByLabel("Appears in Excel")).toBeChecked();
  await settings.getByLabel("Attribute type").click();
  await page.getByRole("option", { name: "Single select" }).click();
  await settings.getByLabel("Choices, one per line").fill("High\nLow");
  await captureScreenshot(page, testInfo, "ward-assignment-attribute-type");
  await settings.getByRole("button", { name: "Save", exact: true }).click();
  await expect(page.getByText("Attribute saved.")).toBeVisible();
  await page.getByRole("link", { name: "Back to Ward Assignment" }).click();

  const picker = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Upload Ward Assignment" }).click();
  await (await picker).setFiles(
    workbook("june-ward-assignment.xlsx", {
      Primary: {
        1: { A: "Doctor", B: "Planned Leave", C: "Priority" },
        2: { A: "Alicia Chong", B: "2–4", C: "High" },
        3: { A: "Malcolm Verne", B: "8 PM", C: "Low" },
      },
      Cover: {
        1: { A: "Doctor", B: "Planned Leave", C: "Priority" },
        2: { A: "Malcolm Verne", B: "8PM", C: "Low" },
        3: { A: "Alicia Chon  #", B: "2, 3, 4", C: "High" },
        4: { A: "Malcolm Verne", B: "8PM", C: "Low" },
      },
    }),
  );
  const issues = page.getByRole("complementary", { name: "Review issues" });
  await issues.getByRole("button", { name: /Different spellings|Doctor name not matched/ }).click();
  const suggestion = issues.getByRole("region", { name: "Suggested doctor" });
  await expect(suggestion).toContainText("Alicia Chong");
  await expect(suggestion).toContainText("Corp ID ALICIA");
  await expect(issues.getByRole("button", { name: "Correct selected names" })).toBeDisabled();
  await captureScreenshot(page, testInfo, "ward-assignment-suggested-doctor");
  const reference = issues.getByRole("button", { name: /Alicia Chong.*Primary/ });
  await reference.getByText("Alicia Chong", { exact: true }).click();
  await expect(page.getByRole("tab", { name: "Primary" })).toHaveAttribute("aria-selected", "true");
  await issues
    .getByRole("button", { name: /Alicia Chon.*Cover/ })
    .getByText("Alicia Chon #")
    .click();
  await expect(page.getByRole("tab", { name: "Cover" })).toHaveAttribute("aria-selected", "true");
  const doctor = issues.getByRole("combobox", { name: "Doctor to confirm" });
  await expect(doctor).toHaveAttribute("placeholder", "Choose a doctor");
  await doctor.click();
  await expect(doctor).toHaveAttribute("placeholder", "Enter a name or Corp ID");
  await expect(page.getByRole("option").first()).toContainText("Alicia Chong");
  await doctor.fill("MALCOLM");
  await expect(page.getByRole("option", { name: /Malcolm Verne/ })).toBeVisible();
  await expect(page.getByRole("option", { name: /Alicia Chong/ })).toHaveCount(0);
  await doctor.fill("Alicia");
  await captureScreenshot(page, testInfo, "ward-assignment-doctor-picker");
  await doctor.press("ArrowDown");
  await doctor.press("Enter");
  await expect(doctor).toHaveValue("Alicia Chong");
  await expect(suggestion.getByRole("button", { name: "Selected", exact: true })).toBeDisabled();
  await doctor.fill("MALCOLM");
  await page.getByRole("option", { name: /Malcolm Verne/ }).click();
  await expect(doctor).toHaveValue("Malcolm Verne");
  await suggestion.getByRole("button", { name: "Select", exact: true }).click();
  await expect(doctor).toHaveValue("Alicia Chong");
  await issues.getByRole("button", { name: "Link doctor, keep Excel name" }).click();
  await expect(page.getByRole("button", { name: "Download corrected Excel" })).toHaveCount(0);

  const cover = page.getByRole("tabpanel", { name: "Cover" });
  const name = cover.getByRole("cell", { name: /Alicia Chon #/ });
  await name.dblclick();
  const editor = cover.getByRole("textbox", { name: "Doctor name in A3" });
  await expect(editor).toBeFocused();
  await expect(editor).toHaveValue("Alicia Chon");
  await captureScreenshot(page, testInfo, "ward-assignment-edit-name");
  await editor.fill("Alicia Chong");
  await editor.press("Enter");
  const renamed = cover.getByRole("cell", { name: /Alicia Chong #/ });
  await expect(renamed).toHaveAttribute("data-review-changed", "true");
  await renamed.click({ button: "right" });
  await page.getByRole("menuitem", { name: "Edit full cell" }).click();
  await expect(page.getByRole("menuitem", { name: "Edit full cell" })).toBeHidden();
  const fullCell = cover.getByRole("textbox", { name: "Cell text in A3" });
  await expect(fullCell).toHaveValue("Alicia Chong  #");
  await captureScreenshot(page, testInfo, "ward-assignment-full-cell");
  await fullCell.fill("Alicia Chong  (QA) *");
  await fullCell.press("Enter");
  await expect(cover.getByRole("cell", { name: /Alicia Chong \(QA\) \*/ })).toBeVisible();
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download corrected Excel" }).click();
  const stream = await (await download).createReadStream();
  const chunks: Buffer[] = [];
  for await (const chunk of stream!) chunks.push(chunk as Buffer);
  expect(strFromU8(unzipSync(Buffer.concat(chunks))["xl/worksheets/sheet2.xml"]!)).toContain(
    "Alicia Chong  (QA) *",
  );

  await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  const list = page.getByRole("table", { name: "Doctors" });
  const headers = list.getByRole("columnheader");
  await expect(headers).toHaveText(["Name", "Corp ID", "Planned Leave", "Priority"]);
  const priority = headers.filter({ hasText: "Priority" });
  const leave = headers.filter({ hasText: "Planned Leave" });
  await priority.dragTo(leave);
  await expect(headers).toHaveText(["Name", "Corp ID", "Priority", "Planned Leave"]);
  const alicia = list.getByRole("row", { name: /Alicia Chong/ });
  await expect(alicia.getByRole("cell")).toHaveText(["ALICIA", "High", "2–4", ""]);
  expect(await alicia.evaluate((row) => row.getBoundingClientRect().height)).toBeLessThanOrEqual(
    24,
  );
  expect(await list.evaluate((table) => table.getBoundingClientRect().width)).toBeLessThan(650);
  await expect(priority).toHaveCSS("border-left-width", "2px");
  const priorityCell = alicia.getByRole("cell").filter({
    has: page.getByRole("button", { name: "Edit Priority for Alicia Chong" }),
  });
  await expect(priorityCell).toHaveCSS("border-left-width", "2px");
  await captureScreenshot(page, testInfo, "ward-assignment-contact-attribute-order");

  const undo = page.getByRole("button", { name: "Undo", exact: true });
  await priorityCell.getByRole("button", { name: "Edit Priority for Alicia Chong" }).click();
  const editPriorityValue = page.getByRole("dialog", { name: "Edit Priority for Alicia Chong" });
  await editPriorityValue.getByLabel("Priority", { exact: true }).click();
  await page.getByRole("option", { name: "Low", exact: true }).click();
  await editPriorityValue.getByRole("button", { name: "Save", exact: true }).click();
  await expect(alicia.getByRole("cell")).toHaveText(["ALICIA", "Low", "2–4", ""]);
  await undo.click();
  await expect(alicia.getByRole("cell")).toHaveText(["ALICIA", "High", "2–4", ""]);

  await page.reload();
  await expect(headers).toHaveText(["Name", "Corp ID", "Priority", "Planned Leave"]);
  await page.getByRole("button", { name: "Edit Planned Leave attribute" }).click();
  const editPosition = page.getByRole("dialog", { name: "Edit attribute" });
  await editPosition.getByLabel("Position").click();
  await page.getByRole("option", { name: "1", exact: true }).click();
  await editPosition.getByRole("button", { name: "Save", exact: true }).click();
  await expect(headers).toHaveText(["Name", "Corp ID", "Planned Leave", "Priority"]);
  await undo.click();
  await expect(headers).toHaveText(["Name", "Corp ID", "Priority", "Planned Leave"]);
});

test("the contact list displays attributes from the selected month's workbook", async ({
  page,
}, testInfo) => {
  await signup(page, `ward-month-${Date.now()}@rakazo.test`, "password12", "Ward Reviewer");
  await completeOnboarding(page);
  await page.goto("/app/ward-assignment?month=2031-06");
  await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  const contacts = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Import contact list" }).click();
  await (await contacts).setFiles(
    workbook("contacts.xlsx", {
      Doctors: {
        1: { A: "Corp ID", B: "Name" },
        2: { A: "A-2031", B: "Alicia Chong" },
        3: { A: "M-2031", B: "Malcolm Verne" },
      },
    }),
  );
  await expect(page.getByText("Saved 2 doctor records.")).toBeVisible();
  const list = page.getByRole("table", { name: "Doctors" });
  const month = page.getByLabel("Month", { exact: true });
  const search = page.getByRole("searchbox", { name: "Search by name or Corp ID" });
  await expect(month).toHaveValue("2031-06");
  await expect(page.getByText("No Ward Assignment uploaded for this month.")).toBeVisible();
  await search.fill("a-2031");
  await expect(list.getByRole("rowheader")).toHaveText("Alicia Chong");
  await search.fill("Malcolm");
  await expect(list.getByRole("rowheader")).toHaveText("Malcolm Verne");
  await expect(list.getByRole("columnheader")).toHaveText(["Name", "Corp ID", "Planned Leave"]);
  await captureScreenshot(page, testInfo, "ward-assignment-contact-list");
  const returnLink = page.getByRole("link", { name: "Back to Ward Assignment" });
  await returnLink.click();
  async function uploadMonth(filename: string, leave: string) {
    const picker = page.waitForEvent("filechooser");
    await page.getByRole("button", { name: "Upload Ward Assignment" }).click();
    await (await picker).setFiles(
      workbook(filename, {
        Ward: {
          1: { A: "Doctor", B: "Planned Leave" },
          2: { A: "Alicia Chong", B: leave },
          3: { A: "Malcolm Verne", B: "" },
        },
        Cover: {
          1: { A: "Doctor", B: "Planned Leave" },
          2: { A: "Alicia Chong", B: "" },
          3: { A: "Malcolm Verne", B: "" },
        },
      }),
    );
    await expect(page.getByText(filename, { exact: true })).toBeVisible();
    await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  }
  await uploadMonth("june.xlsx", "2–4");
  const alicia = list.getByRole("row", { name: /Alicia Chong/ });
  await expect(month).toHaveValue("2031-06");
  await expect(alicia.getByText("2–4", { exact: true })).toBeVisible();
  await month.fill("2031-07");
  await expect(page.getByText("No Ward Assignment uploaded for this month.")).toBeVisible();
  await expect(alicia.getByText("2–4", { exact: true })).toHaveCount(0);
  await returnLink.click();
  await uploadMonth("july.xlsx", "9PM");
  await expect(month).toHaveValue("2031-07");
  await expect(alicia.getByText("9PM", { exact: true })).toBeVisible();
  await month.fill("2031-06");
  await expect(alicia.getByText("2–4", { exact: true })).toBeVisible();
  await expect(alicia.getByText("9PM", { exact: true })).toHaveCount(0);
  await captureScreenshot(page, testInfo, "ward-assignment-contact-month");

  await returnLink.click();
  const blankIssue = page.getByRole("button", { name: /Planned Leave is blank in some cells/ });
  await blankIssue.click();
  const issues = page.getByRole("complementary", { name: "Review issues" });
  await issues.getByRole("button", { name: "Use this value", exact: true }).click();
  await issues.getByRole("button", { name: "Fill selected cells", exact: true }).click();
  const download = page.getByRole("button", { name: "Download corrected Excel" });
  await expect(download).toBeVisible();
  await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  await page.getByRole("button", { name: "Edit Planned Leave attribute" }).click();
  const edit = page.getByRole("dialog", { name: "Edit attribute" });
  await edit.getByRole("button", { name: "Delete attribute", exact: true }).click();
  const confirmation = page.getByRole("alertdialog", { name: "Delete Planned Leave?" });
  await expect(confirmation).toBeVisible();
  await captureScreenshot(page, testInfo, "ward-assignment-delete-attribute");
  await confirmation.getByRole("button", { name: "Cancel" }).click();
  await expect(edit).toBeVisible();
  await edit.getByRole("button", { name: "Delete attribute", exact: true }).click();
  await confirmation.getByRole("button", { name: "Delete attribute", exact: true }).click();
  await expect(list.getByRole("columnheader")).toHaveText(["Name", "Corp ID"]);
  await page.getByRole("button", { name: "Undo", exact: true }).click();
  await expect(list.getByRole("columnheader")).toHaveText(["Name", "Corp ID", "Planned Leave"]);
  await expect(alicia.getByText("2–4", { exact: true })).toBeVisible();
  await returnLink.click();
  await expect(download).toBeVisible();
  await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  await page.getByRole("button", { name: "Edit Planned Leave attribute" }).click();
  await edit.getByRole("button", { name: "Delete attribute", exact: true }).click();
  await confirmation.getByRole("button", { name: "Delete attribute", exact: true }).click();
  await expect(list.getByRole("columnheader")).toHaveText(["Name", "Corp ID"]);
  await page.getByRole("button", { name: "Add attribute", exact: true }).click();
  const add = page.getByRole("dialog", { name: "Add attribute" });
  await add.getByLabel("Attribute name").fill("Planned Leave");
  await expect(add.getByLabel("Frequency")).toContainText("Monthly");
  await add.getByRole("button", { name: "Save", exact: true }).click();
  await expect(alicia.getByText("2–4", { exact: true })).toBeVisible();
  await returnLink.click();
  await expect(blankIssue).toBeVisible();
  await expect(download).toHaveCount(0);
});

test("the contact list can edit doctors, change leave and undo several changes", async ({
  page,
}, testInfo) => {
  await signup(page, `ward-contacts-${Date.now()}@rakazo.test`, "password12", "Ward Reviewer");
  await completeOnboarding(page);
  await page.goto("/app/ward-assignment?month=2032-06");
  const contactListLink = page.getByRole("link", { name: "Doctor Contact List", exact: true });
  await contactListLink.click();
  const importContacts = page.getByRole("button", { name: "Import contact list" });
  const editDoctor = page.getByRole("button", { name: "Edit doctor", exact: true });
  const undo = page.getByRole("button", { name: "Undo", exact: true });
  await expect(page.getByRole("link", { name: "Download Excel template" })).toBeVisible();
  await expect(editDoctor).toBeVisible();
  await expect(undo).toBeDisabled();

  const contacts = page.waitForEvent("filechooser");
  await importContacts.click();
  await (await contacts).setFiles(
    workbook("contacts.xlsx", {
      Doctors: {
        1: { A: "Corp ID", B: "Name" },
        2: { A: "ALICIA-2032", B: "Alicia Chong" },
        3: { A: "MALCOLM-2032", B: "Malcolm Verne" },
      },
    }),
  );
  await expect(page.getByText("Saved 2 doctor records.")).toBeVisible();
  const backToWard = page.getByRole("link", { name: "Back to Ward Assignment" });
  await backToWard.click();
  const wardPicker = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Upload Ward Assignment" }).click();
  await (await wardPicker).setFiles(
    workbook("leave.xlsx", {
      Ward: {
        1: { A: "Doctor", B: "Planned Leave" },
        2: { A: "Alicia Chong", B: "2–4" },
        3: { A: "Malcolm Verne", B: "" },
      },
    }),
  );
  await expect(page.getByText("leave.xlsx", { exact: true })).toBeVisible();
  await contactListLink.click();

  const list = page.getByRole("table", { name: "Doctors" });
  const alicia = list.getByRole("row", { name: /Alicia Chong/ });
  const corpCell = alicia.getByRole("cell").nth(0);
  const leaveCell = alicia.getByRole("cell").nth(1);
  await expect(leaveCell).toHaveText("2–4");
  await leaveCell.getByRole("button", { name: "Edit Planned Leave for Alicia Chong" }).click();
  const leaveEditor = page.getByRole("dialog", { name: "Edit Planned Leave for Alicia Chong" });
  await leaveEditor.getByRole("textbox", { name: "Planned Leave" }).fill("7");
  await leaveEditor.getByRole("button", { name: "Save", exact: true }).click();
  await expect(leaveCell).toHaveText("7");
  await backToWard.click();
  const download = page.getByRole("button", { name: "Download corrected Excel" });
  const exported = page.waitForEvent("download");
  await download.click();
  const archive = unzipSync(await readFile(await (await exported).path()));
  const sheet = strFromU8(archive["xl/worksheets/sheet1.xml"]!);
  const patchedLeave = sheet.match(/<c\b[^>]*\br="B2"[^>]*>.*?<\/c>/s)?.[0];
  expect(patchedLeave).toMatch(/<(?:t|v)(?:\s[^>]*)?>7<\/(?:t|v)>/);
  await contactListLink.click();

  await editDoctor.click();
  const editor = page.getByRole("dialog", { name: "Edit doctor" });
  const doctor = editor.getByRole("combobox", { name: "Name or Corp ID" });
  const corp = editor.getByLabel("Corp ID", { exact: true });
  await doctor.fill("Alicia Chong");
  await expect(corp).toHaveValue("ALICIA-2032");
  await captureScreenshot(page, testInfo, "ward-assignment-edit-contact");
  await corp.fill("ALICIA-REKEYED");
  await editor.getByRole("button", { name: "Save changes" }).click();
  await expect(alicia).toHaveCount(1);
  await expect(corpCell).toHaveText("ALICIA-REKEYED");
  await expect(leaveCell).toHaveText("7");

  await corpCell.getByRole("button", { name: "Edit Corp ID for Alicia Chong" }).dblclick();
  const inline = alicia.getByRole("textbox", { name: "Corp ID for Alicia Chong" });
  await expect(inline).toBeFocused();
  await inline.fill("ALICIA-INLINE");
  await inline.press("Enter");
  await expect(corpCell).toHaveText("ALICIA-INLINE");
  await expect(leaveCell).toHaveText("7");

  await editDoctor.click();
  await doctor.click();
  await doctor.fill("ALICIA-INLIN");
  await page.getByRole("option", { name: /Alicia Chong/ }).click();
  await expect(corp).toHaveValue("ALICIA-INLINE");
  await editor.getByRole("button", { name: "Cancel" }).click();

  await editDoctor.click();
  await doctor.fill("Rowan Example");
  await corp.fill("ROWAN-2032");
  await editor.getByRole("button", { name: "Create a new doctor" }).click();
  const rowan = list.getByRole("row", { name: /Rowan Example/ });
  await expect(rowan).toContainText("ROWAN-2032");
  await captureScreenshot(page, testInfo, "ward-assignment-contact-edits");

  await undo.click();
  await expect(rowan).toHaveCount(0);
  await undo.click();
  await expect(corpCell).toHaveText("ALICIA-REKEYED");
  await undo.click();
  await expect(corpCell).toHaveText("ALICIA-2032");
  await expect(leaveCell).toHaveText("7");
  await undo.click();
  await expect(leaveCell).toHaveText("2–4");
  await expect(undo).toBeEnabled();
  await backToWard.click();
  await expect(download).toHaveCount(0);
  await contactListLink.click();
  await page.reload();
  await expect(corpCell).toHaveText("ALICIA-2032");
  await expect(rowan).toHaveCount(0);
  await expect(undo).toBeDisabled();
});

test("the contact list follows the same account and space into a fresh browser", async ({
  page,
  browser,
  baseURL,
}) => {
  if (!baseURL) throw new Error("Ward Assignment browser test needs a baseURL");
  const email = `ward-browser-${Date.now()}@rakazo.test`;
  const password = "password12";
  await signup(page, email, password, "Ward Reviewer");
  await completeOnboarding(page);
  const account = await rpc<{ userId: string; spaceId: string }>(page, "me", {});
  const month = "2033-06";
  const contactPath = "/app/ward-assignment/roster";
  await page.goto(`${contactPath}?month=${month}`);

  const contacts = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Import contact list" }).click();
  await (await contacts).setFiles(
    workbook("browser-contacts.xlsx", {
      Doctors: {
        1: { A: "Corp ID", B: "Name" },
        2: { A: "CASEY-2033", B: "Casey Window" },
      },
    }),
  );
  const firstList = page.getByRole("table", { name: "Doctors" });
  const firstDoctor = firstList.getByRole("row", { name: /Casey Window/ });
  await expect(firstDoctor.getByText("CASEY-2033", { exact: true })).toBeVisible();
  await page.getByRole("button", { name: "Add attribute", exact: true }).click();
  const settings = page.getByRole("dialog", { name: "Add attribute" });
  await settings.getByLabel("Attribute name").fill("Contact note");
  await settings.getByLabel("Appears in Excel").uncheck();
  await settings.getByRole("button", { name: "Save", exact: true }).click();
  const editNote = firstDoctor.getByRole("button", { name: "Edit Contact note for Casey Window" });
  await editNote.click();
  const note = page.getByRole("dialog", { name: "Edit Contact note for Casey Window" });
  await note.getByRole("textbox", { name: "Contact note" }).fill("Shared contact note");
  await note.getByRole("button", { name: "Save", exact: true }).click();
  await expect(editNote).toHaveText("Shared contact note");

  await page.getByRole("link", { name: "Back to Ward Assignment" }).click();
  const source = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "Upload Ward Assignment" }).click();
  await (await source).setFiles(
    workbook("browser-local-june.xlsx", {
      Ward: {
        1: { A: "Doctor", B: "Planned Leave" },
        2: { A: "Casey Window", B: "2–4" },
      },
    }),
  );
  await expect(page.getByText("browser-local-june.xlsx", { exact: true })).toBeVisible();
  await page.getByRole("link", { name: "Doctor Contact List", exact: true }).click();
  await expect(firstDoctor.getByText("2–4", { exact: true })).toBeVisible();
  await expect(page.getByRole("button", { name: "Undo", exact: true })).toBeEnabled();

  const fresh = await browser.newContext({ baseURL });
  try {
    const second = await fresh.newPage();
    await expect(
      await second.request.post("/api/auth/sign-in/email", {
        data: { email, password },
        headers: { origin: new URL(baseURL).origin },
      }),
    ).toBeOK();
    await second.goto(contactPath);
    expect(await rpc<{ userId: string; spaceId: string }>(second, "me", {})).toMatchObject({
      userId: account.userId,
      spaceId: account.spaceId,
    });
    const secondList = second.getByRole("table", { name: "Doctors" });
    const secondDoctor = secondList.getByRole("row", { name: /Casey Window/ });
    await expect(secondList.getByRole("columnheader")).toHaveText([
      "Name",
      "Corp ID",
      "Planned Leave",
      "Contact note",
    ]);
    await expect(secondDoctor.getByText("CASEY-2033", { exact: true })).toBeVisible();
    await expect(secondDoctor.getByText("Shared contact note", { exact: true })).toBeVisible();
    await second.getByRole("button", { name: "Edit Contact note attribute" }).click();
    const savedSettings = second.getByRole("dialog", { name: "Edit attribute" });
    await expect(savedSettings.getByLabel("Appears in Excel")).not.toBeChecked();
    await expect(savedSettings.getByLabel("Frequency")).toContainText("Per doctor");
    await savedSettings.getByRole("button", { name: "Cancel" }).click();

    const freshMonth = second.getByLabel("Month", { exact: true });
    await expect(freshMonth).not.toHaveValue(month);
    await freshMonth.fill(month);
    await expect(second.getByText("No Ward Assignment uploaded for this month.")).toBeVisible();
    await expect(secondDoctor.getByText("2–4", { exact: true })).toHaveCount(0);
    await expect(second.getByRole("button", { name: "Undo", exact: true })).toBeDisabled();
  } finally {
    await fresh.close();
  }
});

test("the contact list imports an older browser directory", async ({ page }) => {
  await signup(page, `ward-legacy-${Date.now()}@rakazo.test`, "password12", "Ward Reviewer");
  await completeOnboarding(page);
  const { userId, spaceId } = await rpc<{ userId: string; spaceId: string }>(page, "me", {});
  await page.evaluate(
    (scope) =>
      new Promise<void>((resolve, reject) => {
        const request = indexedDB.open("rakazo-ward-assignment-demo", 2);
        request.onupgradeneeded = () => {
          request.result.createObjectStore("workbooks");
          request.result.createObjectStore("review-directory");
        };
        request.onerror = () => reject(request.error);
        request.onsuccess = () => {
          const database = request.result;
          const transaction = database.transaction("review-directory", "readwrite");
          transaction.objectStore("review-directory").put(
            {
              revision: 4,
              doctors: [{ corpId: "LEGACY-01", name: "Casey Legacy", aliases: ["Old example"] }],
              attributes: [
                {
                  id: "planned-leave",
                  label: "Planned Leave",
                  kind: "planned-leave",
                  onWorksheet: true,
                  checkOnUpload: true,
                },
                {
                  id: "legacy-note",
                  label: "Contact note",
                  kind: "text",
                  onWorksheet: false,
                  checkOnUpload: false,
                },
              ],
              attributeValues: [
                { corpId: "LEGACY-01", attributeId: "legacy-note", value: "Previous browser note" },
              ],
            },
            scope,
          );
          transaction.oncomplete = () => {
            database.close();
            resolve();
          };
          transaction.onabort = () => reject(transaction.error);
        };
      }),
    JSON.stringify([userId, spaceId]),
  );

  await page.goto("/app/ward-assignment/roster");
  const list = page.getByRole("table", { name: "Doctors" });
  const row = list.getByRole("row", { name: /Casey Legacy/ });
  await expect(row.getByText("LEGACY-01", { exact: true })).toBeVisible();
  await expect(row.getByText("Previous browser note", { exact: true })).toBeVisible();
  const saved = await rpc<unknown>(page, "spaceSettings/wardDirectory", {});
  expect(saved).toMatchObject({
    revision: 1,
    doctors: [{ corpId: "LEGACY-01", name: "Casey Legacy" }],
    attributes: [
      { id: "planned-leave", type: "text", period: "monthly" },
      { id: "legacy-note", type: "text", period: "per-doctor" },
    ],
    attributeValues: [
      { corpId: "LEGACY-01", attributeId: "legacy-note", value: "Previous browser note" },
    ],
  });
});
