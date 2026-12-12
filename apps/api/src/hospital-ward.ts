import { createHash } from "node:crypto";
import type { HospitalAction, HospitalWardDoctor } from "@rakazo/contracts";
import { hospitalActions } from "@rakazo/contracts";
import { z } from "zod";
import type { HospitalRights } from "./hospital-directory.js";
import { checkRevision, defaultMonth, guard } from "./hospital-directory.js";
import { plannedLeave } from "./hospital-planned.js";
import type { HospitalState, HospitalStore } from "./hospital-store.js";

const meta = z.object({
  filename: z.string(),
  updatedAt: z.string(),
  digest: z.string(),
  author: z.string(),
});
const files = z.object({ filename: z.string(), contacts: z.string(), workbook: z.string() });
export function wardDoctors(state: HospitalState, month: string): HospitalWardDoctor[] {
  return state.doctors
    .filter((d) => d.verified && d.active)
    .map((d) => {
      const { corpId, name, aliases, position, specialty, senior } = d;
      return {
        corpId,
        name,
        aliases,
        position,
        specialty,
        senior,
        ...(state.months[month]?.[d.id] ?? defaultMonth),
        leave: plannedLeave(state, d.id, month),
      };
    });
}
export async function wardAction(
  store: HospitalStore,
  state: HospitalState,
  actor: string,
  rights: HospitalRights,
  action: HospitalAction,
  input: unknown,
) {
  const { canPublish, canDownload } = rights;
  guard(canPublish || canDownload);
  const { month } =
    action === "publish" ? hospitalActions.publish.parse(input) : hospitalActions.ward.parse(input);
  const doctors = wardDoctors(state, month);
  const digest = createHash("sha256").update(JSON.stringify(doctors)).digest("hex");
  const handoff = await store.get(`published:${month}`, meta);
  if (action === "ward")
    return {
      doctors,
      revision: state.revision,
      canPublish,
      canDownload,
      handoff: handoff
        ? {
            filename: handoff.filename,
            updatedAt: handoff.updatedAt,
            stale: handoff.digest !== digest,
          }
        : null,
    };
  if (action === "download") {
    guard(canDownload);
    guard(handoff, "No published workbook", 404);
    guard(
      handoff.digest === digest,
      "Inputs changed. Ask the secretary to publish an updated workbook.",
      409,
    );
    const data = await store.get(`workbook:${month}`, files);
    guard(data, "No published workbook", 404);
    return data;
  }
  guard(canPublish);
  const { revision, filename, workbook, contacts } = hospitalActions.publish.parse(input);
  checkRevision(state, revision);
  guard(doctors.length, "Register doctors before publishing", 400);
  for (const content of [workbook, contacts]) {
    const bytes = Buffer.from(content, "base64");
    guard(
      bytes.length >= 4 &&
        bytes.length <= 8388608 &&
        bytes.readUInt32LE(0) === 0x04034b50 &&
        bytes.includes(Buffer.from("xl/workbook.xml")) &&
        !bytes.includes(Buffer.from("vbaProject.bin")),
      "Choose a macro-free XLSX up to 8 MiB",
      400,
    );
  }
  await store.put(`published:${month}`, {
    filename,
    digest,
    author: actor,
    updatedAt: new Date().toISOString(),
  });
  await store.put(`workbook:${month}`, { filename, workbook, contacts });
  await store.save(state, actor, "publish", month);
  return { ok: true };
}
