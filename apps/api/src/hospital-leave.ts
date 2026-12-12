import { randomUUID } from "node:crypto";
import type { HospitalAction, HospitalDoctor, LeaveEntry, LeaveRequest } from "@rakazo/contracts";
import { hospitalActions, latestLeave, leaveDateRange, leaveDayPart } from "@rakazo/contracts";
import { guard } from "./hospital-directory.js";
import type { HospitalState, HospitalStore } from "./hospital-store.js";

function submit(
  state: HospitalState,
  doctor: HospitalDoctor,
  entry: LeaveEntry,
  requestId?: string,
  expectedVersion?: number,
) {
  const request: LeaveRequest | undefined = requestId
    ? state.requests.find((r) => r.id === requestId && r.doctorId === doctor.id)
    : { id: randomUUID(), doctorId: doctor.id, versions: [] };
  guard(request, "Unknown request", 404);
  guard(
    requestId || leaveDateRange(entry.start, entry.end).some((day) => leaveDayPart(entry, day)),
    "Select at least one day",
    400,
  );
  const last = latestLeave(request);
  guard(
    !requestId || last?.version === expectedVersion,
    "The request has changed. Refresh before editing.",
    409,
  );
  if (last?.status === "pending") {
    last.status = "declined";
    last.reason = "Replaced by a newer submission";
    last.reviewedAt = new Date().toISOString();
  }
  request.versions.push({
    ...entry,
    version: request.versions.length + 1,
    status: "pending",
    submittedAt: new Date().toISOString(),
  });
  if (!requestId) state.requests.push(request);
  return request.id;
}

function overlap(left: LeaveEntry, right: LeaveEntry) {
  if (right.start > left.end || left.start > right.end) return false;
  return leaveDateRange(left.start, left.end).some((date) => {
    const a = leaveDayPart(left, date),
      b = leaveDayPart(right, date);
    return a && b && (a === b || a === "FULL" || b === "FULL");
  });
}

export async function leaveAction(
  store: HospitalStore,
  state: HospitalState,
  actorId: string,
  action: HospitalAction,
  input: unknown,
  doctor?: HospitalDoctor,
) {
  let detail = "";
  if (action === "mine" || action === "apply") {
    guard(doctor?.active);
    if (action === "mine")
      return { doctor, requests: state.requests.filter((r) => r.doctorId === doctor.id) };
    const data = hospitalActions.apply.parse(input);
    detail = submit(state, doctor, data.entry, data.requestId, data.expectedVersion);
  } else if (action === "proxy") {
    const data = hospitalActions.proxy.parse(input);
    const person = state.doctors.find((d) => d.verified && d.active && d.corpId === data.corpId);
    guard(person, "Choose a verified doctor", 400);
    detail = submit(state, person, data.entry, data.requestId, data.expectedVersion);
  } else if (action === "review") {
    const { id, version, decision, reason } = hospitalActions.review.parse(input);
    const request = state.requests.find((r) => r.id === id);
    guard(request, "Request not found", 404);
    const last = latestLeave(request);
    guard(
      last?.version === version && last.status === "pending",
      "Already reviewed or superseded. Refresh this page.",
      409,
    );
    if (decision === "approved") {
      guard(
        state.doctors.some((d) => d.id === request.doctorId && d.verified && d.active),
        "Verify this doctor in the directory before approving leave.",
        409,
      );
      for (const other of state.requests) {
        if (other.id === id || other.doctorId !== request.doctorId) continue;
        const current = latestLeave(other, true);
        guard(
          !current || !overlap(current, last),
          "Overlaps approved leave. Check the dates or amend the existing request.",
          409,
        );
      }
    }
    last.status = decision;
    last.reviewedAt = new Date().toISOString();
    last.reason = reason;
    detail = `${id}:${version}:${decision}`;
  } else if (action === "settings") {
    state.settings = hospitalActions.settings.parse(input).settings;
  } else {
    guard(action === "leave");
    hospitalActions.leave.parse(input);
    return {
      doctors: state.doctors,
      requests: state.requests,
      settings: state.settings,
      spaceId: store.spaceId,
    };
  }
  await store.save(state, actorId, action, detail);
  return { ok: true };
}
