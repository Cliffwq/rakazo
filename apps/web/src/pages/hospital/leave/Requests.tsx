import type {
  HospitalDoctor,
  LeaveCategory,
  LeaveEntry,
  LeaveRequest,
  LeaveVersion,
} from "@rakazo/contracts";
import {
  latestLeave,
  leaveCategories,
  leaveCategoryCodes,
  leaveDateRange,
  leaveDays,
} from "@rakazo/contracts";
import {
  Button,
  Field,
  FieldGroup,
  FieldLabel,
  Input,
  OptionSelect,
  SectionHeading,
  Textarea,
} from "@rakazo/ui-web";
import { useId, useState } from "react";
import { useManagedOperation } from "../../../lib/query/use-managed-operation";
import { hospitalApi } from "../api";

export function Failure({ error }: { error: Error | null }) {
  return error ? (
    <p className="text-body-sm text-destructive" role="alert">
      {error.message}
    </p>
  ) : null;
}
export function currentMonth() {
  return new Date(Date.now() + 8 * 60 * 60 * 1000).toISOString().slice(0, 7);
}
const categoryOptions = leaveCategoryCodes.map((value) => ({
  value,
  label: `${value} / ${leaveCategories[value].name}`,
}));
const parts = [
  { value: "FULL", label: "Full day" },
  { value: "AM", label: "AM" },
  { value: "PM", label: "PM" },
] as const;
function toEntry(version: LeaveVersion): LeaveEntry {
  const { type, start, end, startHalf, endHalf, excludedDates, notes } = version;
  return { type, start, end, startHalf, endHalf, excludedDates, notes };
}
function describeLeave(entry: LeaveEntry) {
  const first = entry.start + (entry.startHalf === "FULL" ? "" : ` ${entry.startHalf}`);
  const last = entry.end + (entry.endHalf === "FULL" ? "" : ` ${entry.endHalf}`);
  if (entry.excludedDates?.length && leaveDays(entry) === 0)
    return "Cancel leave / " + first + (first === last ? "" : " – " + last);
  return [
    leaveCategories[entry.type as LeaveCategory]?.name ?? entry.type,
    first === last ? first : `${first} – ${last}`,
    ...(entry.excludedDates?.length ? ["Except " + entry.excludedDates.join(", ")] : []),
  ].join(" / ");
}

export function RequestForm({
  month,
  doctors,
  request,
  spaceId,
  onCancel,
  onSaved,
  holidays = [],
}: {
  month: string;
  doctors: HospitalDoctor[];
  request?: LeaveRequest;
  spaceId?: string;
  onCancel: () => void;
  onSaved: () => void;
  holidays?: string[];
}) {
  const id = useId();
  const previous = request && latestLeave(request);
  const [corpId, setCorpId] = useState(
    doctors.find((doctor) => doctor.id === request?.doctorId)?.corpId ?? "",
  );
  const [expectedVersion] = useState(previous?.version);
  const [entry, setEntry] = useState<LeaveEntry>(() =>
    previous
      ? toEntry(previous)
      : {
          type: "L6",
          start: `${month}-01`,
          end: `${month}-01`,
          startHalf: "FULL",
          endHalf: "FULL",
          notes: "",
        },
  );
  const single = entry.start === entry.end;
  const period = leaveDateRange(entry.start, entry.end);
  const valid = period.length > 0 && (!!request || leaveDays(entry) > 0);
  const save = useManagedOperation();
  function dates(start: string, end: string) {
    const excludedDates = entry.excludedDates?.filter((day) => day >= start && day <= end);
    if (start === end) setEntry({ ...entry, excludedDates, start, end, endHalf: entry.startHalf });
    else
      setEntry({
        ...entry,
        excludedDates,
        start,
        end,
        startHalf: entry.startHalf === "PM" ? "PM" : "FULL",
        endHalf: !single && entry.endHalf === "AM" ? "AM" : "FULL",
      });
  }
  const people = doctors
    .filter((doctor) => doctor.active && doctor.verified)
    .map((doctor) => ({ value: doctor.corpId, label: `${doctor.name} / ${doctor.corpId}` }));
  return (
    <form
      className="max-w-2xl space-y-5 rounded-xl border p-4"
      onSubmit={(event) => {
        event.preventDefault();
        if (!valid) return;
        save.run(async (scope) => {
          const input = { entry, requestId: request?.id, expectedVersion };
          if (spaceId) await hospitalApi("apply", { ...input, spaceId });
          else await hospitalApi("proxy", { ...input, corpId });
          if (scope.isCurrent()) onSaved();
        });
      }}
    >
      <SectionHeading as="h2">
        {request ? "Amend leave" : spaceId ? "Apply for leave" : "Enter leave for a doctor"}
      </SectionHeading>
      <FieldGroup>
        {!spaceId && (
          <Field>
            <FieldLabel htmlFor={`${id}doctor`}>Doctor</FieldLabel>
            <OptionSelect
              id={`${id}doctor`}
              value={corpId || null}
              disabled={!!request}
              options={people}
              onValueChange={setCorpId}
              required
            />
          </Field>
        )}
        <Field>
          <FieldLabel htmlFor={`${id}type`}>Leave type</FieldLabel>
          <OptionSelect
            id={`${id}type`}
            value={entry.type}
            options={categoryOptions}
            onValueChange={(type) => setEntry({ ...entry, type })}
          />
        </Field>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <Field className="min-w-0">
            <FieldLabel htmlFor={`${id}start`}>From</FieldLabel>
            <Input
              type="date"
              id={`${id}start`}
              required
              value={entry.start}
              onChange={(event) => {
                const date = event.target.value;
                dates(date, single || entry.end < date ? date : entry.end);
              }}
            />
          </Field>
          <Field className="min-w-0">
            <FieldLabel htmlFor={`${id}end`}>To</FieldLabel>
            <Input
              type="date"
              id={`${id}end`}
              min={entry.start}
              required
              value={entry.end}
              onChange={(event) => dates(entry.start, event.target.value)}
            />
          </Field>
          <Field>
            <FieldLabel htmlFor={`${id}first`}>{single ? "Duration" : "First day"}</FieldLabel>
            <OptionSelect
              id={`${id}first`}
              value={entry.startHalf}
              options={single ? parts : parts.filter((p) => p.value !== "AM")}
              onValueChange={(startHalf) =>
                setEntry({ ...entry, startHalf, endHalf: single ? startHalf : entry.endHalf })
              }
            />
          </Field>
          {!single && (
            <Field>
              <FieldLabel htmlFor={`${id}last`}>Last day</FieldLabel>
              <OptionSelect
                id={`${id}last`}
                value={entry.endHalf}
                options={parts.filter((p) => p.value !== "PM")}
                onValueChange={(endHalf) => setEntry({ ...entry, endHalf })}
              />
            </Field>
          )}
        </div>
        {request && period.length > 0 && (
          <details>
            <summary className="cursor-pointer text-body-sm">Remove dates or cancel leave</summary>
            <div className="my-2 flex max-h-44 flex-wrap gap-2 overflow-y-auto">
              {period.map((day) => {
                const removed = entry.excludedDates?.includes(day) ?? false;
                return (
                  <Button
                    type="button"
                    key={day}
                    size="sm"
                    aria-pressed={removed}
                    variant={removed ? "destructive" : "outline"}
                    onClick={() =>
                      setEntry({
                        ...entry,
                        excludedDates: removed
                          ? entry.excludedDates?.filter((d) => d !== day)
                          : [...(entry.excludedDates ?? []), day].sort(),
                      })
                    }
                  >
                    {removed ? "Removed " : ""}
                    {day}
                  </Button>
                );
              })}
            </div>
            <Button
              type="button"
              variant="outline"
              size="sm"
              onClick={() => setEntry({ ...entry, excludedDates: leaveDays(entry) ? period : [] })}
            >
              {leaveDays(entry) ? "Remove all days" : "Restore all days"}
            </Button>
          </details>
        )}
        {entry.excludedDates?.length ? (
          <p className="text-body-sm font-medium">{describeLeave(entry)}</p>
        ) : null}
        <Field>
          <FieldLabel htmlFor={`${id}notes`}>
            {entry.type === "L12"
              ? "Reason (required)"
              : entry.type === "L4"
                ? "Exam details"
                : "Notes"}
          </FieldLabel>
          <Textarea
            id={`${id}notes`}
            required={entry.type === "L12"}
            maxLength={1200}
            value={entry.notes}
            onChange={(event) => setEntry({ ...entry, notes: event.target.value })}
          />
        </Field>
      </FieldGroup>
      {valid ? (
        <p className="text-body-sm text-muted-foreground">
          {leaveDays(entry, holidays)}{" "}
          {spaceId ? "calendar days" : "days excluding configured holidays"}
          {request && latestLeave(request, true)
            ? ". Current approval stays in effect until the change is approved."
            : ""}
        </p>
      ) : (
        <p role="alert">Select a valid period of up to 367 days.</p>
      )}
      <Failure error={save.error} />
      <div className="flex flex-wrap gap-2">
        <Button
          type="submit"
          disabled={
            save.pending ||
            (!spaceId && !corpId) ||
            !valid ||
            (entry.type === "L12" && !entry.notes.trim())
          }
        >
          {request ? "Submit change" : "Submit for approval"}
        </Button>
        <Button variant="ghost" type="button" disabled={save.pending} onClick={onCancel}>
          Cancel
        </Button>
      </div>
    </form>
  );
}

function stamp(iso: string) {
  return new Date(iso).toLocaleString("en-GB", {
    dateStyle: "medium",
    timeStyle: "short",
    timeZone: "Asia/Hong_Kong",
  });
}
function VersionDetails({ entry }: { entry: LeaveVersion }) {
  return (
    <div className="space-y-1 py-2 text-body-sm">
      <p className="font-medium">
        Version {entry.version} / {entry.status} / {describeLeave(entry)}
      </p>
      <p className="text-muted-foreground">
        Submitted {stamp(entry.submittedAt)}
        {entry.reviewedAt ? ` / Reviewed ${stamp(entry.reviewedAt)}` : ""}
      </p>
      {entry.notes && <p className="whitespace-pre-wrap break-words">{entry.notes}</p>}
      {entry.reason && <p className="break-words">Decision / {entry.reason}</p>}
    </div>
  );
}

function Decision({
  request,
  entry,
  onSaved,
  verified,
  issues,
}: {
  request: LeaveRequest;
  entry: LeaveVersion;
  onSaved: () => void;
  verified: boolean;
  issues: string[];
}) {
  const [reason, setReason] = useState("");
  const [declining, setDeclining] = useState(false);
  const review = useManagedOperation();
  const id = useId();
  function decide(decision: "approved" | "declined") {
    review.run(async (scope) => {
      await hospitalApi("review", {
        id: request.id,
        version: entry.version,
        decision,
        reason: reason.trim(),
      });
      if (scope.isCurrent()) onSaved();
    });
  }
  return (
    <div className="space-y-3">
      {issues.length ? (
        <details className="text-body-sm text-warning">
          <summary className="cursor-pointer">
            Review needed / {issues[0]}
            {issues.length > 1 ? ` (+${issues.length - 1})` : ""}
          </summary>
          {issues.length > 1 && (
            <ul className="mt-1 space-y-1">
              {issues.slice(1).map((issue) => (
                <li key={issue}>{issue}</li>
              ))}
            </ul>
          )}
        </details>
      ) : (
        <p className="text-body-sm text-success">Recommended for approval</p>
      )}
      {!verified && (
        <p className="text-body-sm">Verify this doctor in the directory before approval.</p>
      )}
      {declining ? (
        <form
          className="space-y-3"
          onSubmit={(event) => {
            event.preventDefault();
            decide("declined");
          }}
        >
          <FieldGroup>
            <Field>
              <FieldLabel htmlFor={id}>Reason for declining</FieldLabel>
              <Input
                id={id}
                required
                maxLength={1200}
                value={reason}
                onChange={(event) => setReason(event.target.value)}
              />
            </Field>
          </FieldGroup>
          <div className="flex gap-2">
            <Button type="submit" variant="destructive" disabled={!reason.trim() || review.pending}>
              Confirm decline
            </Button>
            <Button
              type="button"
              variant="ghost"
              disabled={review.pending}
              onClick={() => {
                setDeclining(false);
                setReason("");
              }}
            >
              Cancel
            </Button>
          </div>
        </form>
      ) : (
        <div className="flex gap-2">
          <Button
            size="sm"
            disabled={
              review.pending ||
              !verified ||
              issues.some((issue) => issue.startsWith("Overlaps approved leave"))
            }
            onClick={() => decide("approved")}
          >
            {issues.length ? "Approve despite warnings" : "Approve"}
          </Button>
          <Button
            size="sm"
            variant="outline"
            disabled={review.pending}
            onClick={() => setDeclining(true)}
          >
            Decline
          </Button>
        </div>
      )}
      <Failure error={review.error} />
    </div>
  );
}

export function RequestRow({
  request,
  doctor,
  canReview,
  issues,
  onSaved,
  onEdit,
  holidays = [],
}: {
  request: LeaveRequest;
  doctor?: HospitalDoctor;
  canReview?: boolean;
  issues?: string[];
  onSaved: () => void;
  onEdit?: () => void;
  holidays?: string[];
}) {
  const entry = latestLeave(request);
  const current = latestLeave(request, true);
  if (!entry) return null;
  const previous = current && current.version !== entry.version;
  return (
    <article className="space-y-3 py-5">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="min-w-0 space-y-1">
          {doctor && (
            <p className="font-medium">
              {doctor.name}{" "}
              <span className="text-body-sm text-muted-foreground">/ {doctor.corpId}</span>
            </p>
          )}
          {previous && (
            <p className="text-body-sm text-muted-foreground">
              In effect / {describeLeave(current)} / {leaveDays(current, holidays)} d
            </p>
          )}
          <p className="font-medium">
            {previous ? (entry.status === "pending" ? "Proposed / " : "Declined change / ") : ""}
            {describeLeave(entry)} / {leaveDays(entry, holidays)} d
          </p>
          <p className="text-body-sm text-muted-foreground">
            {entry.status === "pending"
              ? "Pending review"
              : entry.status === "approved"
                ? "Approved"
                : "Declined"}{" "}
            / {stamp(entry.submittedAt)}
          </p>
        </div>
        {onEdit && (!canReview || (doctor?.verified && doctor.active)) && (
          <Button variant="outline" size="sm" onClick={onEdit}>
            Amend
          </Button>
        )}
      </div>
      {previous && current.notes !== entry.notes && (
        <p className="break-words text-body-sm text-muted-foreground">
          Previous notes / {current.notes || "None"}
        </p>
      )}
      {entry.notes && <p className="whitespace-pre-wrap break-words text-body-sm">{entry.notes}</p>}
      {entry.reason && <p className="break-words text-body-sm">Decision / {entry.reason}</p>}
      {canReview && entry.status === "pending" && (
        <Decision
          key={entry.version}
          request={request}
          entry={entry}
          onSaved={onSaved}
          verified={!!doctor?.verified && doctor.active}
          issues={issues ?? []}
        />
      )}
      <details className="text-body-sm">
        <summary className="cursor-pointer text-muted-foreground">
          History ({request.versions.length})
        </summary>
        <div className="divide-y">
          {[...request.versions]
            .sort((a, b) => b.version - a.version)
            .map((version) => (
              <VersionDetails key={version.version} entry={version} />
            ))}
        </div>
      </details>
    </article>
  );
}
