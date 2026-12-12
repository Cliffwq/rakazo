import { Trans, useLingui } from "@lingui/react/macro";
import {
  Button,
  Dialog,
  DialogContent,
  DialogDescription,
  DialogHeader,
  DialogTitle,
  Field,
  FieldLabel,
  Input,
  Popover,
  PopoverTrigger,
  SectionHeading,
} from "@rakazo/ui-web";
import { ArrowLeft, Check, Download, FileSpreadsheet, Search, UserPlus } from "lucide-react";
import { useId, useMemo, useRef, useState } from "react";
import type { Doctor, DoctorMatch, WardDemo } from "./model";
import {
  applyDoctorContactImport,
  getWardMonth,
  rankDoctorMatches,
  replaceWardMonth,
} from "./model";
import { PlannedLeaveCalendar } from "./PlannedLeaveCalendar";
import { readPlannedLeave, updatePlannedLeave } from "./planned-leave";

type ImportRow = { row: Doctor; suggestions: DoctorMatch[]; exact?: string };
type ImportFile =
  | { status: "idle" }
  | { status: "reading" }
  | { status: "review"; filename: string; rows: ImportRow[] };

type DoctorContactListPageProps = {
  state: WardDemo;
  month: string;
  onMonthChange: (month: string) => void;
  onChange: (state: WardDemo) => void;
  onBack: () => void;
};

function matchesSearch(doctor: Doctor, search: string) {
  const text = [doctor.name, doctor.corpId, ...doctor.aliases]
    .join(" ")
    .normalize("NFKC")
    .toLowerCase();
  return search
    .normalize("NFKC")
    .toLowerCase()
    .trim()
    .split(/\s+/)
    .every((part) => text.includes(part));
}

export function DoctorContactListPage({
  state,
  month,
  onMonthChange,
  onChange,
  onBack,
}: DoctorContactListPageProps) {
  const { t } = useLingui();
  const fileInput = useRef<HTMLInputElement>(null);
  const latestFile = useRef<symbol | null>(null);
  const directorySearchId = useId();
  const candidateSearchId = useId();
  const [file, setFile] = useState<ImportFile>({ status: "idle" });
  const [resolutions, setResolutions] = useState(new Map<string, string | null>());
  const [reviewId, setReviewId] = useState<string | null>(null);
  const [candidateSearch, setCandidateSearch] = useState("");
  const [directorySearch, setDirectorySearch] = useState("");
  const [fileMessage, setFileMessage] = useState("");
  const [importedCount, setImportedCount] = useState<number | null>(null);
  const [leaveDoctor, setLeaveDoctor] = useState<string | null>(null);
  const current = useMemo(() => getWardMonth(state, month), [state, month]);

  const directory = useMemo(
    () =>
      Object.values(state.doctors).sort(
        (a, b) => a.name.localeCompare(b.name) || a.corpId.localeCompare(b.corpId),
      ),
    [state.doctors],
  );
  const visibleDirectory = directory.filter((doctor) => matchesSearch(doctor, directorySearch));
  const draft = file.status === "review" ? file : null;
  const toReview = draft?.rows.filter(({ row }) => !resolutions.has(row.corpId)).length ?? 0;
  const currentReview = draft?.rows.find(({ row }) => row.corpId === reviewId);
  const usedDoctors = new Set(resolutions.values());
  const candidateScores = new Map(
    currentReview?.suggestions.map((match) => [match.doctor.corpId, match.score]),
  );
  const candidates = candidateSearch.trim()
    ? directory
        .filter((doctor) => matchesSearch(doctor, candidateSearch))
        .sort((a, b) => (candidateScores.get(b.corpId) ?? 0) - (candidateScores.get(a.corpId) ?? 0))
    : (currentReview?.suggestions.map(({ doctor }) => doctor) ?? []);

  async function readContactList(chosen: File) {
    const readToken = Symbol();
    latestFile.current = readToken;
    setFileMessage("");
    setImportedCount(null);
    setReviewId(null);
    setResolutions(new Map());
    setFile({ status: "reading" });
    try {
      if (!chosen.name.toLowerCase().endsWith(".xlsx")) throw new Error(t`Choose an .xlsx file.`);
      if (chosen.size > 5 * 1024 * 1024)
        throw new Error(t`Choose an Excel file smaller than 5 MB.`);
      const [buffer, { parseDoctorContactWorkbook }] = await Promise.all([
        chosen.arrayBuffer(),
        import("./workbook"),
      ]);
      if (latestFile.current !== readToken) return;
      const rows = parseDoctorContactWorkbook(new Uint8Array(buffer));
      const exactMatches = new Map<string, string>();
      const preview = rows.map((row) => {
        if (Object.hasOwn(state.doctors, row.corpId)) {
          exactMatches.set(row.corpId, row.corpId);
          return { row, suggestions: [], exact: row.corpId };
        }
        return { row, suggestions: rankDoctorMatches(row, state.doctors).slice(0, 5) };
      });
      setResolutions(exactMatches);
      setFile({ status: "review", filename: chosen.name, rows: preview });
    } catch (error) {
      if (latestFile.current !== readToken) return;
      setFile({ status: "idle" });
      setFileMessage(error instanceof Error ? error.message : t`Could not read the Excel file.`);
    }
  }

  function chooseDoctor(draftId: string, existing: string | null) {
    setResolutions((previous) => new Map(previous).set(draftId, existing));
    setFileMessage("");
    setReviewId(null);
  }

  function applyImport() {
    if (!draft || toReview) return;
    try {
      const updates = draft.rows.map(({ row }) => {
        const existingCorpId = resolutions.get(row.corpId);
        if (existingCorpId === undefined) throw new Error(t`Review every match before importing.`);
        return { row, existingCorpId };
      });
      onChange(applyDoctorContactImport(state, updates));
      setImportedCount(updates.length);
      setFile({ status: "idle" });
      setFileMessage("");
    } catch (error) {
      setFileMessage(error instanceof Error ? error.message : t`Could not import doctor contacts.`);
    }
  }

  return (
    <main className="h-full min-h-0 overflow-y-auto bg-background px-4 py-5 sm:px-8">
      <div className="mx-auto grid max-w-6xl gap-6">
        <header className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <Button
              type="button"
              variant="ghost"
              size="icon"
              aria-label={t`Back to Ward Assignment`}
              onClick={onBack}
            >
              <ArrowLeft aria-hidden="true" size={18} />
            </Button>
            <h1 className="font-semibold text-heading2">
              <Trans>Doctor Contact List</Trans>
            </h1>
          </div>
          <Input
            type="month"
            size="sm"
            aria-label={t`Planned Leave month`}
            className="w-36"
            value={month}
            onChange={(event) => {
              if (!event.target.value) return;
              setLeaveDoctor(null);
              onMonthChange(event.target.value);
            }}
          />
          <a
            href="/ward-assignment/doctor-roster-template.xlsx"
            download="Doctor Contact List Template.xlsx"
            className="inline-flex items-center gap-2 text-body-sm text-link hover:underline"
          >
            <Download aria-hidden="true" size={15} />
            <Trans>Download sample template</Trans>
          </a>
        </header>

        <section
          aria-label={t`Import doctor contact list`}
          className="flex flex-wrap items-center justify-between gap-4 rounded-xl border border-border bg-card px-4 py-4"
        >
          <div>
            <SectionHeading>
              <Trans>Import doctor contact list</Trans>
            </SectionHeading>
            <p className="text-body-sm text-muted-foreground">
              <Trans>
                Use a Doctors sheet with Corp ID, Name, and optional Aliases separated by |.
              </Trans>
            </p>
          </div>
          <input
            ref={fileInput}
            type="file"
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            aria-label={t`Upload doctor contact list Excel`}
            className="sr-only"
            tabIndex={-1}
            onChange={(event) => {
              const chosen = event.currentTarget.files?.[0];
              event.currentTarget.value = "";
              if (chosen) void readContactList(chosen);
            }}
          />
          <Button
            type="button"
            variant="outline"
            disabled={file.status === "reading"}
            onClick={() => fileInput.current?.click()}
          >
            <FileSpreadsheet aria-hidden="true" size={16} />
            {file.status === "reading" ? (
              <Trans>Reading Excel…</Trans>
            ) : (
              <Trans>Choose Excel file</Trans>
            )}
          </Button>
        </section>
        {fileMessage && (
          <p role="alert" className="text-body-sm text-destructive">
            {fileMessage}
          </p>
        )}
        {importedCount !== null && (
          <p role="status" className="text-body-sm text-muted-foreground">
            <Trans>{importedCount} doctor contacts imported.</Trans>
          </p>
        )}

        {draft && (
          <section aria-label={t`Review doctor matches`} className="grid min-w-0 gap-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="min-w-0">
                <SectionHeading>
                  <Trans>Review matches</Trans>
                </SectionHeading>
                <p className="break-words text-body-sm text-muted-foreground">
                  {draft.filename} <span aria-hidden="true">/</span>{" "}
                  <Trans>{toReview} to review</Trans>
                </p>
              </div>
              <div className="flex items-center gap-2">
                <Button
                  type="button"
                  variant="ghost"
                  onClick={() => {
                    setFile({ status: "idle" });
                    setFileMessage("");
                  }}
                >
                  <Trans>Cancel import</Trans>
                </Button>
                <Button type="button" disabled={toReview > 0} onClick={applyImport}>
                  <Trans>Import contacts</Trans>
                </Button>
              </div>
            </div>
            <p className="text-body-sm text-muted-foreground">
              <Trans>Existing contacts omitted from this file will be kept.</Trans>
            </p>
            <div className="max-h-[28rem] overflow-auto rounded-xl border border-border">
              <table className="w-full min-w-[34rem] border-collapse text-start text-body-sm">
                <thead className="sticky top-0 bg-muted text-muted-foreground">
                  <tr>
                    <th scope="col" className="px-4 py-2.5 text-start font-medium">
                      <Trans>Corp ID</Trans>
                    </th>
                    <th scope="col" className="px-4 py-2.5 text-start font-medium">
                      <Trans>Uploaded name</Trans>
                    </th>
                    <th scope="col" className="px-4 py-2.5 text-start font-medium">
                      <Trans>Contact match</Trans>
                    </th>
                    <th scope="col" className="px-4 py-2.5">
                      <span className="sr-only">
                        <Trans>Actions</Trans>
                      </span>
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {[...draft.rows]
                    .sort(
                      (a, b) =>
                        Number(resolutions.has(a.row.corpId)) -
                        Number(resolutions.has(b.row.corpId)),
                    )
                    .map(({ row, exact, suggestions }) => {
                      const decision = resolutions.get(row.corpId);
                      const chosen = decision ? state.doctors[decision] : undefined;
                      const recommendation = suggestions.find(
                        ({ doctor }) => !usedDoctors.has(doctor.corpId),
                      );
                      return (
                        <tr key={row.corpId} className="border-t border-border">
                          <td className="px-4 py-2.5 font-mono">{row.corpId}</td>
                          <td className="px-4 py-2.5 font-medium">{row.name}</td>
                          <td className="px-4 py-2.5 text-muted-foreground">
                            {chosen ? (
                              <div className="flex items-start gap-2">
                                <Check
                                  aria-hidden="true"
                                  className="mt-0.5 shrink-0 text-success"
                                  size={15}
                                />
                                <span>
                                  <span className="block text-foreground">{chosen.name}</span>
                                  {exact ? <Trans>Exact Corp ID</Trans> : chosen.corpId}
                                </span>
                              </div>
                            ) : decision === null ? (
                              <Trans>New doctor</Trans>
                            ) : recommendation ? (
                              <span>
                                <span className="block text-foreground">
                                  {recommendation.doctor.name}
                                </span>
                                <Trans>{Math.round(recommendation.score * 100)}% name match</Trans>
                              </span>
                            ) : (
                              <Trans>Choose an existing or new doctor</Trans>
                            )}
                          </td>
                          <td className="px-4 py-2.5 text-end">
                            {!exact && (
                              <Button
                                type="button"
                                size="sm"
                                variant="outline"
                                onClick={() => {
                                  setCandidateSearch("");
                                  setReviewId(row.corpId);
                                }}
                              >
                                {decision === undefined ? (
                                  <Trans>Review match</Trans>
                                ) : (
                                  <Trans>Change match</Trans>
                                )}
                              </Button>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                </tbody>
              </table>
            </div>
          </section>
        )}

        <section aria-label={t`Contact list`} className="grid min-w-0 gap-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <SectionHeading>
                <Trans>Contacts</Trans>
              </SectionHeading>
              <p className="text-body-sm text-muted-foreground">
                <Trans>{directory.length} doctors</Trans>
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <Field className="w-auto">
                <FieldLabel htmlFor={directorySearchId} className="sr-only">
                  <Trans>Search contacts</Trans>
                </FieldLabel>
                <Input
                  id={directorySearchId}
                  type="search"
                  placeholder={t`Search name or Corp ID`}
                  value={directorySearch}
                  onChange={(event) => setDirectorySearch(event.target.value)}
                />
              </Field>
            </div>
          </div>
          <div className="max-h-[28rem] overflow-auto rounded-xl border border-border">
            <table className="w-full min-w-[28rem] border-collapse text-start text-body-sm">
              <thead className="sticky top-0 bg-muted text-muted-foreground">
                <tr>
                  <th scope="col" className="px-4 py-2.5 text-start font-medium">
                    <Trans>Corp ID</Trans>
                  </th>
                  <th scope="col" className="px-4 py-2.5 text-start font-medium">
                    <Trans>Name</Trans>
                  </th>
                  <th scope="col" className="px-4 py-2.5 text-start font-medium">
                    <Trans>Planned Leave</Trans>
                  </th>
                </tr>
              </thead>
              <tbody>
                {visibleDirectory.map((doctor) => {
                  const leave = readPlannedLeave(current.plannedLeave?.[doctor.corpId], month);
                  const open = leaveDoctor === doctor.corpId;
                  return (
                    <tr key={doctor.corpId} className="border-t border-border">
                      <td className="px-4 py-2.5 font-mono">{doctor.corpId}</td>
                      <td className="px-4 py-2.5">
                        <span className="block font-medium">{doctor.name}</span>
                        {doctor.aliases.length > 0 && (
                          <span className="text-muted-foreground">{doctor.aliases.join(", ")}</span>
                        )}
                      </td>
                      <td className="px-4 py-2.5">
                        <Popover
                          open={open}
                          onOpenChange={(next) => setLeaveDoctor(next ? doctor.corpId : null)}
                        >
                          <PopoverTrigger
                            render={
                              <Button
                                variant="ghost"
                                size="sm"
                                aria-label={t`Edit Planned Leave for ${doctor.name}`}
                                className={leave.needsReview ? "text-destructive" : undefined}
                              />
                            }
                          >
                            {leave.display || "—"}
                          </PopoverTrigger>
                          {open && (
                            <PlannedLeaveCalendar
                              month={month}
                              initialDays={leave.days}
                              previousText={leave.needsReview ? leave.display : undefined}
                              onApply={(days) => {
                                onChange(
                                  replaceWardMonth(state, month, {
                                    ...current,
                                    ...(!Object.hasOwn(state.months, month) && {
                                      hasOnlyPlannedLeave: true,
                                    }),
                                    plannedLeave: updatePlannedLeave(
                                      current.plannedLeave,
                                      doctor.corpId,
                                      days,
                                    ),
                                  }),
                                );
                                setLeaveDoctor(null);
                              }}
                              onCancel={() => setLeaveDoctor(null)}
                            />
                          )}
                        </Popover>
                      </td>
                    </tr>
                  );
                })}
                {visibleDirectory.length === 0 && (
                  <tr className="border-t border-border">
                    <td colSpan={3} className="px-4 py-8 text-center text-muted-foreground">
                      <Trans>No doctors found</Trans>
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </section>
      </div>

      <Dialog
        open={!!currentReview}
        onOpenChange={(open) => {
          if (!open) setReviewId(null);
        }}
      >
        <DialogContent>
          {currentReview && (
            <>
              <DialogHeader>
                <DialogTitle>
                  <Trans>Match {currentReview.row.name}</Trans>
                </DialogTitle>
                <DialogDescription>
                  <Trans>Uploaded Corp ID {currentReview.row.corpId}</Trans>
                </DialogDescription>
              </DialogHeader>
              <Field>
                <FieldLabel htmlFor={candidateSearchId}>
                  <Trans>Find a doctor</Trans>
                </FieldLabel>
                <Input
                  id={candidateSearchId}
                  type="search"
                  placeholder={t`Search name or Corp ID`}
                  value={candidateSearch}
                  onChange={(event) => setCandidateSearch(event.target.value)}
                />
              </Field>
              {candidates.length ? (
                <ul className="max-h-60 divide-y divide-border overflow-auto rounded-xl border border-border">
                  {candidates.map((doctor) => {
                    const score = candidateScores.get(doctor.corpId);
                    const unavailable =
                      usedDoctors.has(doctor.corpId) &&
                      resolutions.get(currentReview.row.corpId) !== doctor.corpId;
                    return (
                      <li key={doctor.corpId}>
                        <button
                          type="button"
                          disabled={unavailable}
                          className="flex w-full items-center justify-between gap-3 px-4 py-2.5 text-start hover:bg-accent focus-visible:outline-2 focus-visible:outline-ring disabled:opacity-50"
                          onClick={() => chooseDoctor(currentReview.row.corpId, doctor.corpId)}
                        >
                          <span>
                            <span className="block font-medium">{doctor.name}</span>
                            <span className="font-mono text-body-sm text-muted-foreground">
                              {doctor.corpId}
                            </span>
                          </span>
                          <span className="shrink-0 text-body-sm text-muted-foreground">
                            {unavailable ? (
                              <Trans>Already matched</Trans>
                            ) : score === undefined ? null : (
                              <Trans>{Math.round(score * 100)}% match</Trans>
                            )}
                          </span>
                        </button>
                      </li>
                    );
                  })}
                </ul>
              ) : (
                <p className="flex items-center gap-2 text-body-sm text-muted-foreground">
                  <Search aria-hidden="true" size={15} />
                  {candidateSearch.trim() ? (
                    <Trans>No doctors found</Trans>
                  ) : (
                    <Trans>No close match. Search the directory or create a new doctor.</Trans>
                  )}
                </p>
              )}
              <div className="flex justify-end">
                <Button
                  type="button"
                  variant="outline"
                  onClick={() => chooseDoctor(currentReview.row.corpId, null)}
                >
                  <UserPlus aria-hidden="true" size={16} />
                  <Trans>Create new doctor</Trans>
                </Button>
              </div>
            </>
          )}
        </DialogContent>
      </Dialog>
    </main>
  );
}
