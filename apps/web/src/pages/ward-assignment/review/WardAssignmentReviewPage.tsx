import { Trans, useLingui } from "@lingui/react/macro";
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
  Button,
  buttonVariants,
  Dialog,
  DialogContent,
  DialogTitle,
  Field,
  FieldLabel,
  Input,
  OptionSelect,
} from "@rakazo/ui-web";
import { useQuery } from "@tanstack/react-query";
import { ContactRound, Download, FileInput, Undo2 } from "lucide-react";
import { useMemo, useRef, useState } from "react";
import { Link, useBeforeUnload, useMatch, useSearchParams } from "react-router-dom";
import { downloadArtifactBytes } from "../../../lib/pages/artifact-open";
import { useSpaceQueries } from "../../../lib/query/query";
import { SpaceRpcProvider } from "../../../lib/query/space-rpc";
import { approvedWardLeave, workbookMime } from "../../hospital/ward/contact-workbook";
import { useWardMonths } from "../../hospital/ward/use-ward-months";
import { WardExchange } from "../../hospital/ward/WardExchange";
import { normalizeAssignmentName } from "../assignment-label";
import type { WardReviewDirectory } from "../ward-store";
import { emptyWardReviewDirectory } from "../ward-store";
import { excelColumnName, importWardXlsx } from "../ward-xlsx";
import { ReviewDirectory } from "./ReviewDirectory";
import { issueCells, issueSignature, ReviewIssues } from "./ReviewIssues";
import { ReviewWorksheet } from "./ReviewWorksheet";
import { analyzeWardReview } from "./review-analysis";
import { indexReviewNames } from "./review-people";
import type {
  DoctorKeyChange,
  DraftSnapshot,
  MonthReview,
  ReviewDraft,
  ReviewUndo,
} from "./review-session";
import {
  collectDirectoryAttributes,
  doctorAttributeKey,
  editWorkbookAttributes,
  emptyDraft,
  updateDirectoryReferences,
} from "./review-session";
import type {
  ReviewAnalysis,
  ReviewAttribute,
  ReviewCell,
  ReviewColumnOverride,
  ReviewEditableName,
  ReviewIssue,
  ReviewNameDecision,
  ReviewNameEntry,
  ReviewPatch,
  ReviewRegion,
  ReviewValueEntry,
} from "./review-types";
import { reviewCellKey } from "./review-types";
import { comparableReviewValue } from "./review-values";
import { exportReviewedWardXlsx } from "./review-xlsx";
import { useWardReviewDirectory } from "./use-ward-review-directory";

const workbookPath = "/app/ward-assignment";
const contactsPath = `${workbookPath}/roster`;
const monthFormat = /^20\d{2}-(0[1-9]|1[0-2])$/;
const blankDraft = emptyDraft();

type ColumnTarget = { sheetIndex: number; column: number };
type ReviewView = {
  sheetIndex?: number;
  activeId?: string;
  focus?: ReviewCell & { request: number };
  columnTarget?: ColumnTarget;
};

function reviewPatches(result: ReviewAnalysis) {
  const patches = new Map(result.attributePatches.map((patch) => [reviewCellKey(patch), patch]));
  for (const patch of result.namePatches) patches.set(reviewCellKey(patch), patch);
  return [...patches.values()].sort(
    (a, b) => a.sheetIndex - b.sheetIndex || a.row - b.row || a.column - b.column,
  );
}

type ValueIssue = Extract<
  ReviewIssue,
  { kind: "value-conflict" | "value-blank" | "value-invalid" }
>;

export function WardAssignmentReviewPage() {
  const account = useQuery(useSpaceQueries().me.queryOptions());
  if (account.isError)
    return (
      <p className="p-6" role="alert">
        <Trans>Could not open this workspace.</Trans>
      </p>
    );
  if (!account.data)
    return (
      <p className="p-6" role="status">
        <Trans>Opening Ward Assignment…</Trans>
      </p>
    );
  const scope = JSON.stringify([account.data.userId, account.data.spaceId]);
  return (
    <SpaceRpcProvider spaceId={account.data.spaceId}>
      <WardReview key={scope} scope={scope} />
    </SpaceRpcProvider>
  );
}

function WardReview({ scope }: { scope: string }) {
  const { t } = useLingui();
  const primaryKeyConfig = useQuery({
    ...useSpaceQueries().spaceSettings.doctorPrimaryKey.queryOptions(),
    retry: false,
  });
  const [search, setSearch] = useSearchParams();
  const showDirectory = useMatch(contactsPath);
  const now = new Date();
  const defaultMonth = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
  const selectedMonth = search.get("month") ?? "";
  const directoryMonth = monthFormat.test(selectedMonth) ? selectedMonth : "";
  const month = directoryMonth || defaultMonth;
  const [reviews, setReviews] = useState<Record<string, MonthReview>>({});
  const months = useWardMonths(scope, month, Object.keys(reviews));
  const shared = months[month]?.view;
  const useShared = !!shared?.doctors.length;
  const directoryState = useWardReviewDirectory(
    scope,
    primaryKeyConfig.data,
    !useShared && !months[month]?.loading,
  );
  const { pending: savingDirectory } = directoryState;
  const directory = useMemo(() => {
    if (months[month]?.loading) return null;
    if (!shared?.doctors.length) return directoryState.directory;
    return { ...emptyWardReviewDirectory(), doctors: shared.doctors, revision: shared.revision };
  }, [months, month, shared, directoryState.directory]);
  const approved = useMemo(() => approvedWardLeave(month, shared?.doctors ?? []), [shared, month]);
  const [history, setHistory] = useState<ReviewUndo[]>([]);
  const [views, setViews] = useState<Record<string, ReviewView>>({});
  const [pendingFile, setPendingFile] = useState<{ file: File; month: string } | null>(null);
  const [openingWorkbook, setOpeningWorkbook] = useState(false);
  const busy = openingWorkbook || savingDirectory;
  const directoryWrite = useRef(false);
  const [error, setError] = useState("");
  const input = useRef<HTMLInputElement>(null);
  const current = reviews[month];
  const workbook = current?.workbook;
  const draft = current?.draft ?? blankDraft;
  const hasReviewHistory = history.some(({ drafts }) =>
    drafts.some((snapshot) => snapshot.workbook === workbook),
  );
  const view = views[month];
  const sheetIndex = view?.sheetIndex ?? workbook?.sheets[0]?.source?.native?.index ?? 0;
  const { activeId, focus, columnTarget } = view ?? {};

  const personalDirectory = directoryState.directory;
  const analyze = useMemo(() => {
    const cache = new WeakMap<
      ReviewDraft,
      { result: ReviewAnalysis; patches: ReviewPatch[]; signature: string }
    >();
    return (month: string, review: MonthReview) => {
      const official = months[month]?.view?.doctors;
      const local = official?.length ? emptyWardReviewDirectory() : personalDirectory;
      if (!local || months[month]?.loading) return undefined;
      const doctors = official?.length ? official : local.doctors;
      const attributes = local.attributes;
      const draft = review.draft;
      const existing = cache.get(draft);
      if (existing) return existing;
      const result = analyzeWardReview(review.workbook, {
        month,
        doctors,
        attributes,
        approvedLeave: approvedWardLeave(month, official ?? []),
        columnOverrides: draft.columnOverrides,
        nameDecisions: draft.nameDecisions,
        nameEdits: draft.nameEdits,
        attributeEdits: draft.attributeEdits,
      });
      const patches = reviewPatches(result);
      const analysis = { result, patches, signature: JSON.stringify(patches) };
      cache.set(draft, analysis);
      return analysis;
    };
  }, [months, personalDirectory]);
  const analyzed = useMemo(
    () =>
      Object.entries(reviews)
        .sort(([a], [b]) => b.localeCompare(a))
        .map(([month, review]) => ({
          month,
          review,
          analysis: analyze(month, review),
        })),
    [analyze, reviews],
  );
  const active = analyzed.find((entry) => entry.month === month)?.analysis;
  const result = active?.result;
  const patches = active?.patches ?? [];
  const directoryAttributes = useMemo(
    () => collectDirectoryAttributes(directory, analyzed, directoryMonth),
    [analyzed, directory, directoryMonth],
  );

  const issues = useMemo(
    () => (result?.issues ?? []).filter((issue) => !draft.acknowledged.has(issueSignature(issue))),
    [result, draft.acknowledged],
  );
  const markers = useMemo(
    () =>
      issues.flatMap((issue) => issueCells(issue).map((cell) => ({ ...cell, issueId: issue.id }))),
    [issues],
  );
  const hasDoctorRegion = result?.regions.some(({ kind }) => kind === "doctor");
  const query = `?month=${month}`;
  const workbookName = workbook?.nativeWorkbook?.fileName;

  useBeforeUnload((event) => {
    if (
      !analyzed.some(
        ({ review, analysis }) =>
          analysis?.patches.length && review.downloaded !== analysis.signature,
      )
    )
      return;
    event.preventDefault();
    event.returnValue = "";
  });

  function updateReview(update: (review: MonthReview) => MonthReview) {
    setReviews((previous) => {
      const review = previous[month];
      return review ? { ...previous, [month]: update(review) } : previous;
    });
  }

  function updateView(change: Partial<ReviewView>) {
    setViews((previous) => ({ ...previous, [month]: { ...previous[month], ...change } }));
  }

  function setActiveId(activeId?: string) {
    updateView({ activeId });
  }

  function apply(next: ReviewDraft) {
    if (directoryWrite.current || busy || !current) return;
    applyDrafts(new Map([[month, next]]));
    setError("");
  }

  function applyDrafts(
    edits: ReadonlyMap<string, ReviewDraft>,
    previous?: ReviewUndo["directory"],
  ) {
    const drafts: DraftSnapshot[] = [];
    for (const changedMonth of edits.keys()) {
      const review = reviews[changedMonth]!;
      drafts.push({ month: changedMonth, workbook: review.workbook, draft: review.draft });
    }
    if (!previous && !drafts.length) return;
    setHistory((past) => [...past, { directory: previous, drafts }]);
    if (!drafts.length) return;
    setReviews((current) => {
      const updated = { ...current };
      for (const snapshot of drafts) {
        const review = current[snapshot.month];
        if (review?.workbook === snapshot.workbook)
          updated[snapshot.month] = { ...review, draft: edits.get(snapshot.month)! };
      }
      return updated;
    });
  }

  async function undo() {
    const previous = history.at(-1);
    if (!previous || directoryWrite.current || busy) return;
    const directoryStep = previous.directory;
    let restoredDirectory: WardReviewDirectory | undefined;
    if (directoryStep) {
      if (!directory || directoryStep.expectedRevision !== directory.revision)
        throw new Error(
          t`The contact list changed in another browser. This change can no longer be undone.`,
        );
      restoredDirectory = await persistDirectory({
        ...directoryStep.before,
        revision: directoryStep.expectedRevision,
      });
    }
    if (previous.drafts.length)
      setReviews((current) => {
        const restored = { ...current };
        for (const { month, workbook, draft } of previous.drafts) {
          const review = current[month];
          if (review?.workbook === workbook) restored[month] = { ...review, draft };
        }
        return restored;
      });
    setHistory((past) => {
      const remaining = past.slice(0, -1);
      if (restoredDirectory && directoryStep) {
        // Only carry the new revision across consecutive writes from this undo history.
        const index = remaining.findLastIndex((entry) => !!entry.directory);
        const step = remaining[index]?.directory;
        if (step?.expectedRevision === directoryStep.before.revision)
          remaining[index] = {
            ...remaining[index]!,
            directory: { ...step, expectedRevision: restoredDirectory.revision },
          };
      }
      return remaining;
    });
    setActiveId(undefined);
    setError("");
  }

  function locate(cell: ReviewCell, issueId?: string) {
    updateView({
      sheetIndex: cell.sheetIndex,
      focus: { ...cell, request: (focus?.request ?? 0) + 1 },
      ...(issueId && { activeId: issueId }),
    });
  }

  function sheetName(index: number) {
    return (
      workbook?.sheets.find((sheet) => sheet.source?.native?.index === index)?.name ?? t`Worksheet`
    );
  }

  async function openWorkbook(file: File, uploadMonth: string) {
    if (directoryWrite.current || busy) return;
    setError("");
    setOpeningWorkbook(true);
    try {
      if (!file.name.toLowerCase().endsWith(".xlsx"))
        throw new Error(t`Choose an Excel .xlsx file.`);
      const imported = importWardXlsx(new Uint8Array(await file.arrayBuffer()), file.name);
      setReviews((previous) => ({
        ...previous,
        [uploadMonth]: { workbook: imported, draft: emptyDraft() },
      }));
      setHistory((past) =>
        past.flatMap((step) => {
          const drafts = step.drafts.filter(({ month }) => month !== uploadMonth);
          return step.directory || drafts.length ? [{ ...step, drafts }] : [];
        }),
      );
      setViews((previous) => ({ ...previous, [uploadMonth]: {} }));
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : t`Could not open the workbook.`);
    } finally {
      setOpeningWorkbook(false);
    }
  }

  async function persistDirectory(next: WardReviewDirectory) {
    if (useShared) throw new Error(t`Edit official records in the shared doctor directory.`);
    if (!directory || directoryWrite.current || busy)
      throw new Error(t`Wait for the current change to finish.`);
    if (next.revision !== directory.revision)
      throw new Error(t`The contact list changed. Open the editor again before saving.`);
    directoryWrite.current = true;
    try {
      return await directoryState.persist({ ...next, primaryKey: directory.primaryKey });
    } finally {
      directoryWrite.current = false;
    }
  }

  async function saveDirectory(next: WardReviewDirectory, rename?: DoctorKeyChange) {
    if (!directory) return;
    const kept = new Set(next.attributes.map(({ id }) => id));
    const removed = new Set(directory.attributes.flatMap(({ id }) => (kept.has(id) ? [] : [id])));
    const edits = new Map<string, ReviewDraft>();
    if (removed.size || rename) {
      for (const [reviewMonth, { draft }] of Object.entries(reviews)) {
        const edited = updateDirectoryReferences(draft, removed, rename);
        if (edited !== draft) edits.set(reviewMonth, edited);
      }
      next = {
        ...next,
        attributeValues: next.attributeValues
          .filter(({ attributeId }) => !removed.has(attributeId))
          .map((entry) =>
            rename && entry.corpId === rename.from ? { ...entry, corpId: rename.to } : entry,
          ),
      };
    }
    if (!edits.size && JSON.stringify(next) === JSON.stringify(directory)) return;
    const saved = await persistDirectory(next);
    applyDrafts(edits, { before: directory, expectedRevision: saved.revision });
  }

  async function saveContactValue(corpId: string, attributeId: string, input: string) {
    if (!directory?.doctors.some((doctor) => doctor.corpId === corpId))
      throw new Error(t`This doctor is unavailable.`);
    if (directoryWrite.current || busy) throw new Error(t`Wait for the current change to finish.`);
    const attribute = directory.attributes.find(({ id }) => id === attributeId);
    if (!attribute) throw new Error(t`This attribute is unavailable.`);
    if (useShared && approved.has(corpId)) throw new Error(t`Approved leave is read-only.`);
    const valueMonth = attribute.period === "monthly" ? directoryMonth : undefined;
    if (attribute.period === "monthly" && (!valueMonth || !reviews[valueMonth]))
      throw new Error(t`Upload the Ward Assignment for this month first.`);
    const targets = directoryAttributes.targets.get(doctorAttributeKey(corpId, attributeId)) ?? [];
    const value = comparableReviewValue(attribute, input, valueMonth ?? month);
    if (
      value === null ||
      targets.some(
        (target) => comparableReviewValue(attribute, value, target.month, target.date1904) === null,
      )
    )
      throw new Error(t`Enter a valid value for ${attribute.label}.`);

    if (targets.length) {
      applyDrafts(editWorkbookAttributes(reviews, targets, value, corpId, attributeId));
      return;
    }
    const existing = directory.attributeValues.find(
      (entry) =>
        entry.corpId === corpId && entry.attributeId === attributeId && entry.month === valueMonth,
    );
    if (existing?.value === value) return;
    if (!existing && !value && !directoryAttributes.values.get(corpId)?.get(attributeId)?.length)
      return;
    const attributeValues = directory.attributeValues.filter((entry) => entry !== existing);
    attributeValues.push({ corpId, attributeId, month: valueMonth, value });
    const saved = await persistDirectory({ ...directory, attributeValues });
    applyDrafts(new Map(), { before: directory, expectedRevision: saved.revision });
  }

  function reviewNames(entries: readonly ReviewNameEntry[], decision: ReviewNameDecision) {
    const nameDecisions = new Map(draft.nameDecisions);
    for (const { cell } of entries) nameDecisions.set(reviewCellKey(cell), decision);
    apply({ ...draft, nameDecisions });
    setActiveId(undefined);
  }

  function editWorkbookName(cell: ReviewCell, input: string, mode: "name" | "full") {
    const key = reviewCellKey(cell);
    const editable = result?.editableNames.get(key);
    const name = input.trim();
    if (!editable || !name || !/\p{L}/u.test(name) || /^[=\d]+/u.test(name))
      return t`Enter a doctor name.`;
    const { raw, start, end }: ReviewEditableName = editable;
    const value = mode === "full" ? input : raw.slice(0, start) + name + raw.slice(end);
    if (value === raw) return;
    if (value.trim().length > 160) return t`Keep the name and its notes within 160 characters.`;
    const sheet = workbook?.sheets.find(({ source }) => source?.native?.index === cell.sheetIndex);
    const column = sheet?.source?.native?.columns[cell.column]?.key;
    if (!sheet || !column) return t`Could not edit this cell.`;
    const original = sheet.rows[cell.row]?.cells[column] ?? "";
    const nameDecisions = new Map(draft.nameDecisions);
    const names = indexReviewNames(directory?.doctors ?? []);
    const sameIdentityText =
      normalizeAssignmentName(names.parse(raw).name) ===
      normalizeAssignmentName(names.parse(value).name);
    const decision = nameDecisions.get(key);
    if (decision?.corpId && sameIdentityText)
      nameDecisions.set(key, { ...decision, replace: false });
    else nameDecisions.delete(key);
    const nameEdits = new Map(draft.nameEdits);
    if (value === original) nameEdits.delete(key);
    else nameEdits.set(key, { ...cell, value });
    apply({ ...draft, nameDecisions, nameEdits });
    setActiveId(undefined);
  }

  function reviewValues(issue: ValueIssue, entries: readonly ReviewValueEntry[], input: string) {
    const attribute = directory?.attributes.find(({ id }) => id === issue.attributeId);
    if (!attribute) return t`This attribute is unavailable.`;
    const date1904 = workbook?.sheets[0]?.source?.native?.calendarDate1904 === true;
    const value = comparableReviewValue(attribute, input, month, date1904);
    if (value === null) return t`Enter a valid value for ${attribute.label}.`;
    const attributeEdits = new Map(draft.attributeEdits);
    let changed = false;
    for (const entry of entries) {
      if (!entry.editable) continue;
      if (comparableReviewValue(attribute, entry.value, month, date1904) === value) continue;
      attributeEdits.set(reviewCellKey(entry.cell), {
        ...entry.cell,
        value,
        corpId: issue.corpId,
        attributeId: issue.attributeId,
      });
      changed = true;
    }
    if (!changed) return t`The selected cells already have this value.`;
    apply({ ...draft, attributeEdits });
    setActiveId(undefined);
  }

  function acknowledge(issue: ReviewIssue) {
    apply({
      ...draft,
      acknowledged: new Set([...draft.acknowledged, issueSignature(issue)]),
    });
    setActiveId(undefined);
  }

  function changeColumn(target: ColumnTarget, override?: ReviewColumnOverride) {
    const columnOverrides = draft.columnOverrides.filter(
      ({ sheetIndex, column }) => sheetIndex !== target.sheetIndex || column !== target.column,
    );
    if (override) columnOverrides.push(override);
    apply({ ...draft, columnOverrides });
    updateView({ columnTarget: undefined });
  }

  function download() {
    const source = workbook?.nativeWorkbook;
    if (!source || !patches.length) return;
    setError("");
    try {
      const bytes = exportReviewedWardXlsx(source.bytes, patches);
      downloadArtifactBytes(
        source.fileName.replace(/\.xlsx$/i, " - reviewed.xlsx"),
        workbookMime,
        bytes,
      );
      updateReview((review) => ({ ...review, downloaded: active?.signature }));
    } catch (reason) {
      setError(
        reason instanceof Error ? reason.message : t`Could not download the corrected workbook.`,
      );
    }
  }

  if (!directory) {
    return directoryState.error ? (
      <div className="flex items-center gap-2 p-6">
        <p className="text-destructive" role="alert">
          {directoryState.error}
        </p>
        <Button variant="ghost" size="sm" disabled={savingDirectory} onClick={directoryState.retry}>
          <Trans>Retry</Trans>
        </Button>
      </div>
    ) : (
      <p className="p-6" role="status">
        <Trans>Opening the contact list…</Trans>
      </p>
    );
  }
  if (showDirectory)
    return (
      <ReviewDirectory
        directory={directory}
        showOfficialDirectory={!!shared?.canDownload}
        approved={useShared ? approved : undefined}
        back={workbookPath + query}
        month={useShared ? month : directoryMonth}
        onMonthChange={(next) => setSearch(next ? { month: next } : {}, { replace: true })}
        hasWorkbook={!!reviews[directoryMonth]}
        values={directoryAttributes.values}
        workbookTargets={directoryAttributes.counts}
        onSave={saveDirectory}
        onSaveValue={saveContactValue}
        canUndo={history.length > 0}
        saving={savingDirectory || busy}
        onUndo={undo}
      />
    );

  return (
    <main className="flex h-full min-h-0 flex-col overflow-hidden bg-background">
      <header className="flex shrink-0 flex-wrap items-center gap-2 border-b border-border px-4 py-2.5">
        <h1 className="me-2 text-heading2 font-semibold">
          <Trans>Ward Assignment</Trans>
        </h1>
        <label
          htmlFor="ward-review-month"
          className="flex items-center gap-1.5 text-body-sm text-muted-foreground"
        >
          <Trans>Workbook month</Trans>
          <Input
            id="ward-review-month"
            type="month"
            size="sm"
            value={month}
            className="w-36"
            onChange={(event) => {
              if (monthFormat.test(event.target.value))
                setSearch({ month: event.target.value }, { replace: true });
            }}
          />
        </label>
        <div className="ms-auto flex flex-wrap items-center gap-2">
          <Link
            to={contactsPath + query}
            className={buttonVariants({ size: "sm", variant: "ghost" })}
          >
            <ContactRound aria-hidden="true" data-icon="inline-start" />
            <Trans>Doctor Contact List</Trans>
          </Link>
          <input
            ref={input}
            type="file"
            hidden
            accept=".xlsx"
            onChange={(event) => {
              const file = event.currentTarget.files?.[0];
              event.currentTarget.value = "";
              if (file && hasReviewHistory) setPendingFile({ file, month });
              else if (file) void openWorkbook(file, month);
            }}
          />
          <Button
            size="sm"
            disabled={busy || savingDirectory}
            variant={workbook || shared?.handoff ? "outline" : "default"}
            onClick={() => input.current?.click()}
          >
            <FileInput aria-hidden="true" data-icon="inline-start" />
            {busy ? (
              <Trans>Opening workbook…</Trans>
            ) : workbook ? (
              <Trans>Replace workbook</Trans>
            ) : (
              <Trans>Upload Ward Assignment</Trans>
            )}
          </Button>
          {patches.length > 0 && (
            <Button
              size="sm"
              variant={shared?.canPublish && useShared ? "outline" : "default"}
              disabled={busy || savingDirectory}
              onClick={download}
            >
              <Download aria-hidden="true" data-icon="inline-start" />
              <Trans>Download corrected Excel</Trans>
            </Button>
          )}
        </div>
      </header>
      {months[month]?.error && (
        <p className="border-b border-border px-4 py-2 text-body-sm text-muted-foreground">
          <Trans>Personal preview only. Shared records and approved leave are unavailable.</Trans>
        </p>
      )}
      {shared && useShared && (
        <WardExchange
          key={month}
          scope={scope}
          month={month}
          view={shared}
          workbook={workbook}
          analysis={result}
          patches={patches}
          ready={!busy && !savingDirectory && !!result?.assignments.length && !issues.length}
          onPublished={() =>
            updateReview((review) =>
              review.workbook === workbook ? { ...review, downloaded: active?.signature } : review,
            )
          }
        />
      )}
      {error && (
        <p role="alert" className="border-b border-border px-4 py-2 text-body-sm text-destructive">
          {error}
        </p>
      )}
      {workbook && result ? (
        <>
          <div className="flex shrink-0 flex-wrap items-center gap-x-4 gap-y-1 border-b border-border px-4 py-1.5 text-body-sm">
            <span className="me-auto max-w-2xl truncate font-medium" title={workbookName}>
              {workbookName}
            </span>
            {!directory.doctors.length ? (
              <Trans>Import the Doctor Contact List to check names.</Trans>
            ) : !hasDoctorRegion ? (
              <Trans>
                No doctor columns recognized. Right-click a column header to identify it.
              </Trans>
            ) : patches.length ? (
              <span role="status">
                <Trans>Changed cells: {patches.length}</Trans>
              </span>
            ) : !issues.length ? (
              <span role="status">
                <Trans>No corrections needed. Keep using the original workbook.</Trans>
              </span>
            ) : null}
            {history.length > 0 && (
              <Button
                variant="ghost"
                size="sm"
                disabled={busy || savingDirectory}
                onClick={() =>
                  void undo().catch((reason) =>
                    setError(
                      reason instanceof Error ? reason.message : t`Could not undo the change.`,
                    ),
                  )
                }
              >
                <Undo2 aria-hidden="true" data-icon="inline-start" />
                <Trans>Undo</Trans>
              </Button>
            )}
          </div>
          <div
            className="min-h-0 flex-1 overflow-auto md:grid md:grid-cols-[minmax(0,1fr)_22rem] md:overflow-hidden"
            inert={busy || savingDirectory}
          >
            <div className="flex h-[55vh] min-h-0 min-w-0 flex-col md:h-full">
              <ReviewWorksheet
                workbook={workbook}
                month={month}
                sheetIndex={sheetIndex}
                onSheetChange={(sheetIndex) => updateView({ sheetIndex, focus: undefined })}
                regions={result.regions}
                markers={markers}
                focus={focus}
                edits={patches}
                editableNames={result.editableNames}
                onNameEdit={editWorkbookName}
                onIssueClick={setActiveId}
                onColumnMenu={(sheetIndex, column) =>
                  updateView({ columnTarget: { sheetIndex, column } })
                }
              />
            </div>
            <ReviewIssues
              issues={issues}
              active={issues.find(({ id }) => id === activeId)}
              doctors={directory.doctors}
              primaryKeyLabel={directory.primaryKey.label}
              attributes={directory.attributes}
              sheetName={sheetName}
              onLocate={locate}
              onSelect={setActiveId}
              onName={reviewNames}
              onValue={reviewValues}
              onAcknowledge={acknowledge}
            />
          </div>
        </>
      ) : shared?.handoff && useShared ? null : (
        <section className="grid flex-1 place-content-center justify-items-start gap-2 p-6">
          <h2 className="text-heading3 font-semibold">
            <Trans>Check a completed workbook</Trans>
          </h2>
          <p className="max-w-md text-body-sm text-muted-foreground">
            <Trans>
              Upload the Excel file for the selected month to review doctor names and check for
              differences across worksheets.
            </Trans>
          </p>
          {!directory.doctors.length && (
            <Link
              to={contactsPath + query}
              className={buttonVariants({ variant: "link", className: "px-0" })}
            >
              <Trans>Set up the Doctor Contact List</Trans>
            </Link>
          )}
        </section>
      )}
      {columnTarget && result && (
        <ReviewColumnDialog
          key={`${columnTarget.sheetIndex}:${columnTarget.column}`}
          target={columnTarget}
          sheetName={sheetName(columnTarget.sheetIndex)}
          regions={result.regions}
          attributes={directory.attributes}
          current={draft.columnOverrides.find(
            ({ sheetIndex, column }) =>
              sheetIndex === columnTarget.sheetIndex && column === columnTarget.column,
          )}
          onClose={() => updateView({ columnTarget: undefined })}
          onApply={(override) => changeColumn(columnTarget, override)}
        />
      )}
      {pendingFile && (
        <AlertDialog
          open
          onOpenChange={(open) => {
            if (!open) setPendingFile(null);
          }}
        >
          <AlertDialogContent>
            <AlertDialogHeader>
              <AlertDialogTitle>
                <Trans>Replace the workbook?</Trans>
              </AlertDialogTitle>
              <AlertDialogDescription>
                <Trans>The current review and its confirmed changes will be cleared.</Trans>
              </AlertDialogDescription>
            </AlertDialogHeader>
            <AlertDialogFooter>
              <AlertDialogCancel>
                <Trans>Cancel</Trans>
              </AlertDialogCancel>
              <AlertDialogAction
                onClick={() => {
                  const { file, month } = pendingFile;
                  setPendingFile(null);
                  void openWorkbook(file, month);
                }}
              >
                <Trans>Replace workbook</Trans>
              </AlertDialogAction>
            </AlertDialogFooter>
          </AlertDialogContent>
        </AlertDialog>
      )}
    </main>
  );
}

function ReviewColumnDialog({
  target,
  sheetName,
  regions,
  attributes,
  current,
  onClose,
  onApply,
}: {
  target: ColumnTarget;
  sheetName: string;
  regions: readonly ReviewRegion[];
  attributes: readonly ReviewAttribute[];
  current?: ReviewColumnOverride;
  onClose: () => void;
  onApply: (override?: ReviewColumnOverride) => void;
}) {
  const { t } = useLingui();
  const [type, setType] = useState(
    current?.kind === "attribute" ? `attribute:${current.attributeId}` : (current?.kind ?? "auto"),
  );
  const [doctorColumn, setDoctorColumn] = useState(
    current?.kind === "attribute" && current.doctorColumn !== undefined
      ? String(current.doctorColumn)
      : "",
  );
  const people = [
    ...new Set(
      regions
        .filter(({ sheetIndex, kind }) => sheetIndex === target.sheetIndex && kind === "doctor")
        .map(({ startColumn }) => startColumn),
    ),
  ].filter((column) => column !== target.column);
  const property = type.startsWith("attribute:") ? type.slice("attribute:".length) : undefined;
  const columnName = excelColumnName(target.column);
  return (
    <Dialog
      open
      onOpenChange={(open) => {
        if (!open) onClose();
      }}
    >
      <DialogContent>
        <DialogTitle>
          <Trans>
            Review column {columnName} in {sheetName}
          </Trans>
        </DialogTitle>
        <form
          className="grid gap-3"
          onSubmit={(event) => {
            event.preventDefault();
            if (type === "doctor" || type === "text") onApply({ ...target, kind: type });
            else if (property)
              onApply({
                ...target,
                kind: "attribute",
                attributeId: property,
                ...(doctorColumn && { doctorColumn: Number(doctorColumn) }),
              });
            else onApply();
          }}
        >
          <Field>
            <FieldLabel htmlFor="review-column-type">
              <Trans>Column contains</Trans>
            </FieldLabel>
            <OptionSelect
              id="review-column-type"
              value={type}
              onValueChange={setType}
              options={[
                { value: "auto", label: t`Detect automatically` },
                { value: "doctor", label: t`Doctor names` },
                { value: "text", label: t`Ordinary worksheet text` },
                ...attributes
                  .filter(({ onWorksheet }) => onWorksheet)
                  .map(({ id, label }) => ({ value: `attribute:${id}`, label })),
              ]}
            />
          </Field>
          {property && (
            <Field>
              <FieldLabel htmlFor="review-column-owner">
                <Trans>Applies to doctors in</Trans>
              </FieldLabel>
              <OptionSelect
                id="review-column-owner"
                value={doctorColumn || "auto"}
                onValueChange={(value) => setDoctorColumn(value === "auto" ? "" : value)}
                options={[
                  { value: "auto", label: t`Detect automatically` },
                  ...people.map((column) => ({
                    value: String(column),
                    label: t`Column ${excelColumnName(column)}`,
                  })),
                ]}
              />
            </Field>
          )}
          <p className="text-caption text-muted-foreground">
            <Trans>Applies to this workbook only.</Trans>
          </p>
          <div className="flex justify-end gap-2">
            <Button type="button" variant="outline" onClick={onClose}>
              <Trans>Cancel</Trans>
            </Button>
            <Button type="submit">
              <Trans>Apply and recheck</Trans>
            </Button>
          </div>
        </form>
      </DialogContent>
    </Dialog>
  );
}
