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
  Input,
} from "@rakazo/ui-web";
import { useQuery } from "@tanstack/react-query";
import { Download, FileInput, Paperclip } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { Link, useMatch, useNavigate, useSearchParams } from "react-router-dom";
import { useSpaceQueries } from "../../lib/query/query";
import { DoctorContactListPage } from "./DoctorContactListPage";
import { DEMO_MONTH } from "./demo-data";
import type { WardDemo, WardMonth } from "./model";
import { getWardMonth, replaceWardMonth } from "./model";
import { WardGridPage } from "./WardGridPage";
import { WardAgentHandoff } from "./ward-agent-handoff";
import type { WardSnapshot } from "./ward-store";
import { loadWardSnapshot, saveWardSnapshot } from "./ward-store";
import { exportWardXlsx, importWardXlsx } from "./ward-xlsx";

const workbookPath = "/app/ward-assignment";
const contactsPath = `${workbookPath}/roster`;
const monthFormat = /^20\d{2}-(0[1-9]|1[0-2])$/;
const historyLimit = 24;
const workbookPreview = "workbook";
const localHosts = new Set(["127.0.0.1", "localhost", "[::1]"]);

export function WardAssignmentDemoPage() {
  const account = useQuery(useSpaceQueries().me.queryOptions());
  const [search] = useSearchParams();
  const preview =
    import.meta.env.DEV &&
    localHosts.has(window.location.hostname) &&
    search.get("preview") === workbookPreview;
  if (account.isError)
    return (
      <p className="p-6" role="alert">
        Could not open this workspace.
      </p>
    );
  if (!account.data)
    return (
      <p className="p-6" role="status">
        Opening Ward Assignment…
      </p>
    );
  const scope = JSON.stringify([
    account.data.userId,
    account.data.spaceId,
    ...(preview ? ["local-workbook-preview"] : []),
  ]);
  return <WardWorkbook key={scope} scope={scope} preview={preview} />;
}

function WardWorkbook({ scope, preview }: { scope: string; preview: boolean }) {
  const [search, setSearch] = useSearchParams();
  const contacts = useMatch(contactsPath);
  const navigate = useNavigate();
  const selectedMonth = search.get("month");
  const now = new Date();
  const defaultMonth = import.meta.env.DEV
    ? DEMO_MONTH
    : `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
  const month = selectedMonth && monthFormat.test(selectedMonth) ? selectedMonth : defaultMonth;
  const [snapshot, setSnapshot] = useState<WardSnapshot | null>(null);
  const [storageError, setStorageError] = useState<string | null>(null);
  const [fileError, setFileError] = useState<string | null>(null);
  const [fileBusy, setFileBusy] = useState(false);
  const [pendingImport, setPendingImport] = useState<{ month: string; workbook: WardMonth } | null>(
    null,
  );
  const [handoffFile, setHandoffFile] = useState<File | null>(null);
  const filePicker = useRef<HTMLInputElement>(null);
  const latest = useRef<WardSnapshot | null>(null);
  const history = useRef<{ undo: WardDemo[]; redo: WardDemo[] }>({ undo: [], redo: [] });
  const writes = useRef<Promise<void> | null>(null);
  const savedRevision = useRef(0);
  const writeFailed = useRef(false);

  useEffect(() => {
    let current = true;
    void loadWardSnapshot(scope).then(
      (saved) => {
        if (current) {
          latest.current = saved;
          savedRevision.current = saved.revision;
          setSnapshot(saved);
        }
      },
      () => {
        if (current) setStorageError("Could not open the local workbook. Reload to try again.");
      },
    );
    return () => {
      current = false;
    };
  }, [scope]);

  useEffect(() => {
    function confirmUnsavedChanges(event: BeforeUnloadEvent) {
      if ((latest.current?.revision ?? 0) <= savedRevision.current) return;
      event.preventDefault();
      event.returnValue = "";
    }
    window.addEventListener("beforeunload", confirmUnsavedChanges);
    return () => window.removeEventListener("beforeunload", confirmUnsavedChanges);
  }, []);

  function persist(workbook: WardDemo) {
    const current = latest.current;
    if (!current) return;
    const next = { revision: current.revision + 1, workbook };
    latest.current = next;
    setSnapshot(next);
    if (writes.current) return;
    writes.current = (async () => {
      try {
        // Save the newest state when the previous transaction finishes.
        for (
          let pending = latest.current;
          pending && pending.revision > savedRevision.current;
          pending = latest.current
        ) {
          await saveWardSnapshot(scope, savedRevision.current, pending);
          savedRevision.current = pending.revision;
        }
      } catch (error) {
        writeFailed.current = true;
        setStorageError(
          error instanceof Error ? error.message : "The workbook could not be saved.",
        );
      } finally {
        writes.current = null;
      }
    })();
  }

  function changeWorkbook(workbook: WardDemo) {
    const current = latest.current;
    if (writeFailed.current || !current || current.workbook === workbook) return;
    history.current.undo.push(current.workbook);
    if (history.current.undo.length > historyLimit) history.current.undo.shift();
    history.current.redo.length = 0;
    persist(workbook);
  }

  function restoreWorkbook(direction: "undo" | "redo") {
    const current = latest.current;
    if (writeFailed.current || !current) return;
    const previous = history.current[direction].pop();
    if (!previous) return;
    history.current[direction === "undo" ? "redo" : "undo"].push(current.workbook);
    persist(previous);
  }

  function chooseMonth(value: string) {
    if (monthFormat.test(value)) setSearch(makeQuery(value), { replace: true });
  }

  function makeQuery(value: string) {
    return new URLSearchParams({
      month: value,
      ...(preview ? { preview: workbookPreview } : {}),
    });
  }

  function openPreview(workbook: WardDemo) {
    const current = latest.current;
    if (writeFailed.current || !current) return;
    if (current.revision) changeWorkbook(workbook);
    else persist(workbook);
    const nextMonth = Object.hasOwn(workbook.months, month)
      ? month
      : (Object.keys(workbook.months)[0] ?? month);
    if (contacts) void navigate(`${workbookPath}?${makeQuery(nextMonth)}`, { replace: true });
    else if (nextMonth !== month) chooseMonth(nextMonth);
  }

  async function openExcel(file: File, targetMonth: string) {
    if (writeFailed.current) return;
    setFileError(null);
    setFileBusy(true);
    try {
      const buffer = await file.arrayBuffer();
      const workbook = importWardXlsx(new Uint8Array(buffer), file.name);
      const saved = latest.current;
      const currentMonth = saved?.workbook.months[targetMonth];
      if (!saved) return;
      if (currentMonth && !currentMonth.hasOnlyPlannedLeave) {
        setPendingImport({ month: targetMonth, workbook });
      } else {
        changeWorkbook(
          replaceWardMonth(saved.workbook, targetMonth, {
            ...workbook,
            plannedLeave: currentMonth?.plannedLeave ?? {},
          }),
        );
      }
    } catch (error) {
      setFileError(error instanceof Error ? error.message : "Could not open this Excel workbook.");
    } finally {
      setFileBusy(false);
    }
  }

  function replaceImportedWorkbook() {
    const current = latest.current;
    if (!pendingImport || !current) return;
    const oldMonth = getWardMonth(current.workbook, pendingImport.month);
    changeWorkbook(
      replaceWardMonth(current.workbook, pendingImport.month, {
        ...pendingImport.workbook,
        plannedLeave: oldMonth.plannedLeave,
      }),
    );
    setPendingImport(null);
  }

  async function exportExcel(forAgent: boolean) {
    const current = latest.current;
    if (!current || (forAgent && writeFailed.current)) return;
    setFileError(null);
    setFileBusy(true);
    try {
      const workbook = getWardMonth(current.workbook, month);
      let contacts: string[][] | undefined;
      if (forAgent) {
        const { prepareWardAgentXlsx, wardAgentContactListCells } = await import(
          "./ward-agent-export"
        );
        await writes.current;
        if (writeFailed.current) throw new Error("Save the workbook before sending it to Agent.");
        contacts = wardAgentContactListCells(prepareWardAgentXlsx(current.workbook, month));
      }
      const bytes = exportWardXlsx(workbook, month, current.workbook.doctors, contacts);
      const suffix = writeFailed.current ? " recovery" : "";
      const file = new File(
        [new Uint8Array(bytes)],
        `Ward Assignment ${month} r${current.revision}${suffix}.xlsx`,
        {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        },
      );
      if (forAgent) setHandoffFile(file);
      else {
        const url = URL.createObjectURL(file);
        const anchor = document.createElement("a");
        anchor.href = url;
        anchor.download = file.name;
        anchor.click();
        window.setTimeout(() => URL.revokeObjectURL(url), 1_000);
      }
    } catch (error) {
      setFileError(
        error instanceof Error ? error.message : "Could not export this Excel workbook.",
      );
    } finally {
      setFileBusy(false);
    }
  }

  if (storageError && !snapshot)
    return (
      <p className="p-6 text-destructive" role="alert">
        {storageError}
      </p>
    );
  if (!snapshot)
    return (
      <p className="p-6" role="status">
        Opening Ward Assignment…
      </p>
    );
  const monthQuery = `?${makeQuery(month)}`;
  const demoHref = `${workbookPath}?month=${encodeURIComponent(month)}`;
  if (preview && snapshot.revision === 0)
    return <LocalWorkbookPicker demoHref={demoHref} onOpen={openPreview} />;

  const content = contacts ? (
    <DoctorContactListPage
      state={snapshot.workbook}
      month={month}
      onMonthChange={chooseMonth}
      onChange={changeWorkbook}
      onBack={() => void navigate(`${workbookPath}${monthQuery}`)}
    />
  ) : (
    <WardGridPage
      state={snapshot.workbook}
      month={month}
      onMonthChange={chooseMonth}
      onChange={changeWorkbook}
      contactsHref={`${contactsPath}${monthQuery}`}
      canUndo={!storageError && history.current.undo.length > 0}
      canRedo={!storageError && history.current.redo.length > 0}
      onUndo={() => restoreWorkbook("undo")}
      onRedo={() => restoreWorkbook("redo")}
      workbookActions={
        <>
          <input
            ref={filePicker}
            type="file"
            hidden
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            onChange={(event) => {
              const file = event.currentTarget.files?.[0];
              event.currentTarget.value = "";
              if (file) void openExcel(file, month);
            }}
          />
          <Button
            size="sm"
            variant="outline"
            disabled={fileBusy || !!storageError}
            onClick={() => filePicker.current?.click()}
          >
            <FileInput aria-hidden="true" data-icon="inline-start" />
            <Trans>Import Excel</Trans>
          </Button>
          {snapshot.workbook.months[month]?.nativeWorkbook && (
            <>
              <Button
                size="sm"
                variant="outline"
                disabled={fileBusy || !!storageError}
                onClick={() => void exportExcel(false)}
              >
                <Download aria-hidden="true" data-icon="inline-start" />
                <Trans>Download Excel</Trans>
              </Button>
              <Button
                size="sm"
                variant="ghost"
                disabled={fileBusy || !!storageError}
                onClick={() => void exportExcel(true)}
              >
                <Paperclip aria-hidden="true" data-icon="inline-start" />
                <Trans>Attach to Agent draft</Trans>
              </Button>
            </>
          )}
        </>
      }
    />
  );
  return (
    <div className="flex h-full min-h-0 flex-col">
      {preview && !snapshot.workbook.months[month]?.nativeWorkbook && (
        <LocalWorkbookPicker demoHref={demoHref} onOpen={openPreview} compact />
      )}
      {fileError && (
        <p className="border-b border-border px-3 py-2 text-body-sm text-destructive" role="alert">
          {fileError}
        </p>
      )}
      {storageError && (
        <div className="flex shrink-0 items-center justify-between gap-2 border-b border-border px-3 py-2">
          <p className="text-body-sm text-destructive" role="alert">
            {storageError}
          </p>
          <div className="flex shrink-0 gap-2">
            {snapshot.workbook.months[month]?.nativeWorkbook && (
              <Button
                variant="outline"
                size="sm"
                disabled={fileBusy}
                onClick={() => void exportExcel(false)}
              >
                <Trans>Download recovery copy</Trans>
              </Button>
            )}
            <Button variant="outline" size="sm" onClick={() => window.location.reload()}>
              <Trans>Reload</Trans>
            </Button>
          </div>
        </div>
      )}
      <div className="min-h-0 flex-1">{content}</div>
      <AlertDialog open={!!pendingImport} onOpenChange={(open) => !open && setPendingImport(null)}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>
              <Trans>Replace this month's workbook?</Trans>
            </AlertDialogTitle>
            <AlertDialogDescription>
              <Trans>
                Replace the worksheets for {pendingImport?.month}. The contacts and saved leave for
                this month are kept.
              </Trans>
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>
              <Trans>Cancel</Trans>
            </AlertDialogCancel>
            <AlertDialogAction onClick={replaceImportedWorkbook}>
              <Trans>Replace workbook</Trans>
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
      <WardAgentHandoff file={handoffFile} onClose={() => setHandoffFile(null)} />
    </div>
  );
}

function LocalWorkbookPicker({
  demoHref,
  onOpen,
  compact = false,
}: {
  demoHref: string;
  onOpen: (workbook: WardDemo) => void;
  compact?: boolean;
}) {
  const { t } = useLingui();
  const fileInput = useRef<HTMLInputElement>(null);
  const [opening, setOpening] = useState(false);
  const [error, setError] = useState<string | null>(null);

  async function openFile(file: File) {
    setError(null);
    if (!file.name.toLowerCase().endsWith(".json") || file.size > 5 * 1024 * 1024) {
      setError(t`Choose a Ward Assignment preview JSON file under 5 MB.`);
      return;
    }
    setOpening(true);
    try {
      const { parseLocalWardPreview } = await import("./local-ward-preview");
      onOpen(parseLocalWardPreview(await file.text()));
    } catch {
      setError(t`Could not open this Ward Assignment preview file.`);
    } finally {
      setOpening(false);
    }
  }

  return (
    <section
      className={
        compact
          ? "flex shrink-0 flex-wrap items-center gap-2 border-b border-border px-3 py-1"
          : "flex h-full flex-col items-center justify-center gap-3 p-6"
      }
      aria-label={t`Local workbook preview`}
    >
      <Input
        ref={fileInput}
        type="file"
        accept=".json,application/json"
        aria-label={t`Workbook preview file`}
        className="sr-only"
        tabIndex={-1}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file) void openFile(file);
        }}
      />
      <Button
        size={compact ? "xs" : "default"}
        variant={compact ? "outline" : "default"}
        disabled={opening}
        onClick={() => fileInput.current?.click()}
      >
        {opening ? <Trans>Opening workbook…</Trans> : <Trans>Open workbook preview</Trans>}
      </Button>
      <Button size={compact ? "xs" : "default"} variant="ghost" render={<Link to={demoHref} />}>
        <Trans>Back to demo</Trans>
      </Button>
      {error && (
        <p className="text-body-sm text-destructive" role="alert">
          {error}
        </p>
      )}
    </section>
  );
}
