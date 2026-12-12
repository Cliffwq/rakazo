import { Trans, useLingui } from "@lingui/react/macro";
import type { HospitalWardView } from "@rakazo/contracts";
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
} from "@rakazo/ui-web";
import { useQueryClient } from "@tanstack/react-query";
import { useState } from "react";
import { readFileAsBase64 } from "../../../lib/composer/pending-attachments";
import { decodeArtifactBase64, downloadArtifactBytes } from "../../../lib/pages/artifact-open";
import { useSave } from "../../../lib/query/query";
import type { WardMonth } from "../../ward-assignment/model";
import type { ReviewAnalysis, ReviewPatch } from "../../ward-assignment/review/review-types";
import { exportReviewedWardXlsx } from "../../ward-assignment/review/review-xlsx";
import { WardAgentHandoff } from "../../ward-assignment/ward-agent-handoff";
import { hospitalApi } from "../api";
import { contactWorkbook, workbookMime } from "./contact-workbook";
import { wardMonthKey } from "./use-ward-months";

type Destination = "contacts" | "workbook" | "agent";

function xlsx(bytes: Uint8Array, name: string) {
  return new File([new Uint8Array(bytes)], name, { type: workbookMime });
}

export function WardExchange({
  scope,
  month,
  view,
  workbook,
  analysis,
  patches,
  ready,
  onPublished,
}: {
  scope: string;
  month: string;
  view: HospitalWardView;
  workbook?: WardMonth;
  analysis?: ReviewAnalysis;
  patches: readonly ReviewPatch[];
  ready: boolean;
  onPublished: () => void;
}) {
  const { t } = useLingui();
  const client = useQueryClient();
  const key = wardMonthKey(scope, month);
  const [confirming, setConfirming] = useState(false);
  const [files, setFiles] = useState<readonly File[]>();
  const source = workbook?.nativeWorkbook;
  const contactName = `Doctor Contact List - ${month}.xlsx`;
  const { handoff } = view;
  const refresh = () => void client.invalidateQueries({ queryKey: key, exact: true });
  const publish = useSave<void, WardMonth>({
    rememberInput: false,
    stale: [key],
    saveScoped: async (_, _rpc, { isCurrent }) => {
      if (!workbook || !analysis || !source || !ready || !view.canPublish)
        throw new Error(t`Review the workbook before sharing.`);
      const filename = patches.length
        ? source.fileName.replace(/\.xlsx$/i, " - reviewed.xlsx")
        : source.fileName;
      const bytes = exportReviewedWardXlsx(source.bytes, patches);
      const contacts = contactWorkbook(month, view.doctors, workbook, analysis);
      if (Math.max(bytes.byteLength, contacts.byteLength) > 8 * 1024 * 1024)
        throw new Error(t`Each workbook must be 8 MB or smaller.`);
      const [workbook64, contacts64] = await Promise.all([
        readFileAsBase64(xlsx(bytes, filename)),
        readFileAsBase64(xlsx(contacts, contactName)),
      ]);
      if (!isCurrent()) throw new Error(t`Reopen the workbook in the original workspace.`);
      await hospitalApi("publish", {
        month,
        revision: view.revision,
        filename,
        workbook: workbook64,
        contacts: contacts64,
      });
      return workbook;
    },
    onSaved: (saved) => {
      if (saved === workbook) onPublished();
    },
    onFailed: refresh,
  });
  const retrieve = useSave({
    rememberInput: false,
    save: async (destination: Destination) => ({
      destination,
      ...(await hospitalApi("download", { month })),
    }),
    onSaved: ({ destination, filename, workbook, contacts }) => {
      if (destination === "agent") {
        setFiles([
          xlsx(decodeArtifactBase64(workbook), filename),
          xlsx(decodeArtifactBase64(contacts), contactName),
        ]);
      } else if (destination === "contacts")
        downloadArtifactBytes(contactName, workbookMime, decodeArtifactBase64(contacts));
      else downloadArtifactBytes(filename, workbookMime, decodeArtifactBase64(workbook));
    },
    onFailed: refresh,
  });
  const disabled = publish.pending || retrieve.pending;
  const error = publish.error ?? retrieve.error;
  if (!handoff && !(view.canPublish && source)) return null;
  return (
    <section
      aria-label={t`Monthly handoff`}
      className={
        !source
          ? "mx-auto flex w-full max-w-2xl flex-1 flex-wrap content-center items-center justify-center gap-2 overflow-auto px-4 py-6 text-body-sm"
          : handoff
            ? "flex shrink-0 flex-wrap items-center gap-2 border-b border-border px-4 py-2 text-body-sm"
            : "flex shrink-0 flex-wrap items-center gap-2 px-4 pt-2 text-body-sm"
      }
    >
      {handoff && (
        <>
          <span
            className={
              source ? "me-auto min-w-0 max-w-full truncate" : "mb-3 grid w-full gap-1 text-center"
            }
            title={handoff.filename}
          >
            <span className="text-muted-foreground">
              <Trans>Shared workbook</Trans>
            </span>{" "}
            <strong className={source ? "" : "break-words text-heading2"}>
              {handoff.filename}
            </strong>{" "}
            <time className="text-caption text-muted-foreground" dateTime={handoff.updatedAt}>
              {new Date(handoff.updatedAt).toLocaleString()}
            </time>
          </span>
          {handoff.stale ? (
            <span role="status" className="text-warning">
              <Trans>Monthly data changed. Review and share a new copy.</Trans>
            </span>
          ) : (
            view.canDownload && (
              <>
                <Button
                  variant="outline"
                  size="sm"
                  disabled={disabled}
                  onClick={() => retrieve.run("workbook")}
                >
                  <Trans>Download Ward Assignment</Trans>
                </Button>
                <Button
                  variant="outline"
                  size="sm"
                  disabled={disabled}
                  onClick={() => retrieve.run("contacts")}
                >
                  <Trans>Download Contact List</Trans>
                </Button>
                <Button
                  size="sm"
                  variant={source ? "outline" : "default"}
                  disabled={disabled}
                  onClick={() => retrieve.run("agent")}
                >
                  <Trans>Add shared files to Agent draft</Trans>
                </Button>
              </>
            )
          )}
        </>
      )}
      {view.canPublish && source && !handoff && (
        <span className="text-muted-foreground">
          <Trans>Shared files include the workbook and Doctor Contact List.</Trans>
        </span>
      )}
      {view.canPublish && source && (
        <Button
          size="sm"
          className="ms-auto"
          disabled={disabled || !ready}
          onClick={() => setConfirming(true)}
        >
          {publish.pending ? <Trans>Sharing…</Trans> : <Trans>Share with roster manager</Trans>}
        </Button>
      )}
      {error && (
        <p className="w-full text-destructive" role="alert">
          {error.message}
        </p>
      )}
      {files && <WardAgentHandoff files={files} onClose={() => setFiles(undefined)} />}
      <AlertDialog open={confirming} onOpenChange={setConfirming}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>
              <Trans>Share the {month} workbook and Doctor Contact List?</Trans>
            </AlertDialogTitle>
            <AlertDialogDescription>
              {handoff ? (
                <Trans>This replaces the previously shared files for {month}.</Trans>
              ) : (
                <Trans>
                  The roster manager will receive the complete workbook, doctor locations, monthly
                  eligibility and leave.
                </Trans>
              )}
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>
              <Trans>Cancel</Trans>
            </AlertDialogCancel>
            <AlertDialogAction
              disabled={!ready || disabled}
              onClick={() => {
                retrieve.reset();
                publish.run();
              }}
            >
              <Trans>Share files</Trans>
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </section>
  );
}
