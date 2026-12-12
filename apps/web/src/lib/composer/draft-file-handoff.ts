import { newClientId } from "@rakazo/core";

interface HandoffTarget {
  userId: string;
  spaceId: string;
  botId: string;
}

interface DraftFileHandoff extends HandoffTarget {
  token: string;
  file: File;
}

// Navigation stores only a token. The workbook stays in memory, like other unsent attachments.
let pending: DraftFileHandoff | undefined;

export function stageDraftFileHandoff(
  file: File,
  target: HandoffTarget,
): { draftFileHandoff: string } {
  const token = newClientId();
  pending = { ...target, token, file };
  return { draftFileHandoff: token };
}

export function openDraftFileHandoff(
  navigationState: unknown,
  target: HandoffTarget,
  attach: (files: readonly File[]) => boolean,
): boolean {
  const draft = pending;
  if (
    !draft ||
    typeof navigationState !== "object" ||
    navigationState === null ||
    !("draftFileHandoff" in navigationState) ||
    navigationState.draftFileHandoff !== draft.token ||
    target.userId !== draft.userId ||
    target.spaceId !== draft.spaceId ||
    target.botId !== draft.botId ||
    !attach([draft.file])
  )
    return false;
  if (pending === draft) pending = undefined;
  return true;
}
