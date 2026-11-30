/** Dry-run previews for move_message and delete_message (QA 2026-11-30). */
import type { MessageActionPlan } from "./imap-service.js";
import { formatMessageRows } from "./message-rows.js";

/**
 * The dry-run result for one message, from previewMessageAction's plan.
 * `folder` is where the caller named the UID (All Mail, Starred or a real
 * folder); `notes` are the same notes the live result prints (label source,
 * counterpart copy), one per line.
 */
export function formatMessageActionPreview(
  plan: MessageActionPlan,
  action: "move" | "trash" | "permanent",
  folder: string,
  self: string,
  notes: string[] = [],
): string {
  const uid = plan.row.uid;
  const where = plan.viewCopy ? `UID ${uid} in ${folder}` : `UID ${uid}`;
  let head: string;
  if (plan.already && plan.viewCopy) {
    head = `[Dry-run] Nothing to do: ${where} is already in ${plan.viewCopy.folder} (UID ${plan.viewCopy.uid}).`;
  } else if (plan.already) {
    head = `[Dry-run] Nothing to do: UID ${uid} is already in ${folder}. To remove it for good, use permanent: true with confirm: true; that can't be undone.`;
  } else if (plan.folderless) {
    const removed = action === "permanent" ? " and removed there (can't be undone)" : "";
    head = `[Dry-run] UID ${uid} in ${folder} is in no folder; it would be filed into ${plan.target}${removed}:`;
  } else {
    const source = plan.viewCopy
      ? `${where} from its real folder ${plan.viewCopy.folder} (UID ${plan.viewCopy.uid})`
      : `${where} from ${plan.from}`;
    head =
      action === "permanent"
        ? `[Dry-run] Would permanently delete ${source} (${plan.viaTrash ? `moved to ${plan.target}, then removed there; ` : ""}can't be undone):`
        : `[Dry-run] Would move ${source} to ${plan.target}:`;
  }
  const lines = [head, `  ${formatMessageRows([plan.row], self)}`, ...notes];
  return lines.join("\n");
}
