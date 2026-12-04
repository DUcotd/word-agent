import type { DocumentSnapshot, VerificationResult } from "@word-agent/protocol";
import { t } from "../i18n/index.js";
import { OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";

export interface CapturedSelection {
  id: string;
  range: Word.Range;
  text: string;
  paragraphText: string;
}

export interface SelectionTarget extends CapturedSelection {
  anchorId: string;
}

const insideParagraph = new Set<string>(["Equal", "Inside", "InsideStart", "InsideEnd"]);
export const paragraphBreak = /[\r\n\u0007\u000b\u000c]/u;

/** Bind the actual Word range before a model request or a document read can yield to the user. */
export async function captureSelection(): Promise<CapturedSelection | null> {
  if (!Office.context.requirements.isSetSupported("WordApi", "1.3")) return null;
  return runInWord(async (context) => {
    const range = context.document.getSelection();
    const paragraphs = range.paragraphs;
    range.load("text");
    paragraphs.load("items/text");
    await context.sync();
    if (!range.text.trim() || paragraphBreak.test(range.text) || paragraphs.items.length !== 1) return null;

    const paragraph = paragraphs.items[0]!;
    const relation = range.compareLocationWith(paragraph.getRange("Content"));
    const table = range.parentTableOrNullObject;
    const parentControl = range.parentContentControlOrNullObject;
    const controls = range.contentControls;
    table.load("isNullObject");
    parentControl.load("isNullObject");
    controls.load("items");
    const fields = Office.context.requirements.isSetSupported("WordApi", "1.4") ? range.fields : null;
    fields?.load("items");
    await context.sync();
    if (!insideParagraph.has(relation.value) || !table.isNullObject || !parentControl.isNullObject || controls.items.length || fields?.items.length) {
      return null;
    }

    range.track();
    await context.sync();
    return { id: crypto.randomUUID(), range, text: range.text, paragraphText: paragraph.text };
  });
}

/** Resolve the range to the actual body paragraph, even when other paragraphs have identical text. */
export async function identifySelection(selection: CapturedSelection, snapshot: DocumentSnapshot): Promise<SelectionTarget | null> {
  const candidates = snapshot.nodes.filter((node) => /^p_\d+$/.test(node.anchorId) && node.text === selection.paragraphText);
  if (candidates.length === 0) return null;
  return Word.run(selection.range, async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    const selected = context.document.getSelection();
    selected.load("text");
    const unchanged = selection.range.compareLocationWith(selected);
    await context.sync();
    if (unchanged.value !== "Equal" || selected.text !== selection.text) return null;

    const checks = candidates.flatMap((candidate) => {
      const paragraph = paragraphs.items[Number(candidate.anchorId.slice(2))];
      if (!paragraph) return [];
      const relation = selection.range.compareLocationWith(paragraph.getRange("Content"));
      return [{ anchorId: candidate.anchorId, relation }];
    });
    await context.sync();
    const matching = checks.filter(({ relation }) => insideParagraph.has(relation.value));
    return matching.length === 1 ? { ...selection, anchorId: matching[0]!.anchorId } : null;
  });
}

export async function releaseSelection(selection: CapturedSelection): Promise<void> {
  await Word.run(selection.range, async (context) => {
    selection.range.untrack();
    await context.sync();
  }).catch(() => undefined);
}

export async function replaceBoundSelection(
  selection: SelectionTarget,
  text: string,
  dryRun: boolean,
): Promise<{ before: string; after: string; applied: number; writeUncertain?: boolean; verification?: VerificationResult }> {
  if (!text.trim() || paragraphBreak.test(text)) throw new OfficeCallError("InvalidArgument", t("chat.rewrite.invalid"));

  return Word.run(selection.range, async (context) => {
    const current = context.document.getSelection();
    current.load("text");
    const relation = selection.range.compareLocationWith(current);
    await context.sync();
    if (relation.value !== "Equal" || current.text !== selection.text) {
      throw new OfficeCallError("InvalidArgument", t("chat.rewrite.selectionChanged"));
    }
    if (dryRun || current.text === text) return { before: current.text, after: text, applied: 0 };

    let applied = 0;
    let after = "";
    let readError: string | undefined;
    try {
      const inserted = current.insertText(text, "Replace");
      await context.sync();
      applied = 1;
      inserted.load("text");
      await context.sync();
      after = inserted.text;
    } catch (error) {
      readError = (error as Error).message;
    }
    const passed = readError === undefined && after === text;
    return {
      before: selection.text,
      after,
      applied,
      writeUncertain: !passed,
      verification: {
        passed,
        level: "content",
        checks: [{ name: t("chat.rewrite.readback"), expected: text, actual: readError ?? after, passed }],
        warnings: [],
        rollbackRecommended: !passed,
      },
    };
  });
}
