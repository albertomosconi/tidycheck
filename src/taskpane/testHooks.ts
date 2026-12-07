/* global window, Word */
/**
 * Hooks used by the end-to-end test harness (scripts/e2e) through the WebView2 DevTools protocol.
 * They only expose what the UI can already do; nothing here is reachable from the document.
 */
import { normText } from "../core/text";
import { Capabilities } from "../word/capabilities";
import { LinterController } from "./controller";

export interface TestHooks {
  runCheck(): Promise<unknown>;
  navigate(issueId: string): Promise<unknown>;
  /** Issues of the last check as {rule, text} signatures (same format as test/docs/expected.json). */
  signatures(): { rule: string; text: string }[];
  /** Text of the current selection in Word (to verify navigation). */
  selectionText(): Promise<string>;
  /** Inserts a paragraph at the start of the body (to test navigation after edits). */
  insertParagraphAtStart(text: string): Promise<void>;
  appendToParagraph(index: number, text: string): Promise<void>;
  deleteParagraph(index: number): Promise<void>;
  /** Pretends a capability is (not) available, e.g. to test navigation without uniqueLocalId. */
  setCaps(patch: Partial<Capabilities>): void;
  state(): unknown;
  controller: LinterController;
}

declare global {
  interface Window {
    __thesisLinter?: TestHooks;
  }
}

async function withParagraph(index: number, fn: (p: Word.Paragraph) => void): Promise<void> {
  await Word.run(async (context) => {
    const ps = context.document.body.paragraphs;
    ps.load("items");
    await context.sync();
    fn(ps.items[index]);
    await context.sync();
  });
}

export function installTestHooks(controller: LinterController): void {
  window.__thesisLinter = {
    controller,
    runCheck: () => controller.runCheck(),
    navigate: (id) => controller.navigate(id),
    signatures: () =>
      (controller.getState().result?.issues ?? []).map((i) => ({
        rule: i.ruleId,
        text: normText(i.target.text).slice(0, 30),
      })),
    selectionText: () =>
      Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.load("text");
        await context.sync();
        return sel.text;
      }),
    insertParagraphAtStart: (text) =>
      Word.run(async (context) => {
        const p = context.document.body.insertParagraph(text, "Start");
        p.styleBuiltIn = "Normal";
        await context.sync();
      }),
    appendToParagraph: (index, text) => withParagraph(index, (p) => void p.insertText(text, "End")),
    deleteParagraph: (index) => withParagraph(index, (p) => p.delete()),
    setCaps: (patch) => Object.assign(controller.getState().caps, patch),
    state: () => controller.getState(),
  };
}
