/* global Word */
/**
 * Auto re-check: listens to paragraph added/changed/deleted events (WordApi 1.6) and calls
 * `onChange` once the document has been quiet for `delayMs`.
 */
import { Capabilities } from "./capabilities";

export class ChangeWatcher {
  private registered = false;
  private active = false;
  private timer: ReturnType<typeof setTimeout> | undefined;

  constructor(
    private caps: Capabilities,
    private onChange: () => void,
    private delayMs = 2000
  ) {}

  get supported(): boolean {
    return this.caps.paragraphEvents;
  }

  async setActive(active: boolean): Promise<void> {
    this.active = active;
    if (!active) {
      if (this.timer) clearTimeout(this.timer);
      return;
    }
    if (this.registered || !this.supported) return;
    // Handlers stay registered for the life of the task pane; `active` gates them.
    await Word.run(async (context) => {
      const handler = async () => this.poke();
      context.document.onParagraphAdded.add(handler);
      context.document.onParagraphChanged.add(handler);
      context.document.onParagraphDeleted.add(handler);
      await context.sync();
    });
    this.registered = true;
  }

  private poke(): void {
    if (!this.active) return;
    if (this.timer) clearTimeout(this.timer);
    this.timer = setTimeout(() => {
      this.timer = undefined;
      if (this.active) this.onChange();
    }, this.delayMs);
  }
}
