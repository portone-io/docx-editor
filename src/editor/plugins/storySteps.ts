import type { EditorState, Transaction } from "prosemirror-state";
import { Plugin, PluginKey } from "prosemirror-state";

/** Names one undo step of a side story by its identity */
export type StoryStep = Readonly<Record<never, never>>;

const storyStepsKey = new PluginKey<StoryStep | null>("storySteps");

/**
 * Puts a story's edit into the undo step named. A story stands on a document attribute, so the
 * history finds no range by which to join two edits of it, and joins what one composition did.
 */
export function inStoryStep(tr: Transaction, step: StoryStep): Transaction {
  return tr.setMeta(storyStepsKey, step).setMeta("composition", step);
}

/** The step the last edit in the history belongs to, and null where that edit was the body's */
export function openStoryStep(state: EditorState): StoryStep | null {
  return storyStepsKey.getState(state) ?? null;
}

function editsBody(tr: Transaction): boolean {
  return (
    tr.docChanged &&
    tr.getMeta(storyStepsKey) === undefined &&
    tr.getMeta("addToHistory") !== false
  );
}

/** Whether this edit of the body follows one of a story, whose step it has to stay out of */
export function endsStoryStep(tr: Transaction, state: EditorState): boolean {
  return openStoryStep(state) !== null && editsBody(tr);
}

/** Read off every transaction, since an application may apply one without dispatching it */
export function storySteps(): Plugin<StoryStep | null> {
  return new Plugin<StoryStep | null>({
    key: storyStepsKey,
    state: {
      init: () => null,
      apply(tr, open) {
        // What a plugin appends goes into the step of the edit it answers
        if (tr.getMeta("appendedTransaction")) return open;
        const step: StoryStep | undefined = tr.getMeta(storyStepsKey);
        return step ?? (editsBody(tr) ? null : open);
      },
    },
  });
}
