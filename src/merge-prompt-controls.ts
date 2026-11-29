import type { PromptInsertion, RequestMergeAnswer } from './merge-prompts';

export const mergePromptFields = `
  <details class="merge-options-group" id="merge-prompts">
    <summary>Prompts and bookmarks</summary>
    <label>Rule type <select id="merge-prompt-kind">
      <option value="FILLIN">Fill in</option>
      <option value="ASK">Ask</option>
      <option value="SET">Set bookmark</option>
      <option value="REF">Bookmark reference</option>
    </select></label>
    <label id="merge-prompt-bookmark-label" hidden>Bookmark name <input id="merge-prompt-bookmark" maxlength="40" spellcheck="false"></label>
    <div id="merge-prompt-question">
      <label>Prompt text <input id="merge-prompt-text" maxlength="500"></label>
      <label><input type="checkbox" id="merge-prompt-once"> Ask once per export</label>
      <label><input type="checkbox" id="merge-prompt-use-default"> Use a default answer</label>
    </div>
    <label id="merge-prompt-value-label" hidden><span>Default answer</span>
      <textarea id="merge-prompt-value" rows="2" maxlength="4000"></textarea>
    </label>
    <p id="merge-prompt-hint" class="dialog-hint"></p>
    <div class="merge-control"><button type="button" id="merge-prompt-insert">Insert prompt or bookmark</button></div>
  </details>`;

export const mergeAnswerDialog = `
  <dialog id="merge-answer-dialog" class="app-dialog" aria-labelledby="merge-answer-title">
    <form method="dialog">
      <h2 id="merge-answer-title">Answer mail merge prompt</h2>
      <p id="merge-answer-scope" class="dialog-hint"></p>
      <p id="merge-answer-question"></p>
      <label>Answer <textarea id="merge-answer-value" aria-describedby="merge-answer-question" rows="4" autofocus></textarea></label>
      <div class="dialog-actions">
        <button value="cancel">Cancel merge</button>
        <button value="continue" class="primary">Continue merge</button>
      </div>
    </form>
  </dialog>`;

export function bindMergePrompts(panel: HTMLDetailsElement, insert: (field: PromptInsertion) => void) {
  const kind = panel.querySelector<HTMLSelectElement>('#merge-prompt-kind')!;
  const bookmark = panel.querySelector<HTMLInputElement>('#merge-prompt-bookmark')!;
  const prompt = panel.querySelector<HTMLInputElement>('#merge-prompt-text')!;
  const once = panel.querySelector<HTMLInputElement>('#merge-prompt-once')!;
  const useDefault = panel.querySelector<HTMLInputElement>('#merge-prompt-use-default')!;
  const value = panel.querySelector<HTMLTextAreaElement>('#merge-prompt-value')!;
  const button = panel.querySelector<HTMLButtonElement>('#merge-prompt-insert')!;
  const valueLabel = panel.querySelector<HTMLElement>('#merge-prompt-value-label')!;
  const hint = panel.querySelector<HTMLElement>('#merge-prompt-hint')!;

  const instructions = {
    FILLIN: 'Insert the answer at this position during the merge.',
    ASK: 'Store the answer under a bookmark. Insert a reference to display it elsewhere.',
    SET: 'Assign text to a named bookmark. Insert a reference to display it elsewhere.',
    REF: 'Display the value from an earlier Ask or Set Bookmark field.',
  } as const;
  function update() {
    const prompting = kind.value === 'FILLIN' || kind.value === 'ASK';
    panel.querySelector<HTMLElement>('#merge-prompt-bookmark-label')!.hidden = kind.value === 'FILLIN';
    panel.querySelector<HTMLElement>('#merge-prompt-question')!.hidden = !prompting;
    valueLabel.hidden = kind.value === 'REF' || prompting && !useDefault.checked;
    valueLabel.querySelector('span')!.textContent = prompting ? 'Default answer' : 'Bookmark text';
    hint.textContent = instructions[kind.value as keyof typeof instructions];
  }
  kind.addEventListener('change', () => {
    value.value = '';
    update();
  });
  useDefault.addEventListener('change', update);
  button.addEventListener('click', () => {
    const name = bookmark.value.trim();
    const options = { prompt: prompt.value.trim(), once: once.checked, defaultText: useDefault.checked ? value.value : undefined };
    switch (kind.value) {
      case 'FILLIN': insert({ kind: 'FILLIN', ...options }); break;
      case 'ASK': insert({ kind: 'ASK', bookmark: name, ...options }); break;
      case 'SET': insert({ kind: 'SET', bookmark: name, text: value.value }); break;
      case 'REF': insert({ kind: 'REF', bookmark: name }); break;
    }
  });
  update();

  return {
    lock(locked: boolean) {
      for (const control of [kind, bookmark, prompt, once, useDefault, value, button]) control.disabled = locked;
    },
    reset() {
      panel.open = false;
      kind.value = 'FILLIN';
      bookmark.value = prompt.value = value.value = '';
      once.checked = useDefault.checked = false;
      update();
    },
  };
}

export function bindMergeAnswer(dialog: HTMLDialogElement): RequestMergeAnswer {
  const scope = dialog.querySelector<HTMLElement>('#merge-answer-scope')!;
  const question = dialog.querySelector<HTMLElement>('#merge-answer-question')!;
  const input = dialog.querySelector<HTMLTextAreaElement>('#merge-answer-value')!;
  return ({ prompt, once, defaultText, recipientLabel, recipientNumber }) => new Promise((resolve, reject) => {
    scope.textContent = once ? 'Applies to the whole export'
      : 'Recipient ' + recipientNumber + (recipientLabel ? ' · ' + recipientLabel : '');
    question.textContent = prompt;
    input.value = defaultText;
    dialog.returnValue = '';
    dialog.addEventListener('close', () => {
      const answer = input.value;
      input.value = '';
      if (dialog.returnValue === 'continue') resolve(answer);
      else reject(new DOMException('Merge canceled.', 'AbortError'));
    }, { once: true });
    dialog.showModal();
    input.select();
  });
}
