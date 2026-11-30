import { deliverEmail, type EmailDestination } from './merge-email';
import { emailRelayUrl, emailToken, type EmailDelivery, type EmailMessage } from './merge-email-contract';

export const emailMarkup = `
  <details class="merge-options-group" id="merge-email">
    <summary>Email merge</summary>
    <label>Email address column <select id="email-column"></select></label>
    <label>Subject <input id="email-subject" type="text" maxlength="500" placeholder="{{First name}} — your document"></label>
    <label>Message format <select id="email-format"><option value="html">HTML and plain text</option><option value="plain">Plain text</option></select></label>
    <label><input type="checkbox" id="email-attach"> Attach the personalized Word document</label>
    <p class="dialog-hint">Use {{Column name}} in the subject. Prepare a message for each filtered recipient.</p>
    <div class="merge-control"><button type="button" id="email-prepare">Prepare emails</button></div>
    <section id="email-delivery" hidden>
      <label>Prepared message <select id="email-review"></select></label>
      <pre id="email-body-preview" class="dialog-hint" aria-label="Email message preview"></pre>
      <label>Relay send endpoint <input id="email-relay" type="url" placeholder="http://127.0.0.1:12346/send" spellcheck="false"></label>
      <label>Relay access token <input id="email-token" type="password" autocomplete="off" maxlength="64"></label>
      <p id="email-progress" class="dialog-hint" role="status"></p>
      <div class="merge-control"><button type="button" id="email-send" class="primary">Send prepared emails</button></div>
    </section>
  </details>`;

export function bindEmailMerge(panel: HTMLDetailsElement, prepare: (options: EmailDestination) => void,
  run: (action: () => Promise<void>) => void) {
  const column = panel.querySelector<HTMLSelectElement>('#email-column')!;
  const subject = panel.querySelector<HTMLInputElement>('#email-subject')!;
  const format = panel.querySelector<HTMLSelectElement>('#email-format')!;
  const attachment = panel.querySelector<HTMLInputElement>('#email-attach')!;
  const prepareButton = panel.querySelector<HTMLButtonElement>('#email-prepare')!;
  const delivery = panel.querySelector<HTMLElement>('#email-delivery')!;
  const review = panel.querySelector<HTMLSelectElement>('#email-review')!;
  const preview = panel.querySelector<HTMLElement>('#email-body-preview')!;
  const endpoint = panel.querySelector<HTMLInputElement>('#email-relay')!;
  const token = panel.querySelector<HTMLInputElement>('#email-token')!;
  const progress = panel.querySelector<HTMLElement>('#email-progress')!;
  const send = panel.querySelector<HTMLButtonElement>('#email-send')!;
  let ready = false;
  let locked = false;
  let prepared: { messages: EmailMessage[]; outcomes: Map<string, EmailDelivery>; target?: string } | undefined;

  function toggleControls() {
    for (const control of [column, subject, format, attachment, endpoint, token, review]) control.disabled = locked;
    prepareButton.disabled = locked || !ready;
    send.disabled = locked || !prepared?.messages.some(({ id }) => !prepared?.outcomes.has(id));
  }

  function renderProgress() {
    if (!prepared) return;
    const { messages, outcomes } = prepared;
    const count = (name: EmailDelivery) => [...outcomes.values()].filter((state) => state === name).length;
    progress.textContent = messages.length + ' prepared · ' + count('accepted') + ' accepted · ' + count('rejected') +
      ' rejected · ' + count('unknown') + ' unconfirmed';
    messages.forEach((message, index) => {
      const option = review.options[index];
      const outcome = outcomes.get(message.id);
      option.textContent = message.to + ' — ' + message.subject + (outcome ? ' · ' + outcome : '');
    });
    toggleControls();
  }

  function invalidate() {
    prepared = undefined;
    review.replaceChildren();
    preview.textContent = progress.textContent = '';
    delivery.hidden = true;
    toggleControls();
  }

  function renderPreview() {
    const message = prepared?.messages[review.selectedIndex];
    preview.textContent = message ? message.text + (message.attachment ? '\n\nAttachment · ' + message.attachment.name : '') : '';
  }

  for (const control of [column, subject, format, attachment]) control.addEventListener('input', invalidate);
  review.addEventListener('change', renderPreview);
  prepareButton.addEventListener('click', () => {
    invalidate();
    prepare({ kind: 'email', column: column.value, subject: subject.value, format: format.value === 'plain' ? 'plain' : 'html',
      attachDocument: attachment.checked });
  });
  send.addEventListener('click', () => {
    const batch = prepared;
    if (!batch) return;
    run(async () => {
      const target = emailRelayUrl(endpoint.value);
      const access = token.value.trim();
      if (!emailToken.test(access)) throw new Error('Enter the relay’s 64-character hexadecimal access token.');
      if (batch.target && batch.target !== target.href) throw new Error('Use the same relay to finish this prepared batch.');
      batch.target = target.href;
      for (const message of batch.messages) {
        if (batch.outcomes.has(message.id)) continue;
        const result = await deliverEmail(message, target, access);
        batch.outcomes.set(message.id, result);
        renderProgress();
      }
    });
  });

  return {
    rows(available: boolean) {
      ready = available;
      invalidate();
    },
    columns(names: string[]) {
      column.replaceChildren(...names.map((name) => new Option(name, name)));
      const email = names.find((name) => /e[\s-]?mail/i.test(name));
      if (email) column.value = email;
      invalidate();
    },
    review(messages: EmailMessage[]) {
      prepared = { messages, outcomes: new Map() };
      review.replaceChildren(...messages.map(({ id }) => new Option('', id)));
      delivery.hidden = false;
      renderProgress();
      renderPreview();
    },
    lock(value: boolean) { locked = value; toggleControls(); },
    clearToken() { token.value = ''; },
    reset() {
      panel.open = attachment.checked = ready = false;
      endpoint.value = subject.value = token.value = '';
      format.value = 'html';
      invalidate();
    },
  };
}
