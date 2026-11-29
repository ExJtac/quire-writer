import { mailingFieldToken } from './mailing-content';
import {
  envelopeFonts, envelopeLayout, envelopeStocks, maxEnvelopeBatch, previewEnvelope,
  type AddressBox, type EnvelopeContents, type EnvelopeFont, type EnvelopeLayout, type EnvelopeOutput, type EnvelopeSource, type EnvelopeStock,
} from './mailing-envelopes';
import type { MergeMapping } from './merge-mapping';
import type { Recipients } from './recipient-data';

const offsets = { left: 'From left edge', top: 'From top edge', width: 'Box width', height: 'Box height' } as const;
type Offset = keyof typeof offsets;

function placement(name: string, key: 'sender' | 'delivery'): string {
  return `<fieldset class="envelope-placement" data-envelope-box="${key}">
    <legend>${name}</legend>
    <div class="envelope-measurements">
      ${Object.entries(offsets).map(([input, label]) =>
        `<label>${label} (mm) <input type="number" min="0" step="any" data-offset="${input}"></label>`).join('')}
      <label>Font <select data-font>${envelopeFonts.map((font) => `<option>${font}</option>`).join('')}</select></label>
      <label>Size (pt) <input type="number" min="6" max="24" step="0.5" data-size></label>
    </div>
  </fieldset>`;
}

export const envelopeMarkup = `
  <details class="merge-options-group" id="merge-envelopes">
    <summary>Envelopes</summary>
    <fieldset class="envelope-designer">
      <label>Envelope size <select id="envelope-stock">
        ${Object.entries(envelopeStocks).map(([key, stock]) => `<option value="${key}">${stock.name} · ${stock.width} × ${stock.height} mm</option>`).join('')}
        <option value="custom">Custom size</option>
      </select></label>
      <div class="envelope-measurements" id="envelope-custom-size" hidden>
        <label>Envelope width (mm) <input id="envelope-width" type="number" min="25.4" max="558.8" step="any"></label>
        <label>Envelope height (mm) <input id="envelope-height" type="number" min="25.4" max="558.8" step="any"></label>
      </div>
      <label>Return address <textarea id="envelope-sender" rows="3" maxlength="2000" autocomplete="off"></textarea></label>
      <label>Delivery address source <select id="envelope-mode">
        <option value="manual">Type an address</option>
        <option value="address">Recipient address block</option>
        <option value="custom">Custom recipient fields</option>
      </select></label>
      <label id="envelope-manual">Delivery address <textarea id="envelope-address" rows="3" maxlength="4000" autocomplete="off"></textarea></label>
      <label id="envelope-address-options" hidden>
        <input type="checkbox" id="envelope-country" checked> Include country or region on the envelope
      </label>
      <div id="envelope-custom" hidden>
        <label>Delivery text and fields <textarea id="envelope-custom-text" rows="3" maxlength="4000"></textarea></label>
        <div class="merge-control">
          <label>Envelope recipient column <select id="envelope-column"></select></label>
          <button type="button" id="envelope-insert">Add field to envelope</button>
        </div>
      </div>
      <details id="envelope-placement">
        <summary>Address placement and fonts</summary>
        ${placement('Return address placement', 'sender')}
        ${placement('Delivery address placement', 'delivery')}
      </details>
      <div id="envelope-preview" class="envelope-preview" role="group" aria-label="Envelope preview" hidden>
        <div class="envelope-address-preview" id="envelope-preview-sender" aria-label="Return address preview"></div>
        <div class="envelope-address-preview" id="envelope-preview-delivery" aria-label="Delivery address preview"></div>
      </div>
      <p class="dialog-hint" id="envelope-summary" aria-live="polite"></p>
      <div class="dialog-actions">
        <button type="button" id="envelope-template">Save envelope template</button>
        <button type="button" id="envelope-selected">Save envelope DOCX</button>
        <button type="button" id="envelope-batch" class="primary">Save all envelopes</button>
      </div>
    </fieldset>
  </details>`;

function bindBox(parent: HTMLElement) {
  const numeric = Object.fromEntries([...parent.querySelectorAll<HTMLInputElement>('[data-offset]')]
    .map((input) => [input.dataset.offset, input])) as Record<Offset, HTMLInputElement>;
  const size = parent.querySelector<HTMLInputElement>('[data-size]')!;
  const font = parent.querySelector<HTMLSelectElement>('[data-font]')!;
  return {
    read(): AddressBox {
      return { left: numeric.left.valueAsNumber, top: numeric.top.valueAsNumber, width: numeric.width.valueAsNumber,
        height: numeric.height.valueAsNumber, font: font.value as EnvelopeFont, size: size.valueAsNumber };
    },
    apply(box: AddressBox) {
      for (const key of Object.keys(offsets) as Offset[]) numeric[key].valueAsNumber = Number(box[key].toFixed(3));
      size.valueAsNumber = box.size;
      font.value = box.font;
    },
  };
}

type Request = (layout: EnvelopeLayout, contents: EnvelopeContents, source: EnvelopeSource, output: EnvelopeOutput) => void;

export function bindEnvelopes(panel: HTMLDetailsElement, request: Request) {
  const fields = panel.querySelector<HTMLFieldSetElement>('.envelope-designer')!;
  const stock = panel.querySelector<HTMLSelectElement>('#envelope-stock')!;
  const dimensions = panel.querySelector<HTMLElement>('#envelope-custom-size')!;
  const width = panel.querySelector<HTMLInputElement>('#envelope-width')!;
  const height = panel.querySelector<HTMLInputElement>('#envelope-height')!;
  const sender = panel.querySelector<HTMLTextAreaElement>('#envelope-sender')!;
  const mode = panel.querySelector<HTMLSelectElement>('#envelope-mode')!;
  const manual = panel.querySelector<HTMLElement>('#envelope-manual')!;
  const address = panel.querySelector<HTMLTextAreaElement>('#envelope-address')!;
  const addressOptions = panel.querySelector<HTMLElement>('#envelope-address-options')!;
  const country = panel.querySelector<HTMLInputElement>('#envelope-country')!;
  const custom = panel.querySelector<HTMLElement>('#envelope-custom')!;
  const text = panel.querySelector<HTMLTextAreaElement>('#envelope-custom-text')!;
  const column = panel.querySelector<HTMLSelectElement>('#envelope-column')!;
  const insert = panel.querySelector<HTMLButtonElement>('#envelope-insert')!;
  const picture = panel.querySelector<HTMLElement>('#envelope-preview')!;
  const senderPreview = panel.querySelector<HTMLElement>('#envelope-preview-sender')!;
  const deliveryPreview = panel.querySelector<HTMLElement>('#envelope-preview-delivery')!;
  const summary = panel.querySelector<HTMLElement>('#envelope-summary')!;
  const template = panel.querySelector<HTMLButtonElement>('#envelope-template')!;
  const selected = panel.querySelector<HTMLButtonElement>('#envelope-selected')!;
  const batch = panel.querySelector<HTMLButtonElement>('#envelope-batch')!;
  const senderBox = bindBox(panel.querySelector<HTMLElement>('[data-envelope-box="sender"]')!);
  const deliveryBox = bindBox(panel.querySelector<HTMLElement>('[data-envelope-box="delivery"]')!);
  let source: EnvelopeSource = { row: 0, mapping: {} };
  let chosenMode = false;

  function applyStock(key: EnvelopeStock) {
    const layout = envelopeLayout(key);
    width.valueAsNumber = layout.width;
    height.valueAsNumber = layout.height;
    senderBox.apply(layout.sender);
    deliveryBox.apply(layout.delivery);
  }

  function layout(): EnvelopeLayout {
    return { width: width.valueAsNumber, height: height.valueAsNumber, sender: senderBox.read(), delivery: deliveryBox.read() };
  }

  function contents(): EnvelopeContents {
    const delivery = mode.value === 'manual' ? { kind: 'manual', text: address.value } as const
      : mode.value === 'custom' ? { kind: 'custom', text: text.value } as const
      : { kind: 'address', includeCountry: country.checked } as const;
    return { sender: sender.value, delivery };
  }

  function refresh() {
    if (!panel.open) return;
    dimensions.hidden = stock.value !== 'custom';
    manual.hidden = mode.value !== 'manual';
    custom.hidden = mode.value !== 'custom';
    addressOptions.hidden = mode.value !== 'address';
    insert.disabled = !column.value;
    batch.hidden = mode.value === 'manual';
    batch.disabled = selected.disabled = template.disabled = true;
    picture.hidden = true;
    summary.classList.remove('error');
    try {
      const { size, sender, delivery, issue } = previewEnvelope(layout(), contents(), source);
      picture.style.aspectRatio = size.width + ' / ' + size.height;
      picture.style.width = 'min(100%, ' + 40 * size.width / size.height + 'dvh)';
      const paint = (node: HTMLElement, box: (typeof size)['delivery'] | undefined, value: string) => {
        node.hidden = !box;
        if (!box) return;
        node.style.left = box.left / size.width * 100 + '%';
        node.style.top = box.top / size.height * 100 + '%';
        node.style.width = box.width / size.width * 100 + '%';
        node.style.height = box.height / size.height * 100 + '%';
        node.style.fontFamily = box.font;
        node.style.fontSize = box.size * 2000 / size.width + 'cqw';
        node.textContent = value;
      };
      paint(senderPreview, size.sender, sender);
      paint(deliveryPreview, size.delivery, delivery);
      picture.hidden = false;
      const count = source.data?.rows.length ?? 0;
      const ready = !issue && Boolean(delivery.trim());
      template.disabled = mode.value === 'manual' && !ready;
      batch.disabled = !ready || !count || count > maxEnvelopeBatch;
      selected.disabled = !ready;
      summary.textContent = issue ?? (mode.value === 'manual'
        ? ready ? 'One envelope.' : 'Enter a delivery address.'
        : count > maxEnvelopeBatch ? 'Filter or split the source to export up to 500 envelopes at once.'
        : !count ? 'Load recipients to personalize the envelopes.'
        : !ready ? 'The selected recipient has a blank delivery address. Check the field matches.'
        : count.toLocaleString() + (count === 1 ? ' envelope, one page.' : ' envelopes, one per page.'));
      summary.classList.toggle('error', Boolean(issue));
    } catch (error) {
      summary.textContent = error instanceof Error ? error.message : String(error);
      summary.classList.add('error');
    }
  }

  stock.addEventListener('input', () => {
    if (stock.value !== 'custom') applyStock(stock.value as EnvelopeStock);
  });
  mode.addEventListener('input', () => { chosenMode = true; });
  insert.addEventListener('click', () => {
    text.setRangeText(mailingFieldToken(column.value), text.selectionStart, text.selectionEnd, 'end');
    text.focus();
    refresh();
  });
  panel.addEventListener('input', refresh);
  panel.addEventListener('toggle', refresh);
  for (const [button, output] of [[selected, 'selected'], [batch, 'batch'], [template, 'template']] as const) {
    button.addEventListener('click', () => request(layout(), contents(), source, output));
  }
  return {
    update(data: Recipients | undefined, row: number, mapping: MergeMapping) {
      if (source.data?.columns !== data?.columns) {
        column.replaceChildren(...(data?.columns ?? []).map((name) => new Option(name, name)));
      }
      if (!chosenMode && !source.data && data && !address.value.trim()) mode.value = 'address';
      source = { data, row, mapping: { ...mapping } };
      refresh();
    },
    lock(locked: boolean) { fields.disabled = locked; },
    reset() {
      source = { row: 0, mapping: {} };
      chosenMode = false;
      stock.value = 'number10';
      mode.value = 'manual';
      sender.value = address.value = text.value = '';
      country.checked = true;
      column.replaceChildren();
      applyStock('number10');
      panel.querySelector<HTMLDetailsElement>('#envelope-placement')!.open = false;
      panel.open = false;
    },
  };
}
