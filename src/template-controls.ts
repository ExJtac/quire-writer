import { templates, type DocumentTemplate } from './templates';
import type { TemplateSummary } from './storage';

export const templateMarkup = `
  <dialog id="template-dialog" class="app-dialog template-dialog" aria-labelledby="template-heading">
    <form method="dialog" class="template-header">
      <h2 id="template-heading">Templates</h2>
      <button class="template-close">Done</button>
    </form>
    <div class="template-filters">
      <label>Search templates <input id="template-search" type="search" autocomplete="off"></label>
      <label>Category <select id="template-category"><option value="">All templates</option></select></label>
    </div>
    <p id="template-error" role="alert" hidden></p>
    <p id="template-empty" role="status" hidden>No templates match your search.</p>
    <div id="template-gallery" class="template-gallery"></div>
  </dialog>`;

function searchable(value: string): string {
  return value.normalize('NFD').replace(/\p{M}/gu, '').toLowerCase();
}

type PersonalTemplates = {
  list: () => Promise<TemplateSummary[]>;
  use: (id: string) => void;
  remove: (id: string) => Promise<void>;
};

export function bindTemplates(
  dialog: HTMLDialogElement, use: (template: DocumentTemplate) => void, personal: PersonalTemplates,
): () => void {
  const category = dialog.querySelector<HTMLSelectElement>('#template-category')!;
  const search = dialog.querySelector<HTMLInputElement>('#template-search')!;
  const noResults = dialog.querySelector<HTMLElement>('#template-empty')!;
  const failure = dialog.querySelector<HTMLElement>('#template-error')!;
  const gallery = dialog.querySelector('#template-gallery')!;
  const personalCategory = 'My templates';
  category.add(new Option(personalCategory, personalCategory));
  for (const name of new Set(templates.map((template) => template.category))) category.add(new Option(name, name));

  const cards = templates.map((template) => {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'template-card';

    const preview = document.createElement('span');
    preview.className = 'template-preview';
    preview.style.setProperty('--template-title', '#' + template.palette.title);
    preview.style.setProperty('--template-accent', '#' + template.palette.accent);
    preview.style.setProperty('--template-tint', '#' + template.palette.tint);
    if (template.palette.headingFont === 'Georgia') preview.classList.add('template-serif');
    preview.setAttribute('aria-hidden', 'true');
    const paper = document.createElement('span');
    paper.className = 'template-paper';
    const title = document.createElement('strong');
    title.textContent = template.name;
    paper.append(title);
    const headings = template.blocks.flatMap((block) => 'rows' in block || block[0] !== 'Heading1' ? [] : [block[1]]);
    for (const name of headings.slice(0, 2)) {
      const paragraph = document.createElement('span');
      paragraph.textContent = name;
      paper.append(paragraph);
    }
    if (template.blocks.some((block) => 'rows' in block)) {
      const table = document.createElement('span');
      table.className = 'template-table-preview';
      paper.append(table);
    }
    preview.append(paper);

    const name = document.createElement('strong');
    name.id = 'template-name-' + template.id;
    name.textContent = template.name;
    const description = document.createElement('span');
    description.id = 'template-description-' + template.id;
    description.textContent = template.description;
    card.setAttribute('aria-labelledby', name.id);
    card.setAttribute('aria-describedby', description.id);
    card.append(preview, name, description);
    card.addEventListener('click', () => {
      dialog.close();
      use(template);
    });
    gallery.append(card);
    return { category: template.category as string, item: card, terms: searchable([template.name, template.description, template.category, ...headings].join(' ')) };
  });

  let personalCards: { category: string; item: HTMLElement; terms: string }[] = [];

  function showFailure(error: unknown) {
    failure.textContent = error instanceof Error ? error.message : 'My templates could not be updated.';
    failure.hidden = false;
  }

  async function refreshPersonalTemplates() {
    const records = await personal.list();
    for (const { item } of personalCards) item.remove();
    personalCards = records.map(({ id, name, modified }) => {
      const item = document.createElement('div');
      item.className = 'personal-template';
      const card = document.createElement('button');
      card.type = 'button';
      card.className = 'template-card';
      const title = document.createElement('strong');
      title.textContent = name;
      const date = document.createElement('span');
      date.textContent = new Date(modified).toLocaleString();
      card.setAttribute('aria-label', name);
      card.append(title, date);
      card.addEventListener('click', () => {
        dialog.close();
        personal.use(id);
      });

      const remove = document.createElement('button');
      remove.type = 'button';
      remove.className = 'template-remove';
      remove.textContent = 'Remove';
      remove.setAttribute('aria-label', `Remove ${name} from My templates`);
      remove.addEventListener('click', async () => {
        if (!window.confirm(`Remove “${name}” from My templates?`)) return;
        remove.disabled = true;
        try {
          await personal.remove(id);
          await refreshPersonalTemplates();
          category.focus();
        } catch (error) {
          showFailure(error);
          remove.disabled = false;
        }
      });
      item.append(card, remove);
      return { category: personalCategory, item, terms: searchable(name + ' ' + personalCategory) };
    });
    gallery.prepend(...personalCards.map(({ item }) => item));
    filterTemplates();
  }

  function filterTemplates() {
    const words = searchable(search.value).trim().split(/\s+/).filter(Boolean);
    let matches = 0;
    for (const tile of [...personalCards, ...cards]) {
      const matchesCategory = !category.value || category.value === tile.category;
      tile.item.hidden = !matchesCategory || !words.every((word) => tile.terms.includes(word));
      if (!tile.item.hidden) matches++;
    }
    noResults.hidden = matches > 0;
    noResults.textContent = category.value === personalCategory && !words.length
      ? 'Add a document to My templates from the File menu.'
      : 'No templates match your search.';
  }
  category.addEventListener('change', filterTemplates);
  search.addEventListener('input', filterTemplates);
  return () => {
    failure.hidden = true;
    dialog.showModal();
    void refreshPersonalTemplates().catch(showFailure);
  };
}
