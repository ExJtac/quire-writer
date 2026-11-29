let printLayout: HTMLElement | undefined;
let printRules: HTMLStyleElement | undefined;

function clearPrint(): void {
  printLayout?.remove();
  printRules?.remove();
  printLayout = undefined;
  printRules = undefined;
}

function preparePrint(): void {
  clearPrint();
  const pages = document.querySelectorAll<HTMLElement>('.document-editor:not(.staging) .superdoc-page');
  if (!pages.length) return;

  // Keep the editor, toolbar, and offscreen editing surfaces out of the
  // print layout. The document engine has already laid out every page.
  printLayout = document.createElement('div');
  printLayout.id = 'quire-print';
  printLayout.className = 'superdoc-layout sd-editor-scoped';
  printLayout.setAttribute('aria-hidden', 'true');
  const sheets = new Map<string, { id: string; rule: string }>();
  for (const source of pages) {
    const sheet = source.cloneNode(true) as HTMLElement;
    const width = parseFloat(source.style.width);
    const height = parseFloat(source.style.height);
    if (Number.isFinite(width) && Number.isFinite(height) && width > 0 && height > 0) {
      // Rounding the page down to an integer can split a fractional-size sheet.
      const key = `${width}x${height}`;
      let paper = sheets.get(key);
      if (!paper) {
        const id = `quireSheet${sheets.size + 1}`;
        paper = { id, rule: `@page ${id} { size: ${width}px ${height}px; margin: 0; }` };
        sheets.set(key, paper);
      }
      sheet.style.setProperty('page', paper.id);
    }
    printLayout.append(sheet);
  }
  printRules = document.createElement('style');
  printRules.textContent = [...sheets.values()].map(({ rule }) => rule).join('\n');
  document.head.append(printRules);
  document.body.append(printLayout);
}

window.addEventListener('beforeprint', preparePrint);
window.addEventListener('afterprint', clearPrint);
