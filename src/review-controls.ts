import { maxReviewName, maxReviewText, type ReviewInput } from './review-contract';
import type { SharedReview } from './shared-review';

export const reviewMarkup = `
  <dialog id="shared-review" class="app-dialog" aria-labelledby="shared-review-title">
    <h2 id="shared-review-title">Review comments</h2>
    <ol id="review-comments" aria-label="Shared review comments"></ol>
    <p id="review-empty" class="dialog-hint">There are no review comments yet.</p>
    <form id="review-form" hidden>
      <blockquote id="review-quote" hidden></blockquote>
      <label>Display name <input id="review-author" maxlength="${maxReviewName}" autocomplete="nickname" required></label>
      <label>Comment <textarea id="review-text" maxlength="${maxReviewText}" rows="3" required></textarea></label>
      <button type="submit" class="primary">Post comment</button>
    </form>
    <p id="review-status" class="dialog-hint" role="status"></p>
    <div class="dialog-actions"><button type="button" id="review-done">Done</button></div>
  </dialog>`;

export function bindReview(dialog: HTMLDialogElement) {
  const list = dialog.querySelector<HTMLOListElement>('#review-comments')!;
  const empty = dialog.querySelector<HTMLElement>('#review-empty')!;
  const form = dialog.querySelector<HTMLFormElement>('#review-form')!;
  const author = dialog.querySelector<HTMLInputElement>('#review-author')!;
  const input = dialog.querySelector<HTMLTextAreaElement>('#review-text')!;
  const quote = dialog.querySelector<HTMLElement>('#review-quote')!;
  const status = dialog.querySelector<HTMLElement>('#review-status')!;
  const done = dialog.querySelector<HTMLButtonElement>('#review-done')!;
  const post = form.querySelector<HTMLButtonElement>('button')!;
  let review: SharedReview | undefined;
  let detach: (() => void) | undefined;
  let pending = false;
  let draft: ReviewInput | undefined;
  let name = '';

  function notice(text: string, error = false) {
    status.textContent = text;
    status.classList.toggle('error', error);
  }

  function render() {
    if (!review) return;
    const comments = review.comments;
    const rows = comments.map((comment) => {
      const row = document.createElement('li');
      row.dataset.reviewId = comment.id;
      const heading = document.createElement('div');
      const identity = document.createElement('strong');
      identity.textContent = comment.author;
      heading.append(identity, document.createTextNode(comment.role === 'editor' ? ' · Editor' : ' · Commenter'));
      if (comment.resolved) heading.append(document.createTextNode(' · Resolved'));
      row.append(heading);
      if (comment.quote) {
        const cited = document.createElement('blockquote');
        cited.textContent = comment.quote;
        row.append(cited);
      }
      const text = document.createElement('p');
      text.textContent = comment.text;
      row.append(text);
      if (review?.canResolve) {
        const action = document.createElement('button');
        action.type = 'button';
        action.textContent = comment.resolved ? 'Reopen comment' : 'Resolve comment';
        action.disabled = pending;
        action.addEventListener('click', () => {
          const active = review;
          if (active) void save(() => active.resolve(comment.id, !comment.resolved), comment.resolved ? 'Comment reopened.' : 'Comment resolved.');
        });
        row.append(action);
      }
      return row;
    });
    list.replaceChildren(...rows);
    empty.hidden = comments.length > 0;
  }

  async function save(action: () => Promise<void>, success: string, published?: () => void) {
    if (pending) return;
    pending = true;
    done.disabled = post.disabled = author.disabled = input.disabled = true;
    for (const button of list.querySelectorAll('button')) button.disabled = true;
    notice('Saving the review change…');
    try {
      await action();
      published?.();
      notice(success);
    } catch (error) {
      notice(error instanceof Error ? error.message : String(error), true);
    } finally {
      pending = false;
      done.disabled = post.disabled = author.disabled = input.disabled = false;
      render();
    }
  }

  form.addEventListener('submit', (event) => {
    event.preventDefault();
    const active = review;
    if (!active?.canPost || pending) return;
    const text = input.value.trim();
    const label = author.value.trim();
    const excerpt = quote.textContent ?? '';
    if (!text || !label) { notice('Enter a display name and comment.', true); return; }
    if (draft?.text !== text || draft.author !== label || draft.quote !== excerpt) {
      draft = { id: crypto.randomUUID(), text, author: label, quote: excerpt };
    }
    const submission = draft;
    void save(() => active.post(submission), 'Comment posted.', () => {
      draft = undefined;
      input.value = '';
      quote.textContent = '';
      quote.hidden = true;
      name = label;
    });
  });
  dialog.addEventListener('cancel', (event) => { if (pending) event.preventDefault(); });
  done.addEventListener('click', () => dialog.close());
  dialog.addEventListener('close', () => {
    detach?.();
    detach = undefined;
    review = undefined;
    draft = undefined;
    list.replaceChildren();
    form.reset();
  });

  return (current: SharedReview, excerpt: string) => {
    review = current;
    author.value = name;
    quote.textContent = excerpt;
    quote.hidden = !excerpt;
    form.hidden = !current.canPost;
    if (current.canPost) notice('');
    else notice('Your invitation lets you read the review comments.');
    render();
    detach = current.subscribe(render);
    dialog.showModal();
  };
}
