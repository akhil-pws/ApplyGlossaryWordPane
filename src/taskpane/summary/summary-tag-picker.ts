import { StoreService } from "../services/store.service";
import { escapeHtml } from "../draft/draft-functions";

export type SummaryRefreshScope = 'all' | 'selected' | 'none';

export interface SummaryTagPickerResult {
  scope: SummaryRefreshScope;
  tagIds: number[];
}

interface SummaryTagPickerOptions {
  title: string;
  message: string;
  confirmLabel: string;
  tags: any[];
  /** true: ask for all / selected / none first. false: only the tag list is shown (scope is always 'selected'). */
  showScope: boolean;
}

export function getSummaryTagId(tag: any): number {
  return Number(tag.ID || tag.ReportHeadSummaryTagID);
}

/** True while a summary tag is being generated. Uses the current list entry, as an open chat can hold an older copy of the tag. */
export function isSummaryTagProcessing(tag: any): boolean {
  const store = StoreService.getInstance();
  const id = getSummaryTagId(tag);
  const current = store.summaryTagList?.find((t: any) => getSummaryTagId(t) === id) || tag;
  return String(current.Status) === '0' || !!store.reprocessingTagIds[String(id)];
}

/** Tag selection dialog of Summary mode. Resolves null when the user cancels. */
export function openSummaryTagPicker(options: SummaryTagPickerOptions): Promise<SummaryTagPickerResult | null> {
  const host = document.getElementById('confirmation-popup');
  if (!host) return Promise.resolve(null);

  const { title, message, confirmLabel, tags, showScope } = options;
  const isDark = StoreService.getInstance().theme === 'Dark';
  const popupClass = isDark ? 'bg-dark text-light' : 'bg-light text-dark';
  const inputClass = isDark ? 'bg-secondary text-light' : 'bg-white text-dark';
  // Tags already generating can't be picked again
  const isProcessing = (tag: any) => String(tag.Status) === '0';
  const noSelectable = !tags.some(tag => !isProcessing(tag));

  const scopeOption = (value: SummaryRefreshScope, label: string, disabled = false) => `
    <label class="summary-picker-option">
      <input type="radio" name="summary-picker-scope" value="${value}" ${value === 'all' ? 'checked' : ''} ${disabled ? 'disabled' : ''}>
      <span>${label}</span>
    </label>`;

  host.innerHTML = `
<div class="modal show d-block" tabindex="-1" role="dialog" aria-modal="true" aria-labelledby="summary-picker-title">
  <div class="modal-dialog">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0">
        <h5 class="fw-bold" id="summary-picker-title">${title}</h5>
      </div>
      <div class="modal-body">
        <p>${message}</p>
        ${showScope ? `
        <div class="mb-2" role="radiogroup" aria-label="Summary tags to refresh">
          ${scopeOption('all', 'All summary tags')}
          ${scopeOption('selected', 'Selected summary tags', noSelectable)}
          ${scopeOption('none', "Don't refresh summary tags")}
        </div>` : ''}
        <div id="summary-picker-tags" class="${showScope ? 'd-none' : ''}">
          <input type="text" class="form-control mb-2 ${inputClass}" id="summary-picker-search"
            placeholder="Search Summary Tags ..." aria-label="Search summary tags" autocomplete="off">
          <div class="d-flex justify-content-between align-items-center">
            <label class="summary-picker-option">
              <input type="checkbox" id="summary-picker-select-all">
              <span>Select all</span>
            </label>
            <small id="summary-picker-count" aria-live="polite"></small>
          </div>
          <div class="summary-picker-list">
            ${tags.map(tag => `
            <label class="summary-picker-option" data-name="${escapeHtml(String(tag.Name || '').toLowerCase())}">
              <input type="checkbox" class="summary-picker-tag" value="${getSummaryTagId(tag)}" ${isProcessing(tag) ? 'disabled' : ''}>
              <span>${escapeHtml(tag.Name)}${isProcessing(tag) ? ' <small>(generating)</small>' : ''}</span>
            </label>`).join('')}
            <div class="p-2 d-none" id="summary-picker-empty">No summary tags found</div>
          </div>
        </div>
      </div>
      <div class="modal-footer border-0">
        <button type="button" class="btn btn-link ${isDark ? 'text-info' : 'text-primary'}" id="summary-picker-cancel">Cancel</button>
        <button type="button" class="btn btn-primary text-white" id="summary-picker-confirm">${confirmLabel}</button>
      </div>
    </div>
  </div>
</div>`;

  const search = host.querySelector('#summary-picker-search') as HTMLInputElement;
  const selectAll = host.querySelector('#summary-picker-select-all') as HTMLInputElement;
  const count = host.querySelector('#summary-picker-count') as HTMLElement;
  const empty = host.querySelector('#summary-picker-empty') as HTMLElement;
  const tagSection = host.querySelector('#summary-picker-tags') as HTMLElement;
  const confirmBtn = host.querySelector('#summary-picker-confirm') as HTMLButtonElement;
  const rows = Array.from(host.querySelectorAll<HTMLElement>('.summary-picker-list .summary-picker-option'));
  const checkboxes = Array.from(host.querySelectorAll<HTMLInputElement>('.summary-picker-tag'));
  const scopeInputs = Array.from(host.querySelectorAll<HTMLInputElement>('input[name="summary-picker-scope"]'));

  const getScope = (): SummaryRefreshScope =>
    showScope ? scopeInputs.find(input => input.checked)!.value as SummaryRefreshScope : 'selected';
  const getSelected = () => checkboxes.filter(box => box.checked);
  // "Select all" applies to the tags matching the search
  const getVisible = () => checkboxes.filter((box, i) => !box.disabled && !rows[i].classList.contains('d-none'));

  const update = () => {
    const scope = getScope();
    const selectedCount = getSelected().length;
    const visible = getVisible();
    const visibleChecked = visible.filter(box => box.checked).length;

    tagSection.classList.toggle('d-none', scope !== 'selected');
    selectAll.disabled = visible.length === 0;
    selectAll.checked = visible.length > 0 && visibleChecked === visible.length;
    selectAll.indeterminate = visibleChecked > 0 && visibleChecked < visible.length;
    count.textContent = `${selectedCount} selected`;
    empty.classList.toggle('d-none', rows.some(row => !row.classList.contains('d-none')));
    confirmBtn.disabled = scope === 'selected' && selectedCount === 0;
  };

  search.addEventListener('input', () => {
    const term = search.value.trim().toLowerCase();
    rows.forEach(row => row.classList.toggle('d-none', !(row.dataset.name || '').includes(term)));
    update();
  });
  selectAll.addEventListener('change', () => {
    const checked = selectAll.checked;
    getVisible().forEach(box => (box.checked = checked));
    update();
  });
  [...checkboxes, ...scopeInputs].forEach(input => input.addEventListener('change', update));
  update();

  return new Promise(resolve => {
    const close = (result: SummaryTagPickerResult | null) => {
      host.innerHTML = '';
      resolve(result);
    };

    host.querySelector('#summary-picker-cancel')!.addEventListener('click', () => close(null));
    confirmBtn.addEventListener('click', () => {
      const scope = getScope();
      const tagIds = scope === 'all'
        ? tags.map(getSummaryTagId)
        : scope === 'selected' ? getSelected().map(box => Number(box.value)) : [];
      close({ scope, tagIds });
    });
  });
}
