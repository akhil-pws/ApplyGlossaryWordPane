import { addGenAITags, applyTagFn } from "../taskpane";
import {
  activateSummaryMode,
  getSummaryTagsByReportHeadId,
  getSummaryTagHistory,
  getSummaryTagStatus,
  refreshSummaryMode,
  reprocessSummaryTags,
  addSummaryHistory
} from "./summary.api";
import { CONFIG } from "../utils/config";
import { UIService } from "../services/ui.service";
import { StoreService } from "../services/store.service";
import { AIService } from "../services/ai.service";
import { DocStorage } from "../utils/doc-storage";
import { toaster } from "../components/bodyelements";
import { confirmSwitchChatHistory } from "../draft/draft-functions";
import { getSummaryTagId, isSummaryTagProcessing, openSummaryTagPicker } from "./summary-tag-picker";

export var summarySelectedNames: string[] = [];

let currentSummaryInstance = 0;

// Shared by all page instances, so the list still tracks a refresh after a chat was opened and closed.
// Tags whose reprocess request the server hasn't answered yet: the status it reports for them is outdated.
const requestPendingTagIds = new Set<string>();
let requestsInFlight = 0;
// True from the start of a refresh until polling sees it done
let refreshRunning = false;

/** Ends the running summary page's status polling (loops check their instance id); loadSummarypage restarts it. */
export function stopSummaryPolling() {
  currentSummaryInstance++;
}

export async function loadSummarypage(availableKeys: any[]) {
  const instanceId = ++currentSummaryInstance;
  const store = StoreService.getInstance();
  const searchBoxClass = store.theme === 'Dark' ? 'bg-secondary text-light' : 'bg-white text-dark';

  document.getElementById('app-body').innerHTML = `
    <div class="container pt-3">

      <!-- Top bar -->
      <div class="d-flex justify-content-end px-2">
        <div class="dropdown">
          <button class="btn btn-default dropdown-toggle" id="action-dropdown-btn" type="button" data-bs-toggle="dropdown" aria-expanded="false">
            Action
          </button>
          <ul class="dropdown-menu dropdown-menu-end">
            <li>
              <a class="dropdown-item" href="#" id="add-btn-tag">
                <i class="fa-solid fa-plus me-2"></i> Add
              </a>
            </li>
            <li>
              <a class="dropdown-item" href="#" id="apply-btn-tag">
                <i class="fa-solid fa-circle-check me-2"></i> Apply
              </a>
            </li>

            <li>
              <a class="dropdown-item" href="#" id="reanalyze-draft">
                <i class="fa-solid fa-rotate-right me-2"></i> Re-analyze Draft
              </a>
            </li>

            <li>
              <a class="dropdown-item" href="#" id="reprocess-tags">
                <i class="fa-solid fa-wand-magic-sparkles me-2"></i> Reprocess Tags
              </a>
            </li>
          </ul>
        </div>
      </div>

      <!-- Search -->
      <div class="form-group px-2 pt-2">
        <div class="input-group">
          <input type="text" id="search-box"
            class="form-control ${searchBoxClass}"
            placeholder="Search Summary Tags ..."
            autocomplete="off" />
          <span class="input-group-text">
            <i class="fa-solid fa-magnifying-glass text-muted"></i>
          </span>
        </div>
      </div>

      <!-- Card Panel (always visible now) -->
      <div class="card mt-3 mx-2 mb-3" id="summary-card">
        <div class="card-header fw-semibold">Summary Tags</div>

        <div class="list-group list-group-summary list-group-flush" id="summary-tag-list">
          <div class="d-flex justify-content-center align-items-center p-5">
            <div class="loader"></div>
          </div>
        </div>

        <!-- Pagination Footer -->
        <div class="card-footer d-flex justify-content-between align-items-center flex-wrap gap-2">
          <div class="btn-group btn-group-sm" role="group" aria-label="pagination">
            <button class="btn btn-outline-secondary" id="page-first" title="First">
              <i class="fa-solid fa-backward-fast"></i>
            </button>
            <button class="btn btn-outline-secondary" id="page-prev" title="Previous">
              <i class="fa-solid fa-backward-step"></i>
            </button>

            <div class="btn-group btn-group-sm" id="page-buttons"></div>

            <button class="btn btn-outline-secondary" id="page-next" title="Next">
              <i class="fa-solid fa-forward-step"></i>
            </button>
            <button class="btn btn-outline-secondary" id="page-last" title="Last">
              <i class="fa-solid fa-forward-fast"></i>
            </button>
          </div>

          <div class="text-muted small" id="page-count-label"></div>
        </div>
      </div>
    </div>
  `;

  const searchBox = document.getElementById('search-box') as HTMLInputElement;
  const list = document.getElementById('summary-tag-list') as HTMLElement;
  const pageButtons = document.getElementById('page-buttons') as HTMLElement;
  const pageCountLabel = document.getElementById('page-count-label') as HTMLElement;

  const btnFirst = document.getElementById('page-first') as HTMLButtonElement;
  const btnPrev = document.getElementById('page-prev') as HTMLButtonElement;
  const btnNext = document.getElementById('page-next') as HTMLButtonElement;
  const btnLast = document.getElementById('page-last') as HTMLButtonElement;

  const addBtn = document.getElementById('add-btn-tag') as HTMLAnchorElement;
  const applyBtn = document.getElementById('apply-btn-tag') as HTMLAnchorElement;
  const reanalyzeBtn = document.getElementById('reanalyze-draft') as HTMLAnchorElement;
  const reprocessBtn = document.getElementById('reprocess-tags') as HTMLAnchorElement;

  function disableActionButtons(disabled: boolean) {
    if (addBtn) addBtn.classList.toggle("disabled", disabled);
    if (applyBtn) applyBtn.classList.toggle("disabled", disabled);
  }

  function setReanalyzeButtonState(enabled: boolean) {
    if (reanalyzeBtn) reanalyzeBtn.classList.toggle("disabled", !enabled);
    if (reprocessBtn) reprocessBtn.classList.toggle("disabled", !enabled);
  }

  // ✅ Local state for this instance
  let isSummaryLoading = false;
  let allSummaryTags: any[] = [];
  let currentSummaryStatus = 0;

  // ✅ helper to normalize API response into string[]
  function normalizeNames(res: any): string[] {
    let names =
      res?.Data ??
      res?.SelectedNames ??
      res?.selectedNames ??
      res?.data ??
      res ??
      [];

    if (typeof names === "string") {
      return names.split(",").map((x: string) => x.trim()).filter(Boolean);
    }

    if (Array.isArray(names) && names.length > 0 && typeof names[0] === "object") {
      return names
        .map((x: any) => x.DisplayName || x.Name || x.TagName)
        .filter(Boolean);
    }

    return Array.isArray(names) ? names : [];
  }

  let summaryEmptyMessage = "no available summary tags";

  // ✅ Pagination + filter setup
  const pageSize = 8;
  let currentPage = 1;
  let filtered = allSummaryTags;

  function getTotalPages() {
    return Math.max(1, Math.ceil(filtered.length / pageSize));
  }

  function slicePage() {
    const start = (currentPage - 1) * pageSize;
    return filtered.slice(start, start + pageSize);
  }

  function renderRows() {
    list.replaceChildren();

    const pageItems = slicePage();

    if (pageItems.length === 0) {
      if (isSummaryLoading) {
        list.innerHTML = `<div class="d-flex justify-content-center align-items-center p-5"><div class="loader"></div></div>`;
      } else {
        list.innerHTML = `<div class="p-3 text-muted">${summaryEmptyMessage}</div>`;
      }
      return;
    }

    pageItems.forEach(tag => {
      const row = document.createElement('button');
      row.type = 'button';

      const themeClasses = store.theme === 'Dark'
        ? `bg-dark text-light list-hover-dark`
        : `bg-light text-dark list-hover-light`;

      row.className =
        `list-group-item list-group-item-action d-flex justify-content-between align-items-center ${themeClasses}`;


      let tagStatus = (tag.Status === undefined || tag.Status === null) ? "1" : String(tag.Status);

      if (store.reprocessingTagIds[String(tag.ID || tag.ReportHeadSummaryTagID)]) {
        tagStatus = "0";
      }

      let statusIcon = "";
      if (tagStatus === "0") {
        statusIcon = `<i class="fa fa-spinner fa-spin text-muted"></i>`;
      } else if (tagStatus === "2") {
        statusIcon = `<i class="fa-solid fa-circle-info text-warning c-pointer" id="reprocess-${tag.ID || tag.ReportHeadSummaryTagID}" title="Click to Reprocess"></i>`;
      } else {
        // Default or status 1
        statusIcon = `<i class="fa-solid fa-circle-check light-navy-blue"></i>`;
      }

      row.innerHTML = `
        <div class="text-truncate pe-2">${tag.Name}</div>
        <div class="d-flex align-items-center gap-3">
          ${statusIcon}
          <i class="fa-solid fa-angles-right text-muted"></i>
        </div>
      `;

      row.onclick = async () => {
        const tagId = tag.ID || tag.ReportHeadSummaryTagID;
        if (store.currentChatTagId !== -1 && store.currentChatTagId !== undefined && store.currentChatTagId !== null && String(store.currentChatTagId) === String(tagId)) {
          return;
        }
        confirmSwitchChatHistory(async () => {
          try {
            const appBody = document.getElementById('app-body');
            appBody.innerHTML = `
            <div id="button-container">
              <div class="loader" id="loader"></div>
            </div>
          `;
            store.currentChatTagId = tag.ID || tag.ReportHeadSummaryTagID;
            DocStorage.setItem("currentChatTagId", String(store.currentChatTagId));
            const { generateCheckboxHistory } = await import("../draft/home");
            const html = await generateCheckboxHistory(tag, "Summary");
            appBody.innerHTML = html;
          } catch {
            document.getElementById('app-body').innerHTML =
              '<div class="text-danger p-2">Error loading data</div>';
          }
        });
      };

      list.appendChild(row);

      if (tagStatus === "2") {
        const infoBtn = row.querySelector(`#reprocess-${tag.ID || tag.ReportHeadSummaryTagID}`);
        if (infoBtn) {
          infoBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            reprocessTag(tag);
          });
        }
      }
    });
  }

  function renderPager() {
    const totalPages = getTotalPages();
    currentPage = Math.min(Math.max(1, currentPage), totalPages);

    const startItem = filtered.length === 0 ? 0 : (currentPage - 1) * pageSize + 1;
    const endItem = Math.min(currentPage * pageSize, filtered.length);
    pageCountLabel.textContent = `${startItem} - ${endItem} of ${filtered.length} items`;

    btnFirst.toggleAttribute('disabled', currentPage === 1);
    btnPrev.toggleAttribute('disabled', currentPage === 1);
    btnNext.toggleAttribute('disabled', currentPage === totalPages);
    btnLast.toggleAttribute('disabled', currentPage === totalPages);

    pageButtons.replaceChildren();

    const maxButtons = 5;
    let start = Math.max(1, currentPage - Math.floor(maxButtons / 2));
    let end = Math.min(totalPages, start + maxButtons - 1);
    start = Math.max(1, end - maxButtons + 1);

    for (let p = start; p <= end; p++) {
      const b = document.createElement('button');
      b.className = `btn ${p === currentPage ? 'btn-primary' : 'btn-outline-secondary'}`;
      b.textContent = String(p);
      b.onclick = () => {
        currentPage = p;
        renderAll();
      };
      pageButtons.appendChild(b);
    }
  }

  function renderAll() {
    renderRows();
    renderPager();
  }

  function applySearch() {
    const term = searchBox.value.trim().toLowerCase();
    filtered = term
      ? allSummaryTags.filter(t => (t.Name || '').toLowerCase().includes(term))
      : allSummaryTags;

    currentPage = 1;
    renderAll();
  }

  let debounceTimeout: any;
  searchBox.addEventListener('input', () => {
    clearTimeout(debounceTimeout);
    debounceTimeout = setTimeout(applySearch, 250);
  });

  btnFirst.addEventListener('click', () => { currentPage = 1; renderAll(); });
  btnPrev.addEventListener('click', () => { currentPage = Math.max(1, currentPage - 1); renderAll(); });
  btnNext.addEventListener('click', () => { currentPage = Math.min(getTotalPages(), currentPage + 1); renderAll(); });
  btnLast.addEventListener('click', () => { currentPage = getTotalPages(); renderAll(); });

  // ✅ Action button wiring
  addBtn?.addEventListener('click', () => {
    if (!isSummaryLoading) addGenAITags();
  });

  applyBtn?.addEventListener('click', () => {
    if (!isSummaryLoading) applyTagFn();
  });

  // --------------------------
  // ✅ NEW FLOW: First call GET tags API and read SummaryTagGenerated from it
  // --------------------------
  let hasActivated = false;
  function deduplicateSummarySources(sources: any[]) {
    const map = new Map();
    sources.forEach(source => {
      const key = source.FileName;
      if (!map.has(key)) {
        map.set(key, source);
      } else {
        const existing = map.get(key);
        if (String(existing.Status) !== "1" && String(source.Status) === "1") {
          map.set(key, source);
        }
      }
    });
    return Array.from(map.values());
  }

  async function firstLoadAndRender() {
    isSummaryLoading = true;
    disableActionButtons(true);

    try {
      setReanalyzeButtonState(false);

      // ✅ 1) FIRST call GET tags API
      const getRes = await getSummaryTagsByReportHeadId(store.documentID, store.jwt);

      // ✅ 2) check Data.SummaryTagGenerated from GET API response
      currentSummaryStatus = getRes?.Data?.SummaryTagGenerated;

      // ✅ 3) Update status from store if manually reprocessing
      allSummaryTags = getRes?.Data?.SummaryTags || [];
      allSummaryTags.forEach(tag => {
        if (store.reprocessingTagIds[String(tag.ID || tag.ReportHeadSummaryTagID)]) {
          tag.Status = "0";
        }
      });
      store.summaryTagList = allSummaryTags;
      store.sourceSummaryList = deduplicateSummarySources(getRes?.Data?.SummarySources || []);
      filtered = allSummaryTags;
      renderAll();

      const summaryStatus = currentSummaryStatus;

      // Check if any tag is still processing (status 0) or manually reprocessing
      const hasProcessingTags = refreshRunning || requestsInFlight > 0
        || allSummaryTags.some(t => String(t.Status) === "0" || store.reprocessingTagIds[String(t.ID || t.ReportHeadSummaryTagID)]);

      if (summaryStatus === 2 && !hasProcessingTags) {
        setReanalyzeButtonState(true);

        if (allSummaryTags && allSummaryTags.length > 0) {
          summarySelectedNames = normalizeNames(allSummaryTags);
        }
        isSummaryLoading = false;
        renderAll();
        return;
      }

      // status 0 -> activate once, then poll until 2 (the API can also report 0 while our own refresh runs)
      if (summaryStatus === 0 && !refreshRunning && requestsInFlight === 0) {
        if (!hasActivated) {
          try {
            hasActivated = true;
            const base64Data = await getWordAsBase64();
            const payload = {
              ReportHeadID: store.documentID,
              ActiveDocument: base64Data
            };
            await activateSummaryMode(payload, store.jwt);
          } catch (activationErr) {
            console.error("Activation failed:", activationErr);
            summaryEmptyMessage = "no summary tags available";
            isSummaryLoading = false;
            renderAll();
            return;
          }
        }

        await pollSummaryUntilDone();
      }

      // status 1 OR (status 2 but tags still processing) -> poll until 2
      if (summaryStatus === 1 || hasProcessingTags) {
        await pollSummaryUntilDone();
      }

    } catch (err) {
      console.error("Summary load failed:", err);
      if (list && instanceId === currentSummaryInstance) {
        list.innerHTML = `<div class="p-3 text-danger">Failed to load Summary mode</div>`;
      }
    } finally {
      if (instanceId === currentSummaryInstance) {
        isSummaryLoading = false;
        setReanalyzeButtonState(true);
        disableActionButtons(false);
        renderAll();
      }
    }
  }

  // ✅ Reprocess a single tag
  async function reprocessTag(tag: any) {
    const tagKey = String(getSummaryTagId(tag));
    const finishRequest = () => {
      requestPendingTagIds.delete(tagKey);
      delete store.reprocessingTagIds[tagKey];
    };
    requestsInFlight++;
    try {
      requestPendingTagIds.add(tagKey);
      store.reprocessingTagIds[tagKey] = true;
      tag.Status = "0"; // Show spinner immediately
      renderAll();
      const jwt = store.jwt;
      const historyRes = await getSummaryTagHistory(tag.ID || tag.ReportHeadSummaryTagID, jwt);
      const history = historyRes?.Data || [];

      if (history.length === 0) {
        toaster("No history found to reprocess", "error");
        finishRequest();
        tag.Status = "2";
        renderAll();
        await syncOpenChatLock();
        return;
      }

      // Latest history is usually index 0 after unshift, but let's check or just take first in raw list
      const lastHistory = history[0];
      const payload = {
        ReportHeadID: Number(store.documentID),
        ReportHeadSummaryTagID: tag.ID || tag.ReportHeadSummaryTagID,
        Prompt: lastHistory.Prompt,
        Response: "",
        Selected: 1,
        SourceVector: lastHistory.SourceVector ? lastHistory.SourceVector : '',
        Name: tag.Name
      };

      await addSummaryHistory(payload, jwt);
      // From here on the polled status drives the spinner
      finishRequest();

      // Start polling if not already running (status 1)
      if (currentSummaryStatus !== 1) {
        currentSummaryStatus = 1;
        pollSummaryUntilDone();
      }

    } catch (err) {
      console.error("Reprocess failed:", err);
      toaster("Reprocess failed", "error");
      finishRequest();
      tag.Status = "2";
      renderAll();
      await syncOpenChatLock();
    } finally {
      requestsInFlight--;
    }
  }

  // ✅ Reloads the chat of a tag that finished processing, if it is the one on screen
  async function refreshOpenChat(tag: any) {
    const tagId = getSummaryTagId(tag);
    // A prompt being sent renders its own result
    const isOpen = () => instanceId === currentSummaryInstance && store.currentChatTagId === tagId && !store.isPendingResponse;
    if (!isOpen()) return;

    try {
      const { generateCheckboxHistory } = await import("../draft/home");
      if (!isOpen()) return;
      const html = await generateCheckboxHistory(tag, "Summary");
      const appBody = document.getElementById('app-body');
      if (!appBody || !isOpen()) return;

      // Keep what the user was typing
      const oldInput = document.getElementById('chatInput') as HTMLTextAreaElement | null;
      const typed = oldInput?.value || '';
      const hadFocus = !!oldInput && document.activeElement === oldInput;
      appBody.innerHTML = html;
      const newInput = document.getElementById('chatInput') as HTMLTextAreaElement | null;
      if (newInput) {
        if (typed) newInput.value = typed;
        if (hadFocus) newInput.focus();
      }
    } catch (err) {
      console.error("Refreshing the open chat failed:", err);
    }
  }

  // ✅ Blocks sending prompts in the open chat while its tag is processing, and unblocks it afterwards
  async function syncOpenChatLock() {
    if (instanceId !== currentSummaryInstance || store.isPendingResponse) return;
    if (document.getElementById('chatFooter')?.dataset.chatType !== 'Summary') return;

    const openTag = allSummaryTags.find(t => getSummaryTagId(t) === store.currentChatTagId);
    if (!openTag) return;

    // The loader is only shown while the chat is blocked
    const isBlocked = !!document.querySelector('#app-body .horizontal-loader');
    const isProcessing = isSummaryTagProcessing(openTag);
    if (isProcessing && !isBlocked) {
      openTag.IsReprocess = true;
      AIService.showChatReprocessState();
    } else if (!isProcessing && isBlocked) {
      await refreshOpenChat(openTag);
    }
  }

  // ✅ Ping API every 10 sec until status becomes 2 and all tags processed
  async function pollSummaryUntilDone() {
    try {
      while (instanceId === currentSummaryInstance) {
        const statusRes = await getSummaryTagStatus(store.documentID, store.jwt);
        if (instanceId !== currentSummaryInstance) break;

        const data = statusRes?.Data;
        const status = data?.SummaryTagGenerated;
        const tagStatuses = data?.SummaryTagStatus || [];

        currentSummaryStatus = status;

        // Update individual tag statuses in our local list if they exist in the response
        if (tagStatuses && tagStatuses.length > 0) {
          for (const ts of tagStatuses) { // Use for...of for await inside loop
            const matchingTag = allSummaryTags.find(t => (t.ReportHeadSummaryTagID || t.ID) === ts.ReportHeadSummaryTagID);
            if (matchingTag && !requestPendingTagIds.has(String(ts.ReportHeadSummaryTagID))) {
              const oldStatus = String(matchingTag.Status);
              matchingTag.Status = String(ts.Status);

              delete store.reprocessingTagIds[String(ts.ReportHeadSummaryTagID)];

              if (oldStatus === "0" && String(ts.Status) !== "0") {
                // Messages loaded while the tag was processing are outdated: drop them so the chat is fetched again
                matchingTag.ChatSessions = [];
                await refreshOpenChat(matchingTag);
              }
            }
          }
          renderAll();
          await syncOpenChatLock();
        }

        // Check if all tags are processed (status != "0")
        // We consider it done only if status is 2 and there are no tags with Status "0"
        const allTagsProcessed = tagStatuses.length > 0 ? tagStatuses.every((t: any) => String(t.Status) !== "0") : true;

        if (status === 2 && allTagsProcessed && requestsInFlight === 0) {
          refreshRunning = false;
          setReanalyzeButtonState(true);
          disableActionButtons(false);
          isSummaryLoading = false;

          // after done -> fetch tags again and render
          const getRes2 = await getSummaryTagsByReportHeadId(store.documentID, store.jwt);
          if (instanceId !== currentSummaryInstance) break;

          allSummaryTags = getRes2?.Data?.SummaryTags || [];
          store.summaryTagList = allSummaryTags;
          filtered = allSummaryTags;

          if (allSummaryTags && allSummaryTags.length > 0) {
            summarySelectedNames = normalizeNames(allSummaryTags);
          }

          renderAll();
          await syncOpenChatLock();
          break;
        }

        await new Promise(r => setTimeout(r, 10000));
      }
    } catch (err) {
      console.error("Polling failed:", err);
      // restart polling after a delay if still active instance
      if (instanceId === currentSummaryInstance) {
        setTimeout(pollSummaryUntilDone, 10000);
      }
    }
  }

  // ✅ Shows spinners on the given tags, calls the API, renders its summary model and polls until done
  async function runSummaryRefresh(tagIds: number[], callApi: () => Promise<any>) {
    const ids = new Set(tagIds);
    const previousStatuses = new Map<any, any>();
    let requestDone = false;
    const finishRequest = () => {
      if (requestDone) return;
      requestDone = true;
      requestsInFlight--;
      tagIds.forEach(id => {
        requestPendingTagIds.delete(String(id));
        delete store.reprocessingTagIds[String(id)];
      });
    };

    requestsInFlight++;
    refreshRunning = true;
    tagIds.forEach(id => requestPendingTagIds.add(String(id)));

    setReanalyzeButtonState(false);
    disableActionButtons(true);
    isSummaryLoading = true;
    currentSummaryStatus = 1;

    try {
      // Start individual tag spinners immediately
      allSummaryTags.filter(t => ids.has(getSummaryTagId(t))).forEach(t => {
        previousStatuses.set(t, t.Status);
        t.Status = "0";
        store.reprocessingTagIds[String(getSummaryTagId(t))] = true;
      });
      renderRows();

      const res = await callApi();
      if (res?.Status === false) {
        throw new Error(res.Message || "Summary refresh was rejected.");
      }

      // From here on the statuses returned by the API drive the spinners
      finishRequest();

      if (instanceId !== currentSummaryInstance) return;

      // Immediately update state and UI from response
      if (res?.Data?.SummaryTags) {
        allSummaryTags = res.Data.SummaryTags;
        store.summaryTagList = allSummaryTags;
        store.sourceSummaryList = deduplicateSummarySources(res.Data.SummarySources || []);
        currentSummaryStatus = res.Data.SummaryTagGenerated;
        filtered = allSummaryTags;

        if (allSummaryTags.length > 0) {
          summarySelectedNames = normalizeNames(allSummaryTags);
        }

        renderAll();
        await syncOpenChatLock();
      }

      // poll again until done
      await pollSummaryUntilDone();

    } catch (err) {
      console.error("Refresh failed:", err);
      finishRequest();
      refreshRunning = false;
      previousStatuses.forEach((status, tag) => (tag.Status = status));
      toaster("Failed to refresh summary tags", "error");
      if (instanceId === currentSummaryInstance) {
        currentSummaryStatus = 2;
        renderAll();
        await syncOpenChatLock();
      }
    } finally {
      if (instanceId === currentSummaryInstance) {
        setReanalyzeButtonState(true);
        disableActionButtons(false);
        isSummaryLoading = false;
      }
    }
  }

  // ✅ Re-analyze the draft and refresh all, selected or none of the summary tags
  reanalyzeBtn?.addEventListener('click', async () => {
    if (isSummaryLoading || reanalyzeBtn.classList.contains("disabled")) return;

    const choice = await openSummaryTagPicker({
      title: "Re-analyze Draft",
      message: "Which summary tags do you want to refresh?",
      confirmLabel: "Re-analyze",
      tags: allSummaryTags,
      showScope: true
    });
    if (!choice || isSummaryLoading || instanceId !== currentSummaryInstance) return;

    // No tag spinners in this case, so say that the request is running
    if (choice.scope === 'none') toaster("Re-analyzing draft...", "success");

    await runSummaryRefresh(choice.tagIds, async () => refreshSummaryMode({
      ReportHeadID: Number(store.documentID),
      RefreshSummaryTag: choice.scope !== 'none',
      SummaryTagIDs: choice.tagIds,
      ActiveDocument: await getWordAsBase64()
    }, store.jwt));
  });

  // ✅ Reprocess only the selected tags, without re-analyzing the draft
  reprocessBtn?.addEventListener('click', async () => {
    if (isSummaryLoading || reprocessBtn.classList.contains("disabled")) return;

    const choice = await openSummaryTagPicker({
      title: "Reprocess Tags",
      message: "Select the summary tags to reprocess.",
      confirmLabel: "Reprocess",
      tags: allSummaryTags,
      showScope: false
    });
    if (!choice || isSummaryLoading || instanceId !== currentSummaryInstance) return;

    await runSummaryRefresh(choice.tagIds, () => reprocessSummaryTags({
      ReportHeadID: Number(store.documentID),
      SummaryTagIDs: choice.tagIds
    }, store.jwt));
  });

  // ✅ Final: run new logic
  await firstLoadAndRender();
  if (instanceId !== currentSummaryInstance) return;

  // Reopen last active Summary Tag if applicable (a chat opened while the page was still polling is already up to date)
  const savedTagId = DocStorage.getItem("currentChatTagId");
  const isChatShown = document.getElementById('chatFooter')?.dataset.chatType === 'Summary';
  if (savedTagId && savedTagId !== "-1" && !isChatShown) {
    store.currentChatTagId = Number(savedTagId);
    const activeTag = allSummaryTags.find(t => (t.ID || t.ReportHeadSummaryTagID) === store.currentChatTagId);
    if (activeTag) {
      const appBody = document.getElementById('app-body')!;
      appBody.innerHTML = '<div class="text-muted p-2">Loading...</div>';
      const { generateCheckboxHistory } = await import("../draft/home");
      generateCheckboxHistory(activeTag, "Summary")
        .catch(() => appBody.innerHTML = '<div class="text-danger p-2">Error loading data</div>')
        .then(html => {
          if (html) {
            appBody.innerHTML = html;
          }
        });
    }
  }
}

// ------------------ Base64 utils (unchanged) ------------------

export function getWordAsBase64(): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 1024 * 1024 },
      result => {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          reject(result.error);
          return;
        }

        const file = result.value;
        const slices: string[] = [];
        let index = 0;

        const getSlice = () => {
          file.getSliceAsync(index, slice => {
            if (slice.status !== Office.AsyncResultStatus.Succeeded) {
              file.closeAsync();
              reject(slice.error);
              return;
            }

            const data = slice.value.data;

            if (typeof data === "string") {
              slices.push(data);
            } else {
              const bytes = new Uint8Array(data);
              slices.push(uint8ToBase64(bytes));
            }

            index++;

            if (index < file.sliceCount) {
              getSlice();
            } else {
              file.closeAsync();
              resolve(slices.join(""));
            }
          });
        };

        getSlice();
      }
    );
  });
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const len = bytes.byteLength;
  for (let i = 0; i < len; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return window.btoa(binary);
}
