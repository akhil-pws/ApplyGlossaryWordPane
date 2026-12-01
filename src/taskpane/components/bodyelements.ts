import { StoreService } from "../services/store.service";
import { wordTableStyles } from "./tablestyles";
import { WatermarkOptions } from "../utils/watermark";

function addtagbody(sponsorOptions, sourceOptions, isSummaryMode = false, showResponseMode = false) {
  const body = `<div class="modal-dialog">
  <div class="modal-content">
    <div class="modal-body p-3 pt-0">
      <form id="genai-form" autocomplete="off" novalidate>
        <!-- Name Field -->
        <div class="mb-3">
          <label for="name" class="form-label"><span class="text-danger">*</span> Name</label>
          <input type="text" class="form-control" id="name" required>
          <div class="invalid-feedback">Name is required.</div>
          <div id="submition-error" class="invalid-feedback" style="display: none;"></div>

        </div>

        <!-- Description Field -->
        <div class="mb-3">
          <label for="description" class="form-label">Description</label>
          <textarea class="form-control" id="description" rows="6"></textarea>
        </div>

      

        <div class="mb-3">
          <label for="source" class="form-label">
            ${isSummaryMode ? '' : '<span class="text-danger">*</span> '}
            ${isSummaryMode ? 'Additional Source Type' : 'Primary Source Type'}
          </label>
          <div class="dropdown w-100">
            <button 
              class="btn btn-white border w-100 text-start d-flex justify-content-between align-items-center dropdown-toggle" 
              type="button" 
              id="sourceDropdown" 
              data-bs-toggle="dropdown" 
              aria-expanded="false" 
              >
              <span id="sourceDropdownLabel">Select Source</span>
              <span class="dropdown-toggle-icon"></span>
            </button>
            <ul class="dropdown-menu w-100 p-2" aria-labelledby="sourceDropdown" style="box-shadow: 0 4px 8px rgba(0,0,0,0.1);">
              <li class="source-dropdown-item dropdown-item p-2" style="cursor: pointer;">
                <div class="form-check">
                  <input class="form-check-input" type="checkbox" value="selectAll" id="sourceSelectAll">
                  <label class="form-check-label" for="sourceSelectAll">Select All</label>
                </div>
              </li>
              ${sourceOptions}
            </ul>
          </div>
          <div class="invalid-feedback" id="primarySourceError" style="display:none;">
            ${isSummaryMode ? 'Additional Source Type is required.' : 'Primary Source is required.'}
          </div>

        </div>

        <!-- Prompt Field -->
        <div class="mb-3 prompt-box">
          <label for="prompt" class="form-label"><span class="text-danger">*</span> Prompt 
            <small class="text-secondary">(Note: Use # tag for content suggestions)</small>
          </label>
          <textarea class="form-control" id="prompt" rows="6"  required></textarea>
          <div class="invalid-feedback">Prompt is required.</div>
          <div id="mention-dropdown" class="dropdown-menu"></div>
        </div>

        ${showResponseMode ? `<!-- Default Response Mode (0 = Standard, 1 = Agent) -->
        <div class="mb-3">
          <label for="responseMode" class="form-label"><span class="text-danger">*</span> Default Response Mode</label>
          <select class="form-select" id="responseMode" required>
            <option value="" selected disabled>Select Response Mode</option>
            <option value="0">Standard</option>
            <option value="1">Agent</option>
          </select>
          <div class="invalid-feedback">Default Response Mode is required.</div>
        </div>` : ''}

        <!-- Save Globally Checkbox -->
        <div class="form-check mb-3">
          <input type="checkbox" class="form-check-input" id="saveGlobally">
          <label class="form-check-label" for="saveGlobally">Save Globally</label>
        </div>

        <!-- Available to All Sponsors Checkbox -->
        <div class="form-check mb-3">
          <input type="checkbox" class="form-check-input" id="isAvailableForAll" disabled>
          <label class="form-check-label" for="isAvailableForAll">Available to All Sponsors</label>
        </div>

        <!-- Sponsor Dropdown -->
        <div class="mb-3">
          <label for="sponsor" class="form-label"><span class="text-danger">*</span> Sponsor</label>
          <div class="dropdown w-100">
            <button 
              class="btn btn-white border w-100 text-start d-flex justify-content-between align-items-center dropdown-toggle" 
              type="button" 
              id="sponsorDropdown" 
              data-bs-toggle="dropdown" 
              aria-expanded="false" 
              disabled>
              <span id="sponsorDropdownLabel">Select Sponsors</span>
              <span class="dropdown-toggle-icon"></span>
            </button>
            <ul class="dropdown-menu w-100 p-2" aria-labelledby="sponsorDropdown" style="box-shadow: 0 4px 8px rgba(0,0,0,0.1);">
              <li class="sponsor-dropdown-item dropdown-item p-2" style="cursor: pointer;">
                <div class="form-check">
                  <input class="form-check-input" type="checkbox" value="selectAll" id="sponsorSelectAll">
                  <label class="form-check-label" for="sponsorSelectAll">Select All</label>
                </div>
              </li>
              ${sponsorOptions}
            </ul>
          </div>
        </div>

        <!-- Action Buttons -->
        <div class="mt-3 d-flex justify-content-between">
          <span id="cancel-btn-gen-ai" class="fw-bold text-primary my-auto c-pointer">Cancel</span>
          <button type="submit" class="btn btn-primary" id="text-gen-save">Save</button>
        </div>
      </form>
    </div>
  </div>
</div>`

  return body
}



function Confirmationpopup(content: string) {
  const store = StoreService.getInstance();
  const isDark = store.theme === 'Dark';
  const popupClass = isDark ? 'bg-dark text-light' : 'bg-light text-dark';

  const body = `
<div class="modal show d-block" tabindex="-1">
  <div class="modal-dialog">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0">
        <h5 class="fw-bold">Confirmation</h5>
      </div>

      <div class="modal-body">
        <p>${content}</p>
      </div>

      <div class="modal-footer border-0">
        <button type="button" class="btn btn-link ${isDark ? 'text-info' : 'text-primary'}" id="confirmation-popup-cancel">Cancel</button>
        <button type="button" class="btn btn-primary text-white" id="confirmation-popup-confirm">Ok</button>
      </div>
    </div>
  </div>
</div>`;
  return body;
}


function customizeTablePopup(selectedValue: string, type: string) {
  const store = StoreService.getInstance();
  const isDark = store.theme === "Dark";
  const popupClass = isDark ? "bg-dark text-light" : "bg-light text-dark";
  const header = type === "Custom" ? "Customized Tables" : "Default Tables";
  const sourceList = type === "Custom" ? store.customTableStyle : wordTableStyles;
  const warningContent = type === "Custom" ? '' : '<small class="text-secondary font-italic">Warning: The previewed table colors may vary depending on the accent or theme currently selected in Word.</small>'
  const dropdown = `
    <select class="form-select mb-2 ${popupClass}" id="confirmation-popup-dropdown">
      ${sourceList
      .map(opt => {
        const value = type === "Custom" ? opt.Name : opt.style;
        const isSelected = value === selectedValue;
        const text = type === "Custom" ? opt.Name : opt.style;

        return `<option value="${value}" ${isSelected ? "selected" : ""}>
                    ${text}
                  </option>`;
      })
      .join("")}
    </select>
  `;

  const tablePreview = `
    <div class="table-responsive">
      <table class="table table-bordered table-sm" id="confirmation-popup-table-preview">
        <thead>
          <tr>
            <th>Header 1</th>
            <th>Header 2</th>
            <th>Header 3</th>
          </tr>
        </thead>
        <tbody>
          <tr style="color:black;">
            <td>Data 1</td>
            <td>Data 2</td>
            <td>Data 3</td>
          </tr>
          <tr style="background-color:white;color:black;">
            <td>Data 4</td>
            <td>Data 5</td>
            <td>Data 6</td>
          </tr>
          <tr style="color:black;" >
            <td>Data 7</td>
            <td>Data 8</td>
            <td>Data 9</td>
          </tr>
        </tbody>
      </table>
    </div>
  `;

  return `
<div class="modal show d-block" tabindex="-1">
  <div class="modal-dialog">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0">
        <h5 class="fw-bold">${header}</h5>
      </div>

      <div class="modal-body">
        ${dropdown}
        ${tablePreview}
        ${warningContent}
      </div>

      <div class="modal-footer border-0">
        <button type="button" class="btn btn-link ${isDark ? "text-info" : "text-primary"}" id="confirmation-popup-cancel">Cancel</button>
        <button type="button" class="btn btn-primary text-white" id="confirmation-popup-confirm">Ok</button>
      </div>
    </div>
  </div>
</div>
  `;
}

function DataModalPopup(selectedData) {
  const store = StoreService.getInstance();
  const isDark = store.theme === 'Dark';
  const popupClass = isDark ? 'bg-dark text-light' : 'bg-light text-dark';

  const hasEvidences = selectedData?.Data && selectedData.Data.length > 0;

  let bodyContent = '';
  if (hasEvidences) {
    bodyContent = `
      <div class="row g-2 list-height">
        ${selectedData.Data.map(item => `
          <div class="col-md-12 mt-3">
            <div class="border rounded p-2 ${isDark ? 'bg-secondary text-light' : 'bg-light text-dark'} shadow-sm h-100">
              <div class="fw-bold small text-truncate" title="${item.FileName}">
                ${item.FileName}
              </div>
              <div class="text-muted small mb-1">Page: ${item.PageNumber}</div>
              <div class="small" style="white-space: normal;">
                ${item.Sentence}
              </div>
            </div>
          </div>
        `).join('')}
      </div>`;
  } else {
    const message = "No reference details are available for this response. The AI model did not provide source references.";

    bodyContent = `
      <div class="p-3 mb-3" style="background-color: #f0f8ff; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.05); border-left: 4px solid #0056b3 !important;">
        <div style="color: #6c757d; white-space: normal; font-size: 0.9rem; line-height: 1.4;">
          ${message}
        </div>
      </div>`;
  }

  return `
<div class="modal show d-block" tabindex="-1">
  <div class="modal-dialog modal-lg">
    <div class="modal-content p-2 ${popupClass}">
      <div class="modal-header flex-column align-items-start border-0">
        <span class="fw-bold mb-3">${selectedData?.Name || ''}</span>
        <span class="d-block list-height">${selectedData?.UserValue || ''}</span>
        ${selectedData?.Sources ? `
        <hr class="${isDark ? 'border-light' : 'border-dark'}">
        <div class="d-flex align-items-start flex-wrap">
          <span class="fw-bold me-2">Selected Sources :</span>
          <div class="d-flex flex-wrap gap-1">
            ${selectedData.Sources.map(source => `
              <span class="badge ${isDark ? 'text-bg-secondary' : 'text-bg-info'}">${source.FileName}</span>
            `).join('')}
          </div>
        </div>` : ''}
      </div>

      <div class="modal-body p-3 add-ai-gen">
        ${bodyContent}

        <div class="d-flex w-100 justify-content-end mt-3 align-items-center">
          <button type="button" class="btn btn-primary text-white" id="datamodel-popup-ok">OK</button>
        </div>
      </div>
    </div>
  </div>
</div>`;
}



function toaster(message: string, type: string) {
  const icon = type === 'success' ? 'fa-check-circle' : 'fa-exclamation-circle';
  // const color = type === 'success' ? '#28a745' : '#dc3545';
  const color = `#ffffff`
  const body = `<div class="toast show" style="position: fixed; top: 10px; right: 10px; z-index: 1050; max-width: fit-content; background-color: #808080; color: #ffffff;">
    <div class="toast-body">
         <i class="fa ${icon} me-2" style="color: ${color};"></i> ${message}
    </div>
  </div>`;

  document.getElementById('toastr').innerHTML = body;
  setTimeout(() => {
    document.getElementById('toastr').innerHTML = ``;
  }, 4000);
}

// Modes offered in the header mode pill (Review Mode is hidden for now)
const modeOptions = [
  { mode: 'Home', id: 'home', label: 'Draft Mode', icon: 'fa-pen', description: 'Create content directly from the source documents' },
  { mode: 'Summary', id: 'summary-mode', label: 'Summary Mode', icon: 'fa-wand-magic-sparkles', description: 'Create summary sections based on this draft' },
];

function logoheader(storedUrl) {
  const store = StoreService.getInstance();
  const themeicon = store.theme === 'Dark' ? 'fa-sun' : 'fa-moon'
  const activeMode = modeOptions.find(option => option.mode === store.mode) || modeOptions[0];
  const modeItems = modeOptions.map(option => `
          <li>
            <a class="dropdown-item mode-menu-item ${option.mode === activeMode.mode ? 'mode-active' : ''}" href="#" id="${option.id}" data-mode="${option.mode}" role="menuitemradio" aria-checked="${option.mode === activeMode.mode}">
              <span class="mode-menu-icon"><i class="fa ${option.icon}" aria-hidden="true"></i></span>
              <span class="mode-menu-text">
                <span class="mode-menu-title">${option.label}</span>
                <span class="mode-menu-desc">${option.description}</span>
              </span>
              <i class="fa fa-check mode-menu-check" aria-hidden="true"></i>
            </a>
          </li>`).join('');
  const body = `
    <img id="main-logo" src="${storedUrl}/assets/logo.png" alt="" class="logo">
    <div class="icon-nav me-3">
    <div class="dropdown d-inline-block me-3">
        <button type="button" class="mode-pill" id="modeDropdown" data-bs-toggle="dropdown" aria-expanded="false" aria-haspopup="menu" title="Switch mode">
          <i class="fa ${activeMode.icon} mode-pill-icon" aria-hidden="true"></i>
          <span class="mode-pill-label">${activeMode.label}</span>
          <i class="fa fa-chevron-down mode-pill-caret" aria-hidden="true"></i>
        </button>
        <ul class="dropdown-menu dropdown-menu-end mode-menu" aria-labelledby="modeDropdown" aria-label="Assistant mode">
          <li class="mode-menu-header">Switch mode</li>
          ${modeItems}
        </ul>
      </div>


      <div class="dropdown d-inline">
        <i class="fa fa-tools c-pointer me-3" id="settingsDropdown" data-bs-toggle="dropdown" aria-expanded="false" title="Settings"></i>
        <ul class="dropdown-menu" aria-labelledby="settingsDropdown">
         <li>
            <a class="dropdown-item" href="#" id="predefined-table">
              <i class="fa fa-table me-2" aria-hidden="true"></i> Default Tables
            </a>
          </li>
          <li>
            <a class="dropdown-item" href="#" id="customized-table">
              <i class="fa fa-brush me-2" aria-hidden="true"></i> Customized Tables
            </a>
          </li>
          <li>
            <a class="dropdown-item" href="#" id="default-text-style">
              <i class="fa fa-font me-2" aria-hidden="true"></i> Default Text Style
            </a>
          </li>
          <li>
            <a class="dropdown-item" href="#" id="customized-style">
              <i class="fa fa-palette me-2" aria-hidden="true"></i> Customized Styles
            </a>
          </li>
          <li>
            <a class="dropdown-item" href="#" id="configure-watermark">
              <i class="fa fa-stamp me-2" aria-hidden="true"></i> Configure Watermark
            </a>
          </li>
          <li><hr class="dropdown-divider"></li>
        <li>
            <a class="dropdown-item" href="#" id="define-formatting">
              <i class="fa fa-sliders-h me-2" aria-hidden="true"></i> Define Formatting
            </a>
          </li>
          <li>
            <a class="dropdown-item disabled-link" href="#" id="glossary" tabindex="-1" aria-disabled="true">
              <i class="fa fa-book me-2" aria-hidden="true"></i> Apply Glossary
            </a>
          </li>
          <li>
            <a class="dropdown-item disabled-link" href="#" id="removeFormatting" tabindex="-1" aria-disabled="true">
              <i class="fa fa-eraser me-2" aria-hidden="true"></i> Remove Formatting
            </a>
          </li>
         
        </ul>
      </div>

      <!-- Theme Toggle Icon -->
      <span id="theme-toggle"><i class="fa ${themeicon} c-pointer me-3" title="Toggle Theme"></i></span>

      <i class="fa fa-sign-out c-pointer me-3" id="logout" title="Logout"></i>
    </div>    
  `
  return body;
}

const navTabs = `<ul class="nav nav-tabs" id="tabList" role="tablist">
  <li class="nav-item">
    <a class="nav-link active" id="tag-tab" data-bs-toggle="tab" href="#tag" role="tab">Tag</a>
  </li>
  <li class="nav-item">
    <a class="nav-link" id="prompt-tab" data-bs-toggle="tab" href="#prompt" role="tab">Prompt Builder</a>
  </li>
</ul>

<div class="tab-content p-3 border border-top-0">
  <div class="tab-pane fade show active" id="add-tag-body" role="tabpanel" aria-labelledby="tag-tab">
  </div>
  <div class="tab-pane fade" id="add-prompt-template" role="tabpanel" aria-labelledby="prompt-tab">
  </div>
</div>
`



const promptbuilderbody = `<div>hi</div>`


function customizeTextStylePopup(selectedValue: string, availableStyles: string[]) {
  const store = StoreService.getInstance();
  const isDark = store.theme === "Dark";
  const popupClass = isDark ? "bg-dark text-light" : "bg-light text-dark";
  const selectClass = isDark ? "bg-dark text-light border-light" : "bg-white text-dark border-dark";

  if (selectedValue && !availableStyles.includes(selectedValue)) {
    availableStyles.push(selectedValue);
    availableStyles.sort((a, b) => a.localeCompare(b));
  }

  const dropdown = `
    <div class="mb-3">
      <label for="text-style-dropdown" class="form-label fw-bold">Select Default Paragraph Style</label>
      <select class="form-select ${selectClass}" id="text-style-dropdown" style="max-height: 200px;">
        ${availableStyles
      .map(style => {
        const isSelected = style === selectedValue;
        return `<option value="${style}" ${isSelected ? "selected" : ""}>${style}</option>`;
      })
      .join("")}
      </select>
    </div>
  `;

  const previewContainer = `
    <div class="mb-3">
      <label class="form-label fw-bold">Style Preview</label>
      <div id="text-style-preview" class="p-3 border rounded text-center style-preview-box" style="max-height: 150px; max-width: 100%; overflow: auto; min-height: 80px; display: flex; flex-direction: column; transition: all 0.3s ease; box-sizing: border-box;">
        Preview Text
      </div>
    </div>
  `;

  return `
<div class="modal show d-block" tabindex="-1">
  <div class="modal-dialog">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0">
        <h5 class="fw-bold">Default Text Style</h5>
      </div>

      <div class="modal-body">
        ${dropdown}
        ${previewContainer}
        <div class="alert alert-info py-2 small" role="alert">
          This lists all paragraph styles available in the current Word document. The selected style will be applied by default to all inserted AI text content.
        </div>
      </div>

      <div class="modal-footer border-0">
        <button type="button" class="btn btn-link ${isDark ? "text-info" : "text-primary"}" id="text-style-popup-cancel">Cancel</button>
        <button type="button" class="btn btn-primary text-white" id="text-style-popup-confirm">Ok</button>
      </div>
    </div>
  </div>
</div>
  `;
}

function customizedStylePopup(selectedValue: string, availableStyles: any[]) {
  const store = StoreService.getInstance();
  const isDark = store.theme === "Dark";
  const popupClass = isDark ? "bg-dark text-light" : "bg-light text-dark";
  const selectClass = isDark ? "bg-dark text-light border-light" : "bg-white text-dark border-dark";

  const dropdown = `
    <div class="mb-3">
      <label for="customized-style-dropdown" class="form-label fw-bold">Select Customized Style</label>
      <select class="form-select ${selectClass} mb-3" id="customized-style-dropdown">
        ${availableStyles
      .map(style => {
        const isSelected = style.id === selectedValue;
        return `<option value="${style.id}" ${isSelected ? "selected" : ""}>${style.name}</option>`;
      })
      .join("")}
      </select>
    </div>
  `;

  const previewContainer = `
    <div class="mb-3">
      <label class="form-label fw-bold">Style Preview</label>
      <div id="customized-style-preview" class="p-3 border rounded text-center style-preview-box" style="max-height: 150px; max-width: 100%; overflow: auto; min-height: 80px; display: flex; flex-direction: column; transition: all 0.3s ease; box-sizing: border-box;">
        Preview Text
      </div>
    </div>
  `;

  return `
<div class="modal show d-block" tabindex="-1">
  <div class="modal-dialog">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0">
        <h5 class="fw-bold">Customized Styles</h5>
      </div>

      <div class="modal-body">
        ${dropdown}
        ${previewContainer}
        <div class="alert alert-info py-2 small" role="alert">
          Select a style configuration to apply when inserting generated AI text.
        </div>
      </div>

      <div class="modal-footer border-0">
        <button type="button" class="btn btn-link ${isDark ? "text-info" : "text-primary"}" id="customized-style-popup-cancel">Cancel</button>
        <button type="button" class="btn btn-primary text-white" id="customized-style-popup-confirm">Ok</button>
      </div>
    </div>
  </div>
</div>
  `;
}

const WATERMARK_FONTS = ["Calibri", "Arial", "Segoe UI", "Times New Roman", "Georgia", "Verdana", "Courier New"];
const WATERMARK_ROTATIONS = [
  { value: 315, label: "Diagonal (up)" },
  { value: 45, label: "Diagonal (down)" },
  { value: 0, label: "Horizontal" },
  { value: 270, label: "Vertical" },
];

function watermarkPopup(options: WatermarkOptions) {
  const store = StoreService.getInstance();
  const isDark = store.theme === "Dark";
  const popupClass = isDark ? "bg-dark text-light" : "bg-light text-dark";
  const inputClass = isDark ? "bg-dark text-light border-light" : "bg-white text-dark";
  const esc = (v: string) => String(v).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
  const opt = (value: string | number, label: string, selected: boolean) =>
    `<option value="${value}" ${selected ? "selected" : ""}>${label}</option>`;

  const fonts = WATERMARK_FONTS.includes(options.fontFamily) ? WATERMARK_FONTS : [options.fontFamily, ...WATERMARK_FONTS];
  const rotations = WATERMARK_ROTATIONS.some(r => r.value === options.rotation)
    ? WATERMARK_ROTATIONS
    : [...WATERMARK_ROTATIONS, { value: options.rotation, label: `${options.rotation}°` }];
  const isCustomH = typeof options.horizontal === "number";
  const isCustomV = typeof options.vertical === "number";

  return `
<div class="modal show d-block" tabindex="-1">
  <div class="modal-dialog modal-dialog-scrollable">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0 pb-0">
        <h5 class="fw-bold mb-0">Configure Watermark</h5>
      </div>

      <div class="modal-body small">
        <div class="d-flex justify-content-center mb-3">
          <div id="wm-preview-page" class="border rounded position-relative overflow-hidden bg-white" style="width:170px;height:220px;">
            <div id="wm-preview-margin" class="position-absolute" style="border:1px dashed #d0d0d0;"></div>
            <div id="wm-preview-text" class="position-absolute text-nowrap d-flex align-items-center justify-content-center" style="line-height:1;"></div>
          </div>
        </div>

        <div class="mb-2">
          <label for="wm-text" class="form-label fw-bold mb-1">Text</label>
          <input type="text" class="form-control form-control-sm ${inputClass}" id="wm-text" maxlength="100" value="${esc(options.text)}">
        </div>

        <div class="row g-2 mb-2">
          <div class="col-7">
            <label for="wm-font" class="form-label fw-bold mb-1">Font</label>
            <select class="form-select form-select-sm ${inputClass}" id="wm-font">
              ${fonts.map(f => opt(esc(f), esc(f), f === options.fontFamily)).join("")}
            </select>
          </div>
          <div class="col-5 d-flex align-items-end gap-3 pb-1">
            <div class="form-check mb-0">
              <input class="form-check-input" type="checkbox" id="wm-bold" ${options.bold ? "checked" : ""}>
              <label class="form-check-label fw-bold" for="wm-bold">B</label>
            </div>
            <div class="form-check mb-0">
              <input class="form-check-input" type="checkbox" id="wm-italic" ${options.italic ? "checked" : ""}>
              <label class="form-check-label fst-italic" for="wm-italic">I</label>
            </div>
          </div>
        </div>

        <div class="row g-2 mb-2">
          <div class="col-4">
            <label for="wm-color" class="form-label fw-bold mb-1">Colour</label>
            <input type="color" class="form-control form-control-sm form-control-color w-100" id="wm-color" value="${esc(options.color)}">
          </div>
          <div class="col-8">
            <label for="wm-opacity" class="form-label fw-bold mb-1">Opacity: <span id="wm-opacity-value">${Math.round(options.opacity * 100)}%</span></label>
            <input type="range" class="form-range" id="wm-opacity" min="0" max="100" step="5" value="${Math.round(options.opacity * 100)}">
          </div>
        </div>

        <div class="row g-2 mb-2">
          <div class="col-6">
            <label for="wm-rotation" class="form-label fw-bold mb-1">Layout</label>
            <select class="form-select form-select-sm ${inputClass}" id="wm-rotation">
              ${rotations.map(r => opt(r.value, r.label, r.value === options.rotation)).join("")}
            </select>
          </div>
          <div class="col-3">
            <label for="wm-width" class="form-label fw-bold mb-1">Width (pt)</label>
            <input type="number" class="form-control form-control-sm ${inputClass}" id="wm-width" min="10" max="1000" value="${options.widthPt}">
          </div>
          <div class="col-3">
            <label for="wm-height" class="form-label fw-bold mb-1">Height (pt)</label>
            <input type="number" class="form-control form-control-sm ${inputClass}" id="wm-height" min="5" max="1000" value="${options.heightPt}">
          </div>
        </div>

        <div class="row g-2 mb-2">
          <div class="col-6">
            <label for="wm-horizontal" class="form-label fw-bold mb-1">Horizontal</label>
            <select class="form-select form-select-sm ${inputClass}" id="wm-horizontal">
              ${["left", "center", "right"].map(v => opt(v, v[0].toUpperCase() + v.slice(1), options.horizontal === v)).join("")}
              ${opt("custom", "Offset (pt)", isCustomH)}
            </select>
            <input type="number" class="form-control form-control-sm mt-1 ${inputClass} ${isCustomH ? "" : "d-none"}" id="wm-horizontal-offset" placeholder="pt from left" value="${isCustomH ? options.horizontal : 0}">
          </div>
          <div class="col-6">
            <label for="wm-vertical" class="form-label fw-bold mb-1">Vertical</label>
            <select class="form-select form-select-sm ${inputClass}" id="wm-vertical">
              ${["top", "center", "bottom"].map(v => opt(v, v[0].toUpperCase() + v.slice(1), options.vertical === v)).join("")}
              ${opt("custom", "Offset (pt)", isCustomV)}
            </select>
            <input type="number" class="form-control form-control-sm mt-1 ${inputClass} ${isCustomV ? "" : "d-none"}" id="wm-vertical-offset" placeholder="pt from top" value="${isCustomV ? options.vertical : 0}">
          </div>
        </div>

        <div class="row g-2 mb-2">
          <div class="col-6">
            <label for="wm-relative" class="form-label fw-bold mb-1">Position relative to</label>
            <select class="form-select form-select-sm ${inputClass}" id="wm-relative">
              ${opt("margin", "Margins", options.relativeTo === "margin")}
              ${opt("page", "Page edge", options.relativeTo === "page")}
            </select>
          </div>
          <div class="col-6 d-flex align-items-end pb-1">
            <div class="form-check mb-0">
              <input class="form-check-input" type="checkbox" id="wm-behind" ${options.behindText ? "checked" : ""}>
              <label class="form-check-label" for="wm-behind">Behind text</label>
            </div>
          </div>
        </div>

        <div class="alert alert-info py-2 mb-0" role="alert">
          The watermark is added when AI tags, summary tags or properties are inserted. Saving also updates the watermark already in this document.
        </div>
      </div>

      <div class="modal-footer border-0 justify-content-between">
        <button type="button" class="btn btn-link ${isDark ? "text-info" : "text-primary"} px-0" id="wm-reset">Reset to defaults</button>
        <div>
          <button type="button" class="btn btn-link ${isDark ? "text-info" : "text-primary"}" id="wm-cancel">Cancel</button>
          <button type="button" class="btn btn-primary text-white" id="wm-save">Save</button>
        </div>
      </div>
    </div>
  </div>
</div>
  `;
}

function PromptBuilderModalPopup() {
  const store = StoreService.getInstance();
  const isDark = store.theme === 'Dark';
  const popupClass = isDark ? 'bg-dark text-light' : 'bg-light text-dark';

  return `
<div class="modal show d-block" tabindex="-1">
  <div class="modal-dialog">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0">
        <h5 class="fw-bold">Prompt Builder</h5>
      </div>

      <div class="modal-body" style="max-height: 400px; overflow-y: auto;">
        <div class="form-group mb-3">
          <label class='form-label'><span class="text-danger">*</span> Prompt Builder Template</label>
          <select id="promptBuilderTemplatePopup" class="form-select ${isDark ? 'bg-secondary text-light border-secondary' : ''}">
            <option value="" disabled selected>Select a template</option>
          </select>
          <div id="templateErrorPopup" class="invalid-feedback d-none">Type is required.</div>
        </div>

        <div id="fieldsContainerPopup"></div>

        <div class="form-group mb-3" id="previewContainerPopup" style="display: none;">
          <label class="mb-2 fw-bold">Preview</label>
          <div id="previewPopup" class="form-control border p-2 ${isDark ? 'bg-secondary text-light border-secondary' : 'bg-light text-dark'}" style="min-height: 50px; white-space: pre-wrap; word-break: break-word;"></div>
        </div>
      </div>

      <div class="modal-footer border-0">
        <button type="button" class="btn btn-link ${isDark ? 'text-info' : 'text-primary'}" id="prompt-builder-popup-cancel">Cancel</button>
        <button type="button" class="btn btn-primary text-white" id="prompt-builder-popup-insert" disabled>Insert</button>
      </div>
    </div>
  </div>
</div>`;
}

function ReasonForChangePopup(header: string = 'Reason for Change', maxLength: number = 500) {
  const store = StoreService.getInstance();
  const isDark = store.theme === 'Dark';
  const popupClass = isDark ? 'bg-dark text-light' : 'bg-light text-dark';

  return `
<div class="modal show d-block" tabindex="-1" role="dialog" aria-modal="true" aria-labelledby="reason-for-change-title">
  <div class="modal-dialog">
    <div class="modal-content ${popupClass}">
      <div class="modal-header border-0">
        <h5 class="fw-bold" id="reason-for-change-title">${header}</h5>
      </div>

      <div class="modal-body">
        <label class="form-label" for="reason-for-change-input"><span class="text-danger">*</span> Reason for Change</label>
        <textarea class="form-control ${isDark ? 'bg-secondary text-light border-secondary' : ''}" id="reason-for-change-input"
          rows="4" maxlength="${maxLength}" placeholder="Enter reason for change"></textarea>
        <div id="reason-for-change-error" class="invalid-feedback d-none"></div>
      </div>

      <div class="modal-footer border-0">
        <button type="button" class="btn btn-link ${isDark ? 'text-info' : 'text-primary'}" id="reason-for-change-cancel">Cancel</button>
        <button type="button" class="btn btn-primary text-white" id="reason-for-change-save">Save</button>
      </div>
    </div>
  </div>
</div>`;
}

function NewChatSourceModalPopup(sourceList: any[] = [], defaultTitle: string = 'New Chat', type: string = 'AITag') {
  const store = StoreService.getInstance();
  const isDark = store.theme === 'Dark';
  const popupBg = isDark ? 'bg-dark text-light' : 'bg-white text-dark';
  const itemBorder = isDark ? 'border-secondary' : 'border-light';

  // Group sources if grouped, or present unified list
  const groups: { [key: string]: any[] } = {};
  sourceList.forEach((item: any) => {
    const group = item.GroupName || item.SourceType || 'Document Sources';
    if (!groups[group]) groups[group] = [];
    groups[group].push(item);
  });

  const groupKeys = Object.keys(groups);

  const groupHtml = groupKeys.map((groupName, gIdx) => {
    const items = groups[groupName];
    const itemsHtml = items.map((src: any, sIdx: number) => {
      const name = src.SourceName || src.FileName || src.SourceValue || `Source ${sIdx + 1}`;
      const val = src.VectorID ? String(src.VectorID) : (src.SourceValue || name);
      const safeName = String(name).replace(/"/g, '&quot;');
      return `
        <div class="d-flex align-items-center py-2 ps-4 pe-3 border-bottom ${itemBorder} source-item-row gap-2" data-search-text="${safeName.toLowerCase()}">
          <input class="form-check-input single-source-checkbox m-0 flex-shrink-0" type="checkbox" value="${val}" data-vector-id="${src.VectorID || ''}" data-group-index="${gIdx}" id="new-chat-src-${gIdx}-${sIdx}" checked>
          <label class="form-check-label small text-truncate flex-grow-1 m-0 c-pointer d-flex align-items-center gap-2" for="new-chat-src-${gIdx}-${sIdx}" title="${safeName}">
            <i class="fa-regular fa-file-lines text-muted flex-shrink-0"></i>
            <span class="text-truncate">${name}</span>
          </label>
        </div>
      `;
    }).join('');

    return `
      <div class="source-group-section mb-3">
        <div class="d-flex align-items-center px-3 py-2 bg-light text-dark fw-bold small rounded-top border gap-2">
          <input class="form-check-input group-source-checkbox m-0 flex-shrink-0" type="checkbox" data-group-index="${gIdx}" id="group-chk-${gIdx}" checked>
          <label class="form-check-label text-truncate flex-grow-1 m-0 c-pointer" for="group-chk-${gIdx}">${groupName}</label>
        </div>
        <div class="border border-top-0 rounded-bottom">
          ${itemsHtml}
        </div>
      </div>
    `;
  }).join('');

  return `
<div class="modal show d-block" tabindex="-1" style="background: rgba(0,0,0,0.5); z-index: 1055;">
  <div class="modal-dialog modal-dialog-centered" style="max-width: 480px;">
    <div class="modal-content shadow-lg border-0 ${popupBg}">
      <div class="modal-header border-bottom px-3 py-2.5 d-flex align-items-center justify-content-between">
        <div class="d-flex align-items-center">
          <i class="fa fa-plus-circle text-primary me-2"></i>
          <h6 class="modal-title fw-bold m-0" style="font-size: 14px;">Start New Conversation</h6>
        </div>
        <button type="button" class="btn-close ${isDark ? 'btn-close-white' : ''}" id="new-chat-close-x" aria-label="Close"></button>
      </div>

      <div class="modal-body px-3 py-3" style="max-height: 420px; overflow-y: auto;">
        <p class="small text-muted mb-2.5">Select knowledge sources to include for this conversation thread:</p>

        <!-- Search and Select All Toolbar -->
        <div class="d-flex align-items-center justify-content-between mb-3 gap-3">
          <div class="input-group input-group-sm flex-grow-1">
            <span class="input-group-text ${isDark ? 'bg-secondary text-light border-secondary' : ''}"><i class="fa fa-search small"></i></span>
            <input type="text" class="form-control form-control-sm ${isDark ? 'bg-secondary text-light border-secondary' : ''}" id="new-chat-source-search" placeholder="Search sources...">
          </div>
          <div class="d-flex align-items-center gap-1.5 flex-shrink-0">
            <input class="form-check-input m-0" type="checkbox" id="new-chat-select-all" checked>
            <label class="form-check-label small fw-semibold m-0 c-pointer ms-1" for="new-chat-select-all">Select All</label>
          </div>
        </div>

        <div id="new-chat-source-list-container" style="max-height: 250px; overflow-y: auto;">
          ${groupHtml || '<div class="p-3 text-center text-muted small">No source documents available.</div>'}
        </div>

        <div id="new-chat-source-error" class="text-danger small mt-2 d-none">
          <i class="fa fa-exclamation-triangle me-1"></i> Please select at least one source document.
        </div>
      </div>

      <div class="modal-footer border-top px-3 py-2.5 d-flex justify-content-between align-items-center">
        <span class="badge bg-primary text-white rounded-pill small" id="new-chat-selected-badge">${sourceList.length} Selected</span>
        <div>
          <button type="button" class="btn btn-sm btn-outline-secondary me-2" id="new-chat-cancel-btn">Cancel</button>
          <button type="button" class="btn btn-sm btn-primary text-white shadow-sm" id="new-chat-confirm-btn">Start Chat</button>
        </div>
      </div>
    </div>
  </div>
</div>
  `;
}

export { modeOptions, ReasonForChangePopup, navTabs, addtagbody, promptbuilderbody, logoheader, Confirmationpopup, toaster, DataModalPopup, customizeTablePopup, customizeTextStylePopup, customizedStylePopup, watermarkPopup, PromptBuilderModalPopup, NewChatSourceModalPopup };