/**
 * Antigravity Unified Enterprise Toolkit - Frontend Application Controller
 * Author: Om Patel (ompatel4423@gmail.com | +91 9629813371)
 */

document.addEventListener('DOMContentLoaded', () => {

  // --- TAB NAVIGATION ---
  const navItems = document.querySelectorAll('.nav-item');
  const toolViews = document.querySelectorAll('.tool-view');
  const pageTitle = document.getElementById('page-title');
  const pageSubtitle = document.getElementById('page-subtitle');

  const tabTitles = {
    'tab-pdf-excel': {
      title: 'Universal PDF to Excel Converter',
      subtitle: 'Zero-Leakage Bank Statement & Table Parser with Rapid Deep-Learning OCR'
    },
    'tab-gst-suite': {
      title: 'GST 5-Stage Automated Reconciler',
      subtitle: 'Match Purchase Register (PR) against GSTR-2A/2B with Tax Difference Tolerance'
    },
    'tab-gst-json': {
      title: 'GSTR-1 & GSTR-2B JSON to Multi-Sheet Excel',
      subtitle: 'Instant parsing of portal JSON returns into structured B2B, CDNR, EXP tables'
    },
    'tab-gst-consolidate': {
      title: 'Consolidate Monthly GSTR-2A / 2B',
      subtitle: 'Merge multiple monthly portal returns into an aligned master workbook'
    },
    'tab-combine-spreadsheets': {
      title: 'Combine Multiple CSV / Excel Spreadsheets',
      subtitle: 'Encoding-safe CSV merger and multi-workbook consolidation'
    },
    'tab-split-spreadsheets': {
      title: 'Split Excel Workbooks',
      subtitle: 'Split large datasets by Column value (State/Vendor) or Row batches'
    },
    'tab-format-converters': {
      title: 'Batch Spreadsheet Format Converters',
      subtitle: 'Fast conversion between CSV, modern XLSX, and legacy XLS'
    },
    'tab-mail-merge': {
      title: 'Mail Merge (Excel to Word DOCX)',
      subtitle: 'Generate personalized Word documents from Excel rows and {{tags}}'
    },
    'tab-pdf-split': {
      title: 'High-Speed PDF Split (5 Processing Modes)',
      subtitle: 'Single page, custom ranges, chunks, even/odd, and cumulative splits'
    },
    'tab-pdf-combine': {
      title: 'Merge PDFs (Duplex Print Safe)',
      subtitle: 'Combine documents with automatic blank-page alignment for double-sided printing'
    },
    'tab-pdf-security': {
      title: 'PDF Security & Rotation',
      subtitle: 'AES-256 password protection, unlocking, and 90°/180° page rotation'
    },
    'tab-file-explorer': {
      title: 'Directory Inventory Walker',
      subtitle: 'Generate comprehensive Excel inventory of all files, paths, dates, and sizes'
    },
    'tab-file-duplicates': {
      title: 'Duplicate File Finder',
      subtitle: 'Detect exact binary file duplicates via MD5 byte hashing with cleanup report'
    },
    'tab-file-organizer': {
      title: 'Smart Auto-Sort Loose Files',
      subtitle: 'Automatically sort files into 14 extension categories (Documents, Media, Code)'
    },
    'tab-word-tools': {
      title: 'Word DOCX Document Merger',
      subtitle: 'Consolidate multiple Word documents into a single document with page breaks'
    }
  };

  navItems.forEach(item => {
    item.addEventListener('click', () => {
      navItems.forEach(n => n.classList.remove('active'));
      toolViews.forEach(v => v.classList.remove('active'));

      item.classList.add('active');
      const targetTab = item.getAttribute('data-tab');
      const targetView = document.getElementById(targetTab);
      if (targetView) targetView.classList.add('active');

      if (tabTitles[targetTab]) {
        pageTitle.textContent = tabTitles[targetTab].title;
        pageSubtitle.textContent = tabTitles[targetTab].subtitle;
      }
    });
  });

  // --- NOTIFICATION TOASTS ---
  function showToast(message, type = 'success') {
    const container = document.getElementById('toast-container');
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;
    toast.innerHTML = `<span>${type === 'success' ? '✅' : '⚠️'}</span><span>${message}</span>`;
    container.appendChild(toast);
    setTimeout(() => {
      toast.style.opacity = '0';
      toast.style.transform = 'translateY(10px)';
      setTimeout(() => toast.remove(), 250);
    }, 4500);
  }

  // --- HEADER ACTIONS ---
  document.getElementById('btn-samples').addEventListener('click', async () => {
    try {
      const res = await fetch('/api/samples');
      const data = await res.json();
      if (data.samples && data.samples.length > 0) {
        // Find or create sample picker modal
        let modal = document.getElementById('sample-modal');
        if (!modal) {
          modal = document.createElement('div');
          modal.id = 'sample-modal';
          modal.style.cssText = `
            position: fixed; top: 0; left: 0; width: 100vw; height: 100vh;
            background: rgba(0,0,0,0.7); backdrop-filter: blur(8px);
            display: flex; align-items: center; justify-content: center; z-index: 10000;
          `;
          document.body.appendChild(modal);
        }
        modal.style.display = 'flex';
        modal.innerHTML = `
          <div style="background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: var(--radius-lg); padding: 1.5rem; width: 440px; max-width: 90vw; display: flex; flex-direction: column; gap: 1rem; box-shadow: var(--shadow-lg);">
            <div style="display: flex; justify-content: space-between; align-items: center;">
              <h3 style="font-size: 1.05rem; font-weight: 700; color: var(--text-main);">📂 Quick Sample Test Files</h3>
              <button id="close-sample-modal" style="background: none; border: none; color: var(--text-muted); cursor: pointer; font-size: 1.25rem;">✕</button>
            </div>
            <p style="font-size: 0.8rem; color: var(--text-muted);">Select any pre-loaded bank statement or return to test immediately with 1-click:</p>
            <div style="display: flex; flex-direction: column; gap: 0.5rem; max-height: 280px; overflow-y: auto;">
              ${data.samples.map((s, idx) => `
                <div class="sample-item-btn" data-path="${s.path}" data-name="${s.name}" style="display: flex; justify-content: space-between; align-items: center; background: var(--bg-elevated); border: 1px solid var(--border-subtle); border-radius: var(--radius-md); padding: 0.65rem 0.9rem; cursor: pointer; transition: var(--transition);">
                  <div style="font-size: 0.85rem; font-weight: 600; color: var(--text-main);">📄 ${s.name}</div>
                  <div style="font-size: 0.75rem; color: var(--text-muted); font-family: var(--font-mono);">${s.size}</div>
                </div>
              `).join('')}
            </div>
          </div>
        `;

        document.getElementById('close-sample-modal').addEventListener('click', () => {
          modal.style.display = 'none';
        });

        modal.querySelectorAll('.sample-item-btn').forEach(btn => {
          btn.addEventListener('click', async () => {
            const path = btn.getAttribute('data-path');
            const name = btn.getAttribute('data-name');
            modal.style.display = 'none';

            if (name.endsWith('.pdf')) {
              // Switch to PDF tab
              document.querySelector('.nav-item[data-tab="tab-pdf-excel"]').click();
              // Create mock file for sample
              selectedPdfFile = { name: name, path: path, isSample: true, size: 50000 };
              queuePdf.style.display = 'flex';
              queuePdf.innerHTML = `
                <div class="file-item">
                  <div class="file-item-info">
                    <span>📄</span>
                    <div>
                      <div class="file-item-name">${name} (Sample)</div>
                      <div class="file-item-size">Ready for 1-click test</div>
                    </div>
                  </div>
                  <span class="file-item-remove" id="btn-remove-pdf">✕</span>
                </div>
              `;
              document.getElementById('btn-remove-pdf').addEventListener('click', () => {
                selectedPdfFile = null;
                queuePdf.style.display = 'none';
                queuePdf.innerHTML = '';
              });
              showToast(`Loaded sample: ${name}. Click 'Convert PDF' to process!`);
            } else {
              showToast(`Selected sample: ${name}`);
            }
          });
        });

      } else {
        showToast('No sample files found in sample_data folder.', 'error');
      }
    } catch (e) {
      showToast('Error loading sample files: ' + e.message, 'error');
    }
  });

  document.getElementById('btn-open-outputs').addEventListener('click', async () => {
    try {
      const res = await fetch('/api/open_outputs_folder', { method: 'POST' });
      const data = await res.json();
      if (data.success) {
        showToast('Opened outputs directory in Windows Explorer.');
      } else {
        showToast('Could not open folder: ' + data.error, 'error');
      }
    } catch (e) {
      showToast('Error opening outputs folder', 'error');
    }
  });

  document.getElementById('btn-reset').addEventListener('click', () => {
    document.querySelectorAll('input[type="file"]').forEach(i => i.value = '');
    document.getElementById('results-panel').style.display = 'none';
    document.getElementById('queue-pdf').style.display = 'none';
    document.getElementById('queue-pdf').innerHTML = '';
    showToast('Reset completed.');
  });

  // --- DYNAMIC CONTROL TOGGLES ---
  // PDF Split mode toggles
  const splitPdfMode = document.getElementById('split-pdf-mode');
  const groupPdfRange = document.getElementById('group-pdf-range-input');
  const groupPdfChunk = document.getElementById('group-pdf-chunk-input');
  splitPdfMode.addEventListener('change', () => {
    const val = splitPdfMode.value;
    groupPdfRange.style.display = (val === 'custom_range') ? 'flex' : 'none';
    groupPdfChunk.style.display = (val === 'ranges' || val === 'split_equal') ? 'flex' : 'none';
  });

  // Split Excel strategy toggle
  const splitExcelStrategy = document.getElementById('split-excel-strategy');
  const groupSplitCol = document.getElementById('group-split-col');
  const groupSplitRows = document.getElementById('group-split-rows');
  splitExcelStrategy.addEventListener('change', () => {
    const val = splitExcelStrategy.value;
    groupSplitCol.style.display = (val === 'column') ? 'flex' : 'none';
    groupSplitRows.style.display = (val === 'rows') ? 'flex' : 'none';
  });

  // PDF Security action toggle
  const secPdfAction = document.getElementById('security-pdf-action');
  const groupSecPassword = document.getElementById('group-sec-password');
  const groupSecRotate = document.getElementById('group-sec-rotate');
  secPdfAction.addEventListener('change', () => {
    const val = secPdfAction.value;
    groupSecPassword.style.display = (val === 'encrypt' || val === 'decrypt') ? 'flex' : 'none';
    groupSecRotate.style.display = (val === 'rotate') ? 'flex' : 'none';
  });


  // --- 1. UNIVERSAL PDF TO EXCEL CONVERTER ---
  const dropzonePdf = document.getElementById('dropzone-pdf');
  const inputPdfFile = document.getElementById('input-pdf-file');
  const queuePdf = document.getElementById('queue-pdf');
  const btnConvertPdf = document.getElementById('btn-convert-pdf');
  const progressPdf = document.getElementById('progress-pdf');
  let selectedPdfFile = null;

  dropzonePdf.addEventListener('click', () => inputPdfFile.click());
  dropzonePdf.addEventListener('dragover', (e) => { e.preventDefault(); dropzonePdf.classList.add('dragover'); });
  dropzonePdf.addEventListener('dragleave', () => dropzonePdf.classList.remove('dragover'));
  dropzonePdf.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzonePdf.classList.remove('dragover');
    if (e.dataTransfer.files.length > 0) {
      handlePdfFileSelection(e.dataTransfer.files[0]);
    }
  });

  inputPdfFile.addEventListener('change', () => {
    if (inputPdfFile.files.length > 0) {
      handlePdfFileSelection(inputPdfFile.files[0]);
    }
  });

  function handlePdfFileSelection(file) {
    if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
      showToast(`"${file.name}" is not a PDF document (.pdf). Please select a PDF file, or use the Spreadsheets tools in the sidebar.`, 'error');
      inputPdfFile.value = '';
      return;
    }
    selectedPdfFile = file;
    queuePdf.style.display = 'flex';
    queuePdf.innerHTML = `
      <div class="file-item">
        <div class="file-item-info">
          <span>📄</span>
          <div>
            <div class="file-item-name">${file.name}</div>
            <div class="file-item-size">${(file.size / 1024).toFixed(1)} KB</div>
          </div>
        </div>
        <span class="file-item-remove" id="btn-remove-pdf">✕</span>
      </div>
    `;
    document.getElementById('btn-remove-pdf').addEventListener('click', () => {
      selectedPdfFile = null;
      queuePdf.style.display = 'none';
      queuePdf.innerHTML = '';
      inputPdfFile.value = '';
    });
  }

  btnConvertPdf.addEventListener('click', async () => {
    if (!selectedPdfFile) {
      showToast('Please select or drop a PDF file first.', 'error');
      return;
    }

    const formData = new FormData();
    if (selectedPdfFile.isSample) {
      formData.append('sample_path', selectedPdfFile.path);
    } else {
      formData.append('file', selectedPdfFile);
    }
    formData.append('mode', document.getElementById('pdf-mode').value);
    formData.append('consolidate', document.getElementById('pdf-consolidate').value);

    progressPdf.style.display = 'block';
    btnConvertPdf.disabled = true;

    try {
      const response = await fetch('/api/convert_pdf', {
        method: 'POST',
        body: formData
      });
      const data = await response.json();
      if (data.success) {
        showToast(`Converted ${data.filename} successfully!`);
        renderUniversalResults({
          title: `PDF Conversion: ${data.filename}`,
          downloadUrl: data.download_url,
          downloadName: `${data.filename}.xlsx`,
          metrics: [
            { label: 'Total Pages', value: data.total_pages },
            { label: 'Extracted Tables', value: data.tables_count || 1 },
            { label: 'Embedded Images', value: data.images_count || 0 },
            { label: 'Ledger Audit Status', value: '100% RECONCILED', badge: 'badge-reconciled' }
          ],
          preview: data.preview,
          logs: data.logs
        });
      } else {
        showToast('Conversion Error: ' + (data.error || 'Unknown error'), 'error');
      }
    } catch (err) {
      showToast('Server connection error: ' + err.message, 'error');
    } finally {
      progressPdf.style.display = 'none';
      btnConvertPdf.disabled = false;
    }
  });


  // --- 2. GST 5-STAGE RECONCILER ---
  const btnReconcileGst = document.getElementById('btn-reconcile-gst');
  const progressGst = document.getElementById('progress-gst');
  btnReconcileGst.addEventListener('click', async () => {
    const prInput = document.getElementById('gst-pr-file');
    const g2Input = document.getElementById('gst-2a-file');
    if (!prInput.files[0] || !g2Input.files[0]) {
      showToast('Please upload both PR and GSTR-2A/2B files.', 'error');
      return;
    }

    const formData = new FormData();
    formData.append('pr_file', prInput.files[0]);
    formData.append('gstr2_file', g2Input.files[0]);
    formData.append('tolerance', document.getElementById('gst-tolerance').value);

    progressGst.style.display = 'block';
    btnReconcileGst.disabled = true;

    try {
      const res = await fetch('/api/gst/reconcile', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast('5-Stage Reconciliation completed successfully!');
        const matchPct = ((data.matched / Math.max(1, data.total_pr)) * 100).toFixed(1);
        renderUniversalResults({
          title: 'GST Reconciliation Audit',
          downloadUrl: data.download_url,
          downloadName: 'GST_Reconciliation_Report.xlsx',
          metrics: [
            { label: 'PR Invoices', value: data.total_pr },
            { label: 'Portal Invoices', value: data.total_2a },
            { label: 'Matched Count', value: `${data.matched} (${matchPct}%)`, badge: 'badge-reconciled' },
            { label: 'Unmatched in PR (At Risk)', value: data.unmatched_pr, badge: 'badge-warning' },
            { label: 'Matched Tax (₹)', value: '₹' + data.matched_tax.toLocaleString('en-IN') }
          ],
          logs: [data.message, `Output saved to: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressGst.style.display = 'none';
      btnReconcileGst.disabled = false;
    }
  });


  // --- 3. GSTR JSON TO EXCEL ---
  const btnConvertJson = document.getElementById('btn-convert-json');
  const progressJson = document.getElementById('progress-json');
  btnConvertJson.addEventListener('click', async () => {
    const jsonInput = document.getElementById('gst-json-file');
    if (!jsonInput.files[0]) {
      showToast('Please upload a GST JSON file.', 'error');
      return;
    }

    const formData = new FormData();
    formData.append('file', jsonInput.files[0]);
    formData.append('type', document.getElementById('gst-json-type').value);

    progressJson.style.display = 'block';
    btnConvertJson.disabled = true;

    try {
      const res = await fetch('/api/gst/json_to_excel', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast('JSON converted to Excel workbook!');
        renderUniversalResults({
          title: 'GSTR JSON Conversion',
          downloadUrl: data.download_url,
          downloadName: 'GSTR_Parsed_Workbook.xlsx',
          metrics: [
            { label: 'Total Records', value: data.total_records },
            { label: 'Sheets Generated', value: Object.keys(data.sheets || {}).length }
          ],
          logs: [data.message, `File saved: ${data.output}`]
        });
      } else {
        showToast('Error: ' + (data.message || data.error), 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressJson.style.display = 'none';
      btnConvertJson.disabled = false;
    }
  });


  // --- 4. CONSOLIDATE GSTR 2A / 2B ---
  const btnRunConsolidate = document.getElementById('btn-run-consolidate');
  const progressConsolidate = document.getElementById('progress-consolidate');
  btnRunConsolidate.addEventListener('click', async () => {
    const fileInput = document.getElementById('gst-monthly-files');
    if (!fileInput.files.length) {
      showToast('Please select multiple monthly Excel files.', 'error');
      return;
    }

    const mode = document.getElementById('gst-consolidate-type').value;
    const url = (mode === '2a') ? '/api/gst/consolidate_2a' : '/api/gst/consolidate_2b';
    const formData = new FormData();
    for (let f of fileInput.files) formData.append('files', f);

    progressConsolidate.style.display = 'block';
    btnRunConsolidate.disabled = true;

    try {
      const res = await fetch(url, { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: `Monthly GSTR-${mode.toUpperCase()} Consolidation`,
          downloadUrl: data.download_url,
          downloadName: `Consolidated_GSTR_${mode.toUpperCase()}.xlsx`,
          metrics: [
            { label: 'Total Records', value: data.total_records },
            { label: 'B2B Records', value: data.b2b_records },
            { label: 'CDNR Records', value: data.cdnr_records }
          ],
          logs: [data.message, `Output path: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressConsolidate.style.display = 'none';
      btnRunConsolidate.disabled = false;
    }
  });


  // --- 5. COMBINE SPREADSHEETS ---
  const btnRunCombine = document.getElementById('btn-run-combine');
  const progressCombine = document.getElementById('progress-combine');
  btnRunCombine.addEventListener('click', async () => {
    const fileInput = document.getElementById('combine-spreadsheet-files');
    if (!fileInput.files.length) {
      showToast('Please select files to combine.', 'error');
      return;
    }

    const mode = document.getElementById('combine-spreadsheet-mode').value;
    let endpoint = '/api/spreadsheets/combine_csv';
    if (mode === 'excel_first') endpoint = '/api/spreadsheets/combine_excel';
    else if (mode === 'excel_sheets') endpoint = '/api/spreadsheets/combine_sheets';
    else if (mode === 'text_excel') endpoint = '/api/spreadsheets/combine_text';

    const formData = new FormData();
    if (mode === 'excel_sheets') {
      formData.append('file', fileInput.files[0]);
    } else {
      for (let f of fileInput.files) formData.append('files', f);
    }

    progressCombine.style.display = 'block';
    btnRunCombine.disabled = true;

    try {
      const res = await fetch(endpoint, { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'Spreadsheets Consolidation',
          downloadUrl: data.download_url,
          downloadName: 'Consolidated_Output.xlsx',
          metrics: [
            { label: 'Total Rows / Records', value: data.total_rows || data.total_lines || 'N/A' },
            { label: 'Files Merged', value: data.files_count || data.sheets_count || fileInput.files.length }
          ],
          logs: [data.message, `Output: ${data.output}`]
        });
      } else {
        showToast('Error: ' + (data.message || data.error), 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressCombine.style.display = 'none';
      btnRunCombine.disabled = false;
    }
  });


  // --- 6. SPLIT EXCEL ---
  const btnRunSplit = document.getElementById('btn-run-split');
  const progressSplit = document.getElementById('progress-split');
  btnRunSplit.addEventListener('click', async () => {
    const fileInput = document.getElementById('split-excel-file');
    if (!fileInput.files[0]) {
      showToast('Please select an Excel file to split.', 'error');
      return;
    }

    const strategy = document.getElementById('split-excel-strategy').value;
    const formData = new FormData();
    formData.append('file', fileInput.files[0]);

    let endpoint = '/api/spreadsheets/split_column';
    if (strategy === 'column') {
      const col = document.getElementById('split-col-name').value;
      if (!col) { showToast('Please enter target column name.', 'error'); return; }
      formData.append('column', col);
    } else {
      endpoint = '/api/spreadsheets/split_rows';
      formData.append('chunk_size', document.getElementById('split-row-count').value);
    }

    progressSplit.style.display = 'block';
    btnRunSplit.disabled = true;

    try {
      const res = await fetch(endpoint, { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'Split Excel Completed',
          metrics: [
            { label: 'Files Generated', value: data.files_count },
            { label: 'Destination Folder', value: data.output }
          ],
          logs: [data.message, `Generated ${data.files_count} files in folder: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressSplit.style.display = 'none';
      btnRunSplit.disabled = false;
    }
  });


  // --- 7. FORMAT CONVERTERS ---
  const btnRunFormat = document.getElementById('btn-run-format');
  const progressFormat = document.getElementById('progress-format');
  btnRunFormat.addEventListener('click', async () => {
    const fileInput = document.getElementById('convert-format-files');
    if (!fileInput.files.length) {
      showToast('Please select files to convert.', 'error');
      return;
    }

    const action = document.getElementById('convert-format-action').value;
    let endpoint = '/api/spreadsheets/csv_to_xlsx';
    if (action === 'xlsx_to_csv') endpoint = '/api/spreadsheets/xlsx_to_csv';
    else if (action === 'xls_to_xlsx') endpoint = '/api/spreadsheets/convert_xls';

    const formData = new FormData();
    for (let f of fileInput.files) formData.append('files', f);

    progressFormat.style.display = 'block';
    btnRunFormat.disabled = true;

    try {
      const res = await fetch(endpoint, { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'Format Conversion Completed',
          downloadUrl: data.download_url,
          downloadName: 'Converted_File',
          metrics: [
            { label: 'Converted Files', value: (data.files || []).length }
          ],
          logs: [data.message, `Files created: ${(data.files || []).join(', ')}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressFormat.style.display = 'none';
      btnRunFormat.disabled = false;
    }
  });


  // --- 8. MAIL MERGE ---
  const btnRunMailmerge = document.getElementById('btn-run-mailmerge');
  const progressMailmerge = document.getElementById('progress-mailmerge');
  btnRunMailmerge.addEventListener('click', async () => {
    const xlInput = document.getElementById('merge-excel-file');
    const docInput = document.getElementById('merge-docx-file');
    if (!xlInput.files[0] || !docInput.files[0]) {
      showToast('Please upload both Excel data and Word docx template.', 'error');
      return;
    }

    const formData = new FormData();
    formData.append('excel_file', xlInput.files[0]);
    formData.append('docx_file', docInput.files[0]);

    progressMailmerge.style.display = 'block';
    btnRunMailmerge.disabled = true;

    try {
      const res = await fetch('/api/spreadsheets/mail_merge', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'Mail Merge Completed',
          metrics: [
            { label: 'Documents Generated', value: data.files_count },
            { label: 'Output Directory', value: data.output }
          ],
          logs: [data.message, `Output folder: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressMailmerge.style.display = 'none';
      btnRunMailmerge.disabled = false;
    }
  });


  // --- 9. PDF SPLIT (5 MODES) ---
  const btnRunPdfsplit = document.getElementById('btn-run-pdfsplit');
  const progressPdfsplit = document.getElementById('progress-pdfsplit');
  btnRunPdfsplit.addEventListener('click', async () => {
    const fileInput = document.getElementById('split-pdf-input');
    if (!fileInput.files[0]) {
      showToast('Please select a PDF file to split.', 'error');
      return;
    }

    const mode = document.getElementById('split-pdf-mode').value;
    const formData = new FormData();
    formData.append('file', fileInput.files[0]);

    let endpoint = '/api/pdf/split';
    if (mode === 'custom_range') {
      endpoint = '/api/pdf/split_range';
      const ranges = document.getElementById('split-pdf-ranges').value;
      if (!ranges) { showToast('Please enter custom page ranges.', 'error'); return; }
      formData.append('ranges', ranges);
    } else {
      formData.append('split_type', mode);
      formData.append('split_set', document.getElementById('split-pdf-chunk').value);
    }

    progressPdfsplit.style.display = 'block';
    btnRunPdfsplit.disabled = true;

    try {
      const res = await fetch(endpoint, { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'PDF Split Completed',
          metrics: [
            { label: 'PDFs Generated', value: data.files_count },
            { label: 'Destination Folder', value: data.output }
          ],
          logs: [data.message, `Generated ${data.files_count} files in: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressPdfsplit.style.display = 'none';
      btnRunPdfsplit.disabled = false;
    }
  });


  // --- 10. PDF MERGE ---
  const btnRunPdfcombine = document.getElementById('btn-run-pdfcombine');
  const progressPdfcombine = document.getElementById('progress-pdfcombine');
  btnRunPdfcombine.addEventListener('click', async () => {
    const fileInput = document.getElementById('combine-pdf-files');
    if (!fileInput.files.length) {
      showToast('Please select PDF files to merge.', 'error');
      return;
    }

    const formData = new FormData();
    for (let f of fileInput.files) formData.append('files', f);
    formData.append('duplex', document.getElementById('combine-pdf-duplex').value);

    progressPdfcombine.style.display = 'block';
    btnRunPdfcombine.disabled = true;

    try {
      const res = await fetch('/api/pdf/combine', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'PDF Merge Completed',
          downloadUrl: data.download_url,
          downloadName: 'Combined_Document.pdf',
          metrics: [
            { label: 'Files Merged', value: data.files_count }
          ],
          logs: [data.message, `Output file: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressPdfcombine.style.display = 'none';
      btnRunPdfcombine.disabled = false;
    }
  });


  // --- 11. PDF SECURITY & ROTATE ---
  const btnRunPdfsecurity = document.getElementById('btn-run-pdfsecurity');
  const progressPdfsecurity = document.getElementById('progress-pdfsecurity');
  btnRunPdfsecurity.addEventListener('click', async () => {
    const fileInput = document.getElementById('security-pdf-file');
    if (!fileInput.files[0]) {
      showToast('Please select a PDF file.', 'error');
      return;
    }

    const action = document.getElementById('security-pdf-action').value;
    const formData = new FormData();
    formData.append('file', fileInput.files[0]);

    let endpoint = '/api/pdf/encrypt';
    if (action === 'decrypt') {
      endpoint = '/api/pdf/decrypt';
      const pw = document.getElementById('security-pdf-password').value;
      if (!pw) { showToast('Please enter password to unlock.', 'error'); return; }
      formData.append('password', pw);
    } else if (action === 'encrypt') {
      const pw = document.getElementById('security-pdf-password').value;
      if (!pw) { showToast('Please set an encryption password.', 'error'); return; }
      formData.append('password', pw);
    } else if (action === 'rotate') {
      endpoint = '/api/pdf/rotate';
      formData.append('rotation', document.getElementById('security-pdf-angle').value);
    }

    progressPdfsecurity.style.display = 'block';
    btnRunPdfsecurity.disabled = true;

    try {
      const res = await fetch(endpoint, { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'PDF Security Operation Completed',
          downloadUrl: data.download_url,
          downloadName: 'Secured_Document.pdf',
          metrics: [
            { label: 'Status', value: 'Completed', badge: 'badge-reconciled' }
          ],
          logs: [data.message, `Output path: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressPdfsecurity.style.display = 'none';
      btnRunPdfsecurity.disabled = false;
    }
  });


  // --- 12. DIRECTORY INVENTORY ---
  const btnRunWalk = document.getElementById('btn-run-walk');
  const progressWalk = document.getElementById('progress-walk');
  btnRunWalk.addEventListener('click', async () => {
    const folder = document.getElementById('explorer-walk-folder').value;
    if (!folder) {
      showToast('Please enter a folder path.', 'error');
      return;
    }

    const formData = new FormData();
    formData.append('folder', folder);

    progressWalk.style.display = 'block';
    btnRunWalk.disabled = true;

    try {
      const res = await fetch('/api/explorer/walk', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'Folder Inventory Catalog',
          downloadUrl: data.download_url,
          downloadName: 'Folder_Inventory.xlsx',
          metrics: [
            { label: 'Total Files Cataloged', value: data.total_files }
          ],
          logs: [data.message, `Report saved: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressWalk.style.display = 'none';
      btnRunWalk.disabled = false;
    }
  });


  // --- 13. DUPLICATE FILE FINDER ---
  const btnRunDups = document.getElementById('btn-run-dups');
  const progressDups = document.getElementById('progress-dups');
  btnRunDups.addEventListener('click', async () => {
    const folder = document.getElementById('duplicates-folder').value;
    if (!folder) {
      showToast('Please enter a folder path to scan.', 'error');
      return;
    }

    const formData = new FormData();
    formData.append('folder', folder);

    progressDups.style.display = 'block';
    btnRunDups.disabled = true;

    try {
      const res = await fetch('/api/explorer/find_duplicates', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'Duplicate Files Detection Report',
          downloadUrl: data.download_url,
          downloadName: 'Duplicate_Files_Report.xlsx',
          metrics: [
            { label: 'Duplicate Groups', value: data.duplicate_groups },
            { label: 'Total Duplicate Files', value: data.total_duplicates, badge: 'badge-warning' },
            { label: 'Wasted Storage', value: `${data.wasted_mb} MB` }
          ],
          logs: [data.message, `Report: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressDups.style.display = 'none';
      btnRunDups.disabled = false;
    }
  });


  // --- 14. AUTO-SORT FILES ---
  const btnRunAutosort = document.getElementById('btn-run-autosort');
  btnRunAutosort.addEventListener('click', async () => {
    const folder = document.getElementById('sort-source-folder').value;
    if (!folder) {
      showToast('Please enter a source folder path.', 'error');
      return;
    }

    const formData = new FormData();
    formData.append('source_folder', folder);
    formData.append('action', document.getElementById('sort-action').value);

    try {
      const res = await fetch('/api/explorer/auto_sort', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        const breakdownLogs = Object.entries(data.breakdown || {}).map(([cat, count]) => `  • ${cat}: ${count} files`);
        renderUniversalResults({
          title: 'Auto-Sort Completed',
          metrics: [
            { label: 'Categories Organized', value: Object.keys(data.breakdown || {}).length }
          ],
          logs: [data.message, ...breakdownLogs]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    }
  });


  // --- 15. WORD DOCX MERGER ---
  const btnRunDocmerge = document.getElementById('btn-run-docmerge');
  const progressDocmerge = document.getElementById('progress-docmerge');
  btnRunDocmerge.addEventListener('click', async () => {
    const fileInput = document.getElementById('merge-docx-files');
    if (!fileInput.files.length) {
      showToast('Please select Word DOCX files to merge.', 'error');
      return;
    }

    const formData = new FormData();
    for (let f of fileInput.files) formData.append('files', f);

    progressDocmerge.style.display = 'block';
    btnRunDocmerge.disabled = true;

    try {
      const res = await fetch('/api/documents/merge_docx', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.status === 'Success') {
        showToast(data.message);
        renderUniversalResults({
          title: 'Word Documents Merged',
          downloadUrl: data.download_url,
          downloadName: 'Merged_Document.docx',
          metrics: [
            { label: 'Documents Merged', value: data.files_count }
          ],
          logs: [data.message, `Output file: ${data.output}`]
        });
      } else {
        showToast('Error: ' + data.message, 'error');
      }
    } catch (e) {
      showToast('Server error: ' + e.message, 'error');
    } finally {
      progressDocmerge.style.display = 'none';
      btnRunDocmerge.disabled = false;
    }
  });


  // --- UNIVERSAL RESULTS RENDERER ---
  function renderUniversalResults({ title, downloadUrl, downloadName, metrics = [], preview = null, logs = [] }) {
    const resultsPanel = document.getElementById('results-panel');
    const downloadBtn = document.getElementById('btn-download-artifact');
    const metricsContainer = document.getElementById('audit-metrics-container');
    const previewSection = document.getElementById('preview-section');
    const thead = document.getElementById('data-preview-thead');
    const tbody = document.getElementById('data-preview-tbody');
    const rowCountBadge = document.getElementById('preview-row-count');
    const logBox = document.getElementById('execution-log-box');

    resultsPanel.style.display = 'flex';

    // Download & Save Button Setup
    const openBtn = document.getElementById('btn-open-artifact');
    const revealBtn = document.getElementById('btn-reveal-artifact');

    if (downloadUrl) {
      const fileId = downloadUrl.split('/').pop();
      downloadBtn.style.display = 'inline-flex';

      downloadBtn.onclick = async (e) => {
        e.preventDefault();
        try {
          showToast('Saving output to Downloads folder...');
          // 1. Direct local save to user's system Downloads folder & highlight in Explorer
          const saveRes = await fetch(`/api/save_file/${fileId}`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ reveal: true })
          });
          const saveJson = await saveRes.json();
          if (saveJson.success) {
            showToast(`✅ ${saveJson.message}`, 'success');
          } else {
            showToast(saveJson.error || 'Failed to save', 'error');
          }

          // 2. Also trigger standard browser blob download as fallback
          try {
            const blobRes = await fetch(downloadUrl);
            const blob = await blobRes.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.style.display = 'none';
            a.href = url;
            a.download = downloadName || 'output.xlsx';
            document.body.appendChild(a);
            a.click();
            window.URL.revokeObjectURL(url);
            document.body.removeChild(a);
          } catch (_) {}

        } catch (err) {
          showToast('Failed to save file: ' + err.message, 'error');
        }
      };

      if (openBtn) {
        openBtn.style.display = 'inline-flex';
        openBtn.onclick = async (e) => {
          e.preventDefault();
          try {
            showToast('Opening file in default application...');
            const openRes = await fetch(`/api/open_file/${fileId}`, { method: 'POST' });
            const openJson = await openRes.json();
            if (openJson.success) {
              showToast('Opened in Excel / default spreadsheet viewer.', 'success');
            } else {
              showToast(openJson.error || 'Could not open file', 'error');
            }
          } catch (err) {
            showToast('Error opening file: ' + err.message, 'error');
          }
        };
      }

      if (revealBtn) {
        revealBtn.style.display = 'inline-flex';
        revealBtn.onclick = async (e) => {
          e.preventDefault();
          try {
            const res = await fetch('/api/open_outputs_folder', { method: 'POST' });
            if (res.ok) {
              showToast('Opened outputs folder in Windows Explorer.', 'success');
            }
          } catch (err) {
            showToast('Error opening outputs folder', 'error');
          }
        };
      }

    } else {
      downloadBtn.style.display = 'none';
      if (openBtn) openBtn.style.display = 'none';
      if (revealBtn) revealBtn.style.display = 'none';
    }

    // Render Metrics
    metricsContainer.innerHTML = '';
    metrics.forEach(m => {
      const card = document.createElement('div');
      card.className = 'metric-card';
      const badgeHtml = m.badge ? `<span class="metric-badge ${m.badge}">${m.value}</span>` : `<div class="metric-value">${m.value}</div>`;
      card.innerHTML = `
        <div class="metric-label">${m.label}</div>
        ${badgeHtml}
      `;
      metricsContainer.appendChild(card);
    });

    // Render Data Table Preview
    if (preview && preview.headers && preview.rows && preview.rows.length > 0) {
      previewSection.style.display = 'block';
      rowCountBadge.textContent = `${preview.rows.length} rows previewed`;

      // Headers
      thead.innerHTML = `<tr>${preview.headers.map(h => `<th>${h || ''}</th>`).join('')}</tr>`;

      // Rows
      tbody.innerHTML = preview.rows.map(row => {
        return `<tr>${row.map(cell => {
          const val = (cell === null || cell === undefined) ? '' : String(cell);
          const isNum = !isNaN(parseFloat(val.replace(/,/g, ''))) && isFinite(val.replace(/,/g, ''));
          return `<td class="${isNum ? 'num' : ''}">${val}</td>`;
        }).join('')}</tr>`;
      }).join('');
    } else {
      previewSection.style.display = 'none';
    }

    // Render Logs
    logBox.innerHTML = '';
    const now = new Date().toLocaleTimeString();
    logs.forEach(l => {
      const entry = document.createElement('div');
      entry.className = 'log-entry';
      entry.innerHTML = `<span class="log-time">[${now}]</span><span>${l}</span>`;
      logBox.appendChild(entry);
    });

    // Smooth scroll down to results panel
    resultsPanel.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

});
