(() => {
  'use strict';

  const escapeHtml = value => String(value ?? '').replace(/[&<>"']/g, char => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[char]);
  const format = value => Number(value || 0).toLocaleString();
  const statusOptions = ['Open', 'In progress', 'Resolved', 'Not applicable'];
  const barrierOptions = ['Connectivity/network', 'Power/electricity', 'Device access', 'Staffing/coverage',
    'Training/skills', 'Workload/workflow', 'Sync/software', 'Data quality', 'Other'];
  let actionData = { report_id: null, window: '', facilities: [] };
  let visibleActions = 100;
  let actionsLoaded = false;
  let qualityLoaded = false;
  let auditLoaded = false;

  const style = document.createElement('style');
  style.textContent = `
    .followup-panel,.quality-history,.interpretation-panel{margin-top:14px}
    .indicator-guide{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:9px;margin:12px 0}
    .indicator-guide span{display:block;padding:10px 12px;border:1px solid #e1e7eb;border-radius:4px;background:#f8fafb;color:#526574;font-size:11px;line-height:1.5}
    .indicator-guide b{display:block;color:#263746;font-size:12px;margin-bottom:3px}
    .target-settings{display:flex;align-items:center;flex-wrap:wrap;gap:8px;border-top:1px solid #e8edf1;padding-top:12px}
    .target-settings label{font-size:12px;font-weight:700;color:#314758}.target-settings input{width:78px;padding:8px;border:1px solid #dce3e8;border-radius:3px;font:inherit}
    .target-settings .panel-sub{flex:1 1 100%;margin:0}
    .followup-toolbar{display:flex;flex-wrap:wrap;gap:8px;margin:12px 0}
    .followup-toolbar input,.followup-toolbar select,.action-table input,.action-table select,.action-table textarea{font:inherit;border:1px solid #dce3e8;border-radius:3px;padding:7px;color:#263746;background:#fff}
    .followup-toolbar input{flex:1 1 220px}.followup-toolbar select{flex:0 1 190px}
    .action-table-wrap{overflow:auto;max-height:70vh}.action-table{min-width:1450px}
    .action-table th{position:sticky;top:0;background:#fff;z-index:1}
    .action-table td{vertical-align:top;white-space:normal;min-width:80px}
    .action-table td:first-child{min-width:175px}.action-table td:nth-child(3){min-width:250px}
    .action-table td:nth-child(9){min-width:210px}
    .action-table textarea{width:100%;min-height:54px;resize:vertical}
    .action-table input[type=text]{width:140px}.action-table input[type=date]{width:135px}
    .action-save,.action-more,.quality-details-button{border:1px solid #276696;background:#fff;color:#276696;border-radius:3px;padding:7px 10px;font-weight:600;cursor:pointer}
    .action-save:disabled{opacity:.55;cursor:wait}.action-message{display:block;min-width:75px;margin-top:5px;font-size:10px;color:#526574}
    .action-summary,.quality-verdict{padding:10px 12px;background:#f3f6f8;border-left:3px solid #276696;margin:10px 0;color:#435762;font-size:11px}
    .quality-verdict.review{border-color:#d5a513;background:#fff8e6}.quality-verdict.ready{border-color:#2c8c78;background:#edf7f3}
    .quality-list{display:grid;grid-template-columns:minmax(200px,.8fr) minmax(0,2fr);gap:7px 12px;margin:10px 0}
    .quality-item{padding:8px;border:1px solid #e1e7eb;font-size:11px;line-height:1.45}
    .quality-item strong{display:block;color:#263746;margin-bottom:3px}.quality-source{font-size:10px;color:#61717d;overflow-wrap:anywhere}
    .quality-overlap{color:#755300}.quality-listing{margin-top:10px}
    .quality-history table{min-width:780px}.quality-history td{vertical-align:top}#auditHistory table{min-width:800px}
    .quality-badge{display:inline-block;padding:4px 7px;border-radius:3px;background:#edf7f3;color:#226c5c;font-size:10px;font-weight:700}
    .quality-badge.review{background:#fff5df;color:#805d00}
    @media(max-width:760px){.quality-list{grid-template-columns:1fr}.followup-toolbar select{flex:1 1 150px}}
  `;
  document.head.appendChild(style);

  function installActionsPanel() {
    const table = document.getElementById('facilityTable');
    const facilityView = document.getElementById('view-facilities');
    if (!table || !facilityView || document.getElementById('followupPanel')) return;
    const panel = document.createElement('section');
    panel.id = 'followupPanel';
    panel.className = 'panel followup-panel';
    panel.innerHTML = `
      <div class="panel-head"><div><div class="panel-title">Follow-up action register</div>
      <div class="panel-sub" id="actionWindow">Loading current priority facilities</div></div>
      <div class="table-tools"><button type="button" class="action-more" id="exportActions">Export filtered CSV</button>
      <button type="button" class="action-more" id="refreshActions">Refresh</button></div></div>
      <div class="action-summary" id="actionSummary" aria-live="polite"></div>
      <div class="followup-toolbar">
        <input id="actionSearch" type="search" aria-label="Search action register" placeholder="Search facility, district, owner, barrier, or note">
        <select id="actionRegionFilter" aria-label="Filter by region"><option value="">All regions</option></select>
        <select id="actionDistrictFilter" aria-label="Filter by district"><option value="">All districts</option></select>
        <select id="actionFacilityStatus" aria-label="Filter by facility status">
          <option value="">All current statuses</option><option>At risk</option><option>Silent</option><option>Dropped off</option>
          <option>Active</option><option>Too new to assess</option><option>Unknown</option><option>Not in latest report</option>
        </select>
        <select id="actionStateFilter" aria-label="Filter by action state">
          <option value="">All action states</option><option>No action logged</option>${statusOptions.map(state => `<option>${state}</option>`).join('')}
        </select>
      </div>
      <div class="table-wrap action-table-wrap"><table class="action-table">
        <thead><tr><th>Facility / district</th><th>Latest report status</th><th>Status after action</th><th>Daily rate</th><th>Days since record</th><th>Assigned to</th><th>Reported barrier</th><th>Due date / state</th><th>Follow-up note</th><th>Save</th></tr></thead>
        <tbody id="actionRows"><tr><td class="empty" colspan="10">Loading follow-up actions.</td></tr></tbody>
      </table></div>
      <div class="table-tools" style="justify-content:center;margin-top:10px"><button type="button" class="action-more hidden" id="moreActions">Show more facilities</button></div>
      <div class="panel-sub" style="margin-top:8px">Actions remain visible when a facility is no longer flagged or is absent from the latest report. Reported status is an observation, not proof that an action caused a change.</div>`;
    table.closest('.panel').before(panel);

    ['actionSearch', 'actionRegionFilter', 'actionDistrictFilter', 'actionFacilityStatus', 'actionStateFilter'].forEach(id => {
      document.getElementById(id).addEventListener(id === 'actionSearch' ? 'input' : 'change', () => {
        visibleActions = 100;
        if (id === 'actionRegionFilter') syncActionDistricts();
        renderActions();
      });
    });
    document.getElementById('refreshActions').addEventListener('click', () => {
      refreshActions().catch(error => {
        const body = document.getElementById('actionRows');
        if (body) body.innerHTML = `<tr><td class="empty" colspan="9">${escapeHtml(error.message)}</td></tr>`;
      });
    });
    document.getElementById('exportActions').addEventListener('click', exportActions);
    document.getElementById('moreActions').addEventListener('click', () => {
      visibleActions += 100;
      renderActions();
    });
    document.getElementById('actionRows').addEventListener('click', saveAction);
  }

  function filteredActions() {
    const search = (document.getElementById('actionSearch')?.value || '').trim().toLowerCase();
    const region = document.getElementById('actionRegionFilter')?.value || '';
    const district = document.getElementById('actionDistrictFilter')?.value || '';
    const facilityStatus = document.getElementById('actionFacilityStatus')?.value || '';
    const state = document.getElementById('actionStateFilter')?.value || '';
    return actionData.facilities.filter(row => {
      const haystack = [row.facility, row.region, row.district, row.assigned_to, row.barrier, row.note].join(' ').toLowerCase();
      return (!search || haystack.includes(search)) &&
        (!region || row.region === region) &&
        (!district || row.district === district) &&
        (!facilityStatus || row.status === facilityStatus) &&
        (!state || (row.has_action ? row.state : 'No action logged') === state);
    });
  }

  function syncActionDistricts() {
    const region = document.getElementById('actionRegionFilter')?.value || '';
    const select = document.getElementById('actionDistrictFilter');
    if (!select) return;
    const previous = select.value;
    const districts = [...new Set(actionData.facilities
      .filter(row => !region || row.region === region)
      .map(row => row.district).filter(Boolean))].sort((a, b) => a.localeCompare(b));
    select.innerHTML = '<option value="">All districts</option>' +
      districts.map(district => `<option value="${escapeHtml(district)}">${escapeHtml(district)}</option>`).join('');
    if (districts.includes(previous)) select.value = previous;
  }

  function syncActionRegions() {
    const select = document.getElementById('actionRegionFilter');
    if (!select) return;
    const previous = select.value;
    const regions = [...new Set(actionData.facilities.map(row => row.region).filter(Boolean))]
      .sort((a, b) => a.localeCompare(b));
    select.innerHTML = '<option value="">All regions</option>' +
      regions.map(region => `<option value="${escapeHtml(region)}">${escapeHtml(region)}</option>`).join('');
    if (regions.includes(previous)) select.value = previous;
    syncActionDistricts();
  }

  function renderActions() {
    const body = document.getElementById('actionRows');
    if (!body) return;
    const rows = filteredActions();
    const priority = rows.filter(row => row.is_priority).length;
    const noAction = rows.filter(row => row.is_priority && !row.has_action).length;
    const unassigned = rows.filter(row => row.is_priority && !row.assigned_to).length;
    const open = rows.filter(row => row.has_action && row.state === 'Open').length;
    const inProgress = rows.filter(row => row.has_action && row.state === 'In progress').length;
    const resolved = rows.filter(row => row.has_action && row.state === 'Resolved').length;
    const resolvedStillPriority = rows.filter(row => row.has_action && row.state === 'Resolved' && row.is_priority).length;
    const today = new Date().toISOString().slice(0, 10);
    const overdue = rows.filter(row => row.has_action && row.due_date && row.due_date < today &&
      ['Open', 'In progress'].includes(row.state)).length;
    document.getElementById('actionWindow').textContent = actionData.window
      ? `Latest report: ${actionData.window}` : 'No report has been uploaded yet.';
    document.getElementById('actionSummary').textContent =
      `${format(priority)} currently priority · ${format(noAction)} without an action logged · ${format(unassigned)} unassigned · ${format(open)} open · ` +
      `${format(inProgress)} in progress · ${format(overdue)} overdue · ${format(resolved)} marked resolved` +
      `${resolvedStillPriority ? ` · ${format(resolvedStillPriority)} resolved actions remain priority` : ''} · ` +
      `${format(rows.filter(row => row.status === 'Not in latest report').length)} not found in latest report`;
    const shown = rows.slice(0, visibleActions);
      body.innerHTML = shown.length ? shown.map(row => {
      const state = statusOptions.includes(row.state) ? row.state : 'Open';
      const isOverdue = row.due_date && row.due_date < today &&
        !['Resolved', 'Not applicable'].includes(state);
      return `<tr data-report-id="${row.report_id == null ? '' : Number(row.report_id)}" data-source-row="${row.source_row == null ? '' : Number(row.source_row)}" data-identity-key="${escapeHtml(row.identity_key)}">
        <td><strong>${escapeHtml(row.facility)}</strong><br><span class="panel-sub">${escapeHtml(row.district)}, ${escapeHtml(row.region)}</span></td>
        <td>${escapeHtml(row.status)}</td><td>${escapeHtml(row.action_outcome || 'No current report status')}</td>
        <td>${row.rate == null ? 'N/A' : `${(Number(row.rate) * 100).toFixed(1)}%`}</td>
        <td>${row.days_since_last == null ? 'N/A' : `${format(row.days_since_last)} days`}</td>
        <td><input type="text" data-field="assigned_to" maxlength="150" aria-label="Assigned owner for ${escapeHtml(row.facility)}" value="${escapeHtml(row.assigned_to || '')}" placeholder="Owner"></td>
        <td><select data-field="barrier" aria-label="Reported barrier for ${escapeHtml(row.facility)}"><option value="">Not recorded</option>${barrierOptions.map(option => `<option${option === row.barrier ? ' selected' : ''}>${option}</option>`).join('')}</select></td>
        <td><input type="date" data-field="due_date" aria-label="Due date for ${escapeHtml(row.facility)}" value="${escapeHtml(row.due_date || '')}">
          <select data-field="state" aria-label="Follow-up state for ${escapeHtml(row.facility)}">${statusOptions.map(option => `<option${option === state ? ' selected' : ''}>${option}</option>`).join('')}</select>
          ${isOverdue ? '<strong class="quality-overlap">Overdue</strong>' : ''}
          <span class="action-message" aria-live="polite"></span></td>
        <td><textarea data-field="note" maxlength="2000" aria-label="Follow-up note for ${escapeHtml(row.facility)}" placeholder="Contact, cause, or agreed next step">${escapeHtml(row.note || '')}</textarea></td>
        <td><button type="button" class="action-save">Save</button></td></tr>`;
    }).join('') : `<tr><td class="empty" colspan="10">${actionData.facilities.length ? 'No facilities match these filters.' : 'No priority facilities or saved actions are available.'}</td></tr>`;
    const more = document.getElementById('moreActions');
    more?.classList.toggle('hidden', rows.length <= visibleActions);
    if (more) more.textContent = `Show ${Math.min(100, rows.length - visibleActions)} more facilities`;
  }

  async function refreshActions() {
    const response = await fetch('/api/actions');
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || 'Could not load follow-up actions.');
    actionData = result;
    actionsLoaded = true;
    visibleActions = 100;
    syncActionRegions();
    renderActions();
  }

  function exportActions() {
    const columns = [
      ['Facility', 'facility'], ['Region', 'region'], ['District', 'district'],
      ['Latest report status', 'status'], ['Current priority', row => row.is_priority ? 'Yes' : 'No'],
      ['Status after action', 'action_outcome'], ['Daily rate', 'rate'],
      ['Assigned to', 'assigned_to'], ['Due date', 'due_date'], ['Reported barrier', 'barrier'],
      ['Action state', row => row.has_action ? row.state : 'No action logged'],
      ['Follow-up note', 'note'], ['Last updated', 'updated_at']
    ];
    const csvCell = value => {
      const text = String(value ?? '');
      const safe = /^[\t\r\n ]*[=+\-@]/.test(text) ? `'${text}` : text;
      return `"${safe.replaceAll('"', '""')}"`;
    };
    const lines = [
      columns.map(([label]) => label),
      ...filteredActions().map(row => columns.map(([, field]) =>
        typeof field === 'function' ? field(row) : row[field]
      ))
    ].map(line => line.map(csvCell).join(',')).join('\r\n');
    const link = document.createElement('a');
    link.href = URL.createObjectURL(new Blob([lines], { type: 'text/csv;charset=utf-8' }));
    link.download = `statgate-follow-up-actions-${actionData.window_end || 'latest'}.csv`;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  }

  async function saveAction(event) {
    const button = event.target.closest('.action-save');
    if (!button) return;
    const row = button.closest('tr');
    const message = row.querySelector('.action-message');
    const payload = {
      ...(row.dataset.reportId && row.dataset.sourceRow
        ? { report_id: Number(row.dataset.reportId), source_row: Number(row.dataset.sourceRow) }
        : { identity_key: row.dataset.identityKey }),
      assigned_to: row.querySelector('[data-field="assigned_to"]').value,
      barrier: row.querySelector('[data-field="barrier"]').value,
      due_date: row.querySelector('[data-field="due_date"]').value,
      state: row.querySelector('[data-field="state"]').value,
      note: row.querySelector('[data-field="note"]').value
    };
    button.disabled = true;
    message.textContent = 'Saving…';
    try {
      const response = await fetch('/api/actions', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload)
      });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error || 'Could not save this action.');
      const saved = actionData.facilities.find(item => item.identity_key === row.dataset.identityKey);
      if (saved) Object.assign(saved, payload, { has_action: true });
      renderActions();
      const refreshedRow = [...document.querySelectorAll('#actionRows tr')].find(item =>
        item.dataset.identityKey === row.dataset.identityKey);
      if (refreshedRow) refreshedRow.querySelector('.action-message').textContent = 'Saved';
    } catch (error) {
      message.textContent = error.message;
    } finally {
      button.disabled = false;
    }
  }

  function renderQualityHistory(data) {
    const uploads = document.getElementById('view-uploads');
    if (!uploads) return;
    let panel = document.getElementById('sourceQualityHistory');
    if (!panel) {
      panel = document.createElement('section');
      panel.id = 'sourceQualityHistory';
      panel.className = 'panel quality-history';
      panel.innerHTML = `<div class="panel-head"><div><div class="panel-title">Source and report-quality history</div>
        <div class="panel-sub">Original workbook, date source, validation checklist, and comparison status.</div></div></div>
        <div class="table-wrap"><table><thead><tr><th>Report window</th><th>Source workbook / fingerprint</th><th>Period source</th><th>Quality</th><th>Comparability</th></tr></thead>
        <tbody id="qualityHistoryRows"></tbody></table></div>`;
      uploads.appendChild(panel);
    }
    const reports = [...(data.all_reports || data.reports || [])].reverse();
    const body = document.getElementById('qualityHistoryRows');
    body.innerHTML = reports.length ? reports.map(report => {
      const quality = report.quality || {};
      const checklist = quality.checklist || [];
      const sourceHash = report.source_sha256 || 'Fingerprint not recorded';
      const comparisonText = report.comparison_eligible
        ? 'Included'
        : 'Not selected';
      return `<tr><td>${escapeHtml(report.window)}</td><td><strong>${escapeHtml(report.name)}</strong>
        <div class="quality-source">SHA-256: ${escapeHtml(sourceHash)}</div></td>
        <td>${escapeHtml(report.period_source || 'Unknown')}</td>
        <td>${quality.verdict ? `<span class="quality-badge${quality.verdict === 'Looks complete' ? '' : ' review'}">${escapeHtml(quality.verdict)}</span>` : '<span class="quality-badge review">Checklist unavailable</span>'}
          <details class="quality-listing"><summary>View checklist</summary>
          ${checklist.length ? `<div class="quality-list">${checklist.map(item => `<div class="quality-item"><strong>${item.unverified ? 'UNVERIFIED' : item.ok ? 'PASS' : item.optional ? 'OPTIONAL' : 'REVIEW'} — ${escapeHtml(item.label)}</strong>${escapeHtml(item.detail)}</div>`).join('')}</div>` : '<div class="quality-source">Upload this report again to create a normalization checklist.</div>'}
          <div class="quality-item"><strong>Data cleaning</strong>${format(quality.data_cleaning?.analysis_rows)} of ${format(quality.data_cleaning?.source_rows)} source rows included; ${format(quality.data_cleaning?.exact_duplicate_rows)} exact duplicates and ${format(quality.data_cleaning?.quarantined_rows)} incomplete rows excluded.</div></details></td>
        <td>${escapeHtml(comparisonText)}</td></tr>`;
    }).join('') : '<tr><td class="empty" colspan="5">No reports have been imported.</td></tr>';
  }

  async function refreshAuditHistory() {
    const response = await fetch('/api/audit');
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || 'Could not load audit history.');
    const uploads = document.getElementById('view-uploads');
    let panel = document.getElementById('auditHistory');
    if (!panel) {
      panel = document.createElement('section');
      panel.id = 'auditHistory';
      panel.className = 'panel quality-history';
      panel.innerHTML = `<div class="panel-head"><div><div class="panel-title">Change and import audit</div><div class="panel-sub">Trace report uploads and replacements, target changes, and follow-up updates.</div></div></div><div class="table-wrap"><table><thead><tr><th>When</th><th>Change</th><th>Item</th><th>Details</th></tr></thead><tbody id="auditHistoryRows"></tbody></table></div>`;
      uploads.appendChild(panel);
    }
    const labels = {report_imported:'Report imported',report_replaced:'Report replaced',target_updated:'Reference changed',followup_updated:'Follow-up updated'};
    const events = data.events || [];
    document.getElementById('auditHistoryRows').innerHTML = events.length ? events.map(event => {
      const d = event.detail || {};
      const details = event.event_type.startsWith('report_')
        ? `${d.filename || ''} · ${d.window || ''} · ${format(d.facilities)} facilities · ${d.quality_verdict || 'Quality unavailable'}${d.replaced_report ? ` · replaced ${d.replaced_report}` : ''}`
        : event.event_type === 'target_updated'
          ? `${Math.round(Number(d.previous) * 100)}% → ${Math.round(Number(d.value) * 100)}%`
          : `${d.region || ''} / ${d.district || ''} · ${d.state || ''}${d.assigned_to ? ` · owner ${d.assigned_to}` : ''}${d.due_date ? ` · due ${d.due_date}` : ''}`;
      return `<tr><td>${escapeHtml(new Date(event.occurred_at).toLocaleString())}</td><td>${escapeHtml(labels[event.event_type] || event.event_type)}</td><td>${escapeHtml(event.detail?.filename || event.entity)}</td><td>${escapeHtml(details)}</td></tr>`;
    }).join('') : '<tr><td class="empty" colspan="4">No tracked changes yet. Imports and edits will appear here.</td></tr>';
    auditLoaded = true;
  }

  async function refreshQualityHistory() {
    const response = await fetch('/api/quality-history');
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || 'Could not load report-quality history.');
    renderQualityHistory(data);
    qualityLoaded = true;
  }

  function explainClientChart() {
    const title = [...document.querySelectorAll('.panel-title')].find(item => item.textContent.trim() === 'Clients by district');
    const description = title?.parentElement?.querySelector('.panel-sub');
    if (description) description.textContent = 'Highest client volumes in the current reporting window.';
  }

  const originalFetch = window.fetch.bind(window);
  window.fetch = async (...args) => {
    const response = await originalFetch(...args);
    const requestedUrl = String(args[0]?.url || args[0] || '');
    if (/\/api\/upload(?:\?|$)/.test(requestedUrl) && response.ok) {
      window.setTimeout(() => {
        window.dispatchEvent(new Event('statgate:data-updated'));
      }, 100);
    }
    return response;
  };

  installActionsPanel();
  explainClientChart();
  document.addEventListener('statgate:view-changed', event => {
    if (event.detail === 'facilities') {
      refreshActions().catch(error => {
        const body = document.getElementById('actionRows');
        if (body) body.innerHTML = `<tr><td class="empty" colspan="9">${escapeHtml(error.message)}</td></tr>`;
      });
    }
    if (event.detail === 'uploads') {
      refreshQualityHistory().catch(error => console.error(error));
      refreshAuditHistory().catch(error => console.error(error));
    }
  });
  window.addEventListener('statgate:data-updated', () => {
    if (actionsLoaded) refreshActions().catch(error => {
      const body = document.getElementById('actionRows');
      if (body) body.innerHTML = `<tr><td class="empty" colspan="9">${escapeHtml(error.message)}</td></tr>`;
    });
    if (qualityLoaded) refreshQualityHistory().catch(error => console.error(error));
    if (auditLoaded) refreshAuditHistory().catch(error => console.error(error));
  });
})();
