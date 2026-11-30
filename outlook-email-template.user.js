// ==UserScript==
// @name         Outlook Email Template Tool
// @namespace    https://github.com/Porteus88/outlook-email-template
// @version      2.4.0
// @description  Email template builder for Outlook web. Use mode = simple dropdowns; Editor mode = add, edit, reorder, duplicate, delete, favourites, import/export, backups. Output always follows list order. Profiles, {{variables}}, dark mode, undo, snippets, CC/BCC, usage tracking.
// @author       Clint (Porteus88)
// @match        https://outlook.office.com/*
// @match        https://outlook.live.com/*
// @match        https://outlook.office365.com/*
// @match        https://outlook.cloud.microsoft/*
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addStyle
// @run-at       document-end
// @noframes
// @updateURL    https://raw.githubusercontent.com/Porteus88/outlook-email-template/main/outlook-email-template.user.js
// @downloadURL  https://raw.githubusercontent.com/Porteus88/outlook-email-template/main/outlook-email-template.user.js
// ==/UserScript==

(function () {
    'use strict';

    const VERSION = '2.4.0';
    let initAttempts = 0;
    const MAX_ATTEMPTS = 50;

    function waitForOutlook() {
        initAttempts++;
        if (document.querySelector('[data-app-section="Main"]') ||
            document.querySelector('[role="main"]') ||
            document.querySelector('.ms-FocusZone') ||
            document.body.classList.contains('fui-FluentProvider') ||
            initAttempts > MAX_ATTEMPTS) {
            setTimeout(initializeApp, 1000);
        } else {
            setTimeout(waitForOutlook, 500);
        }
    }

    // ============================================================================
    // STYLES (design tokens on .ett-root; .ett-dark swaps the tokens)
    // ============================================================================
    const STYLES = `
        .ett-root {
            --e-bg:#ffffff; --e-bg2:#f7fafc; --e-bg3:#edf2f7; --e-hover:#f0f4f8;
            --e-border:#e2e8f0; --e-border2:#cbd5e0;
            --e-text:#2d3748; --e-text2:#4a5568; --e-muted:#718096; --e-faint:#a0aec0;
            --e-accent:#3182ce; --e-accent-bg:#ebf8ff; --e-accent-bd:#90cdf4; --e-accent-tx:#2c5282;
            --e-warn-bg:#fffff0; --e-warn-bd:#ecc94b; --e-warn-tx:#744210;
            --e-danger:#c53030; --e-danger-bg:#fff5f5; --e-danger-bd:#feb2b2;
            --e-badge-bg:#e6fffa; --e-badge-tx:#047857; --e-fav:#d69e2e;
            --e-edit-bg:#faf5ff; --e-edit-bd:#d6bcfa; --e-edit-tx:#553c9a;
            font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;
            color:var(--e-text);
        }
        .ett-root.ett-dark {
            --e-bg:#1a202c; --e-bg2:#2d3748; --e-bg3:#374151; --e-hover:#374151;
            --e-border:#4a5568; --e-border2:#4a5568;
            --e-text:#e2e8f0; --e-text2:#cbd5e0; --e-muted:#a0aec0; --e-faint:#718096;
            --e-accent:#63b3ed; --e-accent-bg:#2a4365; --e-accent-bd:#3182ce; --e-accent-tx:#90cdf4;
            --e-warn-bg:#2d3320; --e-warn-bd:#744210; --e-warn-tx:#ecc94b;
            --e-danger:#fc8181; --e-danger-bg:#3c1f1f; --e-danger-bd:#822727;
            --e-badge-bg:#234e52; --e-badge-tx:#81e6d9; --e-fav:#ecc94b;
            --e-edit-bg:#322659; --e-edit-bd:#6b46c1; --e-edit-tx:#d6bcfa;
        }
        .ett-root * { box-sizing:border-box; }
        .ett-root:not(.ett-editing) .ett-editor-only { display:none !important; }
        .ett-root.ett-editing .ett-use-only { display:none !important; }

        .ett-container {
            position:fixed; top:80px; right:20px; width:440px; min-width:min(340px, calc(100vw - 16px)); max-width:calc(100vw - 16px);
            background:var(--e-bg); border:1px solid var(--e-border); border-radius:12px;
            box-shadow:0 8px 32px rgba(0,0,0,.18),0 2px 8px rgba(0,0,0,.08);
            z-index:2147483646;
        }
        @media (max-width: 480px) { .ett-container { right:8px; } .ett-sc-input { width:58px; } }
        .ett-container.ett-collapsed { width:60px !important; height:60px !important; min-width:0; border-radius:30px; overflow:hidden; }
        .ett-container.ett-collapsed .ett-content,
        .ett-container.ett-collapsed .ett-header-title,
        .ett-container.ett-collapsed .ett-profile-bar,
        .ett-container.ett-collapsed .ett-resize-handle,
        .ett-container.ett-collapsed .ett-header-btn:not(#ett-collapse-btn) { display:none; }

        /* HEADER */
        .ett-header { background:linear-gradient(135deg,#2c3e50 0%,#34495e 100%); color:#fff; padding:12px 14px; border-radius:12px 12px 0 0; cursor:move; display:flex; justify-content:space-between; align-items:center; user-select:none; }
        .ett-editing .ett-header { background:linear-gradient(135deg,#6b46c1 0%,#553c9a 100%); }
        .ett-container.ett-collapsed .ett-header { border-radius:30px; padding:15px; justify-content:center; height:60px; }
        .ett-header-title { font-size:15px; font-weight:600; letter-spacing:.3px; display:flex; align-items:center; gap:8px; }
        .ett-header-sub { font-size:10px; font-weight:600; background:rgba(255,255,255,.22); padding:2px 7px; border-radius:10px; letter-spacing:.4px; text-transform:uppercase; }
        .ett-header-controls { display:flex; gap:6px; }
        .ett-header-btn { background:rgba(255,255,255,.15); border:1px solid rgba(255,255,255,.2); color:#fff; width:30px; height:30px; border-radius:6px; cursor:pointer; display:flex; align-items:center; justify-content:center; font-size:14px; line-height:1; padding:0; }
        .ett-header-btn:hover { background:rgba(255,255,255,.28); }
        .ett-header-btn.ett-on { background:rgba(255,255,255,.4); border-color:rgba(255,255,255,.6); }

        /* PROFILE BAR */
        .ett-profile-bar { display:flex; gap:6px; align-items:center; padding:8px 14px; background:var(--e-bg2); border-bottom:1px solid var(--e-border); }
        .ett-profile-label { font-size:11px; color:var(--e-muted); font-weight:600; }
        .ett-profile-select { flex:1; padding:5px 8px; border:1px solid var(--e-border); border-radius:6px; font-size:12px; font-family:inherit; background:var(--e-bg); color:var(--e-text); }
        .ett-profile-btn { width:26px; height:26px; border:1px solid var(--e-border); border-radius:6px; cursor:pointer; display:flex; align-items:center; justify-content:center; font-size:12px; background:var(--e-bg); color:var(--e-text2); padding:0; }
        .ett-profile-btn:hover { background:var(--e-bg3); }
        .ett-profile-btn.ett-danger-tx { color:var(--e-danger); }

        /* CONTENT */
        .ett-content { padding:14px; overflow-y:auto; max-height:700px; color:var(--e-text); }
        .ett-mode-banner { background:var(--e-edit-bg); border:1px solid var(--e-edit-bd); color:var(--e-edit-tx); border-radius:8px; padding:8px 10px; font-size:11px; line-height:1.45; margin-bottom:12px; }
        .ett-mode-banner b { font-weight:700; }
        .ett-top-row { display:flex; justify-content:flex-end; gap:6px; margin-bottom:10px; }

        /* TOAST */
        .ett-toast { position:fixed; bottom:30px; left:50%; transform:translateX(-50%) translateY(100px); padding:12px 24px; border-radius:8px; font-size:13px; font-weight:500; z-index:2147483647; opacity:0; transition:all .3s ease; pointer-events:none; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif; max-width:min(400px, calc(100vw - 32px)); text-align:center; color:#fff; }
        .ett-toast.ett-toast-visible { opacity:1; transform:translateX(-50%) translateY(0); }
        .ett-toast-success { background:#48bb78; box-shadow:0 4px 12px rgba(72,187,120,.4); }
        .ett-toast-error { background:#e53e3e; box-shadow:0 4px 12px rgba(229,62,62,.4); }
        .ett-toast-info { background:#3182ce; box-shadow:0 4px 12px rgba(49,130,206,.4); }

        /* SECTIONS */
        .ett-section { margin-bottom:14px; }
        .ett-editing .ett-section { padding:10px; border:1px solid var(--e-border); border-radius:10px; background:var(--e-bg2); }
        .ett-section-header-row { display:flex; justify-content:space-between; align-items:center; margin-bottom:6px; }
        .ett-section-header { font-size:12px; font-weight:600; color:var(--e-text); text-transform:uppercase; letter-spacing:.5px; display:flex; align-items:center; gap:6px; }
        .ett-section-indicator { width:3px; height:14px; background:linear-gradient(180deg,#3182ce,#2c5282); border-radius:2px; display:inline-block; }
        .ett-editing .ett-section-indicator { background:linear-gradient(180deg,#805ad5,#553c9a); }
        .ett-section-count { font-size:10px; font-weight:600; background:var(--e-accent); color:#fff; padding:1px 6px; border-radius:10px; margin-left:2px; }
        .ett-section-controls { display:flex; gap:4px; align-items:center; }
        .ett-hint { font-size:11px; color:var(--e-muted); font-style:italic; margin-top:4px; }

        /* FORM */
        .ett-select, .ett-textarea, .ett-input { width:100%; padding:8px 10px; border:1.5px solid var(--e-border); border-radius:8px; font-family:inherit; font-size:13px; color:var(--e-text); background:var(--e-bg); }
        .ett-select option { background:var(--e-bg); color:var(--e-text); }
        .ett-select:focus, .ett-textarea:focus, .ett-input:focus { outline:none; border-color:var(--e-accent); box-shadow:0 0 0 3px rgba(49,130,206,.15); }
        .ett-textarea { min-height:110px; resize:vertical; line-height:1.6; }

        /* MULTI-SELECT DROPDOWN */
        .ett-ms { position:relative; }
        .ett-ms-btn { width:100%; display:flex; align-items:center; gap:6px; padding:8px 10px; border:1.5px solid var(--e-border); border-radius:8px; background:var(--e-bg); color:var(--e-text); font-family:inherit; font-size:13px; cursor:pointer; text-align:left; }
        .ett-ms-btn:hover { border-color:var(--e-border2); }
        .ett-ms.ett-open .ett-ms-btn { border-color:var(--e-accent); border-radius:8px 8px 0 0; }
        .ett-ms-summary { flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
        .ett-ms-summary.ett-placeholder { color:var(--e-faint); }
        .ett-ms-caret { font-size:11px; color:var(--e-muted); transition:transform .15s; }
        .ett-ms.ett-open .ett-ms-caret { transform:rotate(180deg); }
        .ett-ms-panel { display:none; border:1.5px solid var(--e-accent); border-top:none; border-radius:0 0 8px 8px; background:var(--e-bg); padding:6px; }
        .ett-ms.ett-open .ett-ms-panel { display:block; }
        .ett-ms-tools { display:flex; gap:4px; margin-bottom:6px; align-items:center; }
        .ett-ms-tools .ett-input { padding:5px 8px; font-size:12px; border-width:1px; }
        .ett-ms-list { max-height:200px; overflow-y:auto; }
        .ett-ms-opt { display:flex; align-items:center; gap:6px; padding:5px 6px; border-radius:6px; cursor:pointer; font-size:12px; color:var(--e-text); }
        .ett-ms-opt:hover { background:var(--e-hover); }
        .ett-ms-opt input { width:15px; height:15px; accent-color:#3182ce; flex-shrink:0; cursor:pointer; margin:0; }
        .ett-ms-name { flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
        .ett-ms-order { font-size:10px; color:var(--e-muted); margin-top:5px; padding:0 4px; }

        /* BUTTONS */
        .ett-btn-group { display:flex; gap:6px; margin-top:8px; flex-wrap:wrap; }
        .ett-btn { padding:7px 12px; border:none; border-radius:6px; font-size:12px; font-weight:500; cursor:pointer; display:inline-flex; align-items:center; gap:5px; font-family:inherit; letter-spacing:.2px; }
        .ett-btn-primary { background:linear-gradient(135deg,#3182ce 0%,#2c5282 100%); color:#fff; box-shadow:0 2px 6px rgba(49,130,206,.3); }
        .ett-btn-secondary { background:var(--e-bg2); color:var(--e-text); border:1.5px solid var(--e-border); }
        .ett-btn-secondary:hover { background:var(--e-bg3); }
        .ett-btn-danger { background:var(--e-danger-bg); color:var(--e-danger); border:1.5px solid var(--e-danger-bd); }
        .ett-btn-purple { background:linear-gradient(135deg,#805ad5 0%,#6b46c1 100%); color:#fff; box-shadow:0 2px 6px rgba(128,90,213,.3); }
        .ett-btn-orange { background:linear-gradient(135deg,#ed8936 0%,#dd6b20 100%); color:#fff; box-shadow:0 2px 6px rgba(237,137,54,.3); }
        .ett-mini { padding:3px 8px; font-size:10px; font-weight:600; color:var(--e-muted); background:var(--e-bg2); border:1px solid var(--e-border); border-radius:4px; cursor:pointer; white-space:nowrap; font-family:inherit; }
        .ett-mini:hover { background:var(--e-bg3); color:var(--e-text); }
        .ett-mini-accent { color:var(--e-accent-tx); background:var(--e-accent-bg); border-color:var(--e-accent-bd); }
        .ett-mini-add { color:#fff; background:linear-gradient(135deg,#805ad5,#6b46c1); border-color:#6b46c1; }
        .ett-mini-add:hover { color:#fff; background:#553c9a; }
        .ett-mini-danger { color:var(--e-danger); background:var(--e-danger-bg); border-color:var(--e-danger-bd); }

        /* EDITOR LIST */
        .ett-manage { margin-top:8px; }
        .ett-manage-bar { display:flex; justify-content:space-between; align-items:center; gap:6px; margin-bottom:5px; }
        .ett-manage-note { font-size:10px; color:var(--e-edit-tx); font-weight:600; }
        .ett-manage-search { margin-bottom:5px; }
        .ett-manage-search .ett-input { padding:5px 8px; font-size:11px; border-width:1px; }
        .ett-mlist { border:1.5px solid var(--e-border); border-radius:8px; background:var(--e-bg); max-height:240px; overflow-y:auto; }
        .ett-mrow { display:flex; align-items:center; gap:5px; padding:6px 8px; border-bottom:1px solid var(--e-border); }
        .ett-mrow:last-child { border-bottom:none; }
        .ett-mrow:hover { background:var(--e-hover); }
        .ett-mrow.ett-dragging { opacity:.4; }
        .ett-mrow.ett-drag-over { box-shadow:inset 0 2px 0 var(--e-accent); }
        .ett-drag-handle { cursor:grab; color:var(--e-faint); font-size:11px; user-select:none; }
        .ett-mpos { font-size:10px; font-weight:700; color:var(--e-muted); min-width:16px; text-align:right; }
        .ett-mname { flex:1; min-width:0; font-size:12px; color:var(--e-text); overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
        .ett-mctrls { display:flex; gap:2px; flex-shrink:0; }
        .ett-ib { width:22px; height:22px; border:1px solid var(--e-border); border-radius:4px; cursor:pointer; display:flex; align-items:center; justify-content:center; font-size:10px; background:var(--e-bg); color:var(--e-muted); padding:0; font-family:inherit; }
        .ett-ib:hover:not(:disabled) { background:var(--e-bg3); color:var(--e-text); }
        .ett-ib:disabled { opacity:.3; cursor:default; }
        .ett-ib-edit { color:#3182ce; } .ett-ib-del { color:#e53e3e; } .ett-ib-clone { color:#805ad5; }
        .ett-ib-fav.ett-on { color:var(--e-fav); border-color:var(--e-fav); }
        .ett-empty { padding:12px; text-align:center; color:var(--e-faint); font-size:12px; }
        .ett-badge { display:inline-block; padding:1px 5px; font-size:9px; font-weight:600; border-radius:3px; background:var(--e-badge-bg); color:var(--e-badge-tx); margin-left:4px; vertical-align:middle; }
        .ett-fav-star { color:var(--e-fav); font-size:10px; margin-right:3px; }
        .ett-usage-count { font-size:9px; color:var(--e-faint); margin-left:3px; flex-shrink:0; }

        /* INSERT */
        .ett-insert-btn { width:100%; padding:12px; background:linear-gradient(135deg,#48bb78 0%,#38a169 100%); color:#fff; border:none; border-radius:8px; font-size:14px; font-weight:600; cursor:pointer; margin-top:12px; box-shadow:0 4px 12px rgba(72,187,120,.3); font-family:inherit; }
        .ett-insert-btn:hover { box-shadow:0 6px 16px rgba(72,187,120,.45); }
        .ett-snippet-btn { width:100%; padding:8px; background:linear-gradient(135deg,#667eea 0%,#5a67d8 100%); color:#fff; border:none; border-radius:8px; font-size:12px; font-weight:500; cursor:pointer; margin-top:6px; font-family:inherit; }
        .ett-shortcut-hint { font-size:9px; color:var(--e-faint); text-align:center; margin-top:6px; line-height:1.5; }

        /* PREVIEW */
        .ett-preview-section { margin-top:14px; padding-top:12px; border-top:2px solid var(--e-border); }
        .ett-preview-section.ett-preview-collapsed .ett-preview-box { display:none; }
        .ett-preview-header { display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; cursor:pointer; }
        .ett-preview-title { font-size:12px; font-weight:600; color:var(--e-text); text-transform:uppercase; letter-spacing:.5px; display:flex; align-items:center; gap:6px; }
        .ett-preview-box { background:var(--e-bg2); border:1.5px solid var(--e-border); border-radius:8px; padding:12px; min-height:60px; max-height:200px; overflow-y:auto; font-size:12px; line-height:1.6; color:var(--e-text); white-space:pre-wrap; word-wrap:break-word; }
        .ett-preview-empty { color:var(--e-faint); font-style:italic; text-align:center; padding:14px; }
        .ett-preview-subject { background:var(--e-accent-bg); border:1px solid var(--e-accent-bd); border-radius:6px; padding:6px 10px; margin-bottom:8px; font-size:11px; color:var(--e-accent-tx); }
        .ett-preview-cc-bcc { background:var(--e-warn-bg); border:1px solid var(--e-warn-bd); border-radius:6px; padding:6px 10px; margin-bottom:8px; font-size:11px; color:var(--e-warn-tx); }
        .ett-preview-label { font-weight:600; margin-right:6px; }
        .ett-preview-divider { border:none; border-top:1px dashed var(--e-border2); margin:8px 0; }
        .ett-preview-section-label { font-size:9px; font-weight:600; color:var(--e-muted); text-transform:uppercase; letter-spacing:.5px; margin-bottom:2px; }

        /* EDITOR-ONLY BLOCKS */
        .ett-tool-section { margin-top:14px; padding-top:12px; border-top:2px solid var(--e-border); }
        .ett-tool-buttons { display:flex; gap:8px; flex-wrap:wrap; margin-top:8px; }
        .ett-tool-buttons .ett-btn { flex:1; min-width:80px; justify-content:center; }
        .ett-backup-list { max-height:110px; overflow-y:auto; margin-top:6px; border:1px solid var(--e-border); border-radius:6px; background:var(--e-bg2); }
        .ett-backup-item { padding:6px 10px; border-bottom:1px solid var(--e-border); display:flex; justify-content:space-between; align-items:center; gap:6px; font-size:11px; color:var(--e-text2); }
        .ett-backup-item:last-child { border-bottom:none; }

        /* UNDO */
        .ett-undo-bar { display:flex; align-items:center; gap:6px; padding:6px 10px; margin-bottom:10px; background:var(--e-warn-bg); border:1px solid var(--e-warn-bd); border-radius:6px; font-size:11px; color:var(--e-warn-tx); }
        .ett-undo-btn { padding:3px 8px; font-size:10px; font-weight:600; background:#ecc94b; color:#744210; border:none; border-radius:4px; cursor:pointer; }
        .ett-undo-dismiss { margin-left:auto; cursor:pointer; font-size:14px; color:var(--e-faint); background:none; border:none; }

        /* RESIZE */
        .ett-resize-handle { position:absolute; bottom:0; right:0; width:20px; height:20px; cursor:nwse-resize; z-index:10; }
        .ett-resize-handle::after { content:''; position:absolute; bottom:4px; right:4px; width:8px; height:8px; border-right:2px solid var(--e-border2); border-bottom:2px solid var(--e-border2); }

        /* MODAL */
        .ett-modal-overlay { position:fixed; inset:0; background:rgba(0,0,0,.5); display:flex; align-items:center; justify-content:center; z-index:2147483647; }
        .ett-modal-content { background:var(--e-bg); color:var(--e-text); padding:22px; border-radius:12px; width:90%; max-width:500px; max-height:85vh; overflow-y:auto; box-shadow:0 20px 60px rgba(0,0,0,.3); }
        .ett-modal-header { font-size:16px; font-weight:600; color:var(--e-text); margin-bottom:14px; padding-bottom:10px; border-bottom:2px solid var(--e-border); }
        .ett-modal-body { margin-bottom:16px; }
        .ett-modal-label { display:block; font-size:12px; font-weight:500; color:var(--e-text2); margin:12px 0 6px; }
        .ett-modal-label:first-child { margin-top:0; }
        .ett-modal-buttons { display:flex; gap:8px; justify-content:flex-end; flex-wrap:wrap; }
        .ett-modal-description { font-size:12px; color:var(--e-muted); margin-bottom:12px; line-height:1.5; }
        .ett-radio-group { display:flex; flex-direction:column; gap:8px; margin-top:8px; }
        .ett-radio-item { display:flex; align-items:flex-start; gap:8px; padding:10px; border:1.5px solid var(--e-border); border-radius:8px; cursor:pointer; }
        .ett-radio-item:hover { background:var(--e-bg2); }
        .ett-radio-item.ett-selected { background:var(--e-accent-bg); border-color:var(--e-accent); }
        .ett-radio-item input { width:16px; height:16px; accent-color:#3182ce; flex-shrink:0; margin-top:2px; }
        .ett-radio-title { font-size:13px; font-weight:600; color:var(--e-text); margin-bottom:2px; }
        .ett-radio-desc { font-size:11px; color:var(--e-muted); }
        .ett-file-input { display:none; }
        .ett-file-label { display:block; padding:16px; border:2px dashed var(--e-border2); border-radius:8px; text-align:center; cursor:pointer; margin-top:8px; }
        .ett-file-label:hover, .ett-file-label.ett-drag { border-color:var(--e-accent); background:var(--e-accent-bg); }
        .ett-file-label.ett-has-file { border-color:#48bb78; }
        .ett-file-icon { font-size:24px; margin-bottom:4px; display:block; }
        .ett-file-text { font-size:12px; color:var(--e-text2); }
        .ett-file-name { font-size:11px; color:#38a169; margin-top:4px; font-weight:500; }
        .ett-var-row { display:flex; align-items:center; gap:8px; margin-bottom:8px; }
        .ett-var-name { font-size:12px; font-weight:600; color:var(--e-warn-tx); background:var(--e-warn-bg); border:1px solid var(--e-warn-bd); padding:2px 8px; border-radius:4px; min-width:90px; }
        .ett-snip-row { display:flex; align-items:center; gap:6px; padding:8px 10px; border-bottom:1px solid var(--e-border); cursor:pointer; font-size:12px; }
        .ett-snip-row:hover { background:var(--e-hover); }
        .ett-var-row .ett-input { flex:1; min-width:0; }
        .ett-var-auto { font-size:9px; font-weight:700; text-transform:uppercase; letter-spacing:.04em; color:var(--e-badge-tx); background:var(--e-badge-bg); border-radius:3px; padding:1px 5px; white-space:nowrap; }
        .ett-var-help { font-size:11px; color:var(--e-muted); margin-top:4px; line-height:1.5; }
        .ett-sc-input { width:74px; flex-shrink:0; padding:3px 6px; font-size:11px; font-family:inherit; border:1px solid var(--e-border); border-radius:4px; background:var(--e-bg); color:var(--e-text); }
        .ett-sc-input::placeholder { color:var(--e-faint); }
        .ett-sc-input:focus { outline:none; border-color:var(--e-badge-tx); box-shadow:0 0 0 2px var(--e-badge-bg); }
        .ett-sc-input.ett-has-sc { background:var(--e-badge-bg); color:var(--e-badge-tx); font-weight:600; }
        .ett-combo-box { margin-top:10px; padding:10px; border:1px solid var(--e-border); border-radius:8px; background:var(--e-bg2); }
        .ett-combo-title { font-size:11px; font-weight:600; color:var(--e-text2); margin-bottom:6px; }
        .ett-combo-save { display:flex; gap:6px; align-items:center; }
        .ett-combo-save .ett-input { flex:1; min-width:0; padding:6px 8px; font-size:12px; }
        .ett-combo-save .ett-btn { flex-shrink:0; }
        .ett-combo-list, .ett-sc-list { margin-top:8px; border:1px solid var(--e-border); border-radius:6px; background:var(--e-bg); max-height:240px; overflow-y:auto; }
        .ett-combo-list:empty { display:none; }
        .ett-sc-type { font-size:9px; font-weight:700; text-transform:uppercase; color:var(--e-muted); min-width:34px; flex-shrink:0; }
    `;

    // ============================================================================
    // STORAGE HELPERS
    // ============================================================================
    const clone = (o) => JSON.parse(JSON.stringify(o));
    function gmGet(k, d) { try { const v = GM_getValue(k); return (v === undefined || v === null) ? d : v; } catch (e) { return d; } }
    function gmSet(k, v) { try { GM_setValue(k, v); } catch (e) { /* ignore */ } }
    function gmGetJSON(k, d) { try { const v = GM_getValue(k); return v ? JSON.parse(v) : clone(d); } catch (e) { return clone(d); } }
    function gmSetJSON(k, v) { gmSet(k, JSON.stringify(v)); }

    const DEFAULT_DATA = { contentTypes: [], messageBodies: [], conditionals: [], signatures: [] };
    const DEFAULT_SEL = { contentType: null, messageBodies: [], conditionals: [], signature: null };

    // Section definitions — order here = order of sections and of output parts
    const SECTIONS = [
        { id: 'content-type', key: 'contentTypes',  title: 'Content Type',       multi: false, usage: 'ct' },
        { id: 'message-body', key: 'messageBodies', title: 'Message Body',       multi: true,  usage: 'body' },
        { id: 'conditional',  key: 'conditionals',  title: 'Conditional Add-on', multi: true,  usage: 'cond' },
        { id: 'signature',    key: 'signatures',    title: 'Signature',          multi: false, usage: 'sig' }
    ];
    const SEL_KEY = { contentTypes: 'contentType', messageBodies: 'messageBodies', conditionals: 'conditionals', signatures: 'signature' };
    const cfgByKey = (key) => SECTIONS.find(s => s.key === key);
    const SHORTCUT_KEYS = ['messageBodies', 'conditionals', 'signatures']; // lists whose items can have a ;shortcut

    const uniqSorted = (a) => Array.from(new Set(a)).sort((x, y) => x - y);

    function normalizeData(d) {
        const out = clone(DEFAULT_DATA);
        if (!d || typeof d !== 'object') return out;
        Object.keys(out).forEach(k => { if (Array.isArray(d[k])) out[k] = d[k].filter(it => it && typeof it === 'object'); });
        ['messageBodies', 'conditionals'].forEach(k => out[k].forEach(it => {
            if (it.contentTypeId === '' || it.contentTypeId === undefined || it.contentTypeId === null) it.contentTypeId = null;
            else { const n = parseInt(it.contentTypeId, 10); it.contentTypeId = (isNaN(n) || n < 0 || n >= out.contentTypes.length) ? null : n; }
        }));
        // v2.3.0: shortcut sets — a saved content type + bodies + add-ons + signature
        out.combos = (Array.isArray(d.combos) ? d.combos : []).map(c => normalizeCombo(c, out)).filter(Boolean);
        dedupeShortcuts(out);
        return out;
    }
    function normalizeCombo(c, data) {
        if (!c || typeof c !== 'object') return null;
        const one = (v, arr) => (Number.isInteger(v) && arr[v]) ? v : null;
        const many = (v, arr) => uniqSorted((Array.isArray(v) ? v : []).filter(i => Number.isInteger(i) && arr[i]));
        return {
            shortcut: c.shortcut,
            contentType: one(c.contentType, data.contentTypes),
            messageBodies: many(c.messageBodies, data.messageBodies),
            conditionals: many(c.conditionals, data.conditionals),
            signature: one(c.signature, data.signatures)
        };
    }
    // v2.2.0: keep shortcuts valid and unique (first one wins, e.g. after a merge import)
    // v2.3.0: also covers shortcut sets; a set without a valid shortcut is dropped
    function dedupeShortcuts(data) {
        const seen = new Set();
        SHORTCUT_KEYS.forEach(k => data[k].forEach(it => {
            if (!('shortcut' in it)) return;
            const sc = normalizeShortcut(it.shortcut);
            if (!sc || seen.has(sc)) delete it.shortcut; else { it.shortcut = sc; seen.add(sc); }
        }));
        if (!Array.isArray(data.combos)) data.combos = [];
        data.combos = data.combos.filter(c => {
            const sc = normalizeShortcut(c.shortcut);
            if (!sc || seen.has(sc)) return false;
            c.shortcut = sc; seen.add(sc); return true;
        });
    }
    function normalizeSel(s) {
        const out = clone(DEFAULT_SEL);
        if (!s || typeof s !== 'object') return out;
        out.contentType = Number.isInteger(s.contentType) ? s.contentType : null;
        out.signature = Number.isInteger(s.signature) ? s.signature : null;
        out.messageBodies = Array.isArray(s.messageBodies) ? s.messageBodies.filter(Number.isInteger) : [];
        out.conditionals = Array.isArray(s.conditionals) ? s.conditionals.filter(Number.isInteger) : [];
        return out;
    }

    // PROFILES (storage keys unchanged from v2.0 so existing data carries over)
    const dataKey = (pid) => pid === 'default' ? 'emailTemplateData' : 'emailTemplateData_' + pid;
    const selStoreKey = (pid) => pid === 'default' ? 'emailTemplateSelections' : 'emailTemplateSelections_' + pid;
    function loadProfiles() {
        const p = gmGetJSON('emailTemplateProfiles', null);
        if (!p || !Array.isArray(p.profiles) || !p.profiles.length) return { profiles: [{ name: 'Default', id: 'default' }], activeId: 'default' };
        if (!p.profiles.some(x => x.id === p.activeId)) p.activeId = p.profiles[0].id;
        return p;
    }
    const saveProfiles = () => gmSetJSON('emailTemplateProfiles', profilesData);
    const loadProfileData = (pid) => normalizeData(gmGetJSON(dataKey(pid), DEFAULT_DATA));
    const loadProfileSel = (pid) => normalizeSel(gmGetJSON(selStoreKey(pid), DEFAULT_SEL));
    // v2.1 fix: save to the ACTIVE profile (v2.0 always wrote to the default profile key)
    const saveData = () => gmSetJSON(dataKey(profilesData.activeId), currentData);
    const saveSelections = () => gmSetJSON(selStoreKey(profilesData.activeId), sel);

    // USAGE
    const loadUsageStats = () => gmGetJSON('emailTemplateUsageStats', {});
    const saveUsageStats = () => gmSetJSON('emailTemplateUsageStats', usageStats);
    function trackUsage(type, name) { const k = type + ':' + name; usageStats[k] = (usageStats[k] || 0) + 1; saveUsageStats(); }
    const getUsageCount = (type, name) => usageStats[type + ':' + name] || 0;

    // BACKUPS
    const loadBackups = () => { const b = gmGetJSON('emailTemplateBackups', []); return Array.isArray(b) ? b : []; };
    const saveBackups = (b) => gmSetJSON('emailTemplateBackups', b);
    function createBackup(label) {
        const b = loadBackups();
        const prof = profilesData.profiles.find(p => p.id === profilesData.activeId);
        b.unshift({ timestamp: new Date().toISOString(), label: (label || 'Auto-backup') + (prof ? ' [' + prof.name + ']' : ''), data: clone(currentData) });
        while (b.length > 10) b.pop();
        saveBackups(b);
    }
    function restoreBackup(idx) {
        const b = loadBackups();
        if (!b[idx]) return;
        pushUndo('Restore backup');
        currentData = normalizeData(clone(b[idx].data));
        sel = clone(DEFAULT_SEL);
        saveData(); saveSelections(); refreshUI(); updatePreview();
        showToast('Backup restored', 'success');
    }

    // ============================================================================
    // STATE
    // ============================================================================
    let currentData = null;
    let sel = clone(DEFAULT_SEL);
    let profilesData = null, usageStats = {};
    let containerEl = null, isCollapsed = false, isDarkMode = false, editorMode = false, isPreviewCollapsed = false;
    let openDropdown = null;
    const pickerFilters = { 'message-body': '', 'conditional': '' };
    const editorFilters = { 'message-body': '', 'conditional': '' };
    const collapsedLists = { 'content-type': false, 'message-body': false, 'conditional': false, 'signature': false };
    let undoStack = [];
    let dragSrc = null;
    let lastEditable = null, lastRange = null;

    // ============================================================================
    // GENERIC HELPERS
    // ============================================================================
    function el(tag, attrs, children) {
        const e = document.createElement(tag);
        if (attrs) {
            for (const [k, v] of Object.entries(attrs)) {
                if (v === undefined || v === null) continue;
                if (k === 'className') e.className = v;
                else if (k === 'textContent') e.textContent = v;
                else if (k === 'disabled' || k === 'checked') e[k] = !!v;
                else if (k.startsWith('on') && typeof v === 'function') e.addEventListener(k.slice(2).toLowerCase(), v);
                else if (k === 'style' && typeof v === 'object') Object.assign(e.style, v);
                else e.setAttribute(k, v);
            }
        }
        if (children !== undefined && children !== null) {
            (Array.isArray(children) ? children : [children]).forEach(c => {
                if (c === null || c === undefined || c === false) return;
                e.appendChild(typeof c === 'string' ? document.createTextNode(c) : c);
            });
        }
        return e;
    }
    const clear = (node) => { while (node && node.firstChild) node.removeChild(node.firstChild); };
    const itemName = (it, i) => (it && it.name) || ('Item ' + (i + 1));
    const rootClass = () => 'ett-root' + (isDarkMode ? ' ett-dark' : '');

    function showToast(msg, type) {
        const ex = document.querySelector('.ett-toast'); if (ex) ex.remove();
        const t = el('div', { className: 'ett-toast ett-toast-' + (type || 'info'), textContent: msg });
        document.body.appendChild(t);
        requestAnimationFrame(() => t.classList.add('ett-toast-visible'));
        setTimeout(() => { t.classList.remove('ett-toast-visible'); setTimeout(() => t.remove(), 300); }, 2500);
    }

    // Items linked to the selected content type (or to all types)
    // s = a selection object (the panel's choices by default, or a saved shortcut set)
    function matchesCT(it, s) {
        s = s || sel;
        return s.contentType === null || it.contentTypeId === null || it.contentTypeId === undefined || it.contentTypeId === s.contentType;
    }

    // Selected indices for a list, ALWAYS in list order (not click order)
    function orderedSel(key, s) {
        s = s || sel;
        const arr = currentData[key];
        const v = s[SEL_KEY[key]];
        if (Array.isArray(v)) return uniqSorted(v.filter(i => arr[i] && matchesCT(arr[i], s)));
        return (v !== null && v !== undefined && arr[v]) ? [v] : [];
    }

    function validateSelections() {
        const d = currentData;
        if (sel.contentType !== null && !d.contentTypes[sel.contentType]) sel.contentType = null;
        if (sel.signature !== null && !d.signatures[sel.signature]) sel.signature = null;
        sel.messageBodies = uniqSorted(sel.messageBodies.filter(i => d.messageBodies[i]));
        sel.conditionals = uniqSorted(sel.conditionals.filter(i => d.conditionals[i]));
        saveSelections();
    }

    // ============================================================================
    // UNDO
    // ============================================================================
    function pushUndo(label) {
        undoStack.push({ label: label || 'Action', data: clone(currentData), sel: clone(sel) });
        if (undoStack.length > 5) undoStack.shift();
        updateUndoBar();
    }
    function performUndo() {
        if (!undoStack.length) return;
        const s = undoStack.pop();
        currentData = s.data; sel = s.sel;
        saveData(); saveSelections(); refreshUI(); updatePreview(); updateUndoBar();
        showToast('Undone: ' + s.label, 'info');
    }
    function updateUndoBar() {
        const bar = document.getElementById('ett-undo-bar'); if (!bar) return;
        if (undoStack.length) {
            bar.style.display = 'flex';
            bar.querySelector('.ett-undo-text').textContent = 'Undo "' + undoStack[undoStack.length - 1].label + '"?';
        } else bar.style.display = 'none';
    }

    // ============================================================================
    // LIST MUTATION — keeps selections and content-type links pointing at the
    // same items after any add / delete / reorder / duplicate.
    // ============================================================================
    function mutateList(key, label, fn) {
        pushUndo(label);
        const arr = currentData[key];
        const sk = SEL_KEY[key];
        const selObjs = Array.isArray(sel[sk]) ? sel[sk].map(i => arr[i]) : (sel[sk] !== null ? arr[sel[sk]] : null);
        let ctRefs = null;
        if (key === 'contentTypes') {
            ctRefs = ['messageBodies', 'conditionals'].map(k => currentData[k].map(it => it.contentTypeId == null ? null : (arr[it.contentTypeId] || undefined)));
        }
        // v2.3.0: shortcut sets point at items by position too — remember the items themselves
        const comboObjs = (currentData.combos || []).map(c => Array.isArray(c[sk]) ? c[sk].map(i => arr[i]) : (c[sk] != null ? arr[c[sk]] : null));
        fn(arr);
        if (Array.isArray(selObjs)) sel[sk] = uniqSorted(selObjs.map(o => arr.indexOf(o)).filter(i => i >= 0));
        else if (selObjs) { const ni = arr.indexOf(selObjs); sel[sk] = ni >= 0 ? ni : null; }
        else sel[sk] = null;
        (currentData.combos || []).forEach((c, ci) => {
            const o = comboObjs[ci];
            if (Array.isArray(o)) c[sk] = uniqSorted(o.map(x => arr.indexOf(x)).filter(i => i >= 0));
            else if (o) { const ni = arr.indexOf(o); c[sk] = ni >= 0 ? ni : null; }
            else c[sk] = null;
        });
        if (ctRefs) {
            ['messageBodies', 'conditionals'].forEach((k, ki) => currentData[k].forEach((it, ii) => {
                const r = ctRefs[ki][ii];
                if (r === null) return;
                const ni = r ? arr.indexOf(r) : -1;
                it.contentTypeId = ni >= 0 ? ni : null;
            }));
        }
        saveData(); saveSelections(); refreshUI(); updatePreview();
    }

    function moveItem(cfg, from, to) {
        const arr = currentData[cfg.key];
        if (to < 0 || to >= arr.length || from === to) return;
        mutateList(cfg.key, 'Reorder ' + cfg.title.toLowerCase(), a => { const [m] = a.splice(from, 1); a.splice(to, 0, m); });
    }

    function fieldsFor(cfg, it) {
        it = it || {};
        if (cfg.key === 'contentTypes') {
            return [
                { key: 'name', label: 'Name', type: 'text', value: it.name || '' },
                { key: 'subject', label: 'Subject line', type: 'text', value: it.subject || '' },
                { key: 'cc', label: 'CC (optional)', type: 'text', value: it.cc || '' },
                { key: 'bcc', label: 'BCC (optional)', type: 'text', value: it.bcc || '' }
            ];
        }
        const f = [{ key: 'name', label: 'Name', type: 'text', value: it.name || '' }];
        if (cfg.multi && currentData.contentTypes.length) {
            f.push({
                key: 'contentTypeId', label: 'Linked content type', type: 'select',
                options: [{ value: '', label: 'All content types' }].concat(currentData.contentTypes.map((ct, i) => ({ value: String(i), label: itemName(ct, i) }))),
                value: it.contentTypeId == null ? '' : String(it.contentTypeId)
            });
        }
        f.push({ key: 'content', label: cfg.key === 'signatures' ? 'Content' : 'Content (use {{variable}} for fill-ins)', type: 'textarea', value: it.content || '',
            help: 'Filled in automatically: {{first_name}} {{last_name}} {{full_name}} (from the To field), {{today}}, {{date+7}}, {{schoolday+3}} (skips weekends).' });
        f.push({ key: 'shortcut', label: 'Shortcut (optional) — type it in an email, then press Space or Tab', type: 'text', value: it.shortcut || '', placeholder: ';late' });
        return f;
    }
    // v2.2.0: shortcuts are ";" + letters/numbers/-/_  (stored lower-case, ";" added if missing)
    function normalizeShortcut(s) {
        s = String(s || '').trim().toLowerCase();
        if (!s) return '';
        if (!s.startsWith(';')) s = ';' + s;
        return /^;[\p{L}\p{N}_-]{1,30}$/u.test(s) ? s : null;
    }
    function shortcutOwner(sc) {
        for (const key of SHORTCUT_KEYS) {
            const i = currentData[key].findIndex(it => it.shortcut === sc);
            if (i >= 0) return { key, i, it: currentData[key][i] };
        }
        const ci = (currentData.combos || []).findIndex(c => c.shortcut === sc);
        if (ci >= 0) return { key: 'combos', i: ci, it: Object.assign({ name: 'shortcut set ' + sc }, currentData.combos[ci]) };
        return null;
    }
    // Returns false (and shows a toast) if the shortcut is malformed or already used by another item
    function checkShortcut(v, cfgKey, idx) {
        if (!('shortcut' in v)) return true;
        const sc = normalizeShortcut(v.shortcut);
        if (sc === null) { showToast('Shortcuts use letters, numbers, - or _ only (e.g. ;late)', 'error'); return false; }
        const owner = sc && shortcutOwner(sc);
        if (owner && !(owner.key === cfgKey && owner.i === idx)) { showToast(sc + ' is already used by "' + owner.it.name + '"', 'error'); return false; }
        v.shortcut = sc;
        return true;
    }
    function parseVals(v) {
        const out = Object.assign({}, v);
        if ('contentTypeId' in out) out.contentTypeId = out.contentTypeId === '' ? null : parseInt(out.contentTypeId, 10);
        if (out.shortcut === '') delete out.shortcut;
        return out;
    }
    function addItem(cfg) {
        showModal('Add ' + cfg.title, fieldsFor(cfg, cfg.multi ? { contentTypeId: sel.contentType } : null), (v) => {
            if (!v.name.trim()) { showToast('Name is required', 'error'); return false; }
            if (!checkShortcut(v, cfg.key, -1)) return false;
            const base = { favorite: false };
            if (cfg.multi) base.contentTypeId = sel.contentType; // default link = current content type
            mutateList(cfg.key, 'Add ' + cfg.title.toLowerCase(), arr => arr.push(Object.assign(base, parseVals(v))));
            showToast(cfg.title + ' added', 'success');
        });
    }
    function editItem(cfg, i) {
        const it = currentData[cfg.key][i]; if (!it) return;
        showModal('Edit ' + cfg.title, fieldsFor(cfg, it), (v) => {
            if (!v.name.trim()) { showToast('Name is required', 'error'); return false; }
            if (!checkShortcut(v, cfg.key, i)) return false;
            mutateList(cfg.key, 'Edit ' + cfg.title.toLowerCase(), arr => {
                Object.assign(arr[i], parseVals(v));
                if ('shortcut' in v && !v.shortcut) delete arr[i].shortcut; // shortcut box was cleared
            });
        });
    }
    function deleteItem(cfg, i) {
        const it = currentData[cfg.key][i]; if (!it) return;
        let msg = 'Delete "' + itemName(it, i) + '"?';
        const sk = SEL_KEY[cfg.key];
        const inSets = (currentData.combos || []).filter(c => Array.isArray(c[sk]) ? c[sk].includes(i) : c[sk] === i).map(c => c.shortcut);
        if (inSets.length) msg += '\n\nIt will also be removed from shortcut set(s): ' + inSets.join(', ');
        if (cfg.key === 'contentTypes') {
            const linked = currentData.messageBodies.concat(currentData.conditionals).filter(x => x.contentTypeId === i).length;
            if (linked) msg += '\n\n' + linked + ' linked item(s) will become "All content types".';
        }
        if (!confirm(msg)) return;
        mutateList(cfg.key, 'Delete ' + cfg.title.toLowerCase(), arr => arr.splice(i, 1));
        showToast('Deleted', 'info');
    }
    function cloneItem(cfg, i) {
        const it = currentData[cfg.key][i]; if (!it) return;
        const copy = clone(it); copy.name = itemName(it, i) + ' (copy)';
        delete copy.shortcut; // shortcuts must stay unique
        mutateList(cfg.key, 'Duplicate', arr => arr.splice(i + 1, 0, copy));
        showToast('Duplicated', 'success');
    }
    function toggleFavorite(cfg, i) {
        const it = currentData[cfg.key][i]; if (!it) return;
        it.favorite = !it.favorite; saveData(); refreshUI();
    }

    // ============================================================================
    // PROFILES
    // ============================================================================
    function switchProfile(pid) {
        saveData(); saveSelections();
        profilesData.activeId = pid; saveProfiles();
        currentData = loadProfileData(pid);
        sel = loadProfileSel(pid);
        undoStack = []; updateUndoBar();
        validateSelections(); refreshProfileSelect(); refreshUI(); updatePreview();
        showToast('Switched to "' + ((profilesData.profiles.find(p => p.id === pid) || {}).name || pid) + '"', 'info');
    }
    function refreshProfileSelect() {
        const s = document.getElementById('ett-profile-select'); if (!s) return;
        clear(s);
        profilesData.profiles.forEach(p => s.appendChild(el('option', { value: p.id, textContent: p.name })));
        s.value = profilesData.activeId;
    }

    // ============================================================================
    // MODES / THEME / COLLAPSE
    // ============================================================================
    function setEditorMode(on, silent) {
        editorMode = !!on;
        openDropdown = null;
        if (containerEl) containerEl.classList.toggle('ett-editing', editorMode);
        const b = document.getElementById('ett-editor-btn');
        if (b) { b.classList.toggle('ett-on', editorMode); b.title = editorMode ? 'Exit editor mode (Ctrl+Shift+M)' : 'Editor mode (Ctrl+Shift+M)'; }
        const sub = document.getElementById('ett-header-sub');
        if (sub) sub.style.display = editorMode ? '' : 'none';
        gmSet('emailTemplateEditorMode', editorMode);
        refreshUI();
        if (!silent) showToast(editorMode ? 'Editor mode on' : 'Editor mode off', 'info');
    }
    // v2.1.1 fix: a transparent body (rgba(0,0,0,0)) used to read as "black" and force dark mode
    function detectOutlookDarkMode() {
        const nodes = [document.querySelector('[data-app-section="Main"]'), document.querySelector('[role="main"]'), document.body, document.documentElement];
        for (const n of nodes) {
            if (!n) continue;
            const m = window.getComputedStyle(n).backgroundColor.match(/rgba?\(([\d.]+),\s*([\d.]+),\s*([\d.]+)(?:,\s*([\d.]+))?/);
            if (!m) continue;
            if (m[4] !== undefined && parseFloat(m[4]) < 0.5) continue; // transparent — look further up
            return (parseFloat(m[1]) * 299 + parseFloat(m[2]) * 587 + parseFloat(m[3]) * 114) / 1000 < 128;
        }
        return !!(window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches);
    }
    function setDarkMode(on) {
        isDarkMode = !!on;
        document.querySelectorAll('.ett-root').forEach(n => n.classList.toggle('ett-dark', isDarkMode));
        const b = document.getElementById('ett-dark-mode-btn');
        if (b) { b.textContent = isDarkMode ? '☀' : '🌙'; b.title = isDarkMode ? 'Light mode' : 'Dark mode'; }
        gmSet('emailTemplateDarkMode', isDarkMode);
    }
    function toggleCollapse() {
        isCollapsed = !isCollapsed;
        if (containerEl) containerEl.classList.toggle('ett-collapsed', isCollapsed);
        const btn = document.getElementById('ett-collapse-btn');
        if (btn) { btn.textContent = isCollapsed ? '✉' : '−'; btn.title = isCollapsed ? 'Expand (Ctrl+Shift+E)' : 'Collapse (Esc)'; }
    }
    function togglePreviewCollapse() {
        isPreviewCollapsed = !isPreviewCollapsed;
        const s = document.getElementById('ett-preview-section');
        const icon = document.getElementById('ett-preview-collapse-icon');
        if (s) s.classList.toggle('ett-preview-collapsed', isPreviewCollapsed);
        if (icon) icon.textContent = isPreviewCollapsed ? '▶' : '▼';
        gmSet('emailTemplatePreviewCollapsed', isPreviewCollapsed);
    }

    // ============================================================================
    // RESET / AUTO-SELECT
    // ============================================================================
    function resetAllSelections() {
        pushUndo('Reset all');
        sel = clone(DEFAULT_SEL);
        saveSelections(); refreshUI(); updatePreview();
    }
    function autoSelectLinked(cfg) {
        if (sel.contentType === null) { showToast('Select a content type first', 'info'); return; }
        pushUndo('Auto-select');
        const arr = currentData[cfg.key];
        sel[SEL_KEY[cfg.key]] = arr.map((it, i) => i).filter(i => matchesCT(arr[i]));
        saveSelections(); updatePreview();
        showToast('Selected all items linked to this content type', 'success');
    }

    // ============================================================================
    // TEMPLATE VARIABLES
    // ============================================================================
    function extractVariables(text) {
        const v = new Set(); let m; const r = /\{\{([^}]+)\}\}/g;
        while ((m = r.exec(text)) !== null) v.add(m[1].trim());
        return Array.from(v);
    }
    function fillVariables(text, values) {
        return text.replace(/\{\{([^}]+)\}\}/g, (match, vn) => { const t = vn.trim(); return values[t] ? values[t] : match; });
    }
    // ---- v2.2.0: automatic variables -------------------------------------------
    // {{first_name}} {{last_name}} {{full_name}}  — from the To field of the open email
    // {{today}}  {{date+7}}  {{date-2}}           — calendar days
    // {{schoolday+3}}                              — skips Saturdays and Sundays
    const fmtDate = (d) => d.toLocaleDateString('en-CA', { weekday: 'long', month: 'long', day: 'numeric' });
    function dateVariable(name) {
        const key = name.replace(/\s+/g, '').toLowerCase();
        if (key === 'today' || key === 'date') return fmtDate(new Date());
        let m = key.match(/^date([+-])(\d{1,3})$/);
        if (m) { const d = new Date(); d.setDate(d.getDate() + (m[1] === '-' ? -1 : 1) * parseInt(m[2], 10)); return fmtDate(d); }
        m = key.match(/^schoolday\+(\d{1,3})$/);
        if (m) {
            const d = new Date(); let left = parseInt(m[1], 10);
            while (left > 0) { d.setDate(d.getDate() + 1); if (d.getDay() !== 0 && d.getDay() !== 6) left--; }
            return fmtDate(d);
        }
        return null;
    }
    const titleCase = (s) => (s === s.toUpperCase() || s === s.toLowerCase()) ? s.toLowerCase().replace(/(^|[\s'-])(\p{L})/gu, (a, b, c) => b + c.toUpperCase()) : s;
    // Accepts "First Last", "Last, First", "Last, First Middle", "First Last <a@b.ca>", "First Last (Student)"
    function parsePersonName(raw) {
        let s = String(raw || '').replace(/<[^>]*>/g, ' ').replace(/\([^)]*\)/g, ' ').replace(/\S+@\S+/g, ' ')
            .replace(/\s+-\s+.*$/, '').replace(/\s+/g, ' ').trim().replace(/^["']|["']$/g, '');
        if (!s || !/\p{L}/u.test(s)) return null;
        let first, last;
        if (s.includes(',')) {
            const [l, f] = s.split(',').map(x => x.trim());
            if (!f) return null;
            first = f.split(' ')[0]; last = l;
        } else {
            const w = s.split(' ');
            first = w[0]; last = w.length > 1 ? w[w.length - 1] : '';
        }
        first = titleCase(first); last = titleCase(last);
        return { first, last, full: last ? first + ' ' + last : first };
    }
    // Reads the people in the open email's To field (recipient "pills")
    function getToRecipients() {
        const well = findRecipientField('To');
        if (!well) return [];
        const scope = well.isContentEditable ? well : (well.closest('[role="group"]') || (well.parentElement && well.parentElement.parentElement) || well.parentElement);
        if (!scope) return [];
        const raws = [];
        scope.querySelectorAll('[role="button"], [role="listitem"], [role="option"], span[title], [data-lpc-hover-target-id]').forEach(n => {
            if (n === well || n.closest('.ett-root') || n.querySelector('[role="button"], [role="listitem"]')) return;
            const txt = (n.textContent || '').trim();
            const t = txt || n.getAttribute('title') || n.getAttribute('aria-label') || '';
            if (t && !/^(to|cc|bcc|remove|delete)\b/i.test(t)) raws.push(t);
        });
        if (!raws.length && well.isContentEditable) raws.push(...(well.innerText || '').split(/[;\n]/));
        const seen = new Set(), people = [];
        raws.forEach(r => { const p = parsePersonName(r); if (p && !seen.has(p.full.toLowerCase())) { seen.add(p.full.toLowerCase()); people.push(p); } });
        return people;
    }
    const joinNames = (a) => a.length < 2 ? (a[0] || '') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1];
    function autoVariableValue(name, people) {
        const key = name.replace(/\s+/g, '').toLowerCase();
        if (key === 'first_name' || key === 'firstname') return people.length ? joinNames(people.map(p => p.first)) : null;
        if (key === 'full_name' || key === 'fullname') return people.length ? joinNames(people.map(p => p.full)) : null;
        if (key === 'last_name' || key === 'lastname') return people.length ? people[0].last || null : null;
        return dateVariable(name);
    }
    const isNameVariable = (name) => /^(first_?name|last_?name|full_?name)$/i.test(name.replace(/\s+/g, ''));

    // texts: array of strings (e.g. [body, subject]); callback receives the filled array in the same order
    function showVariableModal(texts, callback) {
        const variables = Array.from(new Set([].concat(...texts.map(t => extractVariables(t || '')))));
        if (!variables.length) { callback(texts); return; }
        const inputs = [];
        const people = variables.some(isNameVariable) ? getToRecipients() : [];
        const { overlay, body, btns } = modalShell('📝 Fill in Template Variables');
        body.appendChild(el('div', { className: 'ett-modal-description', textContent: 'Fill in values below. Values marked AUTO were filled in for you — check them before inserting. Leave blank to keep the placeholder.' }));
        variables.forEach(v => {
            const auto = autoVariableValue(v, people);
            const inp = el('input', { className: 'ett-input', type: 'text', placeholder: isNameVariable(v) ? 'No recipient found — type a name' : v });
            if (auto) inp.value = auto;
            inputs.push({ v, inp });
            const row = [el('span', { className: 'ett-var-name', textContent: '{{' + v + '}}' }), inp];
            if (auto) row.push(el('span', { className: 'ett-var-auto', textContent: 'auto' }));
            body.appendChild(el('div', { className: 'ett-var-row' }, row));
        });
        const apply = () => { const vals = {}; inputs.forEach(x => { vals[x.v] = x.inp.value; }); overlay.remove(); callback(texts.map(t => fillVariables(t || '', vals))); };
        inputs.forEach(x => x.inp.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); apply(); } }));
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-secondary', textContent: 'Skip', onClick: () => { overlay.remove(); callback(texts); } }));
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-primary', textContent: 'Apply & Insert', onClick: apply }));
        // Focus the first box still needing a value; if everything was auto-filled, focus the first one
        setTimeout(() => { const t = inputs.find(x => !x.inp.value) || inputs[0]; t.inp.focus(); t.inp.select(); }, 50);
    }

    // ============================================================================
    // PREVIEW + OUTPUT (all parts built in LIST ORDER)
    // ============================================================================
    // s = selection object (panel choices by default, or a saved shortcut set)
    function generatePreviewContent(s) {
        s = s || sel;
        let subject = null, cc = null, bcc = null;
        const parts = [];
        const ct = (s.contentType !== null && s.contentType !== undefined) ? currentData.contentTypes[s.contentType] : null;
        if (ct) { subject = ct.subject || null; cc = ct.cc || null; bcc = ct.bcc || null; }
        const bodies = orderedSel('messageBodies', s).map(i => currentData.messageBodies[i].content);
        if (bodies.length) parts.push({ type: 'body', content: bodies.join('\n\n') });
        const conds = orderedSel('conditionals', s).map(i => currentData.conditionals[i].content);
        if (conds.length) parts.push({ type: 'conditional', content: conds.join('\n\n') });
        const sig = orderedSel('signatures', s);
        if (sig.length) parts.push({ type: 'signature', content: currentData.signatures[sig[0]].content });
        return { subject, cc, bcc, parts };
    }
    function buildTemplateText(s) {
        return generatePreviewContent(s).parts.map(p => p.content || '').join('\n\n');
    }
    function updatePreview() {
        const pb = document.getElementById('ett-preview-box'); if (!pb) return;
        clear(pb);
        const { subject, cc, bcc, parts } = generatePreviewContent();
        if (!subject && !cc && !bcc && !parts.length) { pb.appendChild(el('div', { className: 'ett-preview-empty', textContent: 'Choose parts above to preview' })); return; }
        if (subject) pb.appendChild(el('div', { className: 'ett-preview-subject' }, [el('span', { className: 'ett-preview-label', textContent: 'Subject:' }), subject]));
        if (cc || bcc) {
            const d = el('div', { className: 'ett-preview-cc-bcc' });
            if (cc) { d.appendChild(el('span', { className: 'ett-preview-label', textContent: 'CC:' })); d.appendChild(document.createTextNode(cc + '  ')); }
            if (bcc) { d.appendChild(el('span', { className: 'ett-preview-label', textContent: 'BCC:' })); d.appendChild(document.createTextNode(bcc)); }
            pb.appendChild(d);
        }
        const labels = { body: 'Message Body', conditional: 'Conditional', signature: 'Signature' };
        parts.forEach((part, i) => {
            if (i > 0) pb.appendChild(el('hr', { className: 'ett-preview-divider' }));
            pb.appendChild(el('div', { className: 'ett-preview-section-label', textContent: labels[part.type] }));
            pb.appendChild(el('div', { textContent: part.content }));
        });
    }

    // ============================================================================
    // INSERT INTO OUTLOOK
    // ============================================================================
    // v2.1.1 fix: the old pattern matched the word "to" anywhere, which rejected Outlook's
    // body label "Message body, press Alt+F10 to exit". Now only labels that START with To/Cc/Bcc
    // (the recipient wells) or mention subject/search are excluded.
    function isBodyEditable(ed) {
        if (!ed || !ed.isContentEditable || ed.closest('.ett-root')) return false;
        const label = (ed.getAttribute('aria-label') || '').trim();
        if (/message body/i.test(label)) return true;
        return !/^(to|cc|bcc)\b/i.test(label) && !/\b(subject|search)\b/i.test(label);
    }
    // Remember where the cursor was in the message body, so clicking the panel doesn't lose it
    function trackCursor() {
        document.addEventListener('selectionchange', () => {
            const s = window.getSelection(); if (!s || !s.rangeCount) return;
            const n = s.anchorNode; const node = n && (n.nodeType === 1 ? n : n.parentElement);
            if (!node || node.closest('.ett-root')) return;
            const ed = node.closest('[contenteditable="true"]');
            if (isBodyEditable(ed)) { lastEditable = ed; lastRange = s.getRangeAt(0).cloneRange(); }
        });
    }
    function findComposeBody() {
        const selectors = ['div[aria-label*="Message body"]', 'div[contenteditable="true"][role="textbox"]', 'div[data-testid="EditorTarget"]', 'div[g_editable="true"]', 'div[contenteditable="true"]'];
        for (const s of selectors) for (const e of document.querySelectorAll(s)) if (isBodyEditable(e)) return e;
        return null;
    }
    function insertIntoCompose(text) {
        const area = (lastEditable && document.contains(lastEditable)) ? lastEditable : findComposeBody();
        if (!area) {
            try { navigator.clipboard.writeText(text).then(() => showToast('No open email found — copied to clipboard instead.', 'info'), () => showToast('Open a new email first, then click in the body.', 'error')); }
            catch (e) { showToast('Open a new email first, then click in the body.', 'error'); }
            return false;
        }
        try {
            area.focus();
            const s = window.getSelection();
            let range;
            if (lastRange && area === lastEditable && area.contains(lastRange.startContainer)) range = lastRange.cloneRange();
            else {
                // No remembered cursor: insert at the TOP of the body so the text lands above the
                // signature and above the quoted thread in replies (v2.1.0 appended at the very end).
                range = document.createRange();
                const first = area.firstElementChild;
                range.selectNodeContents(first && /^(DIV|P)$/.test(first.tagName) ? first : area);
                range.collapse(true);
            }
            s.removeAllRanges(); s.addRange(range);
            range.deleteContents();
            const frag = document.createDocumentFragment();
            let lastNode = null;
            text.split('\n').forEach((line, i, a) => {
                if (line) { lastNode = document.createTextNode(line); frag.appendChild(lastNode); }
                if (i < a.length - 1) { lastNode = document.createElement('br'); frag.appendChild(lastNode); }
            });
            range.insertNode(frag);
            if (lastNode) { range.setStartAfter(lastNode); range.collapse(true); s.removeAllRanges(); s.addRange(range); lastEditable = area; lastRange = range.cloneRange(); }
            area.dispatchEvent(new Event('input', { bubbles: true }));
            return true;
        } catch (err) {
            try { navigator.clipboard.writeText(text).then(() => showToast('Copied to clipboard — paste with Ctrl+V.', 'info')); }
            catch (e) { showToast('Error inserting template.', 'error'); }
            return false;
        }
    }
    function setNativeValue(inp, v) {
        const desc = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(inp), 'value');
        if (desc && desc.set) desc.set.call(inp, v); else inp.value = v;
        inp.dispatchEvent(new Event('input', { bubbles: true }));
        inp.dispatchEvent(new Event('change', { bubbles: true }));
    }
    let lastSetSubject = null;
    function findSubjectInput() {
        for (const s of ['input[aria-label*="Subject"]', 'input[placeholder*="Subject"]', 'input[aria-label="Add a subject"]', 'input[placeholder*="subject"]']) {
            const inp = document.querySelector(s);
            if (inp && !inp.closest('.ett-root')) return inp;
        }
        return null;
    }
    // Recipient wells are <input> in some Outlook builds and contenteditable <div> in others
    function findRecipientField(label) {
        const re = new RegExp('^' + label + '\\b', 'i');
        for (const n of document.querySelectorAll('input[aria-label], [contenteditable="true"][aria-label]')) {
            if (!n.closest('.ett-root') && re.test((n.getAttribute('aria-label') || '').trim())) return n;
        }
        return null;
    }
    function findRecipientToggle(label) {
        const re = new RegExp('^(show\\s+|add\\s+)?' + label + '$', 'i');
        for (const b of document.querySelectorAll('button')) {
            if (b.closest('.ett-root')) continue;
            const t = (b.getAttribute('aria-label') || b.getAttribute('title') || b.textContent || '').trim();
            if (re.test(t)) return b;
        }
        return null;
    }
    function typeIntoField(node, value) {
        node.focus();
        if (node.tagName === 'INPUT') setNativeValue(node, value);
        else if (!document.execCommand('insertText', false, value)) { node.textContent += value; node.dispatchEvent(new Event('input', { bubbles: true })); }
    }
    function fillRecipient(label, value, done) {
        let f = findRecipientField(label);
        if (!f) { const b = findRecipientToggle(label); if (b) b.click(); }
        setTimeout(() => {
            f = f || findRecipientField(label);
            if (f) typeIntoField(f, value.replace(/[;,\s]*$/, '') + ';');
            else showToast(label + ' field not found — add "' + value + '" manually.', 'info');
            if (done) done();
        }, f ? 0 : 400);
    }
    // subjectText has already had {{variables}} filled in
    function fillSubjectAndCcBcc(subjectText, s) {
        s = s || sel;
        const ct = (s.contentType !== null && s.contentType !== undefined) ? currentData.contentTypes[s.contentType] : null;
        if (!ct) return;
        if (subjectText) {
            const inp = findSubjectInput();
            // v2.1.1: never overwrite a subject the user typed or a reply's "RE: …" subject
            if (inp && (!inp.value.trim() || inp.value === lastSetSubject)) { setNativeValue(inp, subjectText); lastSetSubject = subjectText; }
        }
        // Run sequentially so the two fields don't fight over focus
        const doBcc = () => { if (ct.bcc) fillRecipient('Bcc', ct.bcc); };
        if (ct.cc) fillRecipient('Cc', ct.cc, () => setTimeout(doBcc, 200)); else doBcc();
    }
    function insertTemplate() { insertSelection(sel); }
    // Full insert of a selection (the panel's choices, or a saved shortcut set):
    // body text + subject + CC/BCC. beforeInsert runs after the fill-in box is applied
    // (used to remove a typed ;shortcut); onCancel-free: nothing happens if the box is closed.
    function insertSelection(s, beforeInsert, doneMsg) {
        const t = buildTemplateText(s);
        if (!t.trim()) { showToast(s === sel ? 'Choose at least one message part.' : 'That shortcut set has no parts left.', 'error'); return false; }
        const ct = (s.contentType !== null && s.contentType !== undefined) ? currentData.contentTypes[s.contentType] : null;
        const subject = (ct && ct.subject) || '';
        showVariableModal([t, subject], ([filled, filledSubject]) => {
            if (beforeInsert) beforeInsert();
            if (!insertIntoCompose(filled)) return;
            // v2.1.1: usage is counted only when the template is actually inserted (not on Skip/Cancel)
            orderedSel('messageBodies', s).forEach(i => trackUsage('body', currentData.messageBodies[i].name));
            orderedSel('conditionals', s).forEach(i => trackUsage('cond', currentData.conditionals[i].name));
            orderedSel('signatures', s).forEach(i => trackUsage('sig', currentData.signatures[i].name));
            fillSubjectAndCcBcc(filledSubject, s);
            showToast(doneMsg || 'Template inserted!', 'success');
            refreshUI();
        });
        return true;
    }

    // ============================================================================
    // v2.2.0: TYPE-TO-EXPAND SHORTCUTS
    // Type ";late" in the message body and press Space, Tab or Enter → the item's text replaces it.
    // The shortcut text is only removed once the text is actually inserted, so cancelling the
    // variable box leaves ";late" in place.
    // ============================================================================
    // After a cancelled expansion the cursor sits right after ";late" — the next Space there
    // should just type a space, not re-open the box.
    let cancelledShortcutAt = null;
    function setupShortcutExpander() {
        document.addEventListener('keydown', (e) => {
            if (e.isComposing || e.ctrlKey || e.altKey || e.metaKey) return;
            if (e.key !== ' ' && e.key !== 'Tab' && e.key !== 'Enter') return;
            const s = window.getSelection();
            if (!s || !s.rangeCount || !s.isCollapsed) return;
            const node = s.anchorNode, offset = s.anchorOffset;
            if (!node || node.nodeType !== 3) return;
            if (cancelledShortcutAt && cancelledShortcutAt.node === node && cancelledShortcutAt.end === offset) { cancelledShortcutAt = null; return; }
            cancelledShortcutAt = null;
            const ed = node.parentElement && node.parentElement.closest('[contenteditable="true"]');
            if (!isBodyEditable(ed)) return;
            // Look at the text before the caret across the whole body (typing can split text nodes),
            // so "x;late" mid-word never triggers but "Hi ;late" does
            const pre = document.createRange(); pre.setStart(ed, 0); pre.setEnd(node, offset);
            const m = pre.toString().slice(-40).match(/(^|[\s (])(;[\p{L}\p{N}_-]{1,30})$/u);
            if (!m || m[2].length > offset) return; // shortcut must sit inside this one text node
            const owner = shortcutOwner(m[2].toLowerCase());
            if (!owner) return;
            e.preventDefault(); e.stopPropagation();
            expandShortcut(ed, node, offset - m[2].length, offset, owner);
        }, true); // capture phase: run before Outlook handles Tab/Enter
    }
    function expandShortcut(ed, node, start, end, owner) {
        const typed = node.textContent.slice(start, end);
        // Park the cursor right after the shortcut so the variable box doesn't lose our place
        const r = document.createRange(); r.setStart(node, end); r.collapse(true);
        lastEditable = ed; lastRange = r.cloneRange();
        cancelledShortcutAt = { node, end }; // cleared below if the user applies or skips
        // Remove the shortcut text (only if it is still there and unchanged) and park the cursor there
        const removeTyped = () => {
            cancelledShortcutAt = null;
            if (document.contains(node) && node.textContent.slice(start, end) === typed) {
                const del = document.createRange(); del.setStart(node, start); del.setEnd(node, end); del.deleteContents();
                const at = document.createRange(); at.setStart(node, start); at.collapse(true);
                lastEditable = ed; lastRange = at;
            }
        };
        // v2.3.0: a shortcut set inserts the whole template (all parts + subject/CC/BCC)
        if (owner.key === 'combos') {
            if (!insertSelection(owner.it, removeTyped, 'Expanded ' + typed + ' (shortcut set)')) cancelledShortcutAt = null;
            return;
        }
        const usage = { messageBodies: 'body', conditionals: 'cond', signatures: 'sig' }[owner.key];
        showVariableModal([owner.it.content || ''], ([filled]) => {
            removeTyped();
            if (insertIntoCompose(filled)) { trackUsage(usage, owner.it.name); showToast('Expanded ' + typed + ' → "' + owner.it.name + '"', 'success'); refreshUI(); }
        });
    }

    function showSnippetModal() {
        const { overlay, body, btns } = modalShell('📌 Insert Snippet at Cursor');
        body.appendChild(el('div', { className: 'ett-modal-description', textContent: 'Pick one piece to insert where your cursor is in the email.' }));
        const all = [];
        [['messageBodies', 'Body'], ['conditionals', 'Cond'], ['signatures', 'Sig']].forEach(([k, label]) =>
            currentData[k].forEach((it, i) => all.push({ type: label, name: itemName(it, i), content: it.content || '', shortcut: it.shortcut || '' })));
        const search = el('input', { className: 'ett-input', type: 'text', placeholder: 'Filter snippets…', style: { marginBottom: '8px' } });
        const list = el('div', { style: { maxHeight: '260px', overflowY: 'auto', border: '1px solid var(--e-border)', borderRadius: '8px' } });
        const render = () => {
            clear(list);
            const f = search.value.toLowerCase();
            const rows = all.filter(it => !f || it.name.toLowerCase().includes(f) || it.content.toLowerCase().includes(f) || (it.shortcut && it.shortcut.includes(f)));
            if (!rows.length) { list.appendChild(el('div', { className: 'ett-empty', textContent: all.length ? 'No matches' : 'No snippets yet' })); return; }
            rows.forEach(it => list.appendChild(el('div', { className: 'ett-snip-row', onClick: () => {
                overlay.remove();
                showVariableModal([it.content], ([filled]) => { if (insertIntoCompose(filled)) showToast('Inserted "' + it.name + '"', 'success'); });
            } }, [el('span', { className: 'ett-ms-name', textContent: it.name }), it.shortcut ? el('span', { className: 'ett-var-auto', textContent: it.shortcut }) : null, el('span', { className: 'ett-badge', textContent: it.type })].filter(Boolean))));
        };
        search.addEventListener('input', render);
        body.appendChild(search); body.appendChild(list); render();
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-secondary', textContent: 'Cancel', onClick: () => overlay.remove() }));
        setTimeout(() => search.focus(), 50);
    }

    // ============================================================================
    // MODALS
    // ============================================================================
    function modalShell(title) {
        const overlay = el('div', { className: 'ett-modal-overlay ' + rootClass() });
        const mc = el('div', { className: 'ett-modal-content' });
        const body = el('div', { className: 'ett-modal-body' });
        const btns = el('div', { className: 'ett-modal-buttons' });
        mc.appendChild(el('div', { className: 'ett-modal-header', textContent: title }));
        mc.appendChild(body); mc.appendChild(btns); overlay.appendChild(mc);
        overlay.addEventListener('mousedown', (e) => { if (e.target === overlay) overlay.remove(); });
        document.body.appendChild(overlay);
        return { overlay, body, btns };
    }
    function showModal(title, fields, onSave) {
        const { overlay, body, btns } = modalShell(title);
        const inputs = {};
        fields.forEach(f => {
            body.appendChild(el('label', { className: 'ett-modal-label', textContent: f.label }));
            let inp;
            if (f.type === 'textarea') { inp = el('textarea', { className: 'ett-textarea', rows: '6' }); inp.value = f.value || ''; }
            else if (f.type === 'select') {
                inp = el('select', { className: 'ett-select' });
                f.options.forEach(o => inp.appendChild(el('option', { value: o.value, textContent: o.label })));
                inp.value = String(f.value);
            } else { inp = el('input', { className: 'ett-input', type: 'text' }); inp.value = f.value || ''; }
            if (f.placeholder) inp.placeholder = f.placeholder;
            inputs[f.key] = inp;
            body.appendChild(inp);
            if (f.help) body.appendChild(el('div', { className: 'ett-var-help', textContent: f.help }));
        });
        const save = () => {
            const vals = {}; Object.keys(inputs).forEach(k => { vals[k] = inputs[k].value; });
            if (onSave(vals) !== false) overlay.remove();
        };
        Object.values(inputs).forEach(inp => {
            if (inp.tagName === 'INPUT') inp.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); save(); } });
        });
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-secondary', textContent: 'Cancel', onClick: () => overlay.remove() }));
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-primary', textContent: 'Save', onClick: save }));
        const first = Object.values(inputs)[0]; if (first) setTimeout(() => first.focus(), 50);
    }

    // ============================================================================
    // EXPORT / IMPORT
    // ============================================================================
    function createRadioOption(scope, name, value, title, description, checked) {
        const radio = el('input', { type: 'radio', name: name, value: value, checked: checked });
        const item = el('div', { className: 'ett-radio-item' + (checked ? ' ett-selected' : '') }, [radio,
            el('div', {}, [el('div', { className: 'ett-radio-title', textContent: title }), el('div', { className: 'ett-radio-desc', textContent: description })])]);
        radio.addEventListener('change', () => { scope.querySelectorAll('.ett-radio-item').forEach(i => i.classList.remove('ett-selected')); item.classList.add('ett-selected'); });
        item.addEventListener('click', (e) => { if (e.target !== radio) { radio.checked = true; radio.dispatchEvent(new Event('change')); } });
        return item;
    }
    function downloadFile(content, filename, mime) {
        const b = new Blob([content], { type: mime }), u = URL.createObjectURL(b), a = document.createElement('a');
        a.href = u; a.download = filename; document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(u);
    }
    function showExportModal() {
        const { overlay, body, btns } = modalShell('📤 Export Templates');
        body.appendChild(el('div', { className: 'ett-modal-description', textContent: 'Choose what to export:' }));
        const rg = el('div', { className: 'ett-radio-group' });
        rg.appendChild(createRadioOption(rg, 'ett-export-type', 'blank', 'Blank Template', 'An example file showing the format.', true));
        const d = currentData;
        const sc = allShortcuts();
        rg.appendChild(createRadioOption(rg, 'ett-export-type', 'current', 'Current Templates', d.contentTypes.length + ' types, ' + d.messageBodies.length + ' bodies, ' + d.conditionals.length + ' add-ons, ' + d.signatures.length + ' signatures, '
            + sc.length + ' shortcut' + (sc.length === 1 ? '' : 's') + ' (' + sc.filter(s => s.kind === 'Set').length + ' sets)', false));
        body.appendChild(rg);
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-secondary', textContent: 'Cancel', onClick: () => overlay.remove() }));
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-purple', textContent: '📥 Download', onClick: () => {
            if (overlay.querySelector('input[name="ett-export-type"]:checked').value === 'blank') downloadBlankTemplate(); else downloadCurrentTemplate();
            overlay.remove();
        } }));
    }
    function downloadBlankTemplate() {
        const t = {
            contentTypes: [{ name: 'Meeting Request', subject: 'Meeting Request: {{topic}}', cc: '', bcc: '' }],
            messageBodies: [{ name: 'Greeting', content: 'Dear {{first_name}},\n\nI hope this email finds you well.', contentTypeId: null, favorite: false, shortcut: ';greet' }],
            conditionals: [{ name: 'Urgency Note', content: 'Please note this requires attention by {{date+7}}.', contentTypeId: null, favorite: false }],
            signatures: [{ name: 'Professional', content: 'Best regards,\n\n{{my_name}}\n{{my_title}}', favorite: false, shortcut: ';sig' }],
            // Shortcut sets: positions (0 = first item) in each list above
            combos: [{ shortcut: ';meet', contentType: 0, messageBodies: [0], conditionals: [0], signature: 0 }]
        };
        downloadFile(JSON.stringify(t, null, 2), 'email-template-blank.json', 'application/json');
        showToast('Blank template downloaded', 'success');
    }
    function downloadCurrentTemplate() {
        const d = Object.assign({ _exportedAt: new Date().toISOString(), _version: VERSION }, clone(currentData));
        downloadFile(JSON.stringify(d, null, 2), 'email-templates-' + new Date().toISOString().slice(0, 10) + '.json', 'application/json');
        showToast('Templates exported', 'success');
    }
    function showImportModal() {
        const { overlay, body, btns } = modalShell('📥 Import Templates');
        body.appendChild(el('div', { className: 'ett-modal-description', textContent: 'Select a JSON template file:' }));
        const fi = el('input', { type: 'file', className: 'ett-file-input', accept: '.json,application/json' });
        const fn = el('div', { className: 'ett-file-name' });
        const fl = el('div', { className: 'ett-file-label', onClick: () => fi.click() }, [
            el('span', { className: 'ett-file-icon', textContent: '📁' }), el('span', { className: 'ett-file-text', textContent: 'Click to select or drag and drop' }), fn]);
        let chosen = null;
        const pick = (f) => { if (!f || !/\.json$/i.test(f.name)) { showToast('Please choose a .json file', 'error'); return; } chosen = f; fn.textContent = f.name; fl.classList.add('ett-has-file'); };
        fi.addEventListener('change', (e) => pick(e.target.files[0]));
        fl.addEventListener('dragover', (e) => { e.preventDefault(); fl.classList.add('ett-drag'); });
        fl.addEventListener('dragleave', () => fl.classList.remove('ett-drag'));
        fl.addEventListener('drop', (e) => { e.preventDefault(); fl.classList.remove('ett-drag'); pick(e.dataTransfer.files[0]); });
        overlay.addEventListener('dragover', (e) => e.preventDefault());
        overlay.addEventListener('drop', (e) => e.preventDefault());
        body.appendChild(fi); body.appendChild(fl);
        body.appendChild(el('label', { className: 'ett-modal-label', textContent: 'Import mode:' }));
        const rg = el('div', { className: 'ett-radio-group' });
        rg.appendChild(createRadioOption(rg, 'ett-import-mode', 'replace', 'Replace All', 'Delete existing items and use the imported ones.', true));
        rg.appendChild(createRadioOption(rg, 'ett-import-mode', 'merge', 'Merge', 'Add imported items after the existing ones.', false));
        body.appendChild(rg);
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-secondary', textContent: 'Cancel', onClick: () => overlay.remove() }));
        btns.appendChild(el('button', { className: 'ett-btn ett-btn-orange', textContent: '📤 Import', onClick: () => {
            if (!chosen) { showToast('Select a file first', 'error'); return; }
            const mode = overlay.querySelector('input[name="ett-import-mode"]:checked').value;
            const reader = new FileReader();
            reader.onload = (e) => {
                let parsed;
                try { parsed = JSON.parse(e.target.result); } catch (err) { showToast('Invalid JSON: ' + err.message, 'error'); return; }
                if (processImport(parsed, mode)) overlay.remove();
            };
            reader.readAsText(chosen);
        } }));
    }
    function processImport(imported, mode) {
        if (!imported || typeof imported !== 'object' || Array.isArray(imported)) { showToast('That file is not a template export.', 'error'); return false; }
        const strip = (arr) => (Array.isArray(arr) ? arr : []).map(it => { const c = {}; Object.entries(it || {}).forEach(([k, v]) => { if (!k.startsWith('_')) c[k] = v; }); return c; }).filter(it => Object.keys(it).length);
        const d = normalizeData({ contentTypes: strip(imported.contentTypes), messageBodies: strip(imported.messageBodies), conditionals: strip(imported.conditionals), signatures: strip(imported.signatures), combos: imported.combos });
        // v2.1.1: a wrong/empty JSON file in "Replace All" mode used to silently wipe every template
        if (!Object.keys(DEFAULT_DATA).some(k => d[k].length)) { showToast('No templates found in that file — nothing imported.', 'error'); return false; }
        createBackup('Before import'); pushUndo('Import');
        if (mode === 'replace') {
            currentData = d; sel = clone(DEFAULT_SEL);
            showToast('Imported: ' + d.contentTypes.length + ' types, ' + d.messageBodies.length + ' bodies', 'success');
        } else {
            const off = currentData.contentTypes.length;
            d.messageBodies.concat(d.conditionals).forEach(it => { if (it.contentTypeId != null) it.contentTypeId += off; });
            // v2.3.0: imported shortcut sets point at the imported items, which now sit after the existing ones
            const offs = {}; Object.keys(DEFAULT_DATA).forEach(k => { offs[SEL_KEY[k]] = currentData[k].length; });
            d.combos.forEach(c => Object.keys(offs).forEach(f => {
                if (Array.isArray(c[f])) c[f] = c[f].map(i => i + offs[f]); else if (c[f] != null) c[f] += offs[f];
            }));
            Object.keys(DEFAULT_DATA).forEach(k => { currentData[k] = currentData[k].concat(d[k]); });
            currentData.combos = (currentData.combos || []).concat(d.combos);
            dedupeShortcuts(currentData); // an imported ;shortcut that clashes with an existing one is dropped
            showToast('Merged successfully!', 'success');
        }
        saveData(); saveSelections(); refreshUI(); updatePreview(); refreshBackupList();
        return true;
    }

    // ============================================================================
    // UI CREATION
    // ============================================================================
    function createUI() {
        const container = el('div', { className: 'ett-container ' + rootClass() + (editorMode ? ' ett-editing' : ''), id: 'ett-main-container' });

        // Header
        const header = el('div', { className: 'ett-header' });
        header.appendChild(el('div', { className: 'ett-header-title' }, [
            el('span', { textContent: '✉' }), 'Email Templates',
            el('span', { className: 'ett-header-sub', id: 'ett-header-sub', textContent: 'Editor', style: { display: editorMode ? '' : 'none' } })
        ]));
        const hc = el('div', { className: 'ett-header-controls' });
        hc.appendChild(el('button', { className: 'ett-header-btn' + (editorMode ? ' ett-on' : ''), id: 'ett-editor-btn', title: editorMode ? 'Exit editor mode (Ctrl+Shift+M)' : 'Editor mode (Ctrl+Shift+M)', textContent: '✎', onClick: () => setEditorMode(!editorMode) }));
        hc.appendChild(el('button', { className: 'ett-header-btn', id: 'ett-dark-mode-btn', title: isDarkMode ? 'Light mode' : 'Dark mode', textContent: isDarkMode ? '☀' : '🌙', onClick: () => setDarkMode(!isDarkMode) }));
        hc.appendChild(el('button', { className: 'ett-header-btn', id: 'ett-collapse-btn', title: 'Collapse (Esc)', textContent: '−', onClick: toggleCollapse }));
        header.appendChild(hc);
        container.appendChild(header);

        // Profile bar — choosing a profile is always available; managing profiles is editor-only
        const pb = el('div', { className: 'ett-profile-bar' });
        pb.appendChild(el('span', { className: 'ett-profile-label', textContent: 'Profile' }));
        const ps = el('select', { className: 'ett-profile-select', id: 'ett-profile-select' });
        ps.addEventListener('change', (e) => switchProfile(e.target.value));
        pb.appendChild(ps);
        pb.appendChild(el('button', { className: 'ett-profile-btn ett-editor-only', title: 'Add profile', textContent: '+', onClick: () => {
            const n = prompt('New profile name:'); if (!n || !n.trim()) return;
            const id = 'profile_' + Date.now(); profilesData.profiles.push({ name: n.trim(), id }); saveProfiles(); switchProfile(id);
        } }));
        pb.appendChild(el('button', { className: 'ett-profile-btn ett-editor-only', title: 'Rename profile', textContent: '✎', onClick: () => {
            const p = profilesData.profiles.find(x => x.id === profilesData.activeId); if (!p) return;
            const n = prompt('Rename profile:', p.name); if (!n || !n.trim()) return; p.name = n.trim(); saveProfiles(); refreshProfileSelect(); showToast('Renamed', 'info');
        } }));
        pb.appendChild(el('button', { className: 'ett-profile-btn ett-danger-tx ett-editor-only', title: 'Delete profile', textContent: '×', onClick: () => {
            if (profilesData.profiles.length <= 1) { showToast('Cannot delete the only profile', 'error'); return; }
            const p = profilesData.profiles.find(x => x.id === profilesData.activeId);
            if (!confirm('Delete profile "' + (p ? p.name : '') + '"? Its templates will be removed.')) return;
            const idx = profilesData.profiles.findIndex(x => x.id === profilesData.activeId);
            const deadId = profilesData.activeId;
            createBackup('Before deleting profile'); // restorable from the Backups list
            gmSet(dataKey(deadId), ''); gmSet(selStoreKey(deadId), '');
            profilesData.profiles.splice(idx, 1);
            profilesData.activeId = profilesData.profiles[0].id; saveProfiles();
            currentData = loadProfileData(profilesData.activeId); sel = loadProfileSel(profilesData.activeId);
            undoStack = []; updateUndoBar(); validateSelections(); refreshProfileSelect(); refreshUI(); updatePreview();
            refreshBackupList();
            showToast('Profile deleted (a backup was saved)', 'info');
        } }));
        container.appendChild(pb);

        // Content
        const content = el('div', { className: 'ett-content', id: 'ett-content' });

        const ub = el('div', { className: 'ett-undo-bar', id: 'ett-undo-bar', style: { display: 'none' } });
        ub.appendChild(el('span', { className: 'ett-undo-text' }));
        ub.appendChild(el('button', { className: 'ett-undo-btn', textContent: 'Undo', onClick: performUndo }));
        ub.appendChild(el('button', { className: 'ett-undo-dismiss', title: 'Dismiss', textContent: '×', onClick: () => { undoStack = []; updateUndoBar(); } }));
        content.appendChild(ub);

        content.appendChild(el('div', { className: 'ett-mode-banner ett-editor-only' }, [
            el('b', { textContent: 'Editor mode. ' }),
            'Add, edit, reorder (drag ⠿ or ▲▼), duplicate, favourite and delete items. The order of each list is the order parts appear in the email. Click ✎ in the header when you are done.'
        ]));

        content.appendChild(el('div', { className: 'ett-top-row' }, [
            el('button', { className: 'ett-mini ett-mini-danger', textContent: '↺ Reset choices', title: 'Clear all current selections', onClick: resetAllSelections })
        ]));

        content.appendChild(el('div', { id: 'ett-sections' }));

        // Preview
        const prev = el('div', { className: 'ett-preview-section' + (isPreviewCollapsed ? ' ett-preview-collapsed' : ''), id: 'ett-preview-section' });
        prev.appendChild(el('div', { className: 'ett-preview-header', onClick: togglePreviewCollapse }, [
            el('div', { className: 'ett-preview-title' }, [el('span', { className: 'ett-section-indicator' }), '👁 Preview']),
            el('span', { id: 'ett-preview-collapse-icon', style: { fontSize: '10px', color: 'var(--e-muted)' }, textContent: isPreviewCollapsed ? '▶' : '▼' })
        ]));
        prev.appendChild(el('div', { className: 'ett-preview-box', id: 'ett-preview-box' }));
        content.appendChild(prev);

        content.appendChild(el('button', { className: 'ett-insert-btn', textContent: '📧 Insert Template into Email', onClick: insertTemplate }));
        content.appendChild(el('button', { className: 'ett-snippet-btn', textContent: '📌 Insert Snippet at Cursor', onClick: showSnippetModal }));

        // v2.3.0: save the current choices as a shortcut set
        const comboInput = el('input', { className: 'ett-input', type: 'text', id: 'ett-combo-input', placeholder: ';latechem', 'aria-label': 'Shortcut for these choices' });
        comboInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); saveComboFromPanel(comboInput); } });
        content.appendChild(el('div', { className: 'ett-combo-box' }, [
            el('div', { className: 'ett-combo-title', textContent: '⌨ Save these choices as a shortcut' }),
            el('div', { className: 'ett-combo-save' }, [comboInput, el('button', { className: 'ett-btn ett-btn-primary', textContent: 'Save', onClick: () => saveComboFromPanel(comboInput) })]),
            el('div', { className: 'ett-var-help', textContent: 'Type the shortcut in an email and press Space to insert this whole set (content type, bodies, add-ons, signature, subject, CC/BCC).' }),
            el('div', { className: 'ett-combo-list', id: 'ett-combo-list' })
        ]));
        content.appendChild(el('div', { className: 'ett-shortcut-hint', textContent: 'Ctrl+Shift+E show · Ctrl+Shift+M editor mode · while the panel has focus: Ctrl+Enter insert · Esc collapse · Ctrl+Z undo · in an email: ;shortcut + Space expands' }));

        // v2.3.0 Editor-only: every shortcut in one place
        const scs = el('div', { className: 'ett-tool-section ett-editor-only' });
        const scFilter = el('input', { className: 'ett-input', type: 'text', id: 'ett-sc-filter', placeholder: 'Filter by name or shortcut…', style: { marginTop: '8px', padding: '5px 8px', fontSize: '11px' } });
        scFilter.addEventListener('input', renderShortcutList);
        scs.appendChild(el('div', { className: 'ett-section-header' }, [el('span', { className: 'ett-section-indicator' }), '⌨ Shortcuts', el('span', { className: 'ett-section-count', id: 'ett-sc-count' })]));
        scs.appendChild(el('div', { className: 'ett-var-help', textContent: 'Every body, add-on, signature and saved set. Type a shortcut in a box and press Enter; clear the box to remove it.' }));
        scs.appendChild(scFilter);
        scs.appendChild(el('div', { className: 'ett-sc-list', id: 'ett-sc-list' }));
        scs.appendChild(el('div', { className: 'ett-tool-buttons' }, [
            el('button', { className: 'ett-btn ett-btn-secondary', id: 'ett-print-sc', textContent: '🖨 Print shortcuts', title: 'Print a list of every shortcut in this profile', onClick: printShortcuts })
        ]));
        content.appendChild(scs);

        // Editor-only: Import / Export
        const ies = el('div', { className: 'ett-tool-section ett-editor-only' });
        ies.appendChild(el('div', { className: 'ett-section-header' }, [el('span', { className: 'ett-section-indicator' }), 'Import / Export']));
        ies.appendChild(el('div', { className: 'ett-tool-buttons' }, [
            el('button', { className: 'ett-btn ett-btn-purple', textContent: '📤 Export', onClick: showExportModal }),
            el('button', { className: 'ett-btn ett-btn-orange', textContent: '📥 Import', onClick: showImportModal })
        ]));
        content.appendChild(ies);

        // Editor-only: Backups
        const bs = el('div', { className: 'ett-tool-section ett-editor-only' });
        bs.appendChild(el('div', { className: 'ett-section-header' }, [el('span', { className: 'ett-section-indicator' }), 'Backups']));
        bs.appendChild(el('div', { className: 'ett-tool-buttons' }, [
            el('button', { className: 'ett-btn ett-btn-secondary', textContent: '💾 Save Backup', onClick: () => { createBackup('Manual backup'); showToast('Backup saved', 'success'); refreshBackupList(); } })
        ]));
        bs.appendChild(el('div', { className: 'ett-backup-list', id: 'ett-backup-list' }));
        content.appendChild(bs);

        container.appendChild(content);

        const rh = el('div', { className: 'ett-resize-handle' });
        container.appendChild(rh);
        makeResizable(container, rh);
        return container;
    }

    function refreshBackupList() {
        const list = document.getElementById('ett-backup-list'); if (!list) return;
        clear(list);
        const backups = loadBackups();
        if (!backups.length) { list.appendChild(el('div', { className: 'ett-empty', textContent: 'No backups yet' })); return; }
        backups.forEach((b, i) => {
            const d = new Date(b.timestamp);
            list.appendChild(el('div', { className: 'ett-backup-item' }, [
                el('span', { textContent: b.label + ' — ' + d.toLocaleDateString() + ' ' + d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }) }),
                el('button', { className: 'ett-mini', textContent: 'Restore', onClick: () => { if (confirm('Restore this backup into the current profile?')) restoreBackup(i); } })
            ]));
        });
    }

    // ============================================================================
    // SECTIONS
    // ============================================================================
    function renderSections() {
        const host = document.getElementById('ett-sections'); if (!host) return;
        const scroller = document.getElementById('ett-content');
        const scrollTop = scroller ? scroller.scrollTop : 0;
        clear(host);
        SECTIONS.forEach(cfg => host.appendChild(buildSection(cfg)));
        if (scroller) scroller.scrollTop = scrollTop;
    }

    function countText(cfg) {
        const arr = currentData[cfg.key];
        return cfg.multi ? (orderedSel(cfg.key).length + '/' + arr.length) : String(arr.length);
    }
    function updateCount(cfg) {
        const b = document.getElementById('ett-' + cfg.id + '-count'); if (b) b.textContent = countText(cfg);
    }

    function buildSection(cfg) {
        const section = el('div', { className: 'ett-section' });
        const headerRow = el('div', { className: 'ett-section-header-row' });
        headerRow.appendChild(el('div', { className: 'ett-section-header' }, [
            el('span', { className: 'ett-section-indicator' }), cfg.title,
            el('span', { className: 'ett-section-count', id: 'ett-' + cfg.id + '-count', textContent: countText(cfg) })
        ]));
        headerRow.appendChild(el('div', { className: 'ett-section-controls' }, [
            el('button', { className: 'ett-mini ett-mini-add ett-editor-only', type: 'button', textContent: '+ Add', title: 'Add ' + cfg.title.toLowerCase(), onClick: () => addItem(cfg) })
        ]));
        section.appendChild(headerRow);

        section.appendChild(cfg.multi ? buildMultiPicker(cfg) : buildSinglePicker(cfg));
        if (!currentData[cfg.key].length) {
            section.appendChild(el('div', { className: 'ett-hint ett-use-only', textContent: 'None yet — click ✎ (Editor mode) to add some.' }));
        }
        if (editorMode) section.appendChild(buildManageList(cfg));
        return section;
    }

    function buildSinglePicker(cfg) {
        const arr = currentData[cfg.key];
        const selected = sel[SEL_KEY[cfg.key]];
        const s = el('select', { className: 'ett-select', id: 'ett-' + cfg.id + '-select' });
        s.appendChild(el('option', { value: '', textContent: arr.length ? 'Select…' : 'None yet' }));
        arr.forEach((it, i) => s.appendChild(el('option', { value: String(i), textContent: (it.favorite ? '★ ' : '') + itemName(it, i) })));
        s.value = selected === null ? '' : String(selected);
        s.addEventListener('change', (e) => {
            const v = e.target.value === '' ? null : parseInt(e.target.value, 10);
            if (cfg.key === 'contentTypes') {
                if (v !== sel.contentType) {
                    // v2.1.1: keep the signature and any parts that still apply to the new type
                    sel.contentType = v;
                    sel.messageBodies = sel.messageBodies.filter(i => currentData.messageBodies[i] && matchesCT(currentData.messageBodies[i]));
                    sel.conditionals = sel.conditionals.filter(i => currentData.conditionals[i] && matchesCT(currentData.conditionals[i]));
                }
                saveSelections(); refreshUI();
            } else { sel.signature = v; saveSelections(); }
            updatePreview();
        });
        return s;
    }

    function buildMultiPicker(cfg) {
        const wrap = el('div', { className: 'ett-ms' + (openDropdown === cfg.id ? ' ett-open' : ''), 'data-ms': cfg.id });
        const summary = el('span', { className: 'ett-ms-summary' });
        const btn = el('button', { type: 'button', className: 'ett-ms-btn' }, [summary, el('span', { className: 'ett-ms-caret', textContent: '▾' })]);
        const panel = el('div', { className: 'ett-ms-panel' });
        const list = el('div', { className: 'ett-ms-list' });
        const search = el('input', { type: 'text', className: 'ett-input', placeholder: 'Filter…' });
        search.value = pickerFilters[cfg.id] || '';
        search.addEventListener('input', (e) => { pickerFilters[cfg.id] = e.target.value.toLowerCase(); renderMsOptions(cfg, list, summary); });

        btn.addEventListener('click', () => {
            openDropdown = openDropdown === cfg.id ? null : cfg.id;
            document.querySelectorAll('.ett-ms').forEach(m => m.classList.toggle('ett-open', m.getAttribute('data-ms') === openDropdown));
            if (openDropdown === cfg.id) setTimeout(() => search.focus(), 0);
        });

        panel.appendChild(el('div', { className: 'ett-ms-tools' }, [
            search,
            el('button', { type: 'button', className: 'ett-mini ett-mini-accent', textContent: '⚡ Auto', title: 'Select every item linked to the current content type', onClick: () => { autoSelectLinked(cfg); renderMsOptions(cfg, list, summary); } }),
            el('button', { type: 'button', className: 'ett-mini', textContent: 'Clear', onClick: () => {
                pushUndo('Clear ' + cfg.title.toLowerCase()); sel[SEL_KEY[cfg.key]] = []; saveSelections(); renderMsOptions(cfg, list, summary); updatePreview();
            } })
        ]));
        panel.appendChild(list);
        panel.appendChild(el('div', { className: 'ett-ms-order', textContent: 'Parts are inserted in list order, whatever order you tick them.' }));
        wrap.appendChild(btn); wrap.appendChild(panel);
        renderMsOptions(cfg, list, summary);
        return wrap;
    }

    function renderMsOptions(cfg, list, summary) {
        const arr = currentData[cfg.key];
        const sk = SEL_KEY[cfg.key];
        clear(list);
        const f = pickerFilters[cfg.id] || '';
        let rows = arr.map((it, idx) => ({ it, idx })).filter(r => matchesCT(r.it));
        rows.sort((a, b) => ((b.it.favorite ? 1 : 0) - (a.it.favorite ? 1 : 0)) || (a.idx - b.idx)); // favourites first for picking
        if (f) rows = rows.filter(r => itemName(r.it, r.idx).toLowerCase().includes(f) || (r.it.content || '').toLowerCase().includes(f));
        if (!rows.length) {
            list.appendChild(el('div', { className: 'ett-empty', textContent: !arr.length ? 'None yet — click ✎ (Editor mode) to add some.' : (f ? 'No matches' : 'No items for this content type') }));
        }
        rows.forEach(r => {
            const cb = el('input', { type: 'checkbox', checked: sel[sk].includes(r.idx) });
            cb.addEventListener('change', () => {
                let a = sel[sk].slice();
                if (cb.checked) a.push(r.idx); else a = a.filter(i => i !== r.idx);
                sel[sk] = uniqSorted(a);
                saveSelections(); updateSummary(cfg, summary); updateCount(cfg); updatePreview();
            });
            const name = el('span', { className: 'ett-ms-name', title: r.it.content || '' }, [itemName(r.it, r.idx)]);
            if (r.it.contentTypeId != null && currentData.contentTypes[r.it.contentTypeId] && sel.contentType === null) {
                name.appendChild(el('span', { className: 'ett-badge', textContent: itemName(currentData.contentTypes[r.it.contentTypeId], r.it.contentTypeId) }));
            }
            const count = getUsageCount(cfg.usage, r.it.name);
            list.appendChild(el('label', { className: 'ett-ms-opt' }, [
                cb,
                r.it.favorite ? el('span', { className: 'ett-fav-star', textContent: '★' }) : null,
                name,
                count ? el('span', { className: 'ett-usage-count', textContent: '×' + count }) : null
            ]));
        });
        updateSummary(cfg, summary); updateCount(cfg);
    }

    function updateSummary(cfg, summary) {
        const arr = currentData[cfg.key];
        const names = orderedSel(cfg.key).map(i => itemName(arr[i], i));
        summary.classList.toggle('ett-placeholder', !names.length);
        summary.textContent = names.length ? '(' + names.length + ') ' + names.join(' → ') : (arr.length ? 'Select…' : 'None yet');
        summary.title = names.join('\n');
    }

    // Editor list: the full list in its true order, with all management controls
    function buildManageList(cfg) {
        const box = el('div', { className: 'ett-manage' });
        box.appendChild(el('div', { className: 'ett-manage-bar' }, [
            el('span', { className: 'ett-manage-note', textContent: cfg.multi ? 'Output order follows this list ↓' : 'Dropdown order follows this list ↓' }),
            el('button', { className: 'ett-mini', type: 'button', textContent: collapsedLists[cfg.id] ? '▶ Show list' : '▼ Hide list', onClick: () => { collapsedLists[cfg.id] = !collapsedLists[cfg.id]; renderSections(); } })
        ]));
        if (collapsedLists[cfg.id]) return box;
        const rowsEl = el('div', { className: 'ett-mlist' });
        if (cfg.multi) {
            const s = el('input', { type: 'text', className: 'ett-input', placeholder: 'Filter ' + cfg.title.toLowerCase() + '… (drag is off while filtering)' });
            s.value = editorFilters[cfg.id] || '';
            s.addEventListener('input', (e) => { editorFilters[cfg.id] = e.target.value.toLowerCase(); renderManageRows(cfg, rowsEl); });
            box.appendChild(el('div', { className: 'ett-manage-search' }, [s]));
        }
        renderManageRows(cfg, rowsEl);
        box.appendChild(rowsEl);
        return box;
    }

    function ibtn(txt, title, fn, disabled, cls) {
        return el('button', { type: 'button', className: 'ett-ib ' + (cls || ''), title, textContent: txt, disabled: !!disabled,
            onClick: (e) => { e.preventDefault(); e.stopPropagation(); fn(); } });
    }

    function renderManageRows(cfg, rowsEl) {
        const arr = currentData[cfg.key];
        clear(rowsEl);
        const f = cfg.multi ? (editorFilters[cfg.id] || '') : '';
        if (!arr.length) { rowsEl.appendChild(el('div', { className: 'ett-empty', textContent: 'Nothing here yet — click “+ Add”.' })); return; }
        let shown = 0;
        arr.forEach((it, i) => {
            if (f && !itemName(it, i).toLowerCase().includes(f) && !(it.content || '').toLowerCase().includes(f)) return;
            shown++;
            const row = el('div', { className: 'ett-mrow', draggable: f ? 'false' : 'true' });
            row.appendChild(el('span', { className: 'ett-drag-handle', textContent: '⠿', title: 'Drag to reorder' }));
            row.appendChild(el('span', { className: 'ett-mpos', textContent: String(i + 1) }));
            const name = el('div', { className: 'ett-mname', title: cfg.key === 'contentTypes' ? ('Subject: ' + (it.subject || '')) : (it.content || '') });
            if (it.favorite) name.appendChild(el('span', { className: 'ett-fav-star', textContent: '★' }));
            name.appendChild(document.createTextNode(itemName(it, i)));
            if (cfg.multi && it.contentTypeId != null && currentData.contentTypes[it.contentTypeId]) {
                name.appendChild(el('span', { className: 'ett-badge', textContent: itemName(currentData.contentTypes[it.contentTypeId], it.contentTypeId) }));
            }
            const count = cfg.key === 'contentTypes' ? 0 : getUsageCount(cfg.usage, it.name);
            if (count) name.appendChild(el('span', { className: 'ett-usage-count', textContent: ' ×' + count }));
            row.appendChild(name);
            // v2.3.0: shortcut box right on the row (bodies, add-ons, signatures)
            if (SHORTCUT_KEYS.includes(cfg.key)) {
                const box = shortcutBox(it.shortcut, (raw) => setPartShortcut(cfg.key, i, raw));
                // inputs inside a draggable row can't be clicked into properly — pause dragging while typing
                box.addEventListener('focus', () => { row.draggable = false; });
                box.addEventListener('blur', () => { row.draggable = !f; });
                row.appendChild(box);
            }
            row.appendChild(el('div', { className: 'ett-mctrls' }, [
                ibtn('▲', 'Move up', () => moveItem(cfg, i, i - 1), i === 0),
                ibtn('▼', 'Move down', () => moveItem(cfg, i, i + 1), i === arr.length - 1),
                ibtn(it.favorite ? '★' : '☆', it.favorite ? 'Unfavourite' : 'Favourite', () => toggleFavorite(cfg, i), false, 'ett-ib-fav' + (it.favorite ? ' ett-on' : '')),
                ibtn('⧉', 'Duplicate', () => cloneItem(cfg, i), false, 'ett-ib-clone'),
                ibtn('✎', 'Edit', () => editItem(cfg, i), false, 'ett-ib-edit'),
                ibtn('×', 'Delete', () => deleteItem(cfg, i), false, 'ett-ib-del')
            ]));

            if (!f) {
                row.addEventListener('dragstart', (e) => {
                    dragSrc = { key: cfg.key, idx: i }; row.classList.add('ett-dragging');
                    e.dataTransfer.effectAllowed = 'move';
                    try { e.dataTransfer.setData('text/plain', 'ett-' + i); } catch (_) { /* ignore */ }
                });
                row.addEventListener('dragend', () => { row.classList.remove('ett-dragging'); document.querySelectorAll('.ett-drag-over').forEach(n => n.classList.remove('ett-drag-over')); dragSrc = null; });
                row.addEventListener('dragover', (e) => { if (!dragSrc || dragSrc.key !== cfg.key) return; e.preventDefault(); row.classList.add('ett-drag-over'); });
                row.addEventListener('dragleave', () => row.classList.remove('ett-drag-over'));
                row.addEventListener('drop', (e) => {
                    e.preventDefault(); row.classList.remove('ett-drag-over');
                    if (dragSrc && dragSrc.key === cfg.key && dragSrc.idx !== i) { const from = dragSrc.idx; dragSrc = null; moveItem(cfg, from, i); }
                });
            }
            rowsEl.appendChild(row);
        });
        if (!shown) rowsEl.appendChild(el('div', { className: 'ett-empty', textContent: 'No matches' }));
    }

    // ============================================================================
    // v2.3.0: SHORTCUT BOXES, SHORTCUT SETS, ALL-SHORTCUTS LIST
    // ============================================================================
    // A small text box holding a ;shortcut. commit(raw) returns false to reject (box reverts).
    function shortcutBox(value, commit, placeholder) {
        value = value || '';
        const inp = el('input', { className: 'ett-sc-input' + (value ? ' ett-has-sc' : ''), type: 'text', placeholder: placeholder || ';shortcut',
            title: 'Shortcut: type it in an email, then press Space. Enter to save, Esc to undo, clear to remove.', 'aria-label': 'Shortcut' });
        inp.value = value;
        inp.addEventListener('change', () => {
            if (inp.value.trim().toLowerCase() === value) { inp.value = value; return; }
            if (commit(inp.value) === false) inp.value = value;
        });
        inp.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') { e.preventDefault(); inp.blur(); }
            else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); inp.value = value; inp.blur(); }
        });
        inp.addEventListener('mousedown', (e) => e.stopPropagation()); // don't start a row drag
        return inp;
    }
    function setPartShortcut(key, i, raw) {
        const v = { shortcut: raw };
        if (!checkShortcut(v, key, i)) return false;
        mutateList(key, v.shortcut ? 'Set shortcut ' + v.shortcut : 'Remove shortcut', arr => { if (v.shortcut) arr[i].shortcut = v.shortcut; else delete arr[i].shortcut; });
        showToast(v.shortcut ? 'Shortcut ' + v.shortcut + ' saved' : 'Shortcut removed', 'success');
        return true;
    }
    function mutateCombos(label, fn) {
        pushUndo(label);
        if (!Array.isArray(currentData.combos)) currentData.combos = [];
        fn(currentData.combos);
        saveData(); refreshUI();
    }
    function panelChoicesAsCombo(shortcut) {
        return { shortcut, contentType: sel.contentType, messageBodies: orderedSel('messageBodies'), conditionals: orderedSel('conditionals'), signature: orderedSel('signatures')[0] ?? null };
    }
    const comboIsEmpty = (c) => c.contentType === null && !c.messageBodies.length && !c.conditionals.length && c.signature === null;
    function saveComboFromPanel(input) {
        const sc = normalizeShortcut(input.value);
        if (!sc) { showToast(sc === null ? 'Shortcuts use letters, numbers, - or _ only (e.g. ;latechem)' : 'Type a shortcut first, e.g. ;latechem', 'error'); input.focus(); return; }
        const combo = panelChoicesAsCombo(sc);
        if (comboIsEmpty(combo)) { showToast('Choose some parts above first.', 'error'); return; }
        const owner = shortcutOwner(sc);
        if (owner && owner.key !== 'combos') { showToast(sc + ' is already used by "' + owner.it.name + '"', 'error'); return; }
        if (owner && !confirm(sc + ' already exists. Replace it with the current choices?')) return;
        mutateCombos(owner ? 'Replace set ' + sc : 'Save set ' + sc, list => { if (owner) list[owner.i] = combo; else list.push(combo); });
        input.value = '';
        showToast((owner ? 'Updated ' : 'Saved ') + sc + ' — type it in an email and press Space', 'success');
    }
    function setComboShortcut(ci, raw) {
        if (!String(raw || '').trim()) { showToast('A set needs a shortcut — use × to delete the set instead.', 'error'); return false; }
        const v = { shortcut: raw };
        if (!checkShortcut(v, 'combos', ci)) return false;
        mutateCombos('Rename set ' + v.shortcut, list => { list[ci].shortcut = v.shortcut; });
        showToast('Renamed to ' + v.shortcut, 'success');
        return true;
    }
    function loadCombo(ci) {
        const c = currentData.combos[ci]; if (!c) return;
        sel = normalizeSel({ contentType: c.contentType, messageBodies: c.messageBodies.slice(), conditionals: c.conditionals.slice(), signature: c.signature });
        validateSelections(); refreshUI(); updatePreview();
        showToast('Loaded ' + c.shortcut + ' into the panel', 'info');
    }
    function replaceCombo(ci) {
        const c = currentData.combos[ci]; if (!c) return;
        const combo = panelChoicesAsCombo(c.shortcut);
        if (comboIsEmpty(combo)) { showToast('Choose some parts above first.', 'error'); return; }
        if (!confirm('Replace ' + c.shortcut + ' with the current choices?')) return;
        mutateCombos('Replace set ' + c.shortcut, list => { list[ci] = combo; });
        showToast('Updated ' + c.shortcut, 'success');
    }
    function deleteCombo(ci) {
        const c = currentData.combos[ci]; if (!c) return;
        if (!confirm('Delete shortcut set ' + c.shortcut + '? (The parts themselves are kept.)')) return;
        mutateCombos('Delete set ' + c.shortcut, list => list.splice(ci, 1));
        showToast('Deleted ' + c.shortcut, 'info');
    }
    // "Late work · 2 bodies · 1 add-on · Mr. S"; long form lists every part name (for tooltips)
    function comboSummary(c, long) {
        const d = currentData, bits = [];
        const ct = c.contentType !== null ? d.contentTypes[c.contentType] : null;
        const names = (key, idx) => idx.map(i => itemName(d[key][i], i));
        const bodies = names('messageBodies', c.messageBodies), conds = names('conditionals', c.conditionals);
        const sig = c.signature !== null && d.signatures[c.signature] ? itemName(d.signatures[c.signature], c.signature) : null;
        if (long) {
            if (ct) bits.push('Type: ' + itemName(ct, c.contentType));
            if (bodies.length) bits.push('Bodies: ' + bodies.join(', '));
            if (conds.length) bits.push('Add-ons: ' + conds.join(', '));
            if (sig) bits.push('Signature: ' + sig);
            return bits.join('\n') || '(empty)';
        }
        bits.push(ct ? itemName(ct, c.contentType) : 'No type');
        if (bodies.length) bits.push(bodies.length === 1 ? bodies[0] : bodies.length + ' bodies');
        if (conds.length) bits.push(conds.length + (conds.length === 1 ? ' add-on' : ' add-ons'));
        if (sig) bits.push(sig);
        return bits.join(' · ');
    }
    function renderCombos() {
        const list = document.getElementById('ett-combo-list'); if (!list) return;
        clear(list);
        (currentData.combos || []).forEach((c, ci) => {
            list.appendChild(el('div', { className: 'ett-mrow' }, [
                shortcutBox(c.shortcut, (raw) => setComboShortcut(ci, raw)),
                el('div', { className: 'ett-mname', title: comboSummary(c, true), textContent: comboSummary(c) }),
                el('div', { className: 'ett-mctrls' }, [
                    ibtn('↥', 'Load these choices into the panel', () => loadCombo(ci), false, 'ett-ib-edit'),
                    ibtn('⟳', 'Replace with the current choices', () => replaceCombo(ci), false, 'ett-ib-clone'),
                    ibtn('×', 'Delete this set', () => deleteCombo(ci), false, 'ett-ib-del')
                ])
            ]));
        });
    }
    function renderShortcutList() {
        const list = document.getElementById('ett-sc-list'); if (!list) return;
        const fEl = document.getElementById('ett-sc-filter');
        const f = fEl ? fEl.value.trim().toLowerCase() : '';
        clear(list);
        const rows = [];
        [['messageBodies', 'Body'], ['conditionals', 'Add-on'], ['signatures', 'Sig']].forEach(([key, label]) =>
            currentData[key].forEach((it, i) => rows.push({ label, name: itemName(it, i), title: it.content || '', sc: it.shortcut || '', commit: (raw) => setPartShortcut(key, i, raw) })));
        (currentData.combos || []).forEach((c, ci) => rows.push({ label: 'Set', name: comboSummary(c), title: comboSummary(c, true), sc: c.shortcut, commit: (raw) => setComboShortcut(ci, raw) }));
        const total = rows.filter(r => r.sc).length;
        const cnt = document.getElementById('ett-sc-count'); if (cnt) cnt.textContent = String(total);
        const shown = rows.filter(r => !f || r.name.toLowerCase().includes(f) || r.sc.includes(f) || r.label.toLowerCase().includes(f));
        if (!shown.length) { list.appendChild(el('div', { className: 'ett-empty', textContent: rows.length ? 'No matches' : 'Nothing here yet' })); return; }
        shown.forEach(r => list.appendChild(el('div', { className: 'ett-mrow' }, [
            el('span', { className: 'ett-sc-type', textContent: r.label }),
            el('div', { className: 'ett-mname', title: r.title, textContent: r.name }),
            shortcutBox(r.sc, r.commit)
        ])));
    }

    // v2.4.0: every shortcut in the current profile, sorted by shortcut
    function allShortcuts() {
        const out = [];
        [['messageBodies', 'Body'], ['conditionals', 'Add-on'], ['signatures', 'Signature']].forEach(([key, kind]) =>
            currentData[key].forEach((it, i) => { if (it.shortcut) out.push({ sc: it.shortcut, kind, name: itemName(it, i), detail: it.content || '' }); }));
        (currentData.combos || []).forEach(c => out.push({ sc: c.shortcut, kind: 'Set', name: comboSummary(c), detail: comboSummary(c, true) }));
        return out.sort((a, b) => a.sc.localeCompare(b.sc));
    }
    // v2.4.0: print a one-page list of shortcuts. Built with DOM calls (no HTML strings) in a hidden
    // iframe, so it works under Outlook's security rules and isn't blocked as a pop-up.
    function printShortcuts() {
        const list = allShortcuts();
        if (!list.length) { showToast('No shortcuts yet — add one in a row\'s shortcut box first.', 'error'); return; }
        const prof = profilesData.profiles.find(p => p.id === profilesData.activeId);
        const frame = el('iframe', { title: 'Print shortcuts', style: { position: 'fixed', right: '0', bottom: '0', width: '0', height: '0', border: '0' } });
        document.body.appendChild(frame);
        const doc = frame.contentDocument, mk = (tag, txt, cls) => { const n = doc.createElement(tag); if (txt != null) n.textContent = txt; if (cls) n.className = cls; return n; };
        doc.title = 'Email template shortcuts';
        const style = mk('style', [
            'body{font-family:"Segoe UI",Arial,sans-serif;color:#111;margin:24px;font-size:12px}',
            'h1{font-size:18px;margin:0 0 2px}.sub{color:#555;margin:0 0 14px}',
            'table{border-collapse:collapse;width:100%}th,td{border:1px solid #bbb;padding:6px 8px;text-align:left;vertical-align:top}',
            'th{background:#eee;font-size:11px;text-transform:uppercase;letter-spacing:.03em}tr{page-break-inside:avoid}',
            '.sc{font-family:Consolas,monospace;font-weight:700;white-space:nowrap;font-size:13px}.kind{white-space:nowrap}',
            '.detail{color:#444;white-space:pre-line}.how{margin-top:14px;color:#555;font-size:11px}'
        ].join('\n'));
        doc.head.appendChild(style);
        const b = doc.body;
        b.appendChild(mk('h1', 'Email template shortcuts'));
        b.appendChild(mk('p', 'Profile: ' + (prof ? prof.name : 'Default') + ' · ' + list.length + ' shortcut' + (list.length === 1 ? '' : 's') + ' · printed ' + new Date().toLocaleDateString('en-CA', { year: 'numeric', month: 'long', day: 'numeric' }), 'sub'));
        const table = mk('table'), head = mk('tr');
        ['Shortcut', 'Type', 'Name', 'What it inserts'].forEach(h => head.appendChild(mk('th', h)));
        table.appendChild(mk('thead')).appendChild(head);
        const tbody = table.appendChild(mk('tbody'));
        const clip = (t) => t.length > 220 ? t.slice(0, 220).trimEnd() + '…' : t;
        list.forEach(s => {
            const tr = mk('tr');
            tr.appendChild(mk('td', s.sc, 'sc'));
            tr.appendChild(mk('td', s.kind, 'kind'));
            tr.appendChild(mk('td', s.kind === 'Set' ? 'Whole template' : s.name));
            tr.appendChild(mk('td', clip(s.detail), 'detail'));
            tbody.appendChild(tr);
        });
        b.appendChild(table);
        b.appendChild(mk('p', 'In an Outlook email, type the shortcut and press Space, Tab or Enter. A "Set" inserts the whole template and fills the subject, CC and BCC.', 'how'));
        const cleanup = () => setTimeout(() => frame.remove(), 1000);
        frame.contentWindow.addEventListener('afterprint', cleanup);
        setTimeout(() => { try { frame.contentWindow.focus(); frame.contentWindow.print(); } catch (e) { showToast('Could not open the print window.', 'error'); frame.remove(); } }, 50);
        setTimeout(() => { if (document.contains(frame)) frame.remove(); }, 120000); // safety net
    }

    function refreshUI() {
        if (!currentData) return;
        renderSections();
        renderCombos();
        renderShortcutList();
    }

    // ============================================================================
    // DRAG / RESIZE PANEL
    // ============================================================================
    function makeDraggable(container) {
        const header = container.querySelector('.ett-header');
        let dragging = false, sx, sy, ix, iy;
        header.addEventListener('mousedown', (e) => {
            if (e.target.closest('.ett-header-btn')) return;
            dragging = true; sx = e.clientX; sy = e.clientY;
            const r = container.getBoundingClientRect(); ix = r.left; iy = r.top; e.preventDefault();
        });
        document.addEventListener('mousemove', (e) => {
            if (!dragging) return;
            const x = Math.min(Math.max(0, ix + e.clientX - sx), window.innerWidth - 60);
            const y = Math.min(Math.max(0, iy + e.clientY - sy), window.innerHeight - 40);
            container.style.left = x + 'px'; container.style.top = y + 'px'; container.style.right = 'auto';
        });
        document.addEventListener('mouseup', () => { dragging = false; });
    }
    function makeResizable(container, handle) {
        let resizing = false, sx, sy, sw, sh;
        handle.addEventListener('mousedown', (e) => {
            resizing = true; sx = e.clientX; sy = e.clientY;
            const r = container.getBoundingClientRect(); sw = r.width; sh = r.height;
            // Anchor by the left edge so dragging the handle right makes the panel grow right
            container.style.left = r.left + 'px'; container.style.top = r.top + 'px'; container.style.right = 'auto';
            e.preventDefault(); e.stopPropagation();
        });
        document.addEventListener('mousemove', (e) => {
            if (!resizing) return; e.preventDefault();
            container.style.width = Math.max(340, sw + e.clientX - sx) + 'px';
            const content = container.querySelector('.ett-content');
            if (content) content.style.maxHeight = (Math.max(200, sh + e.clientY - sy) - 96) + 'px';
        });
        document.addEventListener('mouseup', () => { resizing = false; });
    }

    // ============================================================================
    // KEYBOARD + GLOBAL LISTENERS
    // ============================================================================
    function setupGlobalListeners() {
        // Close open multi-select when clicking elsewhere
        document.addEventListener('mousedown', (e) => {
            if (!openDropdown) return;
            if (e.target.closest && e.target.closest('.ett-ms')) return;
            openDropdown = null;
            document.querySelectorAll('.ett-ms').forEach(m => m.classList.remove('ett-open'));
        });

        document.addEventListener('keydown', (e) => {
            const inPanel = containerEl && containerEl.contains(document.activeElement);
            const typing = document.activeElement && /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName);

            if (e.ctrlKey && e.shiftKey && e.code === 'KeyE') {
                e.preventDefault();
                if (isCollapsed) toggleCollapse();
                if (containerEl) { const f = containerEl.querySelector('select, .ett-ms-btn'); if (f) f.focus(); }
                return;
            }
            if (e.ctrlKey && e.shiftKey && e.code === 'KeyM') {
                e.preventDefault();
                if (isCollapsed) toggleCollapse();
                setEditorMode(!editorMode);
                return;
            }
            if (e.key === 'Escape') {
                const modals = document.querySelectorAll('.ett-modal-overlay');
                if (modals.length) { modals[modals.length - 1].remove(); return; }
                if (openDropdown) { openDropdown = null; document.querySelectorAll('.ett-ms').forEach(m => m.classList.remove('ett-open')); return; }
                if (inPanel && !isCollapsed) toggleCollapse();
                return;
            }
            // Ctrl+Enter only when the panel has focus (Ctrl+Enter is "Send" in Outlook)
            if (e.ctrlKey && e.key === 'Enter' && !e.shiftKey && inPanel && !isCollapsed && !document.querySelector('.ett-modal-overlay')) {
                e.preventDefault(); insertTemplate(); return;
            }
            if (e.ctrlKey && !e.shiftKey && (e.key === 'z' || e.key === 'Z') && inPanel && !typing) {
                e.preventDefault(); performUndo();
            }
        });
    }

    // ============================================================================
    // INITIALIZATION
    // ============================================================================
    function initializeApp() {
        if (document.getElementById('ett-main-container')) return;

        profilesData = loadProfiles();
        currentData = loadProfileData(profilesData.activeId);
        sel = loadProfileSel(profilesData.activeId);
        usageStats = loadUsageStats();
        const darkPref = gmGet('emailTemplateDarkMode', null);
        isDarkMode = darkPref === null ? detectOutlookDarkMode() : !!darkPref;
        isPreviewCollapsed = !!gmGet('emailTemplatePreviewCollapsed', false);
        const editorPref = gmGet('emailTemplateEditorMode', null);
        const isEmpty = Object.keys(DEFAULT_DATA).every(k => !currentData[k].length);
        editorMode = editorPref === null ? isEmpty : !!editorPref; // first run with no templates opens in Editor mode

        validateSelections();

        try { GM_addStyle(STYLES); } catch (e) { const s = document.createElement('style'); s.textContent = STYLES; document.head.appendChild(s); }

        containerEl = createUI();
        document.body.appendChild(containerEl);

        makeDraggable(containerEl);
        setupGlobalListeners();
        trackCursor();
        setupShortcutExpander();

        refreshProfileSelect();
        refreshUI();
        updatePreview();
        updateUndoBar();
        refreshBackupList();

        console.log('📧 Email Template Tool v' + VERSION + ' loaded');
    }

    waitForOutlook();
})();
