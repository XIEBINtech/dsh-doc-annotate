/**
 * Sidebar document annotator (Markdown and Word .docx/.docm).
 *
 * Replaces the Markdown document body in the right sidebar with a block-level
 * renderer that lets the reader attach notes (rewrite / delete / insert /
 * question) to a block, send the whole set to the composer as one instruction,
 * and keeps the notes in localStorage per file.
 */
window.__ModuleLoader__.load({
  id: 'dsh-doc-annotate',
  factory(require) {
    'use strict';
    const React = require('react');
    const h = React.createElement;

    const BODY_ID = 'dsh-doc-annotate/markdown';
    const WORD_BODY_ID = 'dsh-doc-annotate/word';
    const NS = 'mdAnnotate';
    const EXTENSIONS = ['md', 'markdown'];
    const WORD_EXTENSIONS = ['docx', 'docm'];
    const STORAGE_PREFIX = 'md-annotate:v1:';
    /** Kinds the note dialog offers; deletion is marked directly, so it is not listed. */
    const DIALOG_KINDS = ['rewrite', 'insert', 'question'];
    const KIND_KEYS = {
      rewrite: 'kindRewrite',
      delete: 'kindDelete',
      insert: 'kindInsert',
      question: 'kindQuestion',
    };

    const zh = {
      viewerLabel: '批注',
      add: '添加批注',
      send: '发送到输入框',
      copy: '复制',
      clear: '清空',
      clearConfirm: '清空这个文件的全部批注？',
      empty: '还没有批注。悬停段落左侧的 +，或选中文字后用浮出的「标记删除」划掉、或按 Delete。批注会标成句子末尾的数字。',
      markedDelete: '已标记删减',
      undone: '已撤销删除标记',
      markDeleteBtn: '标记删除',
      delBtn: '删除',
      annotate: '批注',
      undoStrike: '撤销删除标记',
      strikeHint: '点一下删除线可撤销',
      defaultDelete: '整段删掉',
      crossBlock: '请在同一段内选择',
      crossCell: '一次只能选一个格子里的文字',
      save: '保存',
      cancel: '取消',
      remove: '删除',
      edit: '编辑',
      locate: '定位',
      close: '关闭',
      expand: '展开清单',
      collapse: '收起清单',
      sent: '已写入输入框',
      copied: '已复制',
      nothing: '没有批注可发送',
      needInput: '当前没有可写入的输入框',
      placeholder: '写清楚要怎么改，例如：把这段缩到两句，删掉重复的数字。',
      placeholderDelete: '可留空；留空即整段删掉，也可以写明删到哪儿。',
      stale: '原文已变化',
      loading: '加载中…',
      partial: '后续内容尚未加载，滚动到底部继续。',
      unsupported: '这个文件不是文本，无法批注。',
      wordViewerLabel: 'Word 批注',
      docxLoading: '正在读取 Word 文档…',
      docxFailed: '读取这个 Word 文档失败。可能是文件损坏，或它不是 .docx 格式（旧版 .doc 不支持）。',
      rulesDocx:
        '这是 Word（.docx）文件的文本视图，不是原文件本身：P<n> 指正文第 n 段，T<k> 指第 k 个表格，T<k>·r<i>c<j> 指表格第 i 行第 j 列（都从 1 数起）。请用 python-docx 直接修改原始 .docx 文件，按定位符找到对应段落或单元格；改前用给出的原文核对，只改批注指到的位置，其余内容保持原样；改完告诉我改了哪几处。',
      kindRewrite: '改写',
      kindDelete: '删减',
      kindInsert: '新增',
      kindQuestion: '疑问',
      lineOne: '第 {start} 行',
      lineRange: '第 {start}–{end} 行',
      cellAt: '表内第 {row} 行第 {col} 列',
      count: '{n} 条批注',
      prompt: '请按下面的批注修改文件 {path}',
      rules: '只改批注覆盖的地方，其余内容保持原样；改完告诉我改了哪几处。',
      original: '原文：',
      require: '要求：',
      revise: '修订',
      reviseHint: '修订模式：直接点段落或表格单元格，改成你要的句子。改完自动保留修改痕迹，发送时一起交给 AI。',
      reviseOn: '退出修订',
      revisedCount: '{n} 处修订',
      revAccept: '接受',
      revAcceptAll: '接受全部',
      revDiscard: '丢弃',
      revDiscardAll: '丢弃全部',
      revDiscardConfirm: '丢弃这个文件的全部修订？',
      revSaved: '已记录修订',
      revBefore: '原文：',
      revAfter: '改为：',
      revEditBlock: '重新编辑',
      revInsertHint: '直接改这段文字，换行也可以',
      revisedTitle: '修订（下面的文字已经是改好的整段）',
      revRules: '「修订」部分是按上面批注改好的整段文本：请用「改为」的文本整块替换对应的那几行，其余内容保持原样；改后文本里有换行时，按原格式拆成多行。',
      revRulesDocx: '「修订」部分是按定位符给出的段落/单元格新文本：请用「改为」的文本干净替换原文（不要插入 Word 修订标记 w:ins/w:del）；改后文本里有换行时拆成多个段落插入。',
    };

    const en = {
      viewerLabel: 'Notes',
      add: 'Add a note',
      send: 'Send to composer',
      copy: 'Copy',
      clear: 'Clear',
      clearConfirm: 'Clear every note for this file?',
      empty: 'No notes yet. Hover a block to use +, or select text and press Delete, or use the floating “Mark delete”. Notes are tagged with numbers at the end of the sentence.',
      markedDelete: 'Marked for deletion',
      undone: 'Deletion mark removed',
      markDeleteBtn: 'Mark delete',
      delBtn: 'Delete',
      annotate: 'Note',
      undoStrike: 'Remove the deletion mark',
      strikeHint: 'Click the strikethrough to remove it',
      defaultDelete: 'Delete this passage',
      crossBlock: 'Select inside one block',
      save: 'Save',
      cancel: 'Cancel',
      remove: 'Delete',
      edit: 'Edit',
      locate: 'Locate',
      close: 'Close',
      expand: 'Show notes',
      collapse: 'Hide notes',
      sent: 'Written to the composer',
      copied: 'Copied',
      nothing: 'Nothing to send',
      needInput: 'No composer is available here',
      placeholder: 'Say exactly what to change, for example: cut this to two sentences.',
      placeholderDelete: 'Leave it empty to delete the passage, or say what to cut.',
      stale: 'source changed',
      loading: 'Loading…',
      partial: 'The rest of the file has not loaded yet; scroll to the end.',
      unsupported: 'This file is not text and cannot be annotated.',
      wordViewerLabel: 'Word notes',
      docxLoading: 'Reading the Word document…',
      docxFailed: 'Could not read this Word document. It may be damaged, or not a .docx file (the old .doc format is not supported).',
      rulesDocx:
        'This is the text view of a .docx file, not the file itself: P<n> is the n-th body paragraph, T<k> is the k-th table, T<k>·r<i>c<j> is the table cell at row i, column j (all 1-based). Edit the original .docx with python-docx: find the paragraph or cell by its locator, check the source text first, and change only what the notes cover, leaving the rest untouched; then list what you changed.',
      kindRewrite: 'Rewrite',
      kindDelete: 'Delete',
      kindInsert: 'Insert',
      kindQuestion: 'Question',
      lineOne: 'line {start}',
      lineRange: 'lines {start}–{end}',
      cellAt: 'table row {row}, column {col}',
      count: '{n} notes',
      prompt: 'Apply the notes below to file {path}.',
      rules: 'Change only what the notes cover and leave the rest untouched; then list what you changed.',
      original: 'Source: ',
      require: 'Change: ',
      revise: 'Revise',
      reviseHint: 'Revision mode: click a paragraph or table cell and type the sentence you want. Edits are kept in place with their marks and sent to the AI along with the notes.',
      reviseOn: 'Leave revise',
      revisedCount: '{n} edits',
      revAccept: 'Accept',
      revAcceptAll: 'Accept all',
      revDiscard: 'Discard',
      revDiscardAll: 'Discard all',
      revDiscardConfirm: 'Discard every edit for this file?',
      revSaved: 'Edit recorded',
      revBefore: 'Before: ',
      revAfter: 'After: ',
      revEditBlock: 'Edit again',
      revInsertHint: 'Edit this text directly; newlines are fine',
      revisedTitle: 'Edits (already rewritten in full)',
      revRules: 'The edits below are the full rewritten text: replace the matching lines with the "After" text and leave everything else untouched; split the text into several lines where it contains a newline.',
      revRulesDocx: 'The edits below are the new paragraph/cell text by locator: replace the passage cleanly with the "After" text (do not add Word revision marks, w:ins/w:del); split it into several paragraphs where it contains a newline.',
    };

    const CSS = `
.mda-body{position:relative;padding:18px 22px 62px 34px;font-size:14.5px;line-height:1.9;
  color:var(--dsw-alias-label-primary);word-break:break-word;letter-spacing:.01em}
.mda-block{position:relative;margin:0 -6px;padding:1px 6px;border-radius:6px;transition:background .12s}
.mda-block:hover{background:var(--dsw-alias-bg-layer-1)}
.mda-block.mda-has-notes{box-shadow:inset 3px 0 0 #F0A93B;background:rgba(240,169,59,.06)}
.mda-block.mda-active{background:rgba(240,169,59,.14)}
.mda-strike{text-decoration:line-through;text-decoration-thickness:1.5px;text-decoration-color:#E0713F;
  background:rgba(224,113,63,.10);border-radius:2px;color:inherit}
.mda-gutter{position:absolute;left:-28px;top:3px;width:22px;height:22px;padding:0;border:1px solid var(--dsw-alias-border-l1);
  background:var(--dsw-alias-bg-overlay);color:var(--dsw-alias-label-secondary);border-radius:6px;font-size:15px;
  line-height:19px;cursor:pointer;opacity:0;transition:opacity .12s}
.mda-block:hover .mda-gutter,.mda-gutter:focus-visible{opacity:1}
.mda-badge{position:absolute;right:2px;top:2px;min-width:17px;height:17px;padding:0 4px;border-radius:9px;
  background:#F0A93B;color:#fff;font-size:10.5px;line-height:17px;text-align:center;font-weight:600}
.mda-text{position:relative}
.mda-mark{background:rgba(240,169,59,.16);border-bottom:1px dashed rgba(224,160,59,.9);border-radius:2px}
.mda-tag{display:inline-flex;align-items:center;justify-content:center;min-width:15px;height:15px;
  margin:0 1px 0 2px;padding:0 3px;border:0;border-radius:8px;background:#F0A93B;color:#fff;font-family:inherit;
  font-size:9.5px;line-height:1;font-weight:600;vertical-align:super;cursor:pointer;user-select:none}
.mda-tag:hover{background:#DB9429}
.mda-tag[data-kind="delete"]{background:#E0713F}
.mda-tag[data-kind="delete"]:hover{background:#C0562A}
.mda-tag-static{cursor:default}
.mda-tagrow{display:inline-flex;gap:2px;margin-left:4px}
.mda-tagrow .mda-tag{vertical-align:baseline}
.mda-peek{position:fixed;z-index:95;width:300px;max-width:calc(100vw - 20px);padding:9px 10px;border-radius:10px;
  border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-overlay);
  box-shadow:0 10px 26px rgba(0,0,0,.2);font-size:12px;line-height:1.6}
.mda-peek-head{display:flex;align-items:center;gap:6px;margin-bottom:4px;
  color:var(--dsw-alias-label-secondary);font-size:11px}
.mda-peek-title{flex:1;font-weight:600;color:var(--dsw-alias-label-secondary)}
.mda-note-num{flex:none;min-width:17px;height:17px;border-radius:9px;background:#F0A93B;color:#fff;
  font-size:10px;line-height:17px;text-align:center;font-weight:600}
.mda-p{margin:0 0 10px}
.mda-h{margin:18px 0 8px;font-weight:600;line-height:1.5}
.mda-h1{font-size:21px}.mda-h2{font-size:18px}.mda-h3{font-size:16px}.mda-h4,.mda-h5,.mda-h6{font-size:14.5px}
.mda-quote{margin:0 0 10px;padding:2px 0 2px 12px;border-left:3px solid var(--dsw-alias-border-l2);
  color:var(--dsw-alias-label-secondary)}
.mda-item{display:flex;gap:8px;margin:0 0 6px}
.mda-marker{flex:none;color:var(--dsw-alias-label-secondary);min-width:16px}
.mda-pre{margin:0 0 12px;padding:10px 12px;border-radius:6px;background:var(--dsw-alias-bg-layer-2);
  overflow:auto;font-size:12.5px;line-height:1.7;white-space:pre}
.mda-hr{border:0;border-top:1px solid var(--dsw-alias-border-l1);margin:14px 0}
.mda-tablewrap{overflow:auto;margin:0 0 12px}
.mda-table{border-collapse:collapse;font-size:13px;line-height:1.7;min-width:100%}
.mda-table th,.mda-table td{border:1px solid var(--dsw-alias-border-l1);padding:5px 8px;text-align:left;vertical-align:top}
.mda-table th{background:var(--dsw-alias-bg-layer-2);font-weight:600}
.mda-cell .mda-tag{margin-left:3px}
.mda-code{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;font-size:12.5px;
  padding:1px 4px;border-radius:4px;background:var(--dsw-alias-bg-layer-2)}
.mda-link{color:var(--dsw-alias-brand-primary);text-decoration:none}
.mda-status{padding:16px 0;font-size:13px;color:var(--dsw-alias-label-secondary)}
.mda-float{position:fixed;z-index:80;padding:4px 10px;border-radius:6px;border:1px solid var(--dsw-alias-border-l2);
  background:var(--dsw-alias-bg-overlay);color:var(--dsw-alias-label-primary);font-size:12.5px;cursor:pointer;
  box-shadow:0 4px 14px rgba(0,0,0,.16)}
.mda-floatbar{position:fixed;z-index:80;display:flex;align-items:center;gap:2px;padding:3px;border-radius:8px;
  border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-overlay);
  box-shadow:0 4px 16px rgba(0,0,0,.18)}
.mda-floatbar button{padding:3px 8px;border-radius:6px;border:0;cursor:pointer;background:transparent;
  color:var(--dsw-alias-label-primary);font-size:12px}
.mda-floatbar button:hover{background:var(--dsw-alias-bg-layer-2)}
.mda-floatbar button.mda-floatbar-primary{background:#F0A93B;color:#fff;font-weight:600}
.mda-floatbar button.mda-floatbar-primary:hover{background:#DB9429}
.mda-strike[data-undo]{cursor:pointer}
.mda-strike[data-undo]:hover{background:rgba(224,113,63,.2)}
.mda-notes{display:flex;flex-direction:column;gap:6px;margin:8px 0 12px}
.mda-icard{border:1px solid rgba(240,169,59,.55);background:rgba(240,169,59,.08);border-radius:8px;
  padding:6px 9px;font-size:12px;line-height:1.6}
.mda-icard[data-kind="delete"]{border-color:rgba(224,113,63,.55);background:rgba(224,113,63,.08)}
.mda-icard-head{display:flex;align-items:center;gap:8px;font-size:11px;color:var(--dsw-alias-label-secondary)}
.mda-icard-kind{font-weight:600;color:#B8791C}
.mda-icard[data-kind="delete"] .mda-icard-kind{color:#C0562A}
.mda-icard-quote{margin-top:2px;font-size:11.5px;color:var(--dsw-alias-label-secondary);
  white-space:pre-wrap;word-break:break-word}
.mda-icard-text{margin-top:3px;color:var(--dsw-alias-label-primary);white-space:pre-wrap;word-break:break-word}
.mda-icard-acts{display:flex;gap:2px;margin-top:3px;margin-left:-6px}
.mda-figure{margin:12px 0 14px;text-align:center}
.mda-figure-img{max-width:100%;height:auto;border-radius:6px;display:block;margin:0 auto}
.mda-figure-cap{margin-top:6px;font-size:12px;color:var(--dsw-alias-label-secondary);line-height:1.6}
.mda-figure-pending{display:inline-block;padding:10px 14px;border:1px dashed var(--dsw-alias-border-l2);
  border-radius:6px;font-size:12px;color:var(--dsw-alias-label-tertiary)}
.mda-img{max-width:100%;vertical-align:middle;border-radius:4px}
.mda-pop{position:fixed;z-index:90;width:302px;max-width:calc(100vw - 20px);padding:11px 12px;border-radius:10px;
  border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-overlay);
  box-shadow:0 10px 28px rgba(0,0,0,.22);font-size:12.5px}
.mda-pop-quote{max-height:52px;overflow:hidden;margin-bottom:8px;padding-left:7px;border-left:2px solid #F0A93B;
  color:var(--dsw-alias-label-secondary);line-height:1.6}
.mda-chips{display:flex;gap:5px;margin-bottom:8px;flex-wrap:wrap}
.mda-chip{padding:2px 9px;border-radius:12px;border:1px solid var(--dsw-alias-border-l1);cursor:pointer;
  background:transparent;color:var(--dsw-alias-label-secondary);font-size:11.5px}
.mda-chip.mda-on{border-color:#F0A93B;color:#B87700;background:rgba(240,169,59,.14);font-weight:600}
.mda-input{width:100%;box-sizing:border-box;min-height:74px;resize:vertical;padding:7px 8px;border-radius:6px;
  border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-base);color:inherit;
  font:inherit;line-height:1.65;outline:none}
.mda-input:focus{border-color:var(--dsw-alias-brand-primary)}
.mda-pop-actions{display:flex;gap:6px;justify-content:flex-end;margin-top:8px;align-items:center}
.mda-btn{padding:3px 11px;border-radius:6px;border:1px solid var(--dsw-alias-border-l1);cursor:pointer;
  background:transparent;color:var(--dsw-alias-label-primary);font-size:12px}
.mda-btn:hover{background:var(--dsw-alias-bg-layer-2)}
.mda-btn.mda-primary{background:#F0A93B;border-color:#F0A93B;color:#fff;font-weight:600}
.mda-btn.mda-primary:hover{background:#DB9429}
.mda-btn:disabled{opacity:.45;cursor:default}
.mda-bar{position:sticky;bottom:0;z-index:6;margin:26px -22px 0 -34px;padding:7px 14px;
  border-top:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-overlay);
  display:flex;gap:7px;align-items:center;flex-wrap:wrap;font-size:12px}
.mda-bar-count{display:flex;align-items:center;gap:6px;cursor:pointer;user-select:none;
  color:var(--dsw-alias-label-primary);font-weight:600}
.mda-dot{display:inline-block;min-width:17px;height:17px;padding:0 4px;border-radius:9px;background:#F0A93B;
  color:#fff;font-size:10.5px;line-height:17px;text-align:center}
.mda-bar-spacer{flex:1}
.mda-bar-rev{color:#3F7DE0;font-weight:600}
.mda-cellrev{color:#3F7DE0;font-size:11px;margin-left:3px;cursor:pointer}
.mda-list{margin:0 -22px 0 -34px;max-height:270px;overflow:auto;padding:6px 14px 2px;
  border-top:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}
.mda-note{display:flex;gap:8px;padding:6px 0;border-bottom:1px dashed var(--dsw-alias-border-l1);font-size:12px;
  line-height:1.6}
.mda-note:last-child{border-bottom:0}
.mda-note-main{flex:1;min-width:0}
.mda-note-meta{color:var(--dsw-alias-label-secondary);font-size:11px;margin-bottom:1px}
.mda-note-quote{color:var(--dsw-alias-label-secondary);white-space:nowrap;overflow:hidden;
  text-overflow:ellipsis;font-size:11px}
.mda-note-text{color:var(--dsw-alias-label-primary);word-break:break-word}
.mda-note-acts{display:flex;flex-direction:column;gap:2px;flex:none}
.mda-mini{padding:0 6px;border:0;background:transparent;color:var(--dsw-alias-label-secondary);
  font-size:11px;cursor:pointer;text-align:right}
.mda-mini:hover{color:var(--dsw-alias-brand-primary)}
.mda-empty{padding:10px 2px;color:var(--dsw-alias-label-secondary);font-size:12px}
.mda-toast{position:fixed;left:50%;bottom:70px;transform:translateX(-50%);z-index:120;padding:6px 14px;
  border-radius:14px;background:rgba(20,20,20,.86);color:#fff;font-size:12px;pointer-events:none}
.mda-btn.mda-revon{background:#3F7DE0;border-color:#3F7DE0;color:#fff;font-weight:600}
.mda-btn.mda-revon:hover{background:#3468BC}
.mda-block.mda-revised{box-shadow:inset 3px 0 0 #3F7DE0;background:rgba(63,125,224,.06)}
.mda-block.mda-editing{background:var(--dsw-alias-bg-layer-1);box-shadow:inset 3px 0 0 #3F7DE0}
.mda-revtext{white-space:pre-wrap;word-break:break-word}
.mda-ins{background:rgba(47,110,214,.14);border-bottom:2px solid rgba(47,110,214,.8);border-radius:2px;
  text-decoration:none;color:inherit}
.mda-del{text-decoration:line-through;text-decoration-thickness:1.5px;text-decoration-color:#E0713F;
  background:rgba(224,113,63,.12);border-radius:2px;color:inherit}
.mda-edit{display:block;width:100%;box-sizing:border-box;margin:-2px -4px;padding:2px 4px;border:1px dashed #3F7DE0;
  border-radius:4px;background:transparent;color:inherit;font:inherit;line-height:inherit;resize:vertical;outline:none;
  letter-spacing:inherit;min-height:1.9em}
.mda-edit:focus{border-style:solid;background:var(--dsw-alias-bg-base)}
.mda-cell .mda-edit{min-height:1.7em;margin:0;font-size:13px}
.mda-revbadge{position:absolute;right:2px;top:2px;min-width:17px;height:17px;padding:0 4px;border:0;border-radius:9px;
  background:#3F7DE0;color:#fff;font-size:10.5px;line-height:17px;text-align:center;font-weight:600;
  cursor:pointer;opacity:.9}
.mda-revbadge:hover{opacity:1}
.mda-revtools{display:inline-flex;gap:2px;margin-left:6px;vertical-align:middle}
.mda-revtools button{padding:0 5px;border:1px solid var(--dsw-alias-border-l1);border-radius:5px;cursor:pointer;
  background:transparent;color:var(--dsw-alias-label-secondary);font-size:10.5px;line-height:16px}
.mda-revtools button:hover{background:var(--dsw-alias-bg-layer-2);color:var(--dsw-alias-label-primary)}
.mda-revtools button.mda-rev-ok{border-color:rgba(47,145,90,.5);color:#2F915A}
.mda-revpeek h4{margin:0 0 4px;font-size:11px;color:var(--dsw-alias-label-secondary);font-weight:600}
.mda-revpeek .mda-rev-old{white-space:pre-wrap;word-break:break-word;color:var(--dsw-alias-label-secondary);
  font-size:11.5px;line-height:1.6;max-height:120px;overflow:auto;padding-left:6px;border-left:2px solid #E0713F}
.mda-revpeek .mda-rev-new{white-space:pre-wrap;word-break:break-word;font-size:12px;line-height:1.65;
  margin-top:4px;padding-left:6px;border-left:2px solid #3F7DE0}
`;

    // ---------- markdown parsing ----------

    function splitRow(line) {
      return line
        .trim()
        .replace(/^\|/, '')
        .replace(/\|$/, '')
        .split('|')
        .map((cell) => cell.trim());
    }

    function isTableSeparator(line) {
      return /^\s*\|?[\s:|-]*[-:][\s:|-]*\|?\s*$/.test(line) && line.indexOf('-') !== -1;
    }

    function parseBlocks(text) {
      const lines = text.split('\n');
      const blocks = [];
      let i = 0;
      while (i < lines.length) {
        const line = lines[i];
        const trimmed = line.trim();
        if (trimmed === '') {
          i += 1;
          continue;
        }
        const lineNo = i + 1;

        const fence = /^(\s*)(`{3,}|~{3,})(.*)$/.exec(line);
        if (fence) {
          const mark = fence[2][0];
          const close = new RegExp('^\\s*' + mark + '{3,}\\s*$');
          const body = [];
          let j = i + 1;
          while (j < lines.length && !close.test(lines[j])) {
            body.push(lines[j]);
            j += 1;
          }
          blocks.push({ type: 'code', line: lineNo, endLine: Math.min(j + 1, lines.length), text: body.join('\n') });
          i = j + 1;
          continue;
        }

        const heading = /^(#{1,6})\s+(.*?)\s*$/.exec(line);
        if (heading) {
          blocks.push({ type: 'heading', level: heading[1].length, line: lineNo, endLine: lineNo, text: heading[2] });
          i += 1;
          continue;
        }

        if (/^\s{0,3}([-*_])(?:\s*\1){2,}\s*$/.test(line)) {
          blocks.push({ type: 'hr', line: lineNo, endLine: lineNo, text: '' });
          i += 1;
          continue;
        }

        if (/^\s{0,3}>/.test(line)) {
          const body = [];
          let j = i;
          while (j < lines.length && /^\s{0,3}>/.test(lines[j])) {
            body.push(lines[j].replace(/^\s{0,3}>\s?/, ''));
            j += 1;
          }
          blocks.push({ type: 'quote', line: lineNo, endLine: j, text: body.join('\n') });
          i = j;
          continue;
        }

        if (trimmed.indexOf('|') !== -1 && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
          const header = splitRow(line);
          const rows = [];
          let j = i + 2;
          while (j < lines.length && lines[j].trim() !== '' && lines[j].indexOf('|') !== -1) {
            rows.push(splitRow(lines[j]));
            j += 1;
          }
          blocks.push({
            type: 'table',
            line: lineNo,
            endLine: j,
            header,
            rows,
            text: lines.slice(i, j).join('\n'),
          });
          i = j;
          continue;
        }

        const item = /^(\s*)([-*+]|\d+[.)])\s+(.*)$/.exec(line);
        if (item) {
          blocks.push({
            type: 'item',
            line: lineNo,
            endLine: lineNo,
            indent: Math.floor(item[1].replace(/\t/g, '  ').length / 2),
            ordered: /\d/.test(item[2]),
            marker: item[2],
            text: item[3],
          });
          i += 1;
          continue;
        }

        const para = [line];
        let j = i + 1;
        while (j < lines.length) {
          const next = lines[j];
          if (next.trim() === '') break;
          if (/^#{1,6}\s+/.test(next)) break;
          if (/^\s{0,3}>/.test(next)) break;
          if (/^\s*(`{3,}|~{3,})/.test(next)) break;
          if (/^\s*([-*+]|\d+[.)])\s+/.test(next)) break;
          if (/^\s{0,3}([-*_])(?:\s*\1){2,}\s*$/.test(next)) break;
          if (next.indexOf('|') !== -1 && j + 1 < lines.length && isTableSeparator(lines[j + 1])) break;
          para.push(next);
          j += 1;
        }
        blocks.push({ type: 'paragraph', line: lineNo, endLine: j, text: para.join('\n') });
        i = j;
      }
      return blocks;
    }

    function blockText(block) {
      if (block.type === 'table') {
        return block.header.join(' ') + ' ' + block.rows.map((row) => row.join(' ')).join(' ');
      }
      return block.text || '';
    }

    function blockHash(block) {
      const source = block.type + ':' + blockText(block).replace(/\s+/g, '');
      let value = 0x811c9dc5;
      for (let i = 0; i < source.length; i += 1) {
        value ^= source.charCodeAt(i);
        value = (value * 0x01000193) >>> 0;
      }
      return value.toString(16);
    }

    function excerpt(text, max) {
      const flat = text.replace(/\s+/g, ' ').trim();
      return flat.length <= max ? flat : flat.slice(0, max - 1) + '…';
    }

    // ---------- docx parsing ----------
    //
    // A .docx arrives as bytes (`loading: 'bytes-complete'`). It is unzipped and
    // flattened into Markdown-ish text so the very same block renderer, note
    // model and "send to composer" pipeline work on Word files. Every emitted
    // block carries a locator (`P12`, `T3`) the composer payload can quote, so
    // the AI can address the paragraph/table cell with python-docx.

    /** Scheme of the placeholder an embedded image becomes; the body swaps in an object URL. */
    const DOCX_IMAGE_SCHEME = 'docx-image:';
    /** Media bigger than this is shown as a placeholder instead of a blob. */
    const DOCX_MAX_MEDIA_BYTES = 24 * 1024 * 1024;
    const DOCX_MEDIA_TYPES = {
      png: 'image/png',
      jpg: 'image/jpeg',
      jpeg: 'image/jpeg',
      gif: 'image/gif',
      webp: 'image/webp',
      bmp: 'image/bmp',
      svg: 'image/svg+xml',
      tif: 'image/tiff',
      tiff: 'image/tiff',
      emf: 'image/emf',
      wmf: 'image/wmf',
    };

    function readU16(bytes, offset) {
      return bytes[offset] | (bytes[offset + 1] << 8);
    }

    function readU32(bytes, offset) {
      return (bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24)) >>> 0;
    }

    async function inflateRaw(bytes) {
      if (typeof DecompressionStream !== 'function') throw new Error('this browser cannot decompress .docx files');
      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return new Uint8Array(await new Response(stream).arrayBuffer());
    }

    /** Minimal zip reader: central directory only, stored/deflate entries, no zip64. */
    async function readZip(bytes) {
      let eocd = -1;
      const floor = Math.max(0, bytes.length - 66000);
      for (let i = bytes.length - 22; i >= floor; i -= 1) {
        if (readU32(bytes, i) === 0x06054b50) {
          eocd = i;
          break;
        }
      }
      if (eocd === -1) throw new Error('not a zip archive');
      const count = readU16(bytes, eocd + 10);
      const entries = new Map();
      let cursor = readU32(bytes, eocd + 16);
      for (let n = 0; n < count; n += 1) {
        if (cursor + 46 > bytes.length || readU32(bytes, cursor) !== 0x02014b50) break;
        const method = readU16(bytes, cursor + 10);
        const compSize = readU32(bytes, cursor + 20);
        const size = readU32(bytes, cursor + 24);
        const nameLength = readU16(bytes, cursor + 28);
        const extraLength = readU16(bytes, cursor + 30);
        const commentLength = readU16(bytes, cursor + 32);
        const headerOffset = readU32(bytes, cursor + 42);
        const name = new TextDecoder().decode(bytes.subarray(cursor + 46, cursor + 46 + nameLength));
        entries.set(name, { name, method, compSize, size, headerOffset });
        cursor += 46 + nameLength + extraLength + commentLength;
      }
      return {
        names: () => Array.from(entries.keys()),
        has: (name) => entries.has(name),
        get: async (name) => {
          const entry = entries.get(name);
          if (!entry) return null;
          if (entry.headerOffset + 30 > bytes.length || readU32(bytes, entry.headerOffset) !== 0x04034b50) {
            throw new Error('broken zip entry: ' + name);
          }
          const nameLength = readU16(bytes, entry.headerOffset + 26);
          const extraLength = readU16(bytes, entry.headerOffset + 28);
          const start = entry.headerOffset + 30 + nameLength + extraLength;
          const raw = bytes.subarray(start, start + (entry.compSize || entry.size));
          if (entry.method === 0) return raw;
          if (entry.method === 8) return inflateRaw(raw);
          throw new Error('unsupported zip compression: ' + entry.method);
        },
      };
    }

    function decodeXmlEntities(text) {
      if (text.indexOf('&') === -1) return text;
      return text.replace(/&(?:#(\d+)|#x([0-9a-fA-F]+)|(amp|lt|gt|quot|apos));/g, (match, dec, hex, name) => {
        if (dec) return String.fromCodePoint(parseInt(dec, 10));
        if (hex) return String.fromCodePoint(parseInt(hex, 16));
        if (name === 'amp') return '&';
        if (name === 'lt') return '<';
        if (name === 'gt') return '>';
        if (name === 'quot') return '"';
        return "'";
      });
    }

    function localName(qname) {
      const at = qname.indexOf(':');
      return at === -1 ? qname : qname.slice(at + 1);
    }

    function parseXmlAttributes(raw) {
      const attrs = {};
      if (!raw) return attrs;
      const re = /([A-Za-z_][\w.-]*(?::[A-Za-z_][\w.-]*)?)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
      let match;
      while ((match = re.exec(raw)) !== null) {
        attrs[localName(match[1])] = decodeXmlEntities(match[2] !== undefined ? match[2] : match[3]);
      }
      return attrs;
    }

    /** Flat tag/text stream; names are local (`w:p` -> `p`), good enough for OOXML. */
    function tokenizeXml(xml) {
      const tokens = [];
      const source = String(xml || '')
        .replace(/<\?[\s\S]*?\?>/g, '')
        .replace(/<!--[\s\S]*?-->/g, '');
      const re = /<(\/?)([A-Za-z_][\w.:-]*)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
      let last = 0;
      let match;
      while ((match = re.exec(source)) !== null) {
        if (match.index > last) {
          const text = source.slice(last, match.index);
          if (text.trim() !== '') tokens.push({ type: 'text', text: decodeXmlEntities(text) });
        }
        last = re.lastIndex;
        const close = match[1] === '/';
        const empty = match[4] === '/';
        const qname = match[2];
        tokens.push({
          type: close ? 'close' : empty ? 'empty' : 'open',
          qname,
          name: localName(qname),
          attrs: parseXmlAttributes(match[3]),
        });
      }
      return tokens;
    }

    /** Tokens between an element's open and close tags, plus the index after it. */
    function sliceElement(tokens, start) {
      const inner = [];
      if (!tokens[start] || tokens[start].type !== 'open') return { inner, next: start + 1 };
      const name = tokens[start].name;
      let depth = 1;
      let i = start + 1;
      while (i < tokens.length) {
        const token = tokens[i];
        if (token.type === 'open' && token.name === name) depth += 1;
        else if (token.type === 'close' && token.name === name) {
          depth -= 1;
          if (depth === 0) return { inner, next: i + 1 };
        }
        inner.push(token);
        i += 1;
      }
      return { inner, next: tokens.length };
    }

    /** Size/bold/italics declared by `<w:rPr>` or `<w:pPr>`'s run-mark properties. */
    function readFontProps(tokens, index) {
      const props = { size: 0, bold: false, italic: false };
      const inner = sliceElement(tokens, index).inner;
      for (const token of inner) {
        if (token.type !== 'open' && token.type !== 'empty') continue;
        if (token.name === 'b' && token.attrs.val !== '0' && token.attrs.val !== 'false') props.bold = true;
        else if (token.name === 'i' && token.attrs.val !== '0' && token.attrs.val !== 'false') props.italic = true;
        else if (token.name === 'sz' && token.attrs.val) props.size = Math.max(props.size, parseInt(token.attrs.val, 10) || 0);
        else if (token.name === 'szCs' && token.attrs.val) props.size = Math.max(props.size, parseInt(token.attrs.val, 10) || 0);
      }
      return props;
    }

    function paragraphProps(inner) {
      const props = { size: 0, bold: false, align: '', list: false, style: '' };
      const at = inner.findIndex((token) => token.type === 'open' && token.name === 'pPr');
      if (at === -1) return props;
      const pPr = sliceElement(inner, at).inner;
      for (let i = 0; i < pPr.length; i += 1) {
        const token = pPr[i];
        if (token.type !== 'open' && token.type !== 'empty') continue;
        if (token.name === 'pStyle' && token.attrs.val) props.style = token.attrs.val;
        else if (token.name === 'jc' && token.attrs.val) props.align = token.attrs.val;
        else if (token.name === 'numPr') props.list = true;
        else if (token.name === 'rPr') {
          const mark = readFontProps(pPr, i);
          if (mark.size) props.size = mark.size;
          if (mark.bold) props.bold = true;
        }
      }
      return props;
    }

    /** Font properties a paragraph run (`<w:r>`) declares, if any. */
    function runPropsOf(tokens, index) {
      const inner = sliceElement(tokens, index).inner;
      for (let i = 0; i < inner.length; i += 1) {
        const token = inner[i];
        if (token.type === 'open' && token.name === 'rPr') return readFontProps(inner, i);
        if (token.type === 'empty' && token.name === 'rPr') return { size: 0, bold: false, italic: false };
      }
      return { size: 0, bold: false, italic: false };
    }

    /** Plain text plus embedded image ids of one paragraph, in document order. */
    function paragraphContent(inner) {
      const images = [];
      let text = '';
      let size = 0;
      let runs = 0;
      let boldRuns = 0;
      const contexts = [];
      let i = 0;
      while (i < inner.length) {
        const token = inner[i];
        if (token.type === 'open' && token.name === 'pPr') {
          i = sliceElement(inner, i).next;
          continue;
        }
        if (token.type === 'open' && token.name === 'r') {
          contexts.push(runPropsOf(inner, i));
          i += 1;
          continue;
        }
        if (token.type === 'close' && token.name === 'r') {
          contexts.pop();
          i += 1;
          continue;
        }
        if (token.type === 'open' && token.name === 'rPr') {
          i = sliceElement(inner, i).next;
          continue;
        }
        if (token.type === 'empty' && token.name === 'rPr') {
          contexts.push({ size: 0, bold: false, italic: false });
          i += 1;
          continue;
        }
        if (token.type === 'open' && token.name === 't') {
          const { inner: textInner, next } = sliceElement(inner, i);
          const chunk = textInner.filter((item) => item.type === 'text').map((item) => item.text).join('');
          if (chunk !== '') {
            text += chunk;
            runs += 1;
            const props = contexts[contexts.length - 1];
            if (props) {
              if (props.bold) boldRuns += 1;
              size = Math.max(size, props.size);
            }
          }
          i = next;
          continue;
        }
        if (token.type === 'empty' && token.name === 'tab') {
          text += '\t';
          i += 1;
          continue;
        }
        if (token.type === 'empty' && (token.name === 'br' || token.name === 'cr')) {
          text += ' ';
          i += 1;
          continue;
        }
        if (token.type === 'empty' && token.name === 'noBreakHyphen') {
          text += '-';
          i += 1;
          continue;
        }
        if ((token.type === 'open' || token.type === 'empty') && token.name === 'blip' && token.attrs.embed) {
          images.push(token.attrs.embed);
          i += 1;
          continue;
        }
        if (token.type === 'open' && (token.name === 'instrText' || token.name === 'delText' || token.name === 'fldChar')) {
          i = sliceElement(inner, i).next;
          continue;
        }
        i += 1;
      }
      return { text, images, size, bold: runs > 0 && runs === boldRuns };
    }

    /** Every `<a:blip r:embed>` inside a token tree, at any depth. */
    function collectBlips(tokens, out) {
      let i = 0;
      while (i < tokens.length) {
        const token = tokens[i];
        if (token.type === 'open') {
          if (token.name === 'blip' && token.attrs.embed) out.push(token.attrs.embed);
          const element = sliceElement(tokens, i);
          collectBlips(element.inner, out);
          i = element.next;
          continue;
        }
        if (token.type === 'empty' && token.name === 'blip' && token.attrs.embed) out.push(token.attrs.embed);
        i += 1;
      }
      return out;
    }

    /** Image relationships in one table, keyed by row and column (1-based). */
    function tableImages(inner) {
      const images = [];
      let row = 0;
      let i = 0;
      while (i < inner.length) {
        const token = inner[i];
        if (token.type !== 'open' || token.name !== 'tr') {
          i += 1;
          continue;
        }
        const rowElement = sliceElement(inner, i);
        row += 1;
        let col = 0;
        let j = 0;
        while (j < rowElement.inner.length) {
          const cell = rowElement.inner[j];
          if (cell.type === 'open' && cell.name === 'tc') {
            const cellElement = sliceElement(rowElement.inner, j);
            col += 1;
            for (const rid of collectBlips(cellElement.inner, [])) images.push({ rid, row, col });
            j = cellElement.next;
            continue;
          }
          j += 1;
        }
        i = rowElement.next;
      }
      return images;
    }

    function tableFromInner(inner) {
      const rows = [];
      let i = 0;
      while (i < inner.length) {
        const token = inner[i];
        if (token.type === 'open' && token.name === 'tr') {
          const { inner: rowInner, next } = sliceElement(inner, i);
          const cells = [];
          let j = 0;
          while (j < rowInner.length) {
            const cell = rowInner[j];
            if (cell.type === 'open' && cell.name === 'tc') {
              const { inner: cellInner, next: cellNext } = sliceElement(rowInner, j);
              cells.push(cellTextOfInner(cellInner));
              j = cellNext;
              continue;
            }
            j += 1;
          }
          rows.push(cells);
          i = next;
          continue;
        }
        i += 1;
      }
      return rows;
    }

    function cellTextOfInner(inner) {
      const parts = [];
      let i = 0;
      while (i < inner.length) {
        const token = inner[i];
        if (token.type === 'open' && token.name === 'p') {
          const { inner: pInner, next } = sliceElement(inner, i);
          const content = paragraphContent(pInner);
          const text = normalizeParagraphText(content.text);
          if (text !== '') parts.push(text);
          i = next;
          continue;
        }
        if (token.type === 'open' && token.name === 'tbl') {
          const { inner: tInner, next } = sliceElement(inner, i);
          tableFromInner(tInner).forEach((row) => parts.push(row.join(' ')));
          i = next;
          continue;
        }
        i += 1;
      }
      return parts.join(' ').replace(/\s+/g, ' ').trim();
    }

    function normalizeParagraphText(text) {
      return String(text || '').replace(/\s+/g, ' ').trim();
    }

    /** Body blocks in document order; `index` counts every top-level paragraph. */
    function documentBlocks(xml) {
      const tokens = tokenizeXml(xml);
      const bodyAt = tokens.findIndex((token) => token.type === 'open' && token.name === 'body');
      const body = bodyAt === -1 ? tokens : sliceElement(tokens, bodyAt).inner;
      const blocks = [];
      let paragraphIndex = 0;
      let tableIndex = 0;
      let i = 0;
      while (i < body.length) {
        const token = body[i];
        if (token.type === 'open' && token.name === 'p') {
          const { inner, next } = sliceElement(body, i);
          paragraphIndex += 1;
          const content = paragraphContent(inner);
          const props = paragraphProps(inner);
          const text = normalizeParagraphText(content.text);
          if (text !== '' || content.images.length > 0) {
            blocks.push({
              kind: 'paragraph',
              index: paragraphIndex,
              text,
              images: content.images,
              size: props.size || content.size,
              bold: props.bold || content.bold,
              list: props.list,
            });
          }
          i = next;
          continue;
        }
        if (token.type === 'open' && token.name === 'tbl') {
          const { inner, next } = sliceElement(body, i);
          tableIndex += 1;
          blocks.push({ kind: 'table', index: tableIndex, rows: tableFromInner(inner), images: tableImages(inner) });
          i = next;
          continue;
        }
        i += 1;
      }
      return blocks;
    }

    function docxHeadingLevel(block) {
      if (block.size >= 30) return 1;
      if (block.size >= 24) return 2;
      if (block.bold && block.size >= 18 && block.text.length <= 80) return 3;
      return 0;
    }

    function escapeTableCell(text) {
      return String(text || '')
        .replace(/\|/g, '｜')
        .replace(/\s+/g, ' ')
        .trim();
    }

    /**
     * .docx bytes -> `{ text, locators, images, stats }`.
     * `text` is Markdown the block renderer already knows; `locators` maps a
     * 1-based line to `P<n>` (n-th top-level paragraph) or `T<k>` (k-th table).
     * `images` holds `{ token, name, mime, bytes }` for `docx-image:<token>`.
     */
    async function convertDocx(bytes) {
      const zip = await readZip(bytes);
      const documentXml = await zip.get('word/document.xml');
      if (!documentXml) throw new Error('no word/document.xml');
      const relsRaw = await zip.get('word/_rels/document.xml.rels');
      const rels = new Map();
      if (relsRaw) {
        for (const token of tokenizeXml(new TextDecoder().decode(relsRaw))) {
          if (token.type !== 'empty' && token.type !== 'open') continue;
          if (token.name !== 'Relationship' || !token.attrs.Id) continue;
          const type = token.attrs.Type || '';
          const target = token.attrs.Target || '';
          if (!/\/image$/.test(type) || target === '' || /^https?:/i.test(target) || token.attrs.TargetMode === 'External') continue;
          rels.set(token.attrs.Id, target.replace(/^\/?(word\/)?/, ''));
        }
      }
      const blocks = documentBlocks(new TextDecoder().decode(documentXml));
      const lines = [];
      const locators = Object.create(null);
      const images = [];
      const byRid = new Map();
      const stats = { paragraphs: 0, tables: 0, images: 0, headings: 0 };
      const push = (line, locator) => {
        lines.push(line);
        if (locator) locators[lines.length] = locator;
      };
      const imageOf = async (rid) => {
        if (byRid.has(rid)) return byRid.get(rid);
        const target = rels.get(rid);
        let item = null;
        if (target && zip.has('word/' + target)) {
          const media = await zip.get('word/' + target);
          if (media && media.length <= DOCX_MAX_MEDIA_BYTES) {
            const name = target.split('/').pop();
            const ext = (name.split('.').pop() || '').toLowerCase();
            item = {
              token: String(images.length + 1),
              name,
              mime: DOCX_MEDIA_TYPES[ext] || 'application/octet-stream',
              bytes: media,
            };
            images.push(item);
          }
        }
        byRid.set(rid, item);
        return item;
      };
      for (const block of blocks) {
        if (block.kind === 'paragraph') {
          stats.paragraphs = Math.max(stats.paragraphs, block.index);
          if (block.text !== '') {
            const level = docxHeadingLevel(block);
            let line = block.text;
            if (level > 0) {
              line = '#'.repeat(level) + ' ' + block.text;
              stats.headings += 1;
            } else if (block.list) {
              line = '- ' + block.text;
            }
            push(line, 'P' + block.index);
            push('', null);
          }
          for (const rid of block.images) {
            const item = await imageOf(rid);
            if (item) {
              push('![图 ' + item.token + '](' + DOCX_IMAGE_SCHEME + item.token + ')', 'P' + block.index);
              stats.images += 1;
            } else {
              push('（未能读取的图片：' + rid + '）', 'P' + block.index);
            }
            push('', null);
          }
          continue;
        }
        if (block.kind === 'table') {
          stats.tables += 1;
          const rows = block.rows.filter((row) => row.length > 0);
          if (rows.length === 0) continue;
          const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
          if (width === 0) continue;
          const locator = 'T' + block.index;
          rows.forEach((row, rowIndex) => {
            const cells = row.map(escapeTableCell);
            while (cells.length < width) cells.push('');
            const line = '| ' + cells.join(' | ') + ' |';
            if (rowIndex === 0) {
              push(line, locator);
              push('| ' + new Array(width).fill('---').join(' | ') + ' |', null);
            } else {
              push(line, null);
            }
          });
          push('', null);
          for (const image of block.images || []) {
            const item = await imageOf(image.rid);
            const cellLocator = locator + '·r' + image.row + 'c' + image.col;
            if (item) {
              push('![图 ' + item.token + '](' + DOCX_IMAGE_SCHEME + item.token + ')', cellLocator);
              stats.images += 1;
            } else {
              push('（未能读取的图片：' + image.rid + '）', cellLocator);
            }
            push('', null);
          }
        }
      }
      return { text: lines.join('\n'), locators, images, stats };
    }

    // ---------- inline rendering ----------

    const INLINE_TOKEN = /(\*\*[^*\n]+\*\*|__[^_\n]+__|`[^`\n]+`|\*[^*\n]+\*|_[^_\n]+_|!\[[^\]]*\]\([^)]*\)|\[[^\]]+\]\([^)]+\))/g;

    function renderInline(text, resolveImage) {
      const pieces = [];
      let last = 0;
      let key = 0;
      let match;
      INLINE_TOKEN.lastIndex = 0;
      while ((match = INLINE_TOKEN.exec(text)) !== null) {
        if (match.index > last) pieces.push(text.slice(last, match.index));
        const token = match[0];
        if (token.slice(0, 2) === '**' || token.slice(0, 2) === '__') {
          pieces.push(h('strong', { key: 'i' + key++ }, token.slice(2, -2)));
        } else if (token[0] === '`') {
          pieces.push(h('code', { key: 'i' + key++, className: 'mda-code' }, token.slice(1, -1)));
        } else if (token.slice(0, 2) === '![') {
          const image = /^!\[([^\]]*)\]\(([^)]*)\)$/.exec(token);
          const source = image ? image[2].trim() : '';
          const url = image && source && resolveImage ? resolveImage(source) : null;
          if (url) {
            pieces.push(h('img', { key: 'i' + key++, className: 'mda-img', src: url, alt: image[1] || '' }));
          } else {
            pieces.push(h('span', { key: 'i' + key++, className: 'mda-link' }, '[image ' + (image[1] || source) + ']'));
          }
        } else if (token[0] === '[') {
          const link = /^\[([^\]]+)\]\(([^)]+)\)$/.exec(token);
          pieces.push(
            h('a', { key: 'i' + key++, className: 'mda-link', href: link[2], target: '_blank', rel: 'noreferrer' }, link[1]),
          );
        } else {
          pieces.push(h('em', { key: 'i' + key++ }, token.slice(1, -1)));
        }
        last = match.index + token.length;
      }
      if (last < text.length) pieces.push(text.slice(last));

      const output = [];
      pieces.forEach((piece, index) => {
        if (typeof piece !== 'string') {
          output.push(piece);
          return;
        }
        piece.split('\n').forEach((part, partIndex) => {
          if (partIndex > 0) output.push(h('br', { key: 'b' + index + '-' + partIndex }));
          if (part !== '') output.push(part);
        });
      });
      return output;
    }

    // ---------- storage ----------

    /** One stored file: its notes and its in-place revisions, both keyed by block. */
    function readStore(key) {
      try {
        const raw = window.localStorage.getItem(key);
        if (!raw) return { notes: [], revisions: [] };
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) return { notes: parsed.filter((note) => note && typeof note === 'object'), revisions: [] };
        const notes = parsed && Array.isArray(parsed.notes) ? parsed.notes.filter((note) => note && typeof note === 'object') : [];
        const revisions =
          parsed && Array.isArray(parsed.revisions) ? parsed.revisions.filter((item) => item && typeof item === 'object') : [];
        return { notes: notes, revisions: revisions };
      } catch (error) {
        return { notes: [], revisions: [] };
      }
    }

    function writeStore(key, notes, revisions) {
      try {
        window.localStorage.setItem(key, JSON.stringify({ notes: notes, revisions: revisions }));
      } catch (error) {
        /* storage may be unavailable or full; the in-memory state still works. */
      }
    }

    // ---------- revision mode ----------
    //
    // A revision is one block (or one table cell) rewritten in place: `before`
    // is the text the file had, `after` is what the reader typed. The view shows
    // the two as a red/green diff while the note pipeline stays untouched, and
    // `buildPayload` sends both texts with the block's locator, so the AI can
    // replace exactly that passage.

    /** Block types whose whole text can be rewritten in place. */
    const EDITABLE_TYPES = ['paragraph', 'heading', 'item', 'quote'];

    function revisionKey(blockLine, cell) {
      return String(blockLine) + (cell ? ':' + cell[0] + ':' + cell[1] : '');
    }

    /**
     * Character-level diff between a block's old and new text: the shared head
     * and tail stay plain and whatever sits between them becomes removals and
     * additions, which is what a reader expects from an in-place edit.
     */
    function diffParts(before, after) {
      const from = String(before == null ? '' : before);
      const to = String(after == null ? '' : after);
      if (from === to) return [{ kind: 'same', text: from }];
      let head = 0;
      const shortest = Math.min(from.length, to.length);
      while (head < shortest && from.charAt(head) === to.charAt(head)) head += 1;
      let tailFrom = from.length;
      let tailTo = to.length;
      while (tailFrom > head && tailTo > head && from.charAt(tailFrom - 1) === to.charAt(tailTo - 1)) {
        tailFrom -= 1;
        tailTo -= 1;
      }
      const parts = [];
      if (head > 0) parts.push({ kind: 'same', text: from.slice(0, head) });
      if (tailFrom > head) parts.push({ kind: 'del', text: from.slice(head, tailFrom) });
      if (tailTo > head) parts.push({ kind: 'ins', text: to.slice(head, tailTo) });
      if (tailFrom < from.length) parts.push({ kind: 'same', text: from.slice(tailFrom) });
      return parts;
    }

    function newId() {
      return Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
    }

    function clamp(value, min, max) {
      return Math.max(min, Math.min(max, value));
    }

    // ---------- inline ranges (strike-through) ----------

    const STRIKE_TYPES = ['paragraph', 'heading', 'item', 'quote'];

    /**
     * Map the rendered plain text of a block back to source offsets. The renderer
     * drops the inline Markdown markers and turns newlines into <br>, so a text
     * offset picked from the DOM has to be translated before slicing the source.
     */
    function plainMap(text) {
      const chars = [];
      const starts = [];
      const ends = [];
      const push = (start, end, char) => {
        if (char === '\n') return;
        chars.push(char);
        starts.push(start);
        ends.push(end);
      };
      let last = 0;
      let match;
      const tokens = [];
      INLINE_TOKEN.lastIndex = 0;
      while ((match = INLINE_TOKEN.exec(text)) !== null) {
        for (let i = last; i < match.index; i += 1) push(i, i + 1, text[i]);
        const token = match[0];
        const plainFrom = chars.length;
        let inner = '';
        let innerStart = match.index;
        if (token.slice(0, 2) === '**' || token.slice(0, 2) === '__') {
          inner = token.slice(2, -2);
          innerStart = match.index + 2;
        } else if (token[0] === '`') {
          inner = token.slice(1, -1);
          innerStart = match.index + 1;
        } else if (token.slice(0, 2) === '![') {
          const image = /^!\[([^\]]*)\]/.exec(token);
          inner = '[image ' + (image ? image[1] || '' : '') + ']';
          // The renderer replaces the whole image with a placeholder, so every
          // placeholder character maps onto the complete token.
          for (let k = 0; k < inner.length; k += 1) push(match.index, match.index + token.length, inner[k]);
          tokens.push({ plainFrom: plainFrom, plainTo: chars.length, sourceFrom: match.index, sourceTo: match.index + token.length });
          last = match.index + token.length;
          continue;
        } else if (token[0] === '[') {
          const link = /^\[([^\]]+)\]/.exec(token);
          inner = link ? link[1] : token;
          innerStart = match.index + 1;
        } else {
          inner = token.slice(1, -1);
          innerStart = match.index + 1;
        }
        for (let k = 0; k < inner.length; k += 1) push(innerStart + k, innerStart + k + 1, inner[k]);
        tokens.push({ plainFrom: plainFrom, plainTo: chars.length, sourceFrom: match.index, sourceTo: match.index + token.length });
        last = match.index + token.length;
      }
      for (let i = last; i < text.length; i += 1) push(i, i + 1, text[i]);
      return { plain: chars.join(''), starts: starts, ends: ends, tokens: tokens, srcAt: starts.concat(text.length) };
    }

    /**
     * A source slice must not start or end inside an inline token (`**…**`,
     * `code`, `[label](url)`), otherwise the leftover markers would be rendered
     * literally. Ranges touching a token are widened to its edges.
     */
    function alignRanges(map, ranges) {
      return ranges.map((range) => {
        let from = clamp(range[0], 0, map.plain.length);
        let to = clamp(range[1], 0, map.plain.length);
        map.tokens.forEach((token) => {
          if (from > token.plainFrom && from < token.plainTo) from = token.plainFrom;
          if (to > token.plainFrom && to < token.plainTo) to = token.plainTo;
        });
        return [from, to];
      });
    }

    /** Source span for an aligned plain range, widened to whole inline tokens. */
    function sourceSpan(map, from, to) {
      let sourceFrom = map.starts[from];
      let sourceTo = map.ends[to - 1];
      map.tokens.forEach((token) => {
        if (token.plainFrom === from) sourceFrom = token.sourceFrom;
        if (token.plainTo === to) sourceTo = token.sourceTo;
      });
      return [sourceFrom, sourceTo];
    }

    function mergeRanges(list) {
      const sorted = list.slice().sort((left, right) => left[0] - right[0] || left[1] - right[1]);
      const merged = [];
      sorted.forEach((range) => {
        const last = merged[merged.length - 1];
        if (last && range[0] <= last[1]) last[1] = Math.max(last[1], range[1]);
        else merged.push([range[0], range[1]]);
      });
      return merged;
    }

    /** Inline chrome (markers, numbered tags, popovers) that is not part of the block text. */
    const SKIP_TEXT = '.mda-tag, .mda-marker, .mda-notes, .mda-pop, .mda-floatbar, .mda-peek, button';

    /** The element whose text nodes represent the block's source text. */
    function textRootOf(element) {
      if (!element) return null;
      if (element.classList && element.classList.contains('mda-text')) return element;
      return element.querySelector('.mda-text') || element;
    }

    /** Visible text length from the block start to a DOM position, ignoring inline chrome. */
    function textOffsetOf(root, node, offset) {
      if (!root || !node || !root.contains(node)) return 0;
      const pre = document.createRange();
      pre.selectNodeContents(root);
      pre.setEnd(node, offset);
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
      let total = 0;
      let current = walker.nextNode();
      while (current) {
        const parent = current.parentElement;
        const skipped = parent && parent.closest(SKIP_TEXT);
        if (!skipped && pre.intersectsNode(current)) {
          const full = document.createRange();
          full.selectNodeContents(current);
          if (pre.compareBoundaryPoints(Range.END_TO_END, full) >= 0) total += current.data.length;
          else {
            const over = pre.cloneRange();
            over.setStart(current, 0);
            total += over.toString().length;
          }
        }
        current = walker.nextNode();
      }
      return total;
    }

    /**
     * The selected text itself is the reliable anchor: measured offsets drift as
     * soon as the runtime adds tags or badges, so match the quote in the source
     * and keep the occurrence closest to where the selection was measured.
     */
    function locateQuote(text, quote, hint) {
      if (typeof text !== 'string' || text === '') return -1;
      if (typeof quote !== 'string' || quote === '') return -1;
      const at = text.indexOf(quote);
      if (at === -1) return -1;
      const target = Number(hint) || 0;
      let best = at;
      let distance = Math.abs(at - target);
      let cursor = at + 1;
      while (cursor < text.length) {
        const next = text.indexOf(quote, cursor);
        if (next === -1) break;
        const delta = Math.abs(next - target);
        if (delta < distance) {
          best = next;
          distance = delta;
        }
        cursor = next + 1;
      }
      return best;
    }

    /** Read the current window selection if it sits inside one annotatable block. */
    function readSelection(root, blocks) {
      if (!root) return null;
      const space = window.getSelection();
      if (!space || space.isCollapsed || space.rangeCount === 0) return null;
      const range = space.getRangeAt(0);
      const insideCards = (node) => {
        let element = node;
        if (element && element.nodeType === 3) element = element.parentNode;
        while (element && element !== root) {
          if (element.classList && element.classList.contains('mda-notes')) return true;
          element = element.parentNode;
        }
        return false;
      };
      if (insideCards(range.startContainer) || insideCards(range.endContainer)) return null;
      const insideTag = (node) => {
        const element = node && node.nodeType === 3 ? node.parentNode : node;
        return Boolean(element && element.closest && element.closest('.mda-tag'));
      };
      if (insideTag(range.startContainer) || insideTag(range.endContainer)) return null;
      const blockOf = (node) => {
        let element = node;
        if (element && element.nodeType === 3) element = element.parentNode;
        while (element && element !== root) {
          if (element.dataset && element.dataset.blockIndex !== undefined) return element;
          element = element.parentNode;
        }
        return null;
      };
      const element = blockOf(range.commonAncestorContainer);
      if (!element) return null;
      const endElement = blockOf(range.endContainer);
      if (endElement !== element) return { crossBlock: true };
      const blockIndex = Number(element.dataset.blockIndex);
      const block = blocks[blockIndex];
      if (!block) return null;
      const quote = space.toString();
      if (quote.trim() === '') return null;
      const strikeable = STRIKE_TYPES.indexOf(block.type) !== -1 && hasInlineImage(block.text) === false;
      let start = 0;
      let end = 0;
      if (strikeable) {
        const textRoot = textRootOf(element);
        start = Math.max(0, textOffsetOf(textRoot, range.startContainer, range.startOffset));
        end = Math.max(start, textOffsetOf(textRoot, range.endContainer, range.endOffset));
        const at = locateQuote(block.text, quote, start);
        if (at !== -1) {
          start = at;
          end = Math.min(block.text.length, at + quote.length);
        }
      }
      const rect = range.getBoundingClientRect();
      const shape = { left: rect.left, top: rect.top, width: rect.width, height: rect.height };

      // Tables are annotated cell by cell: the cell text is its own source, so a
      // selection is measured (and later drawn) inside that one cell only.
      if (block.type === 'table') {
        const cellOf = (node) => {
          let current = node && node.nodeType === 3 ? node.parentNode : node;
          while (current && current !== element) {
            if (current.dataset && current.dataset.cellRow !== undefined) return current;
            current = current.parentNode;
          }
          return null;
        };
        const startCell = cellOf(range.startContainer);
        const endCell = cellOf(range.endContainer);
        if (startCell && endCell && startCell !== endCell) return { crossCell: true };
        if (startCell) {
          const row = Number(startCell.dataset.cellRow);
          const col = Number(startCell.dataset.cellCol);
          if (Number.isFinite(row) && Number.isFinite(col)) {
            const source = cellTextOf(block, row, col);
            let cellStart = Math.max(0, textOffsetOf(startCell, range.startContainer, range.startOffset));
            let cellEnd = Math.max(cellStart, textOffsetOf(startCell, range.endContainer, range.endOffset));
            cellStart = Math.min(cellStart, source.length);
            cellEnd = Math.min(cellEnd, source.length);
            const at = locateQuote(source, quote, cellStart);
            if (at !== -1) {
              cellStart = at;
              cellEnd = Math.min(source.length, at + quote.length);
            }
            return {
              blockIndex: blockIndex,
              cell: [row, col],
              start: cellStart,
              end: cellEnd,
              quote: quote,
              strikeable: true,
              rect: shape,
            };
          }
        }
      }

      return {
        blockIndex: blockIndex,
        start: start,
        end: end,
        quote: quote,
        strikeable: strikeable,
        rect: shape,
      };
    }

    // ---------- inline images ----------

    const FILE_ADDRESS_PREFIX = 'dsh-resource://file/';
    /** Rendered image sources, keyed by `document address | source`; one read per file. */
    const IMAGE_CACHE = new Map();
    const IMAGE_MIME = {
      png: 'image/png',
      jpg: 'image/jpeg',
      jpeg: 'image/jpeg',
      gif: 'image/gif',
      webp: 'image/webp',
      bmp: 'image/bmp',
      ico: 'image/x-icon',
      svg: 'image/svg+xml',
      avif: 'image/avif',
    };

    function mediaTypeOf(path) {
      const clean = String(path).split(/[?#]/)[0].toLowerCase();
      const dot = clean.lastIndexOf('.');
      const ext = dot === -1 ? '' : clean.slice(dot + 1);
      return IMAGE_MIME[ext] || 'application/octet-stream';
    }

    /** Session file address → `{ sessionId, path }`, mirroring the files sidebar encoding. */
    function hostFileOf(address) {
      if (typeof address !== 'string' || address.indexOf(FILE_ADDRESS_PREFIX) !== 0) return null;
      const parts = address.slice(FILE_ADDRESS_PREFIX.length).split('/');
      if (parts[0] !== 'session' || parts.length < 3) return null;
      const sessionId = decodeURIComponent(parts[1] || '');
      const path = parts
        .slice(2)
        .map((segment) => decodeURIComponent(segment))
        .join('/');
      if (sessionId === '' || path === '') return null;
      return { sessionId: sessionId, path: path };
    }

    /** Every `![](src)` in the document, source order, once each. */
    function collectImageSources(blocks) {
      const seen = new Set();
      blocks.forEach((block) => {
        const text = blockText(block);
        const pattern = /!\[[^\]]*\]\(([^)]+)\)/g;
        let match;
        while ((match = pattern.exec(text)) !== null) {
          const src = match[1].trim();
          if (src !== '' && seen.has(src) === false) seen.add(src);
        }
      });
      return Array.from(seen);
    }

    function hasInlineImage(text) {
      return /!\[[^\]]*\]\([^)]*\)/.test(text || '');
    }

    /** Source text of one table cell; row 0 is the header row. */
    function cellTextOf(block, row, col) {
      if (!block) return '';
      const source = row === 0 ? block.header : block.rows && block.rows[row - 1];
      if (!source || col < 0 || col >= source.length) return '';
      return String(source[col] || '');
    }

    /** `[row, col]` from a stored note; older records may hold `{ row, col }`. */
    function cellPairOf(value) {
      if (!value) return null;
      let row;
      let col;
      if (Array.isArray(value)) {
        row = Number(value[0]);
        col = Number(value[1]);
      } else if (typeof value === 'object') {
        row = Number(value.row);
        col = Number(value.col);
      } else {
        return null;
      }
      if (!Number.isFinite(row) || !Number.isFinite(col) || row < 0 || col < 0) return null;
      return [row, col];
    }

    // ---------- component ----------

    function AnnotateBody(props) {
      const t = props.t;
      const content = props.content;
      const io = props.inputActions;
      const info = props.useTabInfo();
      const address = info && info.tab ? info.tab.contentId : props.resourceAddress;
      const meta = props.useResource(address);
      const draft = props.useInput((state) => state.draft);

      const absolutePath = meta && meta.value ? meta.value.absolutePath : '';
      const storeKey = STORAGE_PREFIX + (absolutePath || address || 'unknown');

      const containerRef = React.useRef(null);
      const loadedRef = React.useRef('');
      const [notes, setNotes] = React.useState([]);
      const [selection, setSelection] = React.useState(null);
      const [dialog, setDialog] = React.useState(null);
      const [panelOpen, setPanelOpen] = React.useState(false);
      const [activeNote, setActiveNote] = React.useState('');
      const [peek, setPeek] = React.useState(null);
      const [toast, setToast] = React.useState('');
      const [revisions, setRevisions] = React.useState([]);
      const [reviseOn, setReviseOn] = React.useState(false);
      /** `{ blockIndex, cell: [row,col]|null, text, original }` while one block is being typed in. */
      const [editing, setEditing] = React.useState(null);
      const [revPeek, setRevPeek] = React.useState(null);

      React.useEffect(() => {
        const loaded = readStore(storeKey);
        setNotes(loaded.notes);
        setRevisions(loaded.revisions);
        setEditing(null);
        setRevPeek(null);
        loadedRef.current = storeKey;
      }, [storeKey]);

      React.useEffect(() => {
        if (loadedRef.current !== storeKey) return;
        writeStore(storeKey, notes, revisions);
      }, [notes, revisions, storeKey]);

      React.useEffect(() => {
        if (!toast) return undefined;
        const timer = window.setTimeout(() => setToast(''), 1800);
        return () => window.clearTimeout(timer);
      }, [toast]);

      /** Word documents arrive as the whole .docx; Markdown arrives as text. */
      const [docx, setDocx] = React.useState(null);

      React.useEffect(() => {
        if (!content || content.kind !== 'bytes') {
          setDocx(null);
          return undefined;
        }
        let alive = true;
        const urls = new Map();
        setDocx({ status: 'loading' });
        const run = async () => {
          try {
            const bytes = content.data instanceof Uint8Array ? content.data : new Uint8Array(content.data);
            const converted = await convertDocx(bytes);
            if (!alive) return;
            converted.images.forEach((item) => {
              try {
                urls.set(item.token, URL.createObjectURL(new Blob([item.bytes], { type: item.mime })));
              } catch (error) {
                /* an image that cannot be turned into an object URL just stays unshown */
              }
            });
            setDocx({ status: 'ready', text: converted.text, locators: converted.locators, urls: urls });
          } catch (error) {
            if (alive) setDocx({ status: 'failed' });
          }
        };
        run();
        return () => {
          alive = false;
          urls.forEach((url) => {
            try {
              URL.revokeObjectURL(url);
            } catch (error) {
              /* the URL is already gone */
            }
          });
        };
      }, [content]);

      const documentText = content && content.kind === 'text' ? content.text : docx && docx.status === 'ready' ? docx.text : '';
      const locators = docx && docx.status === 'ready' ? docx.locators : null;
      const docxUrls = docx && docx.status === 'ready' ? docx.urls : null;

      const blocks = React.useMemo(() => (documentText ? parseBlocks(documentText) : []), [documentText]);

      const readRelated = props.readRelated;
      const imageSources = React.useMemo(() => collectImageSources(blocks), [blocks]);
      const [imageTick, setImageTick] = React.useState(0);

      React.useEffect(() => {
        if (imageSources.length === 0) return undefined;
        if (typeof readRelated !== 'function') return undefined;
        let alive = true;
        imageSources.forEach((source) => {
          if (source.indexOf(DOCX_IMAGE_SCHEME) === 0) return;
          const key = address + '|' + source;
          const cached = IMAGE_CACHE.get(key);
          if (cached) return;
          IMAGE_CACHE.set(key, { status: 'loading' });
          const run = async () => {
            try {
              let url;
              if (/^data:/i.test(source)) url = source;
              else if (/^https?:/i.test(source)) url = source;
              else {
                let relative = source.replace(/[?#].*$/, '');
                try {
                  relative = decodeURIComponent(relative);
                } catch (error) {
                  /* keep the raw text when the path has a stray percent sign */
                }
                const result = await readRelated(address, relative);
                if (!result || result.ok !== true) throw new Error('unreadable image');
                url = 'data:' + mediaTypeOf(relative) + ';base64,' + result.value.data;
              }
              if (!alive) return;
              IMAGE_CACHE.set(key, { status: 'ok', url: url });
            } catch (error) {
              if (!alive) return;
              IMAGE_CACHE.set(key, { status: 'fail', url: '' });
            }
            setImageTick((value) => value + 1);
          };
          run();
        });
        return () => {
          alive = false;
        };
      }, [imageSources, address, readRelated]);

      const resolveImage = React.useCallback(
        (source) => {
          if (source.indexOf(DOCX_IMAGE_SCHEME) === 0) {
            const token = source.slice(DOCX_IMAGE_SCHEME.length);
            return docxUrls && docxUrls.has(token) ? docxUrls.get(token) : null;
          }
          const cached = IMAGE_CACHE.get(address + '|' + source);
          return cached && cached.status === 'ok' ? cached.url : null;
        },
        [address, imageTick, docxUrls],
      );

      const kindLabel = React.useCallback((kind) => t(KIND_KEYS[kind] || 'kindRewrite'), [t]);
      const lineLabel = React.useCallback(
        (start, end) => (end && end !== start ? t('lineRange', { start: start, end: end }) : t('lineOne', { start: start })),
        [t],
      );

      const anchors = React.useMemo(
        () =>
          notes.map((note) => {
            let index = -1;
            for (let i = 0; i < blocks.length; i += 1) {
              if (blocks[i].line === note.blockLine && blockHash(blocks[i]) === note.hash) {
                index = i;
                break;
              }
            }
            if (index === -1) {
              for (let i = 0; i < blocks.length; i += 1) {
                if (blockHash(blocks[i]) === note.hash) {
                  index = i;
                  break;
                }
              }
            }
            let sourceStart = 0;
            let sourceEnd = 0;
            let cell = null;
            if (index !== -1) {
              const pair = blocks[index].type === 'table' ? cellPairOf(note.cell) : null;
              const text = pair ? cellTextOf(blocks[index], pair[0], pair[1]) : blocks[index].text || '';
              if (pair) cell = pair;
              const quote = note.quote || '';
              const measured = clamp(Number(note.start) || 0, 0, text.length);
              const at = locateQuote(text, quote, measured);
              if (at !== -1) {
                sourceStart = at;
                sourceEnd = Math.min(text.length, at + quote.length);
              } else if (Number(note.end) > Number(note.start)) {
                const map = plainMap(text);
                const span = sourceSpan(
                  map,
                  clamp(Number(note.start) || 0, 0, map.plain.length),
                  clamp(Number(note.end) || 0, 0, map.plain.length),
                );
                sourceStart = span[0];
                sourceEnd = span[1];
              }
            }
            return { note, index, cell, sourceStart, sourceEnd };
          }),
        [notes, blocks],
      );

      /** Reading order: by block position, then by the anchored source position. */
      const ordered = React.useMemo(
        () =>
          anchors
            .slice()
            .sort((left, right) => {
              const leftLine = left.index === -1 ? left.note.blockLine : left.index;
              const rightLine = right.index === -1 ? right.note.blockLine : right.index;
              if (leftLine !== rightLine) return leftLine - rightLine;
              const leftCell = left.cell ? left.cell[0] * 1000 + left.cell[1] : -1;
              const rightCell = right.cell ? right.cell[0] * 1000 + right.cell[1] : -1;
              if (leftCell !== rightCell) return leftCell - rightCell;
              if (left.sourceStart !== right.sourceStart) return left.sourceStart - right.sourceStart;
              return left.note.created - right.note.created;
            })
            .map((anchor) => anchor.note),
        [anchors],
      );

      /** Numbers shown at the end of each annotated sentence, in reading order. */
      const numbers = React.useMemo(() => {
        const map = new Map();
        ordered.forEach((note, index) => map.set(note.id, index + 1));
        return map;
      }, [ordered]);

      const byBlock = React.useMemo(() => {
        const map = new Map();
        anchors.forEach((anchor) => {
          if (anchor.index === -1) return;
          if (!map.has(anchor.index)) map.set(anchor.index, []);
          map.get(anchor.index).push(anchor);
        });
        return map;
      }, [anchors]);

      /** Revisions anchored onto the blocks they were typed in, like notes are. */
      const revisionAnchors = React.useMemo(
        () =>
          revisions.map((revision) => {
            let index = -1;
            for (let i = 0; i < blocks.length; i += 1) {
              if (blocks[i].line === revision.blockLine && blockHash(blocks[i]) === revision.hash) {
                index = i;
                break;
              }
            }
            if (index === -1) {
              for (let i = 0; i < blocks.length; i += 1) {
                if (blockHash(blocks[i]) === revision.hash) {
                  index = i;
                  break;
                }
              }
            }
            return { revision: revision, index: index };
          }),
        [revisions, blocks],
      );

      /** Revisions of a whole block, by block index. */
      const blockRevisions = React.useMemo(() => {
        const map = new Map();
        revisionAnchors.forEach((item) => {
          if (item.index === -1 || cellPairOf(item.revision.cell)) return;
          map.set(item.index, item.revision);
        });
        return map;
      }, [revisionAnchors]);

      /** Revisions of one table cell, keyed `blockIndex:row:col`. */
      const cellRevisions = React.useMemo(() => {
        const map = new Map();
        revisionAnchors.forEach((item) => {
          const pair = cellPairOf(item.revision.cell);
          if (item.index === -1 || !pair) return;
          map.set(item.index + ':' + pair[0] + ':' + pair[1], item.revision);
        });
        return map;
      }, [revisionAnchors]);

      /** Reading-order edits, for the payload the composer receives. */
      const orderedRevisions = React.useMemo(
        () =>
          revisionAnchors
            .slice()
            .sort((left, right) => {
              const leftLine = left.index === -1 ? left.revision.blockLine : left.index;
              const rightLine = right.index === -1 ? right.revision.blockLine : right.index;
              if (leftLine !== rightLine) return leftLine - rightLine;
              const leftCell = cellPairOf(left.revision.cell);
              const rightCell = cellPairOf(right.revision.cell);
              if (leftCell && rightCell && leftCell[0] !== rightCell[0]) return leftCell[0] - rightCell[0];
              if (leftCell && rightCell && leftCell[1] !== rightCell[1]) return leftCell[1] - rightCell[1];
              return (left.revision.created || 0) - (right.revision.created || 0);
            })
            .map((item) => item.revision),
        [revisionAnchors],
      );

      /** The text a block or cell holds before the reader touches it. */
      const sourceOf = React.useCallback(
        (block, cell) => (cell ? cellTextOf(block, cell[0], cell[1]) : block.text || ''),
        [],
      );

      /** Start typing in one block (or one cell); the text becomes a textarea. */
      const beginEdit = React.useCallback(
        (index, cell) => {
          const block = blocks[index];
          if (!block) return;
          const pair = cellPairOf(cell);
          const key = revisionKey(block.line, pair);
          const current = revisions.find((item) => revisionKey(item.blockLine, cellPairOf(item.cell)) === key);
          const source = current ? current.after : sourceOf(block, pair);
          setEditing({
            blockIndex: index,
            cell: pair,
            text: source,
            original: current ? current.before : source,
          });
          setSelection(null);
          setRevPeek(null);
        },
        [blocks, revisions, sourceOf],
      );

      /** Keep what was typed: replace this block's revision, or drop it when unchanged. */
      const saveEdit = React.useCallback(() => {
        if (!editing) return;
        const block = blocks[editing.blockIndex];
        if (!block) {
          setEditing(null);
          return;
        }
        const cell = cellPairOf(editing.cell);
        const key = revisionKey(block.line, cell);
        const after = editing.text;
        const before = editing.original;
        setRevisions((previous) => {
          const current = previous.find((item) => revisionKey(item.blockLine, cellPairOf(item.cell)) === key);
          const rest = previous.filter((item) => revisionKey(item.blockLine, cellPairOf(item.cell)) !== key);
          if (after === (current ? current.before : before)) return rest;
          const record = {
            id: current ? current.id : newId(),
            blockLine: block.line,
            blockEndLine: block.endLine,
            blockType: block.type,
            hash: blockHash(block),
            cell: cell,
            before: current ? current.before : before,
            after: after,
            ok: current ? Boolean(current.ok) : false,
            created: current ? current.created : Date.now(),
          };
          return rest.concat(record);
        });
        setEditing(null);
        if (after !== before) setToast(t('revSaved'));
      }, [editing, blocks, t]);

      const dropRevision = React.useCallback((revision) => {
        setRevisions((previous) => previous.filter((item) => item.id !== revision.id));
        setRevPeek(null);
      }, []);

      const acceptRevision = React.useCallback((revision) => {
        setRevisions((previous) =>
          previous.map((item) => (item.id === revision.id ? Object.assign({}, item, { ok: true }) : item)),
        );
      }, []);

      const acceptAllRevisions = React.useCallback(() => {
        setRevisions((previous) => previous.map((item) => Object.assign({}, item, { ok: true })));
      }, []);

      const discardAllRevisions = React.useCallback(() => {
        if (revisions.length === 0) return;
        if (!window.confirm(t('revDiscardConfirm'))) return;
        setRevisions([]);
        setRevPeek(null);
      }, [revisions.length, t]);

      const collect = (kind) => {
        const collected = new Map();
        anchors.forEach((anchor) => {
          if (anchor.index === -1) return;
          if (anchor.cell) return;
          if (kind === 'delete' ? anchor.note.kind !== 'delete' : anchor.note.kind === 'delete') return;
          if (anchor.sourceEnd <= anchor.sourceStart) return;
          if (!collected.has(anchor.index)) collected.set(anchor.index, []);
          collected.get(anchor.index).push([anchor.sourceStart, anchor.sourceEnd]);
        });
        const merged = new Map();
        collected.forEach((ranges, index) => merged.set(index, mergeRanges(ranges)));
        return merged;
      };

      /** Ranges of cell-scoped notes, keyed by `blockIndex:row:col`. */
      const collectCells = (kind) => {
        const collected = new Map();
        anchors.forEach((anchor) => {
          if (anchor.index === -1 || !anchor.cell) return;
          if (kind === 'delete' ? anchor.note.kind !== 'delete' : anchor.note.kind === 'delete') return;
          if (anchor.sourceEnd <= anchor.sourceStart) return;
          const key = anchor.index + ':' + anchor.cell[0] + ':' + anchor.cell[1];
          if (!collected.has(key)) collected.set(key, []);
          collected.get(key).push([anchor.sourceStart, anchor.sourceEnd]);
        });
        const merged = new Map();
        collected.forEach((ranges, key) => merged.set(key, mergeRanges(ranges)));
        return merged;
      };

      const strikes = React.useMemo(() => collect('delete'), [anchors]);
      const marks = React.useMemo(() => collect('mark'), [anchors]);
      const cellStrikes = React.useMemo(() => collectCells('delete'), [anchors]);
      const cellMarks = React.useMemo(() => collectCells('mark'), [anchors]);

      /** Open the floating card that belongs to a numbered tag. */
      const openPeek = React.useCallback((id, element) => {
        if (!element || !element.getBoundingClientRect) return;
        const rect = element.getBoundingClientRect();
        const width = 300;
        const left = clamp(rect.left, 8, Math.max(8, window.innerWidth - width - 8));
        const top = clamp(rect.bottom + 6, 8, Math.max(8, window.innerHeight - 240));
        setPeek({ id: id, left: left, top: top });
      }, []);

      /** Line range, plus the cell address when the note belongs to one table cell. */
      const placeOf = React.useCallback(
        (note) => {
          const lines = lineLabel(note.blockLine, note.blockEndLine || note.blockLine);
          if (!note.cell) return lines;
          const pair = cellPairOf(note.cell);
          return pair ? lines + ' · ' + t('cellAt', { row: pair[0], col: pair[1] }) : lines;
        },
        [lineLabel, t],
      );

      /** The little numbered button that replaces a note card under the paragraph. */
      const tagOf = React.useCallback(
        (note) =>
          h(
            'button',
            {
              key: 'tag-' + note.id,
              type: 'button',
              className: 'mda-tag',
              'data-kind': note.kind,
              'data-note': note.id,
              title: kindLabel(note.kind) + ' · ' + placeOf(note),
              onMouseDown: (event) => event.preventDefault(),
              onClick: (event) => {
                event.stopPropagation();
                openPeek(note.id, event.currentTarget);
              },
            },
            String(numbers.get(note.id) || 1),
          ),
        [numbers, kindLabel, placeOf, openPeek],
      );

      /**
       * Inline content for one block: struck text, lightly marked text, and the
       * numbered tags that open each note in place of a card under the paragraph.
       */
      /** Segment one source text into struck / marked / plain slices, tags in between. */
      const renderSlices = React.useCallback(
        (source, attached, strikeRanges, markRanges) => {
          const text = source || '';
          const length = text.length;
          const tags = new Map();
          attached.forEach((anchor) => {
            const at = anchor.sourceEnd > anchor.sourceStart ? Math.min(anchor.sourceEnd, length) : length;
            if (!tags.has(at)) tags.set(at, []);
            tags.get(at).push(anchor.note);
          });
          const bounds = new Set([0, length]);
          strikeRanges.forEach((range) => {
            bounds.add(range[0]);
            bounds.add(range[1]);
          });
          markRanges.forEach((range) => {
            bounds.add(range[0]);
            bounds.add(range[1]);
          });
          tags.forEach((list, at) => bounds.add(at));
          const points = Array.from(bounds)
            .filter((value) => value >= 0 && value <= length)
            .sort((left, right) => left - right);
          const covers = (ranges, from, to) => ranges.some((range) => range[0] <= from && range[1] >= to);
          const output = [];
          const pushTags = (at) => {
            const list = tags.get(at);
            if (!list) return;
            list.forEach((note) => output.push(tagOf(note)));
          };
          pushTags(points[0]);
          for (let i = 0; i < points.length - 1; i += 1) {
            const from = points[i];
            const to = points[i + 1];
            if (to > from) {
              const piece = renderInline(text.slice(from, to), resolveImage);
              if (covers(strikeRanges, from, to)) {
                const ids = attached
                  .filter((anchor) => anchor.note.kind === 'delete' && anchor.sourceStart < to && anchor.sourceEnd > from)
                  .map((anchor) => anchor.note.id)
                  .join(' ');
                output.push(h('span', { key: 'del' + i, className: 'mda-strike', 'data-undo': ids, title: t('strikeHint') }, piece));
              } else if (covers(markRanges, from, to)) {
                output.push(h('span', { key: 'mark' + i, className: 'mda-mark' }, piece));
              } else {
                output.push(h('span', { key: 'seg' + i }, piece));
              }
            }
            pushTags(to);
          }
          return output;
        },
        [tagOf, t, resolveImage],
      );

      /** The old text struck through and the new text underlined: one edit as a diff. */
      const revisionDiff = React.useCallback(
        (revision) =>
          h(
            'span',
            { className: 'mda-revtext' },
            diffParts(revision.before, revision.after).map((part, index) =>
              part.kind === 'ins'
                ? h('ins', { key: 'i' + index, className: 'mda-ins' }, part.text)
                : part.kind === 'del'
                  ? h('del', { key: 'd' + index, className: 'mda-del' }, part.text)
                  : h('span', { key: 's' + index }, part.text),
            ),
          ),
        [],
      );

      /** Put one existing revision back into the editor. */
      const editRevision = React.useCallback(
        (revision) => {
          let index = blocks.findIndex(
            (block) => block.line === revision.blockLine && blockHash(block) === revision.hash,
          );
          if (index === -1) index = blocks.findIndex((block) => blockHash(block) === revision.hash);
          if (index === -1) return;
          beginEdit(index, cellPairOf(revision.cell));
        },
        [blocks, beginEdit],
      );

      /** ✓ accept · ✎ edit again · × discard, beside a revised block. */
      const revisionTools = React.useCallback(
        (revision) =>
          h(
            'span',
            { className: 'mda-revtools' },
            h(
              'button',
              {
                key: 'ok',
                type: 'button',
                className: revision.ok ? 'mda-rev-ok' : '',
                title: t('revAccept'),
                onMouseDown: (event) => event.preventDefault(),
                onClick: (event) => {
                  event.stopPropagation();
                  acceptRevision(revision);
                },
              },
              '✓',
            ),
            h(
              'button',
              {
                key: 'edit',
                type: 'button',
                title: t('revEditBlock'),
                onMouseDown: (event) => event.preventDefault(),
                onClick: (event) => {
                  event.stopPropagation();
                  editRevision(revision);
                },
              },
              '✎',
            ),
            h(
              'button',
              {
                key: 'del',
                type: 'button',
                title: t('revDiscard'),
                onMouseDown: (event) => event.preventDefault(),
                onClick: (event) => {
                  event.stopPropagation();
                  dropRevision(revision);
                },
              },
              '×',
            ),
          ),
        [t, acceptRevision, editRevision, dropRevision],
      );

      /** Where a revision sits: locator, cell and line range. */
      const revisionPlace = React.useCallback(
        (revision) => {
          const base = locators ? locators[revision.blockLine] || '' : '';
          const pair = cellPairOf(revision.cell);
          const parts = [];
          if (base) {
            parts.push(base.charAt(0) === 'T' && pair ? base + '·r' + (pair[0] + 1) + 'c' + (pair[1] + 1) : base);
          }
          parts.push(lineLabel(revision.blockLine, revision.blockEndLine || revision.blockLine));
          return parts.join(' · ');
        },
        [locators, lineLabel],
      );

      /** The textarea that replaces a block's body while it is being typed in. */
      const editorElement = React.useCallback(
        () =>
          h('textarea', {
            className: 'mda-edit',
            rows: clamp(String((editing && editing.text) || '').split('\n').length + 1, 1, 26),
            value: (editing && editing.text) || '',
            placeholder: t('revInsertHint'),
            autoFocus: true,
            spellCheck: false,
            onChange: (event) =>
              setEditing((previous) => (previous ? Object.assign({}, previous, { text: event.target.value }) : previous)),
            onBlur: () => saveEdit(),
            onKeyDown: (event) => {
              if (event.key === 'Escape') {
                event.preventDefault();
                setEditing(null);
              }
            },
            onMouseDown: (event) => event.stopPropagation(),
            onClick: (event) => event.stopPropagation(),
          }),
        [editing, t, saveEdit],
      );

      const renderBody = React.useCallback(
        (block, index) => {
          const revision = blockRevisions.get(index) || null;
          const editingHere = Boolean(editing) && editing.blockIndex === index && !editing.cell;
          if (editingHere) return editorElement();
          if (reviseOn && revision) {
            return h('span', { className: 'mda-revtext' }, revisionDiff(revision), revisionTools(revision));
          }
          const attached = (byBlock.get(index) || []).filter((anchor) => !anchor.cell);
          if (attached.length === 0) return renderInline(block.text, resolveImage);
          return renderSlices(block.text || '', attached, strikes.get(index) || [], marks.get(index) || []);
        },
        [
          byBlock,
          blockRevisions,
          editing,
          editorElement,
          marks,
          renderSlices,
          reviseOn,
          revisionDiff,
          revisionTools,
          resolveImage,
          strikes,
        ],
      );

      /** One table cell: its own source text, so its own slices, tags and edits. */
      const renderCell = React.useCallback(
        (block, index, row, col) => {
          const source = cellTextOf(block, row, col);
          const cellKey = index + ':' + row + ':' + col;
          const cellRevision = cellRevisions.get(cellKey) || null;
          const editingHere =
            Boolean(editing) && editing.blockIndex === index && Boolean(editing.cell)
              && editing.cell[0] === row && editing.cell[1] === col;
          if (editingHere) return editorElement();
          if (reviseOn && cellRevision) {
            return h('span', { className: 'mda-revtext' }, revisionDiff(cellRevision), revisionTools(cellRevision));
          }
          const attached = (byBlock.get(index) || []).filter(
            (anchor) => anchor.cell && anchor.cell[0] === row && anchor.cell[1] === col,
          );
          const content =
            attached.length === 0
              ? renderInline(source, resolveImage)
              : renderSlices(source, attached, cellStrikes.get(cellKey) || [], cellMarks.get(cellKey) || []);
          if (!cellRevision || reviseOn) return content;
          return h(
            'span',
            null,
            content,
            h(
              'span',
              {
                className: 'mda-cellrev',
                title: t('revEditBlock'),
                onClick: (event) => {
                  event.stopPropagation();
                  setRevPeek({ id: cellRevision.id, left: 120, top: 120 });
                },
              },
              '✎',
            ),
          );
        },
        [
          byBlock,
          cellMarks,
          cellRevisions,
          cellStrikes,
          editing,
          editorElement,
          renderSlices,
          resolveImage,
          reviseOn,
          revisionDiff,
          revisionTools,
        ],
      );

      const markDelete = React.useCallback(
        (found) => {
          const block = blocks[found.blockIndex];
          if (!block) return;
          const record = {
            id: newId(),
            blockLine: block.line,
            blockEndLine: block.endLine,
            blockType: block.type,
            hash: blockHash(block),
            kind: 'delete',
            quote: found.quote,
            text: '',
            start: found.strikeable ? found.start : 0,
            end: found.strikeable ? found.end : 0,
            cell: cellPairOf(found.cell),
            created: Date.now(),
          };
          setNotes((previous) => previous.concat(record));
          setSelection(null);
          setDialog(null);
          const space = window.getSelection();
          if (space && space.removeAllRanges) space.removeAllRanges();
          setToast(t('markedDelete'));
        },
        [blocks, t],
      );

      const undoStrike = React.useCallback(
        (ids) => {
          const list = String(ids || '')
            .split(' ')
            .filter(Boolean);
          if (list.length === 0) return;
          setNotes((previous) => previous.filter((note) => list.indexOf(note.id) === -1));
          setToast(t('undone'));
        },
        [t],
      );

      const handleBodyClick = React.useCallback(
        (event) => {
          const target = event.target;
          if (!target || !target.closest) return;
          const node = target.closest('.mda-strike[data-undo]');
          if (!node) return;
          const space = window.getSelection();
          if (space && String(space.toString()).trim() !== '') return;
          undoStrike(node.getAttribute('data-undo'));
        },
        [undoStrike],
      );

      React.useEffect(() => {
        if (!selection) return undefined;
        function onDown(event) {
          if (containerRef.current && containerRef.current.contains(event.target)) return;
          setSelection(null);
        }
        function onScroll() {
          setSelection(null);
        }
        function onEscape(event) {
          if (event.key === 'Escape') setSelection(null);
        }
        window.addEventListener('mousedown', onDown, true);
        window.addEventListener('keydown', onEscape);
        const root = containerRef.current;
        if (root) root.addEventListener('scroll', onScroll, true);
        return () => {
          window.removeEventListener('mousedown', onDown, true);
          window.removeEventListener('keydown', onEscape);
          if (root) root.removeEventListener('scroll', onScroll, true);
        };
      }, [selection]);

      React.useEffect(() => {
        function onKeyDown(event) {
          if (event.key !== 'Delete' && event.key !== 'Backspace') return;
          if (event.metaKey || event.ctrlKey || event.altKey || event.shiftKey) return;
          const target = event.target;
          if (target && target.closest && target.closest('input, textarea, select, [contenteditable="true"]')) return;
          if (dialog) return;
          const found = readSelection(containerRef.current, blocks);
          if (!found) return;
          event.preventDefault();
          if (found.crossBlock) {
            setToast(t('crossBlock'));
            return;
          }
          if (found.crossCell) {
            setToast(t('crossCell'));
            return;
          }
          markDelete(found);
        }
        window.addEventListener('keydown', onKeyDown);
        return () => window.removeEventListener('keydown', onKeyDown);
      }, [blocks, dialog, markDelete, t]);

      const stale = React.useMemo(() => anchors.filter((anchor) => anchor.index === -1).length, [anchors]);

      const openEditor = React.useCallback((payload) => {
        setDialog(payload);
        setSelection(null);
      }, []);

      const editNote = React.useCallback(
        (note) => {
          const anchor = anchors.find((item) => item.note.id === note.id);
          const index = anchor ? anchor.index : -1;
          if (index === -1) return;
          openEditor({
            id: note.id,
            blockIndex: index,
            start: note.start,
            end: note.end,
            quote: note.quote,
            kind: note.kind,
            text: note.text,
            cell: note.cell || null,
            rect: { left: window.innerWidth / 2 - 150, top: 100, width: 0, height: 0 },
          });
        },
        [anchors, openEditor],
      );

      const handleMouseUp = React.useCallback(() => {
        const found = readSelection(containerRef.current, blocks);
        if (!found) {
          setSelection(null);
          return;
        }
        if (found.crossBlock) {
          setSelection(null);
          setToast(t('crossBlock'));
          return;
        }
        if (found.crossCell) {
          setSelection(null);
          setToast(t('crossCell'));
          return;
        }
        setSelection(found);
      }, [blocks, t]);

      const saveDialog = React.useCallback(() => {
        if (!dialog || (dialog.text.trim() === '' && dialog.kind !== 'delete')) return;
        const block = blocks[dialog.blockIndex];
        if (!block) return;
        const record = {
          id: dialog.id || newId(),
          blockLine: block.line,
          blockEndLine: block.endLine,
          blockType: block.type,
          hash: blockHash(block),
          kind: dialog.kind,
          quote: dialog.quote || '',
          text: dialog.text.trim(),
          start: dialog.start || 0,
          end: dialog.end || 0,
          cell: cellPairOf(dialog.cell),
          created: Date.now(),
        };
        const next = dialog.id ? notes.map((note) => (note.id === dialog.id ? record : note)) : notes.concat(record);
        setNotes(next);
        setDialog(null);
      }, [dialog, blocks, notes]);

      /** P<n> / T<k> position of a note inside a Word document, empty for Markdown. */
      const locatorOf = React.useCallback(
        (note) => {
          if (!locators) return '';
          const base = locators[note.blockLine];
          if (!base) return '';
          const pair = cellPairOf(note.cell);
          if (!pair || base.charAt(0) !== 'T') return base;
          // Stored rows count the header as 0; Word counts every row from 1.
          return base + '·r' + (pair[0] + 1) + 'c' + (pair[1] + 1);
        },
        [locators],
      );

      const buildPayload = React.useCallback(() => {
        const target = absolutePath || address || 'file';
        const lines = [t('prompt', { path: '`' + target + '`' }), locators ? t('rulesDocx') : t('rules'), ''];
        ordered.forEach((note, index) => {
          const end = note.blockEndLine || note.blockLine;
          const pair = cellPairOf(note.cell);
          const shownPair = pair && locators ? [pair[0] + 1, pair[1] + 1] : pair;
          const cellAt = shownPair ? t('cellAt', { row: shownPair[0], col: shownPair[1] }) : '';
          const locator = locatorOf(note);
          lines.push(
            '### ' + (index + 1) + '｜' + kindLabel(note.kind) + ' (' + (locator ? locator + ' · ' : '') + lineLabel(note.blockLine, end) + (cellAt ? ' · ' + cellAt : '') + ')',
          );
          if (note.quote) lines.push(t('original') + '「' + note.quote + '」');
          lines.push(t('require') + (note.text ? note.text : t('defaultDelete')));
          lines.push('');
        });
        if (orderedRevisions.length > 0) {
          lines.push('## ' + t('revisedTitle'));
          lines.push(locators ? t('revRulesDocx') : t('revRules'));
          lines.push('');
          orderedRevisions.forEach((revision, index) => {
            lines.push('### R' + (index + 1) + '｜' + revisionPlace(revision) + (revision.ok ? ' · ' + t('revAccept') : ''));
            lines.push(t('revBefore') + '「' + revision.before + '」');
            lines.push(t('revAfter') + '「' + revision.after + '」');
            lines.push('');
          });
        }
        return lines.join('\n').trim();
      }, [
        absolutePath,
        address,
        ordered,
        orderedRevisions,
        kindLabel,
        lineLabel,
        locatorOf,
        locators,
        revisionPlace,
        t,
      ]);

      const sendAll = React.useCallback(() => {
        if (notes.length === 0 && revisions.length === 0) {
          setToast(t('nothing'));
          return;
        }
        if (!io || typeof io.setDraft !== 'function') {
          setToast(t('needInput'));
          return;
        }
        const payload = buildPayload();
        const current = typeof draft === 'string' ? draft : '';
        const next = current.trim() === '' ? payload : current.replace(/\s+$/, '') + '\n\n' + payload;
        try {
          io.setDraft(next);
          setToast(t('sent'));
        } catch (error) {
          setToast(t('needInput'));
        }
      }, [notes, revisions.length, buildPayload, io, draft, t]);

      const copyAll = React.useCallback(() => {
        if (notes.length === 0 && revisions.length === 0) {
          setToast(t('nothing'));
          return;
        }
        const payload = buildPayload();
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(payload).then(
            () => setToast(t('copied')),
            () => setToast(t('copied')),
          );
        } else {
          setToast(t('copied'));
        }
      }, [notes, revisions.length, buildPayload, t]);

      const clearAll = React.useCallback(() => {
        if (notes.length === 0 && revisions.length === 0) return;
        if (!window.confirm(t('clearConfirm'))) return;
        setNotes([]);
        setRevisions([]);
        setEditing(null);
      }, [notes, revisions.length, t]);

      const locate = React.useCallback(
        (note) => {
          const anchor = anchors.find((item) => item.note.id === note.id);
          const root = containerRef.current;
          if (!anchor || anchor.index === -1 || !root) return;
          const target = root.querySelector('[data-block-index="' + anchor.index + '"]');
          if (!target) return;
          target.scrollIntoView({ block: 'center', behavior: 'smooth' });
          setActiveNote(note.id);
          window.setTimeout(() => setActiveNote(''), 1800);
        },
        [anchors],
      );

      const renderBlock = (block, index) => {
        const attached = byBlock.get(index) || [];
        const hasActive = attached.some((anchor) => anchor.note.id === activeNote);
        const blockRevision = blockRevisions.get(index) || null;
        const editingHere = Boolean(editing) && editing.blockIndex === index && !editing.cell;
        const className =
          'mda-block mda-' + block.type + (attached.length > 0 ? ' mda-has-notes' : '') +
          (hasActive ? ' mda-active' : '') + (blockRevision ? ' mda-revised' : '') + (editingHere ? ' mda-editing' : '');

        let body;
        const inline = renderBody(block, index);
        const imageOnly = block.type === 'paragraph' ? /^\s*!\[([^\]]*)\]\(([^)]+)\)\s*$/.exec(block.text) : null;
        /** Clicking a paragraph, heading, list line or quote opens it for revision. */
        const beginFromEvent = (event) => {
          if (!reviseOn || editing) return;
          if (EDITABLE_TYPES.indexOf(block.type) === -1) return;
          if (imageOnly) return;
          const target = event.target;
          if (target && target.closest && target.closest('.mda-gutter, .mda-tag, .mda-tagrow, .mda-revtools, .mda-revbadge, .mda-edit, .mda-table')) {
            return;
          }
          if (window.getSelection && String(window.getSelection()).trim() !== '') return;
          event.preventDefault();
          beginEdit(index, null);
        };
        if (block.type === 'heading') {
          const level = clamp(block.level, 1, 6);
          body = h('h' + level, { className: 'mda-h mda-h' + level + ' mda-text' }, inline);
        } else if (block.type === 'item') {
          body = h(
            'div',
            { className: 'mda-item', style: { paddingLeft: block.indent * 16 } },
            h('span', { className: 'mda-marker' }, block.ordered ? block.marker : '•'),
            h('span', { className: 'mda-text' }, inline),
          );
        } else if (block.type === 'quote') {
          body = h('blockquote', { className: 'mda-quote mda-text' }, inline);
        } else if (block.type === 'code') {
          body = h('pre', { className: 'mda-pre' }, h('code', null, block.text));
        } else if (block.type === 'hr') {
          body = h('hr', { className: 'mda-hr' });
        } else if (block.type === 'table') {
          body = h(
            'div',
            { className: 'mda-tablewrap' },
            h(
              'table',
              { className: 'mda-table' },
              h(
                'thead',
                null,
                h(
                  'tr',
                  null,
                  block.header.map((cell, cellIndex) =>
                    h(
                      'th',
                      {
                        key: 'h' + cellIndex,
                        className: 'mda-cell',
                        'data-cell-row': 0,
                        'data-cell-col': cellIndex,
                        onClick: reviseOn
                          ? (event) => {
                              const target = event.target;
                              if (target && target.closest && target.closest('.mda-tag, .mda-revtools, .mda-edit')) return;
                              if (window.getSelection && String(window.getSelection()).trim() !== '') return;
                              event.preventDefault();
                              event.stopPropagation();
                              beginEdit(index, [0, cellIndex]);
                            }
                          : undefined,
                      },
                      renderCell(block, index, 0, cellIndex),
                    ),
                  ),
                ),
              ),
              h(
                'tbody',
                null,
                block.rows.map((row, rowIndex) =>
                  h(
                    'tr',
                    { key: 'r' + rowIndex },
                    row.map((cell, cellIndex) =>
                      h(
                        'td',
                        {
                          key: 'c' + cellIndex,
                          className: 'mda-cell',
                          'data-cell-row': rowIndex + 1,
                          'data-cell-col': cellIndex,
                          onClick: reviseOn
                            ? (event) => {
                                const target = event.target;
                                if (target && target.closest && target.closest('.mda-tag, .mda-revtools, .mda-edit')) return;
                                if (window.getSelection && String(window.getSelection()).trim() !== '') return;
                                event.preventDefault();
                                event.stopPropagation();
                                beginEdit(index, [rowIndex + 1, cellIndex]);
                              }
                            : undefined,
                        },
                        renderCell(block, index, rowIndex + 1, cellIndex),
                      ),
                    ),
                  ),
                ),
              ),
            ),
          );
        } else if (imageOnly) {
          const source = imageOnly[2].trim();
          const url = resolveImage(source);
          body = h(
            'figure',
            { className: 'mda-figure' },
            url
              ? h('img', { className: 'mda-figure-img', src: url, alt: imageOnly[1] || '' })
              : h('div', { className: 'mda-figure-pending' }, '[image ' + (imageOnly[1] || source) + ']'),
            imageOnly[1] ? h('figcaption', { className: 'mda-figure-cap' }, imageOnly[1]) : null,
          );
        } else {
          body = h('p', { className: 'mda-p mda-text' }, inline);
        }

        const textTypes = ['heading', 'item', 'quote', 'paragraph'];
        const loose = attached.filter((anchor) => !anchor.cell);
        const tailTags =
          loose.length > 0 && (textTypes.indexOf(block.type) === -1 || imageOnly)
            ? h('span', { className: 'mda-tagrow' }, loose.map((anchor) => tagOf(anchor.note)))
            : null;

        return h(
          'div',
          {
            key: 'block-' + index,
            className: className,
            'data-block-index': index,
            'data-block-line': block.line,
            onClick: reviseOn ? beginFromEvent : undefined,
          },
          h(
            'button',
            {
              type: 'button',
              className: 'mda-gutter',
              title: t('add'),
              'aria-label': t('add') + ' · ' + lineLabel(block.line, block.endLine),
              onClick: (event) => {
                const rect = event.currentTarget.getBoundingClientRect();
                openEditor({
                  blockIndex: index,
                  start: 0,
                  end: 0,
                  quote: '',
                  kind: 'rewrite',
                  text: '',
                  rect: { left: rect.left, top: rect.top, width: rect.width, height: rect.height },
                });
              },
            },
            '+',
          ),
          body,
          tailTags,
          blockRevision && !reviseOn
            ? h(
                'button',
                {
                  key: 'revbadge',
                  type: 'button',
                  className: 'mda-revbadge',
                  title: t('revEditBlock'),
                  onClick: (event) => {
                    event.stopPropagation();
                    const rect = event.currentTarget.getBoundingClientRect();
                    setRevPeek({ id: blockRevision.id, left: rect.left, top: rect.top });
                  },
                },
                '✎',
              )
            : null,
        );
      };

      React.useEffect(() => {
        if (!peek) return undefined;
        function onDown(event) {
          const target = event.target;
          if (target && target.closest && target.closest('.mda-peek, .mda-tag')) return;
          setPeek(null);
        }
        function onKey(event) {
          if (event.key === 'Escape') setPeek(null);
        }
        function onScroll() {
          setPeek(null);
        }
        window.addEventListener('mousedown', onDown, true);
        window.addEventListener('keydown', onKey);
        const root = containerRef.current;
        if (root) root.addEventListener('scroll', onScroll, true);
        return () => {
          window.removeEventListener('mousedown', onDown, true);
          window.removeEventListener('keydown', onKey);
          if (root) root.removeEventListener('scroll', onScroll, true);
        };
      }, [peek]);

      React.useEffect(() => {
        if (!revPeek) return undefined;
        function onDown(event) {
          const target = event.target;
          if (target && target.closest && target.closest('.mda-revpeek, .mda-revbadge')) return;
          setRevPeek(null);
        }
        function onKey(event) {
          if (event.key === 'Escape') setRevPeek(null);
        }
        function onScroll() {
          setRevPeek(null);
        }
        window.addEventListener('mousedown', onDown, true);
        window.addEventListener('keydown', onKey);
        const root = containerRef.current;
        if (root) root.addEventListener('scroll', onScroll, true);
        return () => {
          window.removeEventListener('mousedown', onDown, true);
          window.removeEventListener('keydown', onKey);
          if (root) root.removeEventListener('scroll', onScroll, true);
        };
      }, [revPeek]);

      const peekNote = peek ? notes.find((note) => note.id === peek.id) : null;
      const peekElement =
        peek && peekNote
          ? h(
              'div',
              { className: 'mda-peek', style: { left: peek.left + 'px', top: peek.top + 'px' } },
              h(
                'div',
                { className: 'mda-peek-head' },
                h('span', { className: 'mda-tag mda-tag-static' }, String(numbers.get(peekNote.id) || 1)),
                h(
                  'span',
                  { className: 'mda-peek-title' },
                  kindLabel(peekNote.kind) + ' · ' + placeOf(peekNote),
                ),
                h('button', { type: 'button', className: 'mda-mini', title: t('close'), onClick: () => setPeek(null) }, '×'),
              ),
              peekNote.quote ? h('div', { className: 'mda-icard-quote' }, '「' + excerpt(peekNote.quote, 100) + '」') : null,
              h(
                'div',
                { className: 'mda-icard-text' },
                peekNote.text ? peekNote.text : peekNote.kind === 'delete' ? t('defaultDelete') : '',
              ),
              h(
                'div',
                { className: 'mda-icard-acts' },
                peekNote.kind === 'delete'
                  ? h(
                      'button',
                      {
                        type: 'button',
                        className: 'mda-mini',
                        onClick: () => {
                          undoStrike(peekNote.id);
                          setPeek(null);
                        },
                      },
                      t('undoStrike'),
                    )
                  : h(
                      'button',
                      {
                        type: 'button',
                        className: 'mda-mini',
                        onClick: () => {
                          editNote(peekNote);
                          setPeek(null);
                        },
                      },
                      t('edit'),
                    ),
                h(
                  'button',
                  {
                    type: 'button',
                    className: 'mda-mini',
                    onClick: () => {
                      setNotes(notes.filter((item) => item.id !== peekNote.id));
                      setPeek(null);
                    },
                  },
                  t('remove'),
                ),
              ),
            )
          : null;

      const revPeekElement = (() => {
        if (!revPeek) return null;
        const revision = revisions.find((item) => item.id === revPeek.id);
        if (!revision) return null;
        const width = 300;
        const left = clamp(Number(revPeek.left) || 120, 8, Math.max(8, window.innerWidth - width - 8));
        const top = clamp(Number(revPeek.top) || 120, 8, Math.max(8, window.innerHeight - 260));
        return h(
          'div',
          { className: 'mda-peek mda-revpeek', style: { left: left + 'px', top: top + 'px' } },
          h(
            'div',
            { className: 'mda-peek-head' },
            h('span', { className: 'mda-peek-title' }, t('revise') + ' · ' + revisionPlace(revision)),
            h('button', { type: 'button', className: 'mda-mini', title: t('close'), onClick: () => setRevPeek(null) }, '×'),
          ),
          h('h4', null, t('revBefore')),
          h('div', { className: 'mda-rev-old' }, revision.before),
          h('h4', null, t('revAfter')),
          h('div', { className: 'mda-rev-new' }, revision.after),
          h(
            'div',
            { className: 'mda-icard-acts' },
            h(
              'button',
              {
                type: 'button',
                className: 'mda-mini',
                onClick: () => {
                  acceptRevision(revision);
                  setRevPeek(null);
                },
              },
              t('revAccept'),
            ),
            h(
              'button',
              {
                type: 'button',
                className: 'mda-mini',
                onClick: () => {
                  editRevision(revision);
                  setRevPeek(null);
                },
              },
              t('revEditBlock'),
            ),
            h(
              'button',
              { type: 'button', className: 'mda-mini', onClick: () => dropRevision(revision) },
              t('revDiscard'),
            ),
          ),
        );
      })();

      const dialogElement = dialog
        ? (() => {
            const rect = dialog.rect || { left: 120, top: 120, width: 0, height: 0 };
            const width = 302;
            const left = clamp(rect.left, 8, Math.max(8, window.innerWidth - width - 8));
            const top = clamp(rect.top + rect.height + 6, 8, Math.max(8, window.innerHeight - 230));
            const block = blocks[dialog.blockIndex];
            return h(
              'div',
              { className: 'mda-pop', style: { left: left + 'px', top: top + 'px' } },
              h(
                'div',
                { className: 'mda-pop-quote' },
                dialog.quote ? '「' + excerpt(dialog.quote, 90) + '」' : block ? lineLabel(block.line, block.endLine) : '',
              ),
              h(
                'div',
                { className: 'mda-chips' },
                DIALOG_KINDS.map((kind) =>
                  h(
                    'button',
                    {
                      key: kind,
                      type: 'button',
                      className: 'mda-chip' + (dialog.kind === kind ? ' mda-on' : ''),
                      onClick: () => setDialog(Object.assign({}, dialog, { kind: kind })),
                    },
                    kindLabel(kind),
                  ),
                ),
              ),
              h('textarea', {
                className: 'mda-input',
                value: dialog.text,
                placeholder: dialog.kind === 'delete' ? t('placeholderDelete') : t('placeholder'),
                autoFocus: true,
                onChange: (event) => setDialog(Object.assign({}, dialog, { text: event.target.value })),
                onKeyDown: (event) => {
                  if ((event.metaKey || event.ctrlKey) && event.key === 'Enter') {
                    event.preventDefault();
                    saveDialog();
                  }
                  if (event.key === 'Escape') setDialog(null);
                },
              }),
              h(
                'div',
                { className: 'mda-pop-actions' },
                dialog.id
                  ? h(
                      'button',
                      {
                        type: 'button',
                        className: 'mda-btn',
                        onClick: () => {
                          setNotes(notes.filter((note) => note.id !== dialog.id));
                          setDialog(null);
                        },
                      },
                      t('remove'),
                    )
                  : null,
                h('button', { type: 'button', className: 'mda-btn', onClick: () => setDialog(null) }, t('cancel')),
                h(
                  'button',
                  {
                    type: 'button',
                    className: 'mda-btn mda-primary',
                    disabled: dialog.text.trim() === '' && dialog.kind !== 'delete',
                    onClick: saveDialog,
                  },
                  t('save'),
                ),
              ),
            );
          })()
        : null;

      const floatElement =
        selection && !dialog
          ? (() => {
              const rect = selection.rect;
              const width = 178;
              const left = clamp(rect.left, 8, Math.max(8, window.innerWidth - width - 8));
              const top = clamp(rect.top - 36, 8, Math.max(8, window.innerHeight - 40));
              const press = (event) => event.preventDefault();
              const startNote = (kind) =>
                openEditor({
                  blockIndex: selection.blockIndex,
                  start: selection.start,
                  end: selection.end,
                  quote: selection.quote,
                  kind: kind,
                  text: '',
                  cell: selection.cell || null,
                  rect: selection.rect,
                });
              return h(
                'div',
                {
                  className: 'mda-floatbar',
                  style: { left: left + 'px', top: top + 'px' },
                  onMouseDown: press,
                },
                h(
                  'button',
                  {
                    type: 'button',
                    className: 'mda-floatbar-primary',
                    onMouseDown: press,
                    onClick: () => markDelete(selection),
                  },
                  t('delBtn'),
                ),
                h(
                  'button',
                  { type: 'button', onMouseDown: press, onClick: () => startNote('rewrite') },
                  t('kindRewrite'),
                ),
                h(
                  'button',
                  { type: 'button', onMouseDown: press, onClick: () => startNote('insert') },
                  t('kindInsert'),
                ),
                h(
                  'button',
                  { type: 'button', onMouseDown: press, onClick: () => startNote('question') },
                  t('kindQuestion'),
                ),
              );
            })()
          : null;

      const listElement = panelOpen
        ? h(
            'div',
            { className: 'mda-list' },
            ordered.length === 0
              ? h('div', { className: 'mda-empty' }, t('empty'))
              : ordered.map((note) =>
                  h(
                    'div',
                    { key: note.id, className: 'mda-note' },
                    h('span', { className: 'mda-note-num' }, String(numbers.get(note.id) || 0)),
                    h(
                      'div',
                      { className: 'mda-note-main' },
                      h(
                        'div',
                        { className: 'mda-note-meta' },
                        kindLabel(note.kind) + ' · ' + placeOf(note),
                      ),
                      note.quote ? h('div', { className: 'mda-note-quote' }, '「' + excerpt(note.quote, 60) + '」') : null,
                      h('div', { className: 'mda-note-text' }, note.text ? excerpt(note.text, 90) : t('defaultDelete')),
                    ),
                    h(
                      'div',
                      { className: 'mda-note-acts' },
                      h('button', { type: 'button', className: 'mda-mini', onClick: () => locate(note) }, t('locate')),
                      note.kind === 'delete'
                        ? h(
                            'button',
                            {
                              type: 'button',
                              className: 'mda-mini',
                              title: t('undoStrike'),
                              onClick: () => undoStrike(note.id),
                            },
                            t('undoStrike'),
                          )
                        : h(
                            'button',
                            {
                              type: 'button',
                              className: 'mda-mini',
                              onClick: () => editNote(note),
                            },
                            t('edit'),
                          ),
                      h(
                        'button',
                        {
                          type: 'button',
                          className: 'mda-mini',
                          onClick: () => setNotes(notes.filter((item) => item.id !== note.id)),
                        },
                        t('remove'),
                      ),
                    ),
                  ),
                ),
          )
        : null;

      const barElement = h(
        'div',
        { className: 'mda-bar' },
        h(
          'span',
          { className: 'mda-bar-count', onClick: () => setPanelOpen(!panelOpen), title: t(panelOpen ? 'collapse' : 'expand') },
          h('span', { className: 'mda-dot' }, String(notes.length)),
          t('count', { n: notes.length }) + (stale > 0 ? ' · ' + stale + ' ' + t('stale') : ''),
        ),
        revisions.length > 0 ? h('span', { className: 'mda-bar-rev' }, t('revisedCount', { n: revisions.length })) : null,
        h('span', { className: 'mda-bar-spacer' }),
        h(
          'button',
          {
            type: 'button',
            className: 'mda-btn' + (reviseOn ? ' mda-revon' : ''),
            title: t('reviseHint'),
            onClick: () => {
              if (editing) saveEdit();
              setReviseOn(!reviseOn);
            },
          },
          reviseOn ? t('reviseOn') : t('revise'),
        ),
        reviseOn && revisions.length > 0
          ? h(
              'button',
              {
                type: 'button',
                className: 'mda-btn',
                onClick: () => {
                  if (editing) saveEdit();
                  acceptAllRevisions();
                },
              },
              t('revAcceptAll'),
            )
          : null,
        reviseOn && revisions.length > 0
          ? h(
              'button',
              {
                type: 'button',
                className: 'mda-btn',
                onClick: () => {
                  setEditing(null);
                  discardAllRevisions();
                },
              },
              t('revDiscardAll'),
            )
          : null,
        h('button', { type: 'button', className: 'mda-btn', onClick: copyAll }, t('copy')),
        h('button', { type: 'button', className: 'mda-btn', onClick: clearAll }, t('clear')),
        h('button', { type: 'button', className: 'mda-btn mda-primary', onClick: sendAll }, t('send')),
      );

      const isWord = Boolean(content) && content.kind === 'bytes';
      if (!content || (!isWord && content.kind !== 'text')) {
        return h('div', { className: 'mda-body' }, h('style', null, CSS), h('div', { className: 'mda-status' }, t('unsupported')));
      }
      if (isWord && (!docx || docx.status !== 'ready')) {
        const failed = Boolean(docx) && docx.status === 'failed';
        return h(
          'div',
          { className: 'mda-body' },
          h('style', null, CSS),
          h('div', { className: 'mda-status' }, t(failed ? 'docxFailed' : 'docxLoading')),
        );
      }

      return h(
        'div',
        { className: 'mda-body', ref: containerRef, onMouseUp: handleMouseUp, onClick: handleBodyClick },
        h('style', null, CSS),
        blocks.length === 0 ? h('div', { className: 'mda-status' }, t('loading')) : blocks.map(renderBlock),
        content.eof === false ? h('div', { className: 'mda-status' }, t('partial')) : null,
        panelOpen ? listElement : null,
        barElement,
        floatElement,
        peekElement,
        revPeekElement,
        dialogElement,
        toast ? h('div', { className: 'mda-toast' }, toast) : null,
      );
    }

    // ---------- plugin ----------

    function apply(ctx) {
      const t = ctx.locale.bind(NS);
      ctx.effect(() => ctx.locale.register(NS, { zh: zh, en: en }), 'dsh-doc-annotate: dictionaries');
      ctx.effect(
        () =>
          ctx.documentPreviews.register({
            id: BODY_ID,
            extensions: EXTENSIONS,
            priority: 'extension',
            title: () => t('viewerLabel'),
            loading: 'text-pages',
            wrap: false,
          }),
        'dsh-doc-annotate: metadata',
      );
      ctx.effect(
        () =>
          ctx.documentPreviews.register({
            id: WORD_BODY_ID,
            extensions: WORD_EXTENSIONS,
            binaryExtensions: WORD_EXTENSIONS,
            priority: 'extension',
            title: () => t('wordViewerLabel'),
            loading: 'bytes-complete',
            wrap: false,
          }),
        'dsh-doc-annotate: word metadata',
      );
      /** Read a file relative to this document, for images the Markdown links to. */
      const injectReadRelated = () => ({
        readRelated: (documentAddress, relativePath, signal) => {
          const file = hostFileOf(documentAddress);
          if (!file) return Promise.resolve({ ok: false, error: { message: 'not a session file address' } });
          return ctx.remote.workspaceFiles.readRelated(file.sessionId, file.path, relativePath, signal);
        },
      });
      ctx.effect(
        () =>
          ctx.slots.inject('sidebar.right.tab.document', () =>
            ctx.slots.register(
              {
                name: 'sidebar.right.tab.document',
                key: BODY_ID,
                locale: NS,
                inject: injectReadRelated,
              },
              AnnotateBody,
            ),
          ),
        'dsh-doc-annotate: body',
      );
      ctx.effect(
        () =>
          ctx.slots.inject('sidebar.right.tab.document', () =>
            ctx.slots.register(
              {
                name: 'sidebar.right.tab.document',
                key: WORD_BODY_ID,
                locale: NS,
                inject: injectReadRelated,
              },
              AnnotateBody,
            ),
          ),
        'dsh-doc-annotate: word body',
      );
    }

    /** Node-side tests reach the pure reader/converter through this; cordis never looks at it. */
    apply.__test = {
      readZip: readZip,
      convertDocx: convertDocx,
      tokenizeXml: tokenizeXml,
      diffParts: diffParts,
      revisionKey: revisionKey,
    };

    return { inject: ['slots', 'locale', 'documentPreviews', 'remote', 'remote.workspaceFiles'], apply: apply };
  },
});
