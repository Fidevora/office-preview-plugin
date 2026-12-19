import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

const root = document.getElementById('root');

const state = {
  loading: false,
  loadingText: '正在连接预览服务…',
  error: null,
  env: null,
  recent: [],
  doc: null,            // { docId, name, path, ext, kind, sizeLabel, pageCount, activeMode, availableModes, renderError }
  mode: 'launcher',     // 'launcher' | 'rendered' | 'structured'
  page: 1,
  zoom: 'fit',          // 'fit' | number (percentage, e.g., 100, 125)
  showThumbs: false,
  pageCache: new Map(), // `${docId}:${page}` -> dataUrl
  thumbCache: new Map(),// `${docId}:${page}` -> dataUrl
  structured: null,     // parsed JSON
  structuredDocId: null,
  sheetIdx: 0,
  sheetFilter: '',
  pendingInputPath: '',
  hasToolInput: false,
  pageError: null,
  structError: null,
  handledFileUri: null,
  fallbackMatch: null,
  htmlContent: null,
  htmlDocId: null,
  htmlAllowScripts: true,
  htmlError: null,
};

const app = new App({ name: 'Office 本地预览', version: '0.1.0' }, {});

function clear(node) {
  while (node.firstChild) node.removeChild(node.firstChild);
}

function el(tag, attrs = {}, children = []) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v === null || v === undefined || v === false) continue;
    if (k === 'class') node.className = v;
    else if (k === 'text') node.textContent = String(v);
    else if (k.startsWith('on') && typeof v === 'function') {
      node.addEventListener(k.slice(2).toLowerCase(), v);
    } else {
      node.setAttribute(k, v === true ? '' : String(v));
    }
  }
  for (const ch of Array.isArray(children) ? children : [children]) {
    if (ch === null || ch === undefined || ch === false) continue;
    node.appendChild(typeof ch === 'string' ? document.createTextNode(ch) : ch);
  }
  return node;
}

function kindLabel(kind) {
  if (kind === 'presentation') return '幻灯片';
  if (kind === 'document') return '文档';
  if (kind === 'spreadsheet') return '表格';
  if (kind === 'html') return '网页';
  return '文件';
}

function applyPayload(payload) {
  if (!payload || typeof payload !== 'object') return;
  if (payload.env) state.env = payload.env;
  if (Array.isArray(payload.recent)) state.recent = payload.recent;

  if (payload.ok === false) {
    state.error = payload.error || '打开文件失败。';
    state.loading = false;
    if (!state.doc) state.mode = 'launcher';
    render();
    return;
  }

  state.error = null;
  if (!payload.doc) {
    state.doc = null;
    state.mode = 'launcher';
    state.loading = false;
    render();
    return;
  }

  const prevId = state.doc?.docId;
  state.doc = payload.doc;
  if (prevId !== state.doc.docId) {
    state.pageCache.clear();
    state.thumbCache.clear();
    state.structured = null;
    state.structuredDocId = null;
    state.htmlContent = null;
    state.htmlDocId = null;
    state.htmlError = null;
    state.sheetIdx = 0;
    state.sheetFilter = '';
    state.zoom = 'fit';
  }
  state.page = state.doc.initialPage || 1;
  state.pageError = null;
  state.structError = null;
  state.mode = state.doc.activeMode === 'none' ? 'launcher' : state.doc.activeMode;
  state.showThumbs = state.doc.kind === 'presentation' && (state.doc.pageCount || 0) > 1 && state.mode === 'rendered';
  state.loading = false;
  render();

  if (state.mode === 'rendered') {
    loadCurrentPage();
    if (state.showThumbs) loadThumbsBatch();
  } else if (state.mode === 'structured') {
    loadStructured();
  } else if (state.mode === 'html' || state.mode === 'source') {
    loadHtml();
  }
}

function decodeBase64Utf8(b64) {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(bytes);
    } catch {
      return new TextDecoder('utf-8').decode(bytes);
    }
  }
}

async function loadHtml() {
  if (!state.doc) return;
  if (state.htmlDocId === state.doc.docId && state.htmlContent !== null) return;
  state.loading = true;
  state.htmlError = null;
  state.loadingText = '正在加载 HTML 页面…';
  render();
  try {
    const data = await callTool('app_get_html', { docId: state.doc.docId });
    state.loading = false;
    if (data?.ok && typeof data.html === 'string') {
      state.htmlContent = data.html;
      state.htmlDocId = state.doc.docId;
    } else {
      state.htmlError = data?.error || '无法读取 HTML 内容。';
    }
    render();
  } catch (err) {
    state.loading = false;
    state.htmlError = `读取 HTML 失败：${err?.message || err}`;
    render();
  }
}

async function callTool(name, args = {}) {
  const res = await app.callServerTool({ name, arguments: args });
  return res?.structuredContent || null;
}

async function openPath(filePath, mode = 'auto') {
  const trimmed = (filePath || '').trim();
  if (!trimmed) {
    state.error = '请先输入或选择一个本地 Office 文件路径。';
    render();
    return;
  }
  state.loading = true;
  state.loadingText = mode === 'rendered'
    ? '正在用 LibreOffice 转换高保真页面，请稍候…'
    : '正在打开文件…';
  state.error = null;
  render();
  try {
    const payload = await callTool('app_open_path', { path: trimmed, mode });
    applyPayload(payload);
  } catch (err) {
    state.loading = false;
    state.error = `调用失败：${err?.message || err}`;
    render();
  }
}

async function loadCurrentPage() {
  if (!state.doc || state.mode !== 'rendered') return;
  const key = `${state.doc.docId}:${state.page}`;
  if (state.pageCache.has(key)) return;
  state.pageError = null;
  try {
    const data = await callTool('app_get_page', {
      docId: state.doc.docId,
      page: state.page,
      thumb: false,
    });
    if (data?.ok && data.dataUrl) {
      state.pageCache.set(key, data.dataUrl);
      if (state.doc?.docId === data.docId && state.page === data.page) {
        render();
      }
      // Silently prefetch next page for instant flipping
      if (state.doc.pageCount && state.page < state.doc.pageCount) {
        const nextKey = `${state.doc.docId}:${state.page + 1}`;
        if (!state.pageCache.has(nextKey)) {
          callTool('app_get_page', { docId: state.doc.docId, page: state.page + 1, thumb: false })
            .then((nd) => {
              if (nd?.ok && nd.dataUrl) state.pageCache.set(nextKey, nd.dataUrl);
            })
            .catch(() => {});
        }
      }
    } else {
      state.pageError = data?.error || `无法加载第 ${state.page} 页（原文件可能已移动或删除）。`;
      render();
    }
  } catch (err) {
    state.pageError = `加载第 ${state.page} 页失败：${err?.message || err}`;
    render();
  }
}

let thumbsToken = 0;
async function loadThumbsBatch() {
  if (!state.doc || !state.doc.pageCount) return;
  const myToken = ++thumbsToken;
  const docId = state.doc.docId;
  const total = Math.min(state.doc.pageCount, 80);
  for (let p = 1; p <= total; p++) {
    if (myToken !== thumbsToken || state.doc?.docId !== docId) return;
    const key = `${docId}:${p}`;
    if (state.thumbCache.has(key)) continue;
    try {
      const data = await callTool('app_get_page', { docId, page: p, thumb: true });
      if (myToken !== thumbsToken || state.doc?.docId !== docId) return;
      if (data?.ok && data.dataUrl) {
        state.thumbCache.set(key, data.dataUrl);
        const slot = document.querySelector(`[data-thumb-page="${p}"]`);
        if (slot) {
          clear(slot);
          slot.appendChild(el('img', { src: data.dataUrl, alt: `第 ${p} 页` }));
        }
      }
    } catch {
      // Stop thumbnail storm if aborted
      return;
    }
  }
}

async function loadStructured() {
  if (!state.doc) return;
  if (state.structuredDocId === state.doc.docId && state.structured) return;
  state.loading = true;
  state.structError = null;
  state.loadingText = '正在解析文本与表格内容…';
  render();
  try {
    const data = await callTool('app_get_structured', { docId: state.doc.docId });
    state.loading = false;
    if (data?.ok) {
      state.structured = data;
      state.structuredDocId = state.doc.docId;
      state.sheetIdx = 0;
    } else {
      state.structError = data?.error || '无法解析结构化内容（原文件可能已移动或删除）。';
    }
    render();
  } catch (err) {
    state.loading = false;
    state.structError = `解析失败：${err?.message || err}`;
    render();
  }
}

async function switchMode(newMode) {
  if (!state.doc || state.mode === newMode) return;
  if (newMode === 'rendered' && !state.doc.pageCount) {
    await openPath(state.doc.path, 'rendered');
    return;
  }
  state.mode = newMode;
  state.error = null;
  render();
  if (newMode === 'rendered') {
    loadCurrentPage();
    if (state.showThumbs) loadThumbsBatch();
  } else if (newMode === 'structured') {
    loadStructured();
  } else if (newMode === 'html' || newMode === 'source') {
    loadHtml();
  }
}

function goPage(target) {
  if (!state.doc || !state.doc.pageCount) return;
  const n = Math.max(1, Math.min(state.doc.pageCount, Number(target) || 1));
  if (n === state.page) return;
  state.page = n;
  render();
  loadCurrentPage();
  const activeThumb = document.querySelector(`.thumb-item[data-page="${n}"]`);
  if (activeThumb) activeThumb.scrollIntoView({ block: 'nearest' });
}

async function pickNativeFile() {
  try {
    const res = await callTool('app_open_native_dialog', {});
    if (res?.ok && res.path) {
      state.pendingInputPath = res.path;
      await openPath(res.path, 'auto');
    } else if (res?.error) {
      state.error = res.error;
      render();
    }
  } catch (err) {
    state.error = `无法打开文件选择器：${err?.message || err}`;
    render();
  }
}

async function openExternal() {
  if (!state.doc) return;
  try {
    const res = await callTool('app_open_external', { docId: state.doc.docId });
    if (res?.ok === false && res.error) {
      state.error = res.error;
      render();
    }
  } catch (err) {
    state.error = `外部打开失败：${err?.message || err}`;
    render();
  }
}

async function clearCache() {
  try {
    const res = await callTool('app_clear_cache', {});
    if (res?.env) state.env = res.env;
    state.pageCache.clear();
    state.thumbCache.clear();
    render();
  } catch (err) {
    state.error = `清理缓存失败：${err?.message || err}`;
    render();
  }
}

// ---------------------------------------------------------------------------
// Renderers
// ---------------------------------------------------------------------------
function renderToolbar() {
  const doc = state.doc;
  const bar = el('div', { class: 'toolbar' });

  if (!doc || state.mode === 'launcher') {
    bar.appendChild(el('div', { class: 'brand' }, [
      el('span', { class: 'badge', text: 'Office & HTML 预览' }),
      el('span', { text: '本地 PPT · Word · Excel · HTML' }),
    ]));
    bar.appendChild(el('div', { class: 'spacer' }));
    if (state.env) {
      bar.appendChild(el('span', {
        class: `badge ${state.env.highFidelityAvailable ? 'ok' : 'warn'}`,
        text: state.env.highFidelityAvailable
          ? `高保真就绪 (${state.env.pdfBackend})`
          : '仅文本/表格模式',
      }));
    }
    return bar;
  }

  bar.appendChild(el('div', { class: 'brand' }, [
    el('span', { class: 'badge', text: `${doc.ext.replace('.', '').toUpperCase()} · ${kindLabel(doc.kind)}` }),
    el('span', { class: 'filename', text: doc.name, title: doc.path }),
    el('span', { class: 'meta', text: doc.sizeLabel }),
  ]));

  bar.appendChild(el('div', { class: 'spacer' }));

  // Mode toggle when multiple modes supported
  const isHtml = doc.kind === 'html';
  const canRender = Boolean(state.env?.highFidelityAvailable || doc.availableModes?.includes('rendered'));
  const canStruct = doc.availableModes?.includes('structured');
  if (isHtml) {
    bar.appendChild(el('div', { class: 'seg' }, [
      el('button', {
        class: `btn ${state.mode === 'html' ? 'active' : ''}`,
        text: '渲染网页',
        onClick: () => switchMode('html'),
      }),
      el('button', {
        class: `btn ${state.mode === 'source' ? 'active' : ''}`,
        text: '源码视图',
        onClick: () => switchMode('source'),
      }),
    ]));
    if (state.mode === 'html') {
      bar.appendChild(el('button', {
        class: `btn ${state.htmlAllowScripts ? 'active' : ''}`,
        text: state.htmlAllowScripts ? 'JS 已开启' : '纯静态模式',
        title: '切换沙箱内是否允许运行页面内置脚本（已隔离，无法访问本机或联网）',
        onClick: () => {
          state.htmlAllowScripts = !state.htmlAllowScripts;
          render();
        },
      }));
    }
  } else if (canRender && canStruct) {
    bar.appendChild(el('div', { class: 'seg' }, [
      el('button', {
        class: `btn ${state.mode === 'rendered' ? 'active' : ''}`,
        text: '高保真页面',
        onClick: () => switchMode('rendered'),
      }),
      el('button', {
        class: `btn ${state.mode === 'structured' ? 'active' : ''}`,
        text: doc.kind === 'spreadsheet' ? '表格视图' : '文本视图',
        onClick: () => switchMode('structured'),
      }),
    ]));
  }

  if (state.mode === 'rendered' && (doc.pageCount || 0) > 1) {
    bar.appendChild(el('button', {
      class: `btn ${state.showThumbs ? 'active' : ''}`,
      text: state.showThumbs ? '隐藏缩略图' : '缩略图',
      onClick: () => {
        state.showThumbs = !state.showThumbs;
        render();
        if (state.showThumbs) loadThumbsBatch();
      },
    }));
  }

  bar.appendChild(el('button', {
    class: 'btn',
    text: '换文件',
    onClick: () => {
      state.mode = 'launcher';
      state.error = null;
      render();
    },
  }));

  bar.appendChild(el('button', {
    class: 'btn primary',
    text: '用系统软件打开',
    title: '调用 Keynote / PowerPoint / Word / Excel / WPS 等默认应用打开',
    onClick: openExternal,
  }));

  return bar;
}

function renderLauncher() {
  const wrap = el('div', { class: 'canvas' });
  const box = el('div', { class: 'launcher' });

  // Open file card
  const input = el('input', {
    type: 'text',
    class: 'text-input',
    placeholder: '粘贴本地绝对路径，例如 /Users/name/Downloads/report.pptx',
    value: state.pendingInputPath,
    onInput: (e) => { state.pendingInputPath = e.target.value; },
    onKeydown: (e) => {
      if (e.key === 'Enter') openPath(input.value, 'auto');
    },
  });

  const openCard = el('div', { class: 'card' }, [
    el('h2', { text: '在右侧栏直接预览本地 Office 文件' }),
    el('p', {
      class: 'sub',
      text: '支持 .pptx / .docx / .xlsx / .csv / .odf 以及 .html / .htm —— 全程本机处理，零联网、直接点击聊天链接即看。',
    }),
    el('div', { class: 'input-row' }, [
      input,
      el('button', {
        class: 'btn primary',
        text: '打开预览',
        onClick: () => openPath(input.value, 'auto'),
      }),
      state.env?.platform === 'Darwin'
        ? el('button', {
            class: 'btn',
            text: '从访达选择…',
            onClick: pickNativeFile,
          })
        : null,
    ]),
  ]);
  box.appendChild(openCard);

  // Recent files
  if (state.recent && state.recent.length > 0) {
    const list = el('div', { class: 'recent-list' });
    for (const r of state.recent) {
      list.appendChild(el('button', {
        class: 'recent-item',
        onClick: () => openPath(r.path, 'auto'),
      }, [
        el('span', { class: 'badge', text: (r.ext || '').replace('.', '').toUpperCase() || 'DOC' }),
        el('div', { class: 'recent-info' }, [
          el('div', { class: 'recent-name', text: r.name }),
          el('div', { class: 'recent-path', text: `${r.sizeLabel || ''} · ${r.path}` }),
        ]),
      ]));
    }
    box.appendChild(el('div', { class: 'card' }, [
      el('h2', { text: '最近预览' }),
      list,
    ]));
  }

  // Env card
  if (state.env) {
    const envChildren = [
      el('h2', { text: '本机预览环境' }),
      el('div', { class: 'env-row' }, [
        el('span', {
          class: `badge ${state.env.soffice ? 'ok' : 'warn'}`,
          text: state.env.soffice ? 'LibreOffice 已安装' : '未装 LibreOffice',
        }),
        el('span', {
          class: `badge ${state.env.pdfBackend !== 'none' ? 'ok' : 'warn'}`,
          text: `转图后端：${state.env.pdfBackend}`,
        }),
        el('span', { class: 'meta', text: `缓存：${state.env.cacheDocs} 份 / ${state.env.cacheSize}` }),
        state.env.cacheDocs > 0
          ? el('button', { class: 'btn', text: '清理缓存', onClick: clearCache })
          : null,
      ]),
    ];
    if (state.env.hints && state.env.hints.length > 0) {
      const ul = el('ul', { class: 'hint-list' });
      for (const h of state.env.hints) ul.appendChild(el('li', { text: h }));
      envChildren.push(ul);
    }
    box.appendChild(el('div', { class: 'card' }, envChildren));
  }

  wrap.appendChild(box);
  return wrap;
}

function renderRenderedView() {
  const doc = state.doc;
  const main = el('div', { class: 'main' });

  if (state.showThumbs && (doc.pageCount || 0) > 1) {
    const rail = el('div', { class: 'thumbs' });
    for (let p = 1; p <= doc.pageCount; p++) {
      const key = `${doc.docId}:${p}`;
      const cached = state.thumbCache.get(key);
      const wrap = el('div', { class: 'thumb-img-wrap', 'data-thumb-page': String(p) }, [
        cached ? el('img', { src: cached, alt: `第 ${p} 页` }) : `${p}`,
      ]);
      rail.appendChild(el('div', {
        class: `thumb-item ${p === state.page ? 'active' : ''}`,
        'data-page': String(p),
        onClick: () => goPage(p),
      }, [wrap, el('div', { class: 'thumb-label', text: `${p} / ${doc.pageCount}` })]));
    }
    main.appendChild(rail);
  }

  const canvas = el('div', { class: 'canvas' });
  const key = `${doc.docId}:${state.page}`;
  const imgUrl = state.pageCache.get(key);
  if (imgUrl) {
    const frameStyle = state.zoom === 'fit'
      ? 'width: 100%; max-width: 1200px;'
      : `width: ${Math.round(9.6 * Number(state.zoom))}px;`;
    canvas.appendChild(el('div', { class: 'slide-frame', style: frameStyle }, [
      el('img', { src: imgUrl, alt: `${doc.name} 第 ${state.page} 页` }),
    ]));
  } else if (state.pageError) {
    canvas.appendChild(el('div', { class: 'status-center' }, [
      el('div', { text: state.pageError }),
      el('button', { class: 'btn', text: '重试加载', onClick: () => { loadCurrentPage(); } }),
    ]));
  } else {
    canvas.appendChild(el('div', { class: 'status-center' }, [
      el('div', { class: 'spinner' }),
      el('div', { text: `正在加载第 ${state.page} 页…` }),
    ]));
  }
  main.appendChild(canvas);
  return main;
}

function renderTableEl(rows, options = {}) {
  const { stickyHeader = false, rowNumbers = false } = options;
  const tbl = el('table', { class: 'grid' });
  if (!rows || rows.length === 0) {
    tbl.appendChild(el('tbody', {}, [
      el('tr', {}, [el('td', { text: '（空表格或筛选无结果）' })]),
    ]));
    return tbl;
  }
  const thead = el('thead');
  const hrow = el('tr');
  if (rowNumbers) hrow.appendChild(el('th', { class: 'rownum', text: '#' }));
  const headerCells = rows[0];
  headerCells.forEach((c) => hrow.appendChild(el('th', { text: c })));
  thead.appendChild(hrow);
  tbl.appendChild(thead);

  const tbody = el('tbody');
  for (let i = 1; i < rows.length; i++) {
    const tr = el('tr');
    if (rowNumbers) tr.appendChild(el('td', { class: 'rownum', text: String(i) }));
    const cells = rows[i];
    const width = Math.max(headerCells.length, cells.length);
    for (let j = 0; j < width; j++) {
      tr.appendChild(el('td', { text: cells[j] ?? '' }));
    }
    tbody.appendChild(tr);
  }
  tbl.appendChild(tbody);
  return tbl;
}

function renderStructuredView() {
  const data = state.structured;
  if (!data) {
    if (state.structError) {
      return el('div', { class: 'canvas' }, [
        el('div', { class: 'status-center' }, [
          el('div', { text: state.structError }),
          el('button', { class: 'btn', text: '返回文件列表', onClick: () => { state.mode = 'launcher'; render(); } }),
        ]),
      ]);
    }
    return el('div', { class: 'canvas' }, [
      el('div', { class: 'status-center' }, [
        el('div', { class: 'spinner' }),
        el('div', { text: '正在解析内容…' }),
      ]),
    ]);
  }

  if (data.message && !data.slides && !data.blocks && !data.sheets) {
    return el('div', { class: 'canvas' }, [
      el('div', { class: 'card' }, [el('p', { text: data.message })]),
    ]);
  }

  if (data.kind === 'spreadsheet') {
    const sheets = data.sheets || [];
    const active = sheets[state.sheetIdx] || sheets[0];
    const container = el('div', { style: 'display:flex;flex-direction:column;flex:1;min-height:0;' });

    const sbar = el('div', { class: 'sheet-bar' });
    sheets.forEach((sh, idx) => {
      sbar.appendChild(el('button', {
        class: `btn ${idx === state.sheetIdx ? 'active' : ''}`,
        text: `${sh.name} (${sh.rowCount})`,
        onClick: () => {
          state.sheetIdx = idx;
          state.sheetFilter = '';
          render();
        },
      }));
    });
    sbar.appendChild(el('div', { class: 'spacer' }));
    const filterInput = el('input', {
      type: 'text',
      class: 'text-input',
      style: 'max-width: 220px; padding: 4px 8px;',
      placeholder: '搜索当前工作表…',
      value: state.sheetFilter,
      onInput: (e) => {
        state.sheetFilter = e.target.value;
        updateGridOnly(active, gridWrap);
      },
    });
    sbar.appendChild(filterInput);
    container.appendChild(sbar);

    const gridWrap = el('div', { class: 'sheet-table-wrap' });
    updateGridOnly(active, gridWrap);

    const canvas = el('div', { class: 'canvas', style: 'align-items:stretch;' }, [
      active?.truncated
        ? el('div', { class: 'meta', style: 'margin-bottom:6px;', text: `提示：工作表较大，当前预览前 ${active.rowCount} 行；完整数据请点「用系统软件打开」。` })
        : null,
      gridWrap,
    ]);
    container.appendChild(canvas);
    return container;
  }

  const wrap = el('div', { class: 'structured-wrap' });

  if (data.kind === 'presentation') {
    for (const sl of data.slides || []) {
      const card = el('div', { class: 'doc-card' }, [
        el('h3', { text: `第 ${sl.index} 页` }),
      ]);
      for (const blk of sl.blocks || []) {
        if (blk.type === 'text') {
          for (const line of blk.lines) card.appendChild(el('div', { class: 'doc-line', text: line }));
        } else if (blk.type === 'table') {
          card.appendChild(el('div', { class: 'sheet-table-wrap', style: 'margin:8px 0;' }, [
            renderTableEl(blk.rows),
          ]));
        }
      }
      if (sl.notes) {
        card.appendChild(el('div', { class: 'notes-box', text: `演讲备注：${sl.notes}` }));
      }
      wrap.appendChild(card);
    }
  } else if (data.kind === 'document') {
    const card = el('div', { class: 'doc-card' });
    for (const blk of data.blocks || []) {
      if (blk.type === 'heading') {
        const cls = blk.level <= 1 ? 'doc-h1' : (blk.level === 2 ? 'doc-h2' : 'doc-h3');
        card.appendChild(el('div', { class: cls, text: blk.text }));
      } else if (blk.type === 'paragraph') {
        card.appendChild(el('div', { class: 'doc-line', text: blk.text }));
      } else if (blk.type === 'table') {
        card.appendChild(el('div', { class: 'sheet-table-wrap', style: 'margin:8px 0;' }, [
          renderTableEl(blk.rows),
        ]));
      }
    }
    wrap.appendChild(card);
  }

  return el('div', { class: 'canvas' }, [wrap]);
}

function updateGridOnly(sheet, gridWrap) {
  clear(gridWrap);
  if (!sheet || !sheet.rows || sheet.rows.length === 0) {
    gridWrap.appendChild(el('div', { class: 'status-center', text: '（此工作表为空）' }));
    return;
  }
  const kw = state.sheetFilter.trim().toLowerCase();
  if (!kw) {
    gridWrap.appendChild(renderTableEl(sheet.rows, { stickyHeader: true, rowNumbers: true }));
    return;
  }
  const header = sheet.rows[0];
  const filtered = [header];
  for (let i = 1; i < sheet.rows.length; i++) {
    if (sheet.rows[i].some((cell) => String(cell).toLowerCase().includes(kw))) {
      filtered.push(sheet.rows[i]);
    }
  }
  gridWrap.appendChild(renderTableEl(filtered, { stickyHeader: true, rowNumbers: true }));
}

function renderFooter() {
  if (!state.doc || state.mode !== 'rendered' || !state.doc.pageCount) return null;
  const total = state.doc.pageCount;
  const pageInput = el('input', {
    type: 'number',
    class: 'page-input',
    min: '1',
    max: String(total),
    value: String(state.page),
    onChange: (e) => goPage(e.target.value),
    onKeydown: (e) => {
      if (e.key === 'Enter') goPage(e.target.value);
    },
  });

  const zoomOut = () => {
    const cur = state.zoom === 'fit' ? 100 : Number(state.zoom);
    state.zoom = Math.max(50, cur - 20);
    render();
  };
  const zoomIn = () => {
    const cur = state.zoom === 'fit' ? 100 : Number(state.zoom);
    state.zoom = Math.min(220, cur + 20);
    render();
  };

  return el('div', { class: 'footer' }, [
    el('button', { class: 'btn', text: '← 上一页', disabled: state.page <= 1, onClick: () => goPage(state.page - 1) }),
    pageInput,
    el('span', { class: 'meta', text: `/ ${total}` }),
    el('button', { class: 'btn', text: '下一页 →', disabled: state.page >= total, onClick: () => goPage(state.page + 1) }),
    el('span', { class: 'meta', text: '｜' }),
    el('button', { class: 'btn', text: '−', onClick: zoomOut }),
    el('button', {
      class: `btn ${state.zoom === 'fit' ? 'active' : ''}`,
      text: state.zoom === 'fit' ? '适应宽度' : `${state.zoom}%`,
      onClick: () => { state.zoom = state.zoom === 'fit' ? 100 : 'fit'; render(); },
    }),
    el('button', { class: 'btn', text: '+', onClick: zoomIn }),
  ]);
}

function render() {
  clear(root);
  root.appendChild(renderToolbar());

  if (state.error) {
    root.appendChild(el('div', { class: 'banner err' }, [
      el('span', { text: state.error }),
      el('div', { class: 'spacer' }),
      state.fallbackMatch
        ? el('button', {
            class: 'btn primary',
            text: '直接打开最近记录',
            onClick: () => openPath(state.fallbackMatch.path, 'auto'),
          })
        : null,
      el('button', { class: 'btn', text: '关闭', onClick: () => { state.error = null; state.fallbackMatch = null; render(); } }),
    ]));
  } else if (state.doc?.renderError && state.mode === 'structured') {
    root.appendChild(el('div', { class: 'banner warn' }, [
      el('span', { text: state.doc.renderError }),
    ]));
  }

  if (state.loading) {
    root.appendChild(el('div', { class: 'canvas' }, [
      el('div', { class: 'status-center' }, [
        el('div', { class: 'spinner' }),
        el('div', { text: state.loadingText }),
      ]),
    ]));
    return;
  }

  if (state.mode === 'launcher' || !state.doc) {
    root.appendChild(renderLauncher());
    return;
  }

  if (state.mode === 'rendered') {
    root.appendChild(renderRenderedView());
    const foot = renderFooter();
    if (foot) root.appendChild(foot);
  } else if (state.mode === 'html' || state.mode === 'source') {
    root.appendChild(renderHtmlView());
  } else {
    root.appendChild(renderStructuredView());
  }
}

function renderHtmlView() {
  if (state.htmlError) {
    return el('div', { class: 'canvas' }, [
      el('div', { class: 'status-center' }, [
        el('div', { text: state.htmlError }),
        el('button', { class: 'btn', text: '返回文件列表', onClick: () => { state.mode = 'launcher'; render(); } }),
      ]),
    ]);
  }
  if (state.htmlContent === null) {
    return el('div', { class: 'canvas' }, [
      el('div', { class: 'status-center' }, [
        el('div', { class: 'spinner' }),
        el('div', { text: '正在渲染 HTML 页面…' }),
      ]),
    ]);
  }
  if (state.mode === 'source') {
    return el('pre', { class: 'source-view', text: state.htmlContent });
  }
  // Sandboxed opaque-origin srcdoc iframe (no allow-same-origin -> cannot touch MCP bridge!)
  const iframe = document.createElement('iframe');
  iframe.className = 'html-frame';
  iframe.setAttribute('sandbox', state.htmlAllowScripts ? 'allow-scripts' : '');
  iframe.setAttribute('referrerpolicy', 'no-referrer');
  iframe.setAttribute('title', state.doc?.name || 'HTML 预览');
  iframe.srcdoc = state.htmlContent;
  return el('div', { class: 'html-frame-wrap' }, [iframe]);
}

// Keyboard shortcuts for fast slide navigation
window.addEventListener('keydown', (e) => {
  if (e.target && ['INPUT', 'TEXTAREA'].includes(e.target.tagName)) return;
  if (state.mode !== 'rendered' || !state.doc?.pageCount) return;
  if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
    e.preventDefault();
    goPage(state.page + 1);
  } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
    e.preventDefault();
    goPage(state.page - 1);
  } else if (e.key === 'Home') {
    e.preventDefault();
    goPage(1);
  } else if (e.key === 'End') {
    e.preventDefault();
    goPage(state.doc.pageCount);
  }
});

async function openHostFileEntry(fileObj) {
  const uri = fileObj?.resourceUri;
  const name = fileObj?.name || 'Office 文件';
  if (!uri || state.handledFileUri === uri) return;
  state.handledFileUri = uri;
  state.hasToolInput = true;
  state.error = null;
  state.fallbackMatch = null;
  state.loading = true;
  state.loadingText = `正在读取「${name}」…`;
  render();

  try {
    const res = await app.readServerResource({ uri });
    const content = res?.contents?.[0];
    const blob = content?.blob;
    if (!blob) {
      throw new Error('宿主未返回二进制文件内容（可能超过 10 MB 直读上限）。');
    }
    state.loadingText = `正在渲染「${name}」…`;
    render();
    const payload = await callTool('app_open_blob', {
      name,
      blobBase64: blob,
      mode: 'auto',
    });
    if (payload) {
      if (/\.(html?|HTM?)$/i.test(name) && payload.ok && payload.doc) {
        state.htmlContent = decodeBase64Utf8(blob);
        state.htmlDocId = payload.doc.docId;
      }
      applyPayload(payload);
    } else {
      throw new Error('预览服务未返回文档结果。');
    }
  } catch (err) {
    state.loading = false;
    state.mode = 'launcher';
    const rawMsg = err?.message || String(err);
    const isTooLarge = /10\s*m|size|limit|large|too big|exceed/i.test(rawMsg);
    state.error = isTooLarge
      ? `「${name}」超过对话框直点直读上限（10 MB）。请点下方「从访达选择…」直接打开，或让助手用预览工具打开（支持最大 150 MB）。`
      : `无法直接读取「${name}」：${rawMsg}。你可以点「从访达选择…」或粘贴本地路径打开。`;
    // Check if the exact filename is already in recently previewed history
    try {
      const found = await callTool('app_find_recent_by_name', { name });
      if (found?.match) state.fallbackMatch = found.match;
      if (found?.env) state.env = found.env;
    } catch {}
    render();
  }
}

// Register MCP App handlers BEFORE connect()
app.ontoolinput = ({ arguments: args }) => {
  state.hasToolInput = true;
  if (args?.file?.resourceUri) {
    openHostFileEntry(args.file);
    return;
  }
  state.loading = true;
  state.loadingText = args?.path
    ? `正在打开 ${String(args.path).split('/').pop()}…`
    : '正在准备预览环境…';
  render();
};

app.ontoolresult = (result) => {
  state.hasToolInput = true;
  const sc = result?.structuredContent;
  if (sc?.file?.resourceUri) {
    if (sc.env) state.env = sc.env;
    if (Array.isArray(sc.recent)) state.recent = sc.recent;
    openHostFileEntry(sc.file);
    return;
  }
  if (sc) {
    applyPayload(sc);
  } else {
    state.loading = false;
    state.mode = 'launcher';
    render();
  }
};

app.onhostcontextchanged = (ctx) => {
  if (ctx?.theme) {
    applyDocumentTheme(ctx.theme);
    document.documentElement.setAttribute('data-theme', ctx.theme);
  }
  if (ctx?.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
};

// Initial boot
state.loading = true;
state.loadingText = '正在初始化 Office 预览器…';
render();

(async () => {
  try {
    await app.connect();
    const ctx = app.getHostContext();
    if (ctx?.theme) {
      applyDocumentTheme(ctx.theme);
      document.documentElement.setAttribute('data-theme', ctx.theme);
    }
    if (ctx?.styles?.variables) {
      applyHostStyleVariables(ctx.styles.variables);
    }
    // If launched without an immediate tool result (e.g. standalone open), hydrate recent/env
    setTimeout(async () => {
      if (!state.hasToolInput && state.loading && !state.doc) {
        try {
          const data = await callTool('app_list_recent', {});
          if (!state.hasToolInput && data) applyPayload({ ...data, doc: null });
        } catch {
          if (!state.hasToolInput) {
            state.loading = false;
            state.mode = 'launcher';
            render();
          }
        }
      }
    }, 800);
  } catch (err) {
    state.loading = false;
    state.error = `无法连接到宿主环境：${err?.message || err}`;
    state.mode = 'launcher';
    render();
  }
})();
