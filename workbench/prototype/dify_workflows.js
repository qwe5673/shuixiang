(() => {
  'use strict';

  const api = 'https://udify.app/api';
  const panels = [...document.querySelectorAll('[data-workflow]')];
  const links = [...document.querySelectorAll('.workflow-nav a')];
  const outputLabels = {
    rewrite_caption: '返修后 Caption',
    draft_caption: 'Caption 初稿',
    final_caption: '最终 Caption',
    qc_feedback: '质检意见',
    rewrite_qa_result: '返修质检说明',
    qa_result: '质检结果',
    eval_report: '五维评测报告',
    raw_scores: '原始评分',
  };

  async function request(path, headers, timeout, options = {}) {
    const response = await fetch(api + path, {
      ...options,
      headers: {...headers, ...options.headers},
      signal: AbortSignal.timeout(timeout),
    });
    if (!response.ok) {
      const details = await response.json().catch(() => ({}));
      throw new Error(details.message || `Dify 请求失败（HTTP ${response.status}）`);
    }
    return response;
  }

  // A result can be replayed on the public Web App stream using its original visitor passport.
  async function readEvents(response, onEvent) {
    const reader = response.body.pipeThrough(new TextDecoderStream()).getReader();
    let pending = '';
    try {
      for (;;) {
        const {done, value} = await reader.read();
        pending += done ? '\n' : value;
        const lines = pending.split('\n');
        pending = lines.pop();
        for (const line of lines) {
          if (!line.startsWith('data:')) continue;
          const event = JSON.parse(line.slice(5));
          if (event.event === 'workflow_finished') return event.data;
          if (event.event === 'error') throw new Error(event.message || 'Dify 执行失败');
          onEvent(event);
        }
        if (done) return null;
      }
    } finally {
      void reader.cancel().catch(() => {});
      reader.releaseLock();
    }
  }

  function showPanel() {
    const chosen = panels.find(panel => '#' + panel.dataset.workflow === location.hash) || panels[0];
    for (const panel of panels) panel.hidden = panel !== chosen;
    for (const link of links) {
      const active = link.hash === '#' + chosen.dataset.workflow;
      if (active) link.setAttribute('aria-current', 'page');
      else link.removeAttribute('aria-current');
    }
  }

  function outputText(value) {
    if (typeof value !== 'string') return JSON.stringify(value, null, 2);
    // Some Dify output nodes emit a JSON-encoded string.
    if (value.startsWith('"')) {
      try {
        const decoded = JSON.parse(value);
        if (typeof decoded === 'string') return decoded;
      } catch { /* Plain model output beginning with quotation marks. */ }
    }
    return value;
  }

  function appendInline(element, value) {
    for (const part of value.split(/(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)/g)) {
      const mark = /^(\*\*|\*|`)(.+)\1$/.exec(part);
      if (!mark) {
        element.append(part);
        continue;
      }
      const inline = document.createElement({'**': 'strong', '*': 'em', '`': 'code'}[mark[1]]);
      inline.textContent = mark[2];
      element.append(inline);
    }
  }

  function tableCells(line = '') {
    return line.trim().replace(/^\||\|$/g, '').split('|').map(cell => cell.trim());
  }

  function formatTable(headers, rows) {
    const table = document.createElement('table');
    const head = table.createTHead().insertRow();
    for (const label of headers) {
      const cell = document.createElement('th');
      cell.scope = 'col';
      appendInline(cell, label);
      head.append(cell);
    }
    const body = table.createTBody();
    for (const row of rows) {
      const tr = body.insertRow();
      headers.forEach((_, index) => appendInline(tr.insertCell(), row[index] || ''));
    }
    const wrapper = document.createElement('div');
    wrapper.className = 'result-table';
    wrapper.append(table);
    return wrapper;
  }

  function formatOutput(text, structured) {
    const body = document.createElement('div');
    body.className = 'result-prose';
    if (structured) {
      const pre = document.createElement('pre');
      pre.textContent = text;
      body.append(pre);
      return body;
    }
    let list = null;
    const lines = text.split(/\r?\n/);
    for (let index = 0; index < lines.length; index++) {
      const line = lines[index].trim();
      const header = tableCells(line);
      const separator = tableCells(lines[index + 1]);
      if (header.length > 1 && separator.length === header.length && separator.every(cell => /^:?-{3,}:?$/.test(cell))) {
        const rows = [];
        index++;
        while (lines[index + 1]?.includes('|')) rows.push(tableCells(lines[++index]));
        body.append(formatTable(header, rows));
        list = null;
        continue;
      }
      if (!line) {
        list = null;
        continue;
      }
      const item = line.match(/^(?:(\d+)[.)]|[-*])\s+(.+)/);
      if (item) {
        const kind = item[1] ? 'OL' : 'UL';
        if (list?.tagName !== kind) {
          list = document.createElement(kind.toLowerCase());
          if (item[1]) list.start = Number(item[1]);
          body.append(list);
        }
        const li = document.createElement('li');
        appendInline(li, item[2]);
        list.append(li);
        continue;
      }
      list = null;
      if (/^[-*_]{3,}$/.test(line)) continue;
      const heading = line.match(/^#{1,6}\s+(.+)/);
      const block = document.createElement(heading ? 'h4' : 'p');
      appendInline(block, heading ? heading[1] : line);
      body.append(block);
    }
    return body;
  }

  function renderOutput(key, value) {
    const text = outputText(value);
    const label = outputLabels[key] || key;
    const section = document.createElement('div');
    section.className = 'result-section';
    const auxiliary = ['raw_scores', 'rewrite_qa_result', 'qa_result', 'qc_feedback'].includes(key);
    if (auxiliary) {
      const details = document.createElement('details');
      const summary = document.createElement('summary');
      summary.textContent = label;
      details.append(summary, formatOutput(text, typeof value !== 'string' || key === 'raw_scores'));
      section.append(details);
    } else {
      const heading = document.createElement('h3');
      heading.textContent = label;
      section.append(heading, formatOutput(text, typeof value !== 'string'));
    }
    return {section, text: label + '\n' + text};
  }

  function setup(panel) {
    const form = panel.querySelector('form');
    const fileInput = form.querySelector('input[type=file]');
    const submit = form.querySelector('button[type=submit]');
    const submitLabel = submit.textContent;
    const drop = form.querySelector('.workflow-upload');
    const fileList = form.querySelector('[data-files]');
    const placeholder = panel.querySelector('[data-empty]');
    const status = panel.querySelector('[role=status]');
    const output = panel.querySelector('[data-output]');
    const copy = panel.querySelector('[data-copy]');
    const recover = panel.querySelector('[data-recover]');
    const code = new URL(form.querySelector('a').href).pathname.split('/').pop();
    const storageKey = 'jianji-dify-run:' + code;
    const headers = {'X-App-Code': code};
    let activeRun = null;
    let busy = false;
    let resultText = '';

    function report(message, state = 'pending') {
      placeholder.hidden = state !== 'idle';
      status.textContent = message;
      status.dataset.state = state;
    }

    function setBusy(value) {
      busy = value;
      submit.disabled = value;
      recover.disabled = value;
      fileInput.disabled = value;
      submit.textContent = value ? '处理中…' : submitLabel;
      drop.setAttribute('aria-disabled', String(value));
    }

    function saveRun(run) {
      activeRun = run;
      try {
        if (run) sessionStorage.setItem(storageKey, JSON.stringify(run));
        else sessionStorage.removeItem(storageKey);
      } catch { /* Recovery remains available until this page is closed. */ }
    }

    function showResult(result) {
      recover.hidden = true;
      if (result.status !== 'succeeded' && result.status !== 'partial-succeeded') {
        report(result.error || `Dify 已结束运行（${result.status || '未知状态'}）。`, 'error');
        return;
      }
      const entries = Object.entries(result.outputs || {}).filter(([,value]) => value != null && value !== '');
      const elapsed = Number.isFinite(result.elapsed_time) ? `，耗时 ${result.elapsed_time.toFixed(1)} 秒` : '';
      if (!entries.length) {
        report('Dify 已完成，但没有返回结果。', 'error');
        return;
      }
      report((result.status === 'succeeded' ? '运行成功' : '运行结束，部分步骤失败') + elapsed + '。', 'success');
      resultText = entries.map(([key, value]) => {
        const rendered = renderOutput(key, value);
        output.append(rendered.section);
        return rendered.text;
      }).join('\n\n');
      copy.hidden = false;
    }

    async function restoreResult(run) {
      report('正在从 Dify 获取本次任务的结果…');
      const auth = {...headers, 'X-App-Passport': run.passport};
      const response = await request(`/workflow/${encodeURIComponent(run.id)}/events`, auth, 25000);
      const final = await readEvents(response, () => {});
      if (!final) throw new Error('Dify 尚未返回最终状态');
      return final;
    }

    async function recoverResult(run) {
      try {
        showResult(await restoreResult(run));
      } catch {
        report('暂时无法确认任务是否结束。可重新获取本次结果，无需重新提交素材。', 'error');
        recover.hidden = false;
      }
    }

    fileInput.addEventListener('change', () => {
      const items = [...fileInput.files].map(file => {
        const row = document.createElement('li');
        const name = document.createElement('span');
        const size = document.createElement('small');
        name.textContent = file.name;
        const kilobytes = file.size / 1024;
        size.textContent = kilobytes < 1024
          ? Math.ceil(kilobytes) + ' KB'
          : (kilobytes / 1024).toFixed(1) + ' MB';
        row.append(name, size);
        return row;
      });
      fileList.replaceChildren(...items);
      fileList.hidden = !items.length;
    });

    drop.addEventListener('dragover', event => {
      if (!event.dataTransfer.types.includes('Files')) return;
      event.preventDefault();
      event.dataTransfer.dropEffect = busy ? 'none' : 'copy';
      drop.classList.toggle('is-over', !busy);
    });
    drop.addEventListener('dragleave', event => {
      if (!drop.contains(event.relatedTarget)) drop.classList.remove('is-over');
    });
    drop.addEventListener('drop', event => {
      if (!event.dataTransfer.types.includes('Files')) return;
      event.preventDefault();
      drop.classList.remove('is-over');
      if (busy) return;
      fileInput.files = event.dataTransfer.files;
      fileInput.dispatchEvent(new Event('change'));
    });

    form.addEventListener('submit', async event => {
      event.preventDefault();
      if (busy) return;
      const files = [...fileInput.files];
      const accepted = new Set(fileInput.accept.split(','));
      const unsupported = files.find(file => !accepted.has(file.name.slice(file.name.lastIndexOf('.')).toLowerCase()));
      if (unsupported) {
        report(`「${unsupported.name}」格式不支持，请选择视频或图片。`, 'error');
        return;
      }
      const invalid = files.find(file => {
        const isImage = /\.(jpe?g|png|webp|gif|svg)$/i.test(file.name);
        return !file.size || file.size > (isImage ? 10 : 100) * 1024 * 1024;
      });
      if (!files.length || files.length > 6 || invalid) {
        report(invalid ? `「${invalid.name}」为空或超过 Dify 大小限制（图片 10 MB，视频 100 MB）。` : '请选择 1 至 6 个素材文件。', 'error');
        return;
      }

      const data = new FormData(form);
      const inputs = Object.fromEntries([...data].filter(([,value]) => typeof value === 'string'));
      if ('prompt_text' in inputs && !inputs.prompt_text.trim()) {
        report('请输入生成视频时使用的提示词。', 'error');
        return;
      }
      output.replaceChildren();
      copy.hidden = true;
      recover.hidden = true;
      saveRun(null);
      setBusy(true);

      try {
        report('正在连接 Dify…');
        if (matchMedia('(max-width: 740px)').matches) {
          status.closest('.workflow-result').scrollIntoView({ block: 'start' });
        }
        const session = await request('/passport', headers, 15000);
        const {access_token: passport} = await session.json();
        if (!passport) throw new Error('Dify 未建立访客会话');
        const auth = {...headers, 'X-App-Passport': passport};
        const uploaded = [];
        for (const [index, file] of files.entries()) {
          report(`正在上传素材 ${index + 1} / ${files.length}…`);
          const body = new FormData();
          body.set('file', file);
          const response = await request('/files/upload', auth, 120000, {method: 'POST', body});
          const result = await response.json();
          if (!result.id) throw new Error(`Dify 未确认「${file.name}」上传完成`);
          const video = result.mime_type?.startsWith('video/') || /\.(mp4|mov|mpeg|webm)$/i.test(file.name);
          uploaded.push({type: video ? 'video' : 'image', transfer_method: 'local_file', upload_file_id: result.id});
        }

        inputs[fileInput.name] = uploaded;
        report('上传完成，Dify 正在启动工作流…');
        const stream = await request('/workflows/run', auth, 120000, {
          method: 'POST',
          headers: {'Content-Type': 'application/json'},
          body: JSON.stringify({inputs, files: [], response_mode: 'streaming'}),
        });
        const final = await readEvents(stream, message => {
          const runId = message.workflow_run_id || (message.event === 'workflow_started' ? message.data?.id : '');
          if (runId && !activeRun) saveRun({id: runId, passport});
          if (message.event === 'node_started' && message.data?.title) report(`正在运行 · ${message.data.title}`);
        });
        if (final) showResult(final);
        else if (activeRun) await recoverResult(activeRun);
        else report('连接已结束，Dify 未返回任务编号。请检查网络后再提交。', 'error');
      } catch (error) {
        if (activeRun) await recoverResult(activeRun);
        else report(error.name === 'TimeoutError' ? '请求超时，尚未收到任务编号。请检查网络后再试。' : error.message, 'error');
      } finally {
        setBusy(false);
      }
    });

    recover.addEventListener('click', async () => {
      if (busy || !activeRun) return;
      setBusy(true);
      output.replaceChildren();
      copy.hidden = true;
      await recoverResult(activeRun);
      setBusy(false);
    });

    copy.addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(resultText);
        copy.textContent = '已复制';
        setTimeout(() => { copy.textContent = '复制结果'; }, 1300);
      } catch {
        report('浏览器未授予剪贴板权限，可选中下方结果手动复制。', 'error');
      }
    });

    try {
      const previous = JSON.parse(sessionStorage.getItem(storageKey));
      if (previous?.id && previous?.passport) {
        activeRun = previous;
        recover.click();
      }
    } catch { /* A new tab can still start a run. */ }
  }

  panels.forEach(setup);
  addEventListener('hashchange', showPanel);
  showPanel();
})();
