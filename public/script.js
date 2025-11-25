async function postForm(url, form){
  const resp = await fetch(url, { method: 'POST', body: form });
  return resp.json();
}

let lastPreviewData = null;

document.getElementById('previewBtn').addEventListener('click', async ()=>{
  const file = document.getElementById('fileInput').files[0];
  if(!file){ alert('выберите файл'); return; }
  const form = new FormData();
  form.append('file', file);
  document.getElementById('status').textContent = 'Парсинг файла...';
  const resp = await fetch('/x8f9a2b7c/api/preview', { method: 'POST', body: form });
  const data = await resp.json();
  if (!resp.ok){
    let err = data && data.error ? data.error : 'unknown';
    document.getElementById('status').innerHTML = '<div class="error">Ошибка: '+err+'</div>';
    if (data.missing) document.getElementById('status').innerHTML += '<div>Отсутствуют необходимые колонки: '+JSON.stringify(data.missing) +'</div>';
    return;
  }
  lastPreviewData = data;
  document.getElementById('status').innerHTML = 'Файл распознан. Найдено строк: '+data.data.length + (data.issues && data.issues.length ? ' (есть ошибки в некоторых строках)' : '');

  // render preview table (first 50 rows)
  const rows = data.data.slice(0,50);
  let html = '<table><thead><tr>' + Object.keys(rows[0]||{}).map(h=>' <th>'+h+'</th>').join('') + '</tr></thead><tbody>';
  for(const r of rows){
    html += '<tr>' + Object.values(r).map(v=>' <td>'+ (v||'') + '</td>').join('') + '</tr>';
  }
  html += '</tbody></table>';
  if (data.issues && data.issues.length){
    html += '<h4 class="error">Проблемы в строках:</h4><pre>'+JSON.stringify(data.issues, null, 2)+'</pre>';
  }
  document.getElementById('preview').innerHTML = html;
  document.getElementById('importBtn').disabled = false;
});

document.getElementById('importBtn').addEventListener('click', async ()=>{
  if(!lastPreviewData) return alert('сначала предпросмотр');
  const rows = lastPreviewData.data;
  // ask user to confirm (simple)
  if(!confirm('Импортировать '+rows.length+' строк в Bitrix?')) return;
  document.getElementById('status').textContent = 'Запуск импорта...';
  const webhook = document.getElementById('webhook').value || '';
  const resp = await fetch('/x8f9a2b7c/api/import', { method: 'POST', headers: {'Content-Type':'application/json'}, body: JSON.stringify({ rows, webhookUrl: webhook, matchBy: 'sku' }) });
  const data = await resp.json();
  if (!resp.ok){
   document.getElementById('status').innerHTML = `
  <div class="error">
    <strong>${data.error}</strong><br>
    ${data.message || ''}<br>
    ${data.detail?.message || ''}<br>
    ${data.detail?.url || ''}
  </div>`;
    return;
  }

  if (Array.isArray(data.results)) {
    document.getElementById('status').innerHTML = '';
    data.results.forEach(r => {
      const color = r.action === 'error' ? 'red'
                  : r.action === 'success' ? 'green'
                  : 'gray';

      document.getElementById('status').innerHTML += `
        <div style="color: ${color}">
          [ROW ${r.row}] ${r.action.toUpperCase()}: ${r.message}
        </div>`;
    });
  }
});