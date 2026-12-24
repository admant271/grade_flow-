const roster = document.querySelector('#roster');
const rows = [...roster.querySelectorAll('tbody tr')];
const tabs = [...document.querySelectorAll('.roster-tabs button')];
const search = document.querySelector('#lookup');
const grade = document.querySelector('#grade-filter');
const detail = document.querySelector('#detail-filter');
const key = 'roster:' + location.pathname + ':' + roster.dataset.assignment;
const params = new URLSearchParams(location.search);
let saved = {};
if (params.has('resume')) {
  try { saved = JSON.parse(sessionStorage.getItem(key)) || {}; } catch {}
}
let status = saved.status || params.get('status');
if (!tabs.some(tab => tab.dataset.status === status)) status = 'all';
search.value = saved.query || '';
grade.value = saved.grade || params.get('grade') || '';
detail.value = saved.detail || '';

function filterRows() {
  const query = search.value.trim().toLowerCase();
  tabs.forEach(tab => tab.setAttribute('aria-pressed', tab.dataset.status === status));
  let matches = 0;
  for (const row of rows) {
    const data = row.dataset;
    row.hidden = !data.status.split(' ').includes(status)
      || (grade.value && grade.value !== data.grade)
      || (detail.value && !data.detail.split(' ').includes(detail.value))
      || !data.search.toLowerCase().includes(query);
    if (!row.hidden) matches++;
  }
  document.querySelector('#result-count').textContent = '显示 ' + matches + ' / ' + rows.length + ' 人';
  document.querySelector('#no-results').hidden = matches > 0;
  roster.querySelector('.table-wrap').scrollTop = 0;
}
tabs.forEach(tab => tab.addEventListener('click', () => {
  status = tab.dataset.status;
  filterRows();
}));
[grade, detail, search].forEach(control => control.addEventListener('input', filterRows));
document.querySelector('#reset-filter').addEventListener('click', () => {
  status = 'all';
  search.value = grade.value = detail.value = '';
  filterRows();
});
filterRows();
const table = roster.querySelector('.table-wrap');
table.scrollTop = saved.scroll || 0;
window.addEventListener('pagehide', () => {
  try {
    sessionStorage.setItem(key, JSON.stringify({
      status, query: search.value, grade: grade.value, detail: detail.value, scroll: table.scrollTop
    }));
  } catch {}
});

const remind = document.querySelector('#remind-form');
if (remind) {
  const all = remind.querySelector('#select-all');
  const checks = [...remind.querySelectorAll('.remind-check')];
  function syncChecks() {
    const n = checks.filter(box => box.checked).length;
    all.checked = n === checks.length;
    all.indeterminate = n > 0 && !all.checked;
    document.querySelector('#reminder-count').textContent = '已选 ' + n + ' 人';
    remind.querySelectorAll('button').forEach(b => b.disabled = !n);
  }
  all.addEventListener('change', () => checks.forEach(box => box.checked = all.checked));
  remind.addEventListener('change', syncChecks);
  remind.addEventListener('submit', event => {
    const n = checks.filter(box => box.checked).length;
    if (!n || (event.submitter?.id === 'send-reminders'
        && !window.confirm('确认对选中的 ' + n + ' 位未交学生执行提醒操作？'))) event.preventDefault();
  });
  syncChecks();
}
