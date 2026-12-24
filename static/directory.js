for (const panel of document.querySelectorAll('[data-directory]')) {
  const search = panel.querySelector('input');
  const filters = Array.from(panel.querySelectorAll('select'));
  const rows = Array.from(panel.querySelectorAll('tbody tr'), row => ({
    row, text: row.textContent.toLowerCase(), tags: row.dataset.tags.split(' ')
  }));
  function update() {
    let found = 0;
    const query = search.value.trim().toLowerCase();
    for (const {row, text, tags} of rows) {
      row.hidden = !text.includes(query) || filters.some(f => f.value && !tags.includes(f.value));
      if (!row.hidden) found++;
    }
    panel.querySelector('[role="status"]').textContent = found + ' / ' + rows.length + ' 条';
    panel.querySelector('.empty').hidden = found !== 0;
  }
  panel.addEventListener('input', update);
  panel.addEventListener('change', update);
  update();
}
