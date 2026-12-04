chrome.action.onClicked.addListener((tab) => {
  if (!tab.id) return;

  chrome.scripting.executeScript({
    target: { tabId: tab.id, allFrames: true },
    func: extractSapTable
  });
});

function extractSapTable() {
  const tables = Array.from(document.querySelectorAll('table'));
  const table = tables.find(t => t.id && t.id.includes('_table-listUl')) 
             || tables.find(t => t.querySelectorAll('tr').length > 1) 
             || tables[0];

  if (!table) {
    if (window === window.top) {
      alert('لم يتم العثور على أي جدول في الصفحة');
    }
    return;
  }

  const rows = Array.from(table.querySelectorAll('tr'));
  const csvRows = [];

  rows.forEach(tr => {
    const cells = Array.from(tr.querySelectorAll('th, td'));
    if (!cells.length) return;

    const rowData = cells.map(cell => {
      const input = cell.querySelector('input, select, textarea');
      let val = '';

      if (input) {
        if (input.tagName === 'SELECT' && input.selectedIndex >= 0) {
          val = input.options[input.selectedIndex].text || input.value;
        } else {
          val = input.value;
        }
      } else {
        val = cell.innerText || cell.textContent || '';
      }

      val = String(val).replace(/\s+/g, ' ').trim();
      return `"${val.replace(/"/g, '""')}"`;
    });

    const hasRealData = rowData.some(v => v !== '""');
    if (hasRealData) {
      csvRows.push(rowData.join(','));
    }
  });

  if (!csvRows.length) {
    if (window === window.top) {
      alert('الجدول فارغ أو لا يحتوي على بيانات قابلة للاستخراج');
    }
    return;
  }

  const bom = '\uFEFF';
  const blob = new Blob([bom + csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'sap_table_export.csv';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
