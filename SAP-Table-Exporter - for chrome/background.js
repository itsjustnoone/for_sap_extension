chrome.action.onClicked.addListener(async (tab) => {
  if (!tab.id) return;

  try {
    // 1. حقن مكتبة SheetJS داخل الصفحة أولاً
    await chrome.scripting.executeScript({
      target: { tabId: tab.id, allFrames: true },
      files: ['xlsx.full.min.js']
    });

    // 2. تنفيذ دالة استخراج الجداول وتصديرها بصيغة .xlsx
    await chrome.scripting.executeScript({
      target: { tabId: tab.id, allFrames: true },
      func: exportAllTablesToXLSX
    });
  } catch (err) {
    console.error('Error executing script:', err);
  }
});

function exportAllTablesToXLSX() {
  if (typeof XLSX === 'undefined') {
    if (window === window.top) {
      alert('تعذر تحميل مكتبة الإكسل. تأكد من وجود ملف xlsx.full.min.js داخل مجلد الإضافة.');
    }
    return;
  }

  // البحث عن الجداول الظاهرة التي تحتوي على بيانات
  const allTables = Array.from(document.querySelectorAll('table')).filter(t => {
    if (t.offsetParent === null) return false;
    return t.querySelectorAll('tr').length > 1;
  });

  if (!allTables.length) {
    if (window === window.top) {
      alert('لم يتم العثور على أي جداول في الصفحة');
    }
    return;
  }

  // إنشاء ملف عمل Excel جديد
  const wb = XLSX.utils.book_new();
  // ضبط اتجاه الملف من اليمين لليسار (RTL) ليناسب الجداول العربية
  wb.Workbook = { Views: [{ RTL: true }] };

  let addedSheetsCount = 0;

  allTables.forEach((table, index) => {
    const rows = Array.from(table.querySelectorAll('tr'));
    const aoaData = []; // مصفوفة الصفوف والأعمدة

    rows.forEach(tr => {
      const cells = Array.from(tr.querySelectorAll('th, td'));
      if (!cells.length) return;

      const rowData = [];
      cells.forEach(cell => {
        // تجاهل عمود مربع الاختيار (Checkbox) الفارغ
        if (cell.querySelector('input[type="checkbox"]') && !cell.innerText.trim()) {
          return;
        }

        const input = cell.querySelector('input:not([type="checkbox"]), select, textarea');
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

        // تحويل الأرقام إلى قيم رقمية حقيقية في الإكسل مع الحفاظ على النصوص والأكواد التي تبدأ بصفر
        const cleanNum = val.replace(/,/g, '');
        if (cleanNum !== '' && !isNaN(cleanNum) && !/^0\d+/.test(cleanNum)) {
          rowData.push(Number(cleanNum));
        } else {
          rowData.push(val);
        }
      });

      if (rowData.some(v => v !== '')) {
        aoaData.push(rowData);
      }
    });

    if (aoaData.length > 1) {
      // تحديد اسم التابة تلقائياً
      let sheetName = `جدول_${addedSheetsCount + 1}`;
      const firstCell = String(aoaData || '');
      if (firstCell.includes('فئة الضريبة')) sheetName = 'المبيعات';
      else if (firstCell.includes('المدخلات')) sheetName = 'المدخلات';

      // تجنب تكرار أسماء الأوراق
      if (wb.SheetNames.includes(sheetName)) {
        sheetName = `${sheetName}_${addedSheetsCount + 1}`;
      }

      // تحويل البيانات إلى ورقة عمل Excel
      const ws = XLSX.utils.aoa_to_sheet(aoaData);
      
      // ضبط اتجاه الورقة من اليمين لليسار وتوسيع الأعمدة تلقائياً
      ws['!views'] = [{ rightToLeft: true }];
      ws['!cols'] = aoaData.map((_, colIdx) => {
        const maxLen = Math.max(...aoaData.map(r => String(r[colIdx] || '').length));
        return { wch: Math.max(maxLen + 5, 12) };
      });

      XLSX.utils.book_append_sheet(wb, ws, sheetName);
      addedSheetsCount++;
    }
  });

  if (addedSheetsCount === 0) {
    if (window === window.top) {
      alert('الجداول الموجودة فارغة ولا تحتوي على بيانات قابلة للاستخراج');
    }
    return;
  }

  // تحميل الملف بصيغة .xlsx حديثة مع التاريخ في اسم الملف
  const today = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `SAP_Export_${today}.xlsx`);
}
