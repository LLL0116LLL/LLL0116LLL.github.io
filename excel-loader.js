function getCellValue(sheet, addr) {
    const cell = sheet[addr];
    if (!cell || cell.v === undefined) return null;
    return cell.v;
}

function getCellValue(sheet, addr) {
    if (!sheet) return null;

    // 1. 本身有值
    if (sheet[addr] && sheet[addr].v !== undefined) {
        return sheet[addr].v;
    }

    // 2. 如果 addr 落在合并单元格里，取合并区左上角的值
    if (sheet['!merges']) {
        const target = XLSX.utils.decode_cell(addr); // {r, c}
        for (const m of sheet['!merges']) {
            if (
                target.r >= m.s.r && target.r <= m.e.r &&
                target.c >= m.s.c && target.c <= m.e.c
            ) {
                const topLeft = XLSX.utils.encode_cell({ r: m.s.r, c: m.s.c });
                if (sheet[topLeft] && sheet[topLeft].v !== undefined) {
                    return sheet[topLeft].v;
                }
            }
        }
    }

    return null;
}

      // 把 "8/15" 转成一年中的第几天（按 2025 平年 365 天）
function dayOfYear(str) {
    const [m, d] = String(str).replace(/\s/g, '').split('/').map(Number);
    const days = [0,31,59,90,120,151,181,212,243,273,304,334];
    return days[m - 1] + d;
}

// 根据起点单元格、终点单元格，重设某个 .gantt-block 的 left / width
function updateBarPosition(sheet, startAddr, endAddr, blockSelector) {
    const s = dayOfYear(getCellValue(sheet, startAddr));
    const e = dayOfYear(getCellValue(sheet, endAddr));
    if (!s || !e) return;

    const left = ((s - 1) / 365) * 100;
    const width = ((e - s + 1) / 365) * 100;

    const el = document.querySelector(blockSelector);
    if (el) {
        el.style.left = left + '%';
        el.style.width = width + '%';
    }
}
	  
	  
// ===== 工具函数 =====
window.fmtNumber = function(n) {
    return Number(n).toLocaleString('en-US');
};
window.fmtFixed = function(n, d) {
    return Number(n).toFixed(d);
};

// ===== 通用：从某个 sheet 取某单元格并写入 DOM =====
window.setCell = function(sheetName, addr, elementId, formatter) {
    const sheet = window.__excelWorkbook && window.__excelWorkbook.Sheets[sheetName];
    if (!sheet) return;

    const cell = sheet[addr];
    if (!cell || cell.v === undefined) return;

    const el = document.getElementById(elementId);
    if (!el) return;

    el.textContent = formatter ? formatter(cell.v) : cell.v;
};

// ===== 读取 Excel 并填充 =====
fetch('书.xlsx')
  .then(res => {
      if (!res.ok) throw new Error('Excel 文件读取失败: ' + res.status);
      return res.arrayBuffer();
  })
  .then(buffer => {
      const workbook = XLSX.read(buffer, { type: 'array' });
      window.__excelWorkbook = workbook;

      console.log('Sheet 列表:', workbook.SheetNames);

      // ===== 中文书籍 =====
      setCell('统计', 'C3', 'cnBooksNum');
      setCell('统计', 'D3', 'cnPagesNum', fmtNumber);
      setCell('统计', 'E3', 'cnAvgPagesNum', n => fmtFixed(n, 1));
      setCell('统计', 'F3', 'cnWordsNum', fmtNumber);
      setCell('统计', 'G3', 'cnAvgWordsNum', n => fmtFixed(n, 2));
      setCell('统计', 'H3', 'cnAvgWordsPerPageNum', n => fmtFixed(n, 1));

      // ===== 英文书籍 =====
      setCell('统计', 'C4', 'enBooksNum');
      setCell('统计', 'D4', 'enPagesNum', fmtNumber);
      setCell('统计', 'E4', 'enAvgPagesNum', n => fmtFixed(n, 1));

      // ===== 漫画 =====
      setCell('统计', 'D7', 'mnBooksMoneyNum');
	  setCell('统计', 'C7', 'mnNumberNum', fmtNumber);
      setCell('统计', 'E7', 'mnAvgPagesNum', n => fmtFixed(n, 1));

	  // ===== 刷边工艺 =====
	  setCell('统计', 'F13', 'edgeCnPattern');
	  setCell('统计', 'G13', 'edgeCnGold');
	  setCell('统计', 'H13', 'edgeCnOther');
	  setCell('统计', 'I13', 'edgeCnTopOnly');
	  setCell('统计', 'J13', 'edgeCnTotal');
	  setCell('统计', 'F14', 'edgeEnPattern');
	  setCell('统计', 'G14', 'edgeEnGold');
	  setCell('统计', 'H14', 'edgeEnOther');
	  setCell('统计', 'I14', 'edgeEnTopOnly');
	  setCell('统计', 'J14', 'edgeEnTotal');
	  setCell('统计', 'J15', 'cnedgeEnTotal');
	  
	  // ===== 真皮装帧 =====
	  setCell('统计', 'H8', 'leatherCnSheep');
	  setCell('统计', 'I8', 'leatherCnCow');
	  setCell('统计', 'J8', 'leatherCnTotal');
	  setCell('统计', 'H9', 'leatherEnSheep');
	  setCell('统计', 'I9', 'leatherEnCow');
	  setCell('统计', 'J9', 'leatherEnTotal');
	  setCell('统计', 'J10', 'leathercnenTotal');

	  // ===== 书籍购入成本 =====
	  // 中文
	  setCell('统计', 'D8', 'priceCnBooks');
	  setCell('统计', 'C8', 'priceCnTotal', fmtNumber);
	  setCell('统计', 'E8', 'priceCnAvg', n => fmtFixed(n, 1));

	  // 英文
	  setCell('统计', 'D9', 'priceEnBooks');
	  setCell('统计', 'C9', 'priceEnTotal', fmtNumber);
	  setCell('统计', 'E9', 'priceEnAvg', n => fmtFixed(n, 1));

	  // 漫画
	  setCell('统计', 'D7', 'priceMnBooks');
	  setCell('统计', 'C7', 'priceMnTotal', fmtNumber);
	  setCell('统计', 'E7', 'priceMnAvg', n => fmtFixed(n, 1));

	  // 总支出
	  setCell('统计', 'D10', 'priceAllBooks');
	  setCell('统计', 'C13', 'priceAllTotal', fmtNumber);
	  // 总平均价格 = C13 / D10
	  const totalSheet = window.__excelWorkbook && window.__excelWorkbook.Sheets['统计'];
	  if (totalSheet) {
 	     const allTotalPrice = getCellValue(totalSheet, 'C13');
  	    const allTotalBooks = getCellValue(totalSheet, 'D10');

   	   console.log('C13:', allTotalPrice, 'D10:', allTotalBooks);

   	   if (allTotalPrice !== null && allTotalBooks) {
   	       const avg = Number(allTotalPrice) / Number(allTotalBooks);
  	        const el = document.getElementById('priceAllAvg');
   	       if (el) {
   	           el.textContent = fmtFixed(avg, 1);
  	        }
  	    }
	  }
	  
	  // ===== 书房硬件建设 =====
	  const statSheet = window.__excelWorkbook.Sheets['统计'];

	  setCell('统计', 'C14', 'furnitureDesk', fmtNumber);
	  setCell('统计', 'C15', 'furnitureBookcase', fmtNumber);
	  setCell('统计', 'C16', 'furnitureLeft', fmtNumber);
	  setCell('统计', 'C17', 'furnitureTop', fmtNumber);
	  setCell('统计', 'C18', 'furnitureRoof', fmtNumber);
	  setCell('统计', 'C19', 'furnitureLight', fmtNumber);

	  setCell('统计', 'C20', 'grandTotal', fmtNumber);
	  setCell('统计', 'C13', 'grandBookCost', fmtNumber);
	  // 硬件投入 = C14:C19 求和
	  if (statSheet) {
  	    const addrs = ['C14', 'C15', 'C16', 'C17', 'C18', 'C19'];
  	    const sum = addrs.reduce((acc, addr) => {
  	       const cell = statSheet[addr];
  	        const val = cell && cell.v !== undefined ? Number(cell.v) : 0;
   	       return acc + val;
 	     }, 0);

  	    const hwEl = document.getElementById('grandHardwareCost');
  	    if (hwEl) {
  	        hwEl.textContent = fmtNumber(sum);
  	    } else {
  	        console.warn('未找到 id=grandHardwareCost 的元素');
  	    }

   	   console.log('硬件合计:', sum);
	  }
	  
	  // ===== 阅读记录：2025~2026 总汇总 =====
      const readSheet = window.__excelWorkbook && window.__excelWorkbook.Sheets['读书记录'];
      if (readSheet) {
          const totalBooks = getCellValue(readSheet, 'E2');  // 12
          const totalWords = getCellValue(readSheet, 'I2');  // 487.8
          const totalPages = getCellValue(readSheet, 'M2');  // 7105

          const setTxt = (id, val) => {
              const el = document.getElementById(id);
              if (el && val !== null) el.textContent = val;
          };

          setTxt('readTotalBooks', totalBooks);
          setTxt('readTotalWords', totalWords);
          setTxt('readTotalPages', totalPages);

          if (totalPages !== null) setTxt('readAvgPages', fmtFixed(Number(totalPages) / 504, 2));
          if (totalWords !== null) setTxt('readAvgWordsSub', fmtFixed(Number(totalWords) / 504, 2));
      }
	  
	  // ===== 阅读记录：2025 年度统计 =====
      if (readSheet) {
          const y25Pages = getCellValue(readSheet, 'D12');
          const y25Words = getCellValue(readSheet, 'E12');
          const y25Books = getCellValue(readSheet, 'B12');
          const y25AvgPages = getCellValue(readSheet, 'D13');
          const y25AvgWords = getCellValue(readSheet, 'E13');

          console.log('2025:', y25Pages, y25Words, y25Books, y25AvgPages, y25AvgWords);

          const setTxt25 = (id, val, fixed) => {
              const el = document.getElementById(id);
              if (!el || val === null || val === undefined) return;
              const num = Number(val);
              el.textContent = isNaN(num) ? val : (fixed !== undefined ? num.toFixed(fixed) : num);
          };

          setTxt25('read25Pages', y25Pages, 0);
          setTxt25('read25Words', y25Words, 1);
          setTxt25('read25Books', y25Books, 0);
          setTxt25('read25AvgPages', y25AvgPages, 2);
          setTxt25('read25AvgWords', y25AvgWords, 2);
      }
	  
	  // ===== 2025 甘特图书名/页数/字数/日期 =====

      setCell('读书记录', 'B6', 'g25book1Name');
      setCell('读书记录', 'D6', 'g25book1Pages');
      setCell('读书记录', 'E6', 'g25book1Words');
      setCell('读书记录', 'F6', 'g25book1Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H6', 'g25book1Date2', v => String(v).replace(/\s/g, ''));
	  
	  
	  
      console.log('Excel 数据已更新');
  })
  .catch(err => {
      console.error(err);
  });