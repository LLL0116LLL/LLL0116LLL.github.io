function getCellValue(sheet, addr) {
    const cell = sheet[addr];
    if (!cell || cell.v === undefined) return null;
    return cell.v;
}

window.fmtFixed2 = function(n) {
    return Number(n).toFixed(1);
};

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
	  //==========1.书架总览=============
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
	
      //==============4.阅读记录================	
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
	  
	  // ===== 甘特图：根据日期重新计算 left / width =====
      const dayOfYear = (str) => {
          if (!str) return 0;
          const [m, d] = String(str).replace(/\s/g, '').split('/').map(Number);
          const daysInMonth = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
          return daysInMonth[m - 1] + d;
      };

      const updateBarPosition = (sheet, startAddr, endAddr, blockSelector) => {
          const sText = getCellValue(sheet, startAddr);
          const eText = getCellValue(sheet, endAddr);
          if (!sText || !eText) return;

          const s = dayOfYear(sText);
          const e = dayOfYear(eText);
          if (!s || !e || e < s) return;

          const left = ((s - 1) / 365) * 100;
          const width = ((e - s + 1) / 365) * 100;

          const el = document.querySelector(blockSelector);
          if (el) {
              el.style.left = left + '%';
              el.style.width = width + '%';
          }
      };

      if (readSheet) {
          // 2025 年度
          updateBarPosition(readSheet, 'F6', 'H6', '#g25bar1');
          updateBarPosition(readSheet, 'F7', 'H7', '#g25bar2');
          updateBarPosition(readSheet, 'F8', 'H8', '#g25bar3');
          updateBarPosition(readSheet, 'F9', 'H9', '#g25bar4a');
          updateBarPosition(readSheet, 'F10', 'H10', '#g25bar4b');
          updateBarPosition(readSheet, 'F11', 'H11', '#g25bar5');
      }
      setCell('读书记录', 'B6', 'g25book1Name');
      setCell('读书记录', 'D6', 'g25book1Pages');
      setCell('读书记录', 'E6', 'g25book1Words');
      setCell('读书记录', 'F6', 'g25book1Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H6', 'g25book1Date2', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B7', 'g25book2Name');
      setCell('读书记录', 'D7', 'g25book2Pages');
      setCell('读书记录', 'E7', 'g25book2Words');
      setCell('读书记录', 'F7', 'g25book2Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H7', 'g25book2Date2', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B8', 'g25book3Name');
      setCell('读书记录', 'D8', 'g25book3Pages');
      setCell('读书记录', 'E8', 'g25book3Words');
      setCell('读书记录', 'F8', 'g25book3Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H8', 'g25book3Date2', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B9', 'g25book4Name');
      setCell('读书记录', 'D9', 'g25book4Pages');
      setCell('读书记录', 'E9', 'g25book4Words');
      setCell('读书记录', 'F9', 'g25book4Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H9', 'g25book4Date2', v => String(v).replace(/\s/g, ''));
	  setCell('读书记录', 'F10', 'g25book4Date3', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H10', 'g25book4Date4', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B11', 'g25book5Name');
      setCell('读书记录', 'D11', 'g25book5Pages');
      setCell('读书记录', 'E11', 'g25book5Words');
      setCell('读书记录', 'F11', 'g25book5Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H11', 'g25book5Date2', v => String(v).replace(/\s/g, ''));
	  
	  // ===== 阅读记录：2026 年度统计 =====
      if (readSheet) {
          const y26Pages = getCellValue(readSheet, 'D26');
          const y26Words = getCellValue(readSheet, 'E26');
          const y26Books = getCellValue(readSheet, 'B26');
          const y26AvgPages = getCellValue(readSheet, 'D27');
          const y26AvgWords = getCellValue(readSheet, 'E27');

          console.log('2026:', y26Pages, y26Words, y26Books, y26AvgPages, y26AvgWords);

          const setTxt26 = (id, val, fixed) => {
              const el = document.getElementById(id);
              if (!el || val === null || val === undefined) return;
              const num = Number(val);
              el.textContent = isNaN(num) ? val : (fixed !== undefined ? num.toFixed(fixed) : num);
          };

          setTxt26('read26Pages', y26Pages, 0);
          setTxt26('read26Words', y26Words, 1);
          setTxt26('read26Books', y26Books, 0);
          setTxt26('read26AvgPages', y26AvgPages, 2);
          setTxt26('read26AvgWords', y26AvgWords, 2);
      }
	  
	  if (readSheet) {
          // 2026 年度
          updateBarPosition(readSheet, 'F17', 'H17', '#g26bar1');
          updateBarPosition(readSheet, 'F18', 'H18', '#g26bar2');
          updateBarPosition(readSheet, 'F19', 'H19', '#g26bar3');
          updateBarPosition(readSheet, 'F20', 'H20', '#g26bar4a');
          updateBarPosition(readSheet, 'F21', 'H21', '#g26bar4b');
		  updateBarPosition(readSheet, 'F22', 'H22', '#g26bar5a');
          updateBarPosition(readSheet, 'F23', 'H23', '#g26bar5b');
          updateBarPosition(readSheet, 'F24', 'H24', '#g26bar6');
		  updateBarPosition(readSheet, 'F25', 'H25', '#g26bar6');
      }
      setCell('读书记录', 'B17', 'g26book1Name');
      setCell('读书记录', 'D17', 'g26book1Pages');
      setCell('读书记录', 'E17', 'g26book1Words');
      setCell('读书记录', 'F17', 'g26book1Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H17', 'g26book1Date2', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B18', 'g26book2Name');
      setCell('读书记录', 'D18', 'g26book2Pages');
      setCell('读书记录', 'E18', 'g26book2Words');
      setCell('读书记录', 'F18', 'g26book2Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H18', 'g26book2Date2', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B19', 'g26book3Name');
      setCell('读书记录', 'D19', 'g26book3Pages');
      setCell('读书记录', 'E19', 'g26book3Words');
      setCell('读书记录', 'F19', 'g26book3Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H19', 'g26book3Date2', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B20', 'g26book4Name');
      setCell('读书记录', 'D20', 'g26book4Pages');
      setCell('读书记录', 'E20', 'g26book4Words');
      setCell('读书记录', 'F20', 'g26book4Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H20', 'g26book4Date2', v => String(v).replace(/\s/g, ''));
	  setCell('读书记录', 'F21', 'g26book4Date3', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H21', 'g26book4Date4', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B22', 'g26book5Name');
      setCell('读书记录', 'D22', 'g26book5Pages');
      setCell('读书记录', 'E22', 'g26book5Words');
      setCell('读书记录', 'F22', 'g26book5Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H22', 'g26book5Date2', v => String(v).replace(/\s/g, ''));
	  setCell('读书记录', 'F23', 'g26book5Date3', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H23', 'g26book5Date4', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B24', 'g26book6Name');
      setCell('读书记录', 'D24', 'g26book6Pages');
      setCell('读书记录', 'E24', 'g26book6Words');
      setCell('读书记录', 'F24', 'g26book6Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H24', 'g26book6Date2', v => String(v).replace(/\s/g, ''));
	  
	  setCell('读书记录', 'B25', 'g26book7Name');
      setCell('读书记录', 'D25', 'g26book7Pages');
      setCell('读书记录', 'E25', 'g26book7Words');
      setCell('读书记录', 'F25', 'g26book7Date1', v => String(v).replace(/\s/g, ''));
      setCell('读书记录', 'H25', 'g26book7Date2', v => String(v).replace(/\s/g, ''));
	  
	  //================3.分类明细=================
	  // ===== 奇幻/英文/漫画 全盘统计 =====
      // 中文总计
      setCell('奇幻&英文版&漫画', 'C1', 'fanCnBooks');
      setCell('奇幻&英文版&漫画', 'E1', 'fanCnPages', fmtNumber);
      setCell('奇幻&英文版&漫画', 'G1', 'fanCnWords', n => fmtFixed(n, 2));
      setCell('奇幻&英文版&漫画', 'K1', 'fanCnEdge');
      setCell('奇幻&英文版&漫画', 'I1', 'fanCnLeather');
      setCell('奇幻&英文版&漫画', 'Q1', 'fanCnEdgePattern');
      setCell('奇幻&英文版&漫画', 'S1', 'fanCnEdgeGold');
      setCell('奇幻&英文版&漫画', 'U1', 'fanCnEdgeOther');
      setCell('奇幻&英文版&漫画', 'W1', 'fanCnEdgeTopOnly');
      setCell('奇幻&英文版&漫画', 'M1', 'fanCnSheep');
      setCell('奇幻&英文版&漫画', 'O1', 'fanCnCow');

      // 英文总计
      setCell('奇幻&英文版&漫画', 'C2', 'fanEnBooks');
      setCell('奇幻&英文版&漫画', 'E2', 'fanEnPages', fmtNumber);
      setCell('奇幻&英文版&漫画', 'G2', 'fanEnWords', n => fmtFixed(n, 2));
      setCell('奇幻&英文版&漫画', 'K2', 'fanEnEdge');
      setCell('奇幻&英文版&漫画', 'I2', 'fanEnLeather');
      setCell('奇幻&英文版&漫画', 'Q2', 'fanEnEdgePattern');
      setCell('奇幻&英文版&漫画', 'S2', 'fanEnEdgeGold');
      setCell('奇幻&英文版&漫画', 'U2', 'fanEnEdgeOther');
      setCell('奇幻&英文版&漫画', 'W2', 'fanEnEdgeTopOnly');
      setCell('奇幻&英文版&漫画', 'M2', 'fanEnSheep');
      setCell('奇幻&英文版&漫画', 'O2', 'fanEnCow');
	  
	  
      console.log('Excel 数据已更新');
  })
  .catch(err => {
      console.error(err);
  });