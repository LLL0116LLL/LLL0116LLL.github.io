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
	  
	  // ===== 4.阅读记录：2025 年度统计 =====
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
		  updateBarPosition(readSheet, 'F25', 'H25', '#g26bar7');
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
	  // ===== 3.1奇幻/英文/漫画 全盘统计 =====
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
	  
	  // ===== 指环王 =====
		const FAN = '奇幻&英文版&漫画';

		// 中文书目
		setCell(FAN, 'A9', 'ringCnBook1'); setCell(FAN, 'B9', 'ringCnPages1');
		setCell(FAN, 'A10', 'ringCnBook2'); setCell(FAN, 'B10', 'ringCnPages2');
		setCell(FAN, 'A11', 'ringCnBook3'); setCell(FAN, 'B11', 'ringCnPages3');
		setCell(FAN, 'A12', 'ringCnBook4'); setCell(FAN, 'B12', 'ringCnPages4');
		setCell(FAN, 'A13', 'ringCnBook5'); setCell(FAN, 'B13', 'ringCnPages5');
		setCell(FAN, 'A14', 'ringCnBook6'); setCell(FAN, 'B14', 'ringCnPages6');
		setCell(FAN, 'A15', 'ringCnBook7'); setCell(FAN, 'B15', 'ringCnPages7');
		setCell(FAN, 'A16', 'ringCnBook8'); setCell(FAN, 'B16', 'ringCnPages8');
		setCell(FAN, 'A17', 'ringCnBook9'); setCell(FAN, 'B17', 'ringCnPages9');
		setCell(FAN, 'A18', 'ringCnBook10'); setCell(FAN, 'B18', 'ringCnPages10');
		setCell(FAN, 'A19', 'ringCnBook11'); setCell(FAN, 'B19', 'ringCnPages11');
		setCell(FAN, 'A20', 'ringCnBook12'); setCell(FAN, 'B20', 'ringCnPages12');
		setCell(FAN, 'A21', 'ringCnBook13'); setCell(FAN, 'B21', 'ringCnPages13');
		setCell(FAN, 'A22', 'ringCnBook14'); setCell(FAN, 'B22', 'ringCnPages14');
		setCell(FAN, 'A23', 'ringCnBook15'); setCell(FAN, 'B23', 'ringCnPages15');
		setCell(FAN, 'A24', 'ringCnBook16'); setCell(FAN, 'B24', 'ringCnPages16');
		setCell(FAN, 'A25', 'ringCnBook17'); setCell(FAN, 'B25', 'ringCnPages17');
		setCell(FAN, 'A26', 'ringCnBook18'); setCell(FAN, 'B26', 'ringCnPages18');

		// 字数（合并单元格，只读首格）
		setCell(FAN, 'C9', 'ringCnWords1');
		setCell(FAN, 'C16', 'ringCnWords2');
		setCell(FAN, 'C19', 'ringCnWords3');
		setCell(FAN, 'C20', 'ringCnWords4');
		setCell(FAN, 'C21', 'ringCnWords5');
		setCell(FAN, 'C22', 'ringCnWords6');
		setCell(FAN, 'C23', 'ringCnWords7');
		setCell(FAN, 'C24', 'ringCnWords8');
		setCell(FAN, 'C25', 'ringCnWords9');
		setCell(FAN, 'C26', 'ringCnWords10');

		// 英文书目
		setCell(FAN, 'D9', 'ringEnBook1'); setCell(FAN, 'E9', 'ringEnPages1');
		setCell(FAN, 'D10', 'ringEnBook2'); setCell(FAN, 'E10', 'ringEnPages2');
		setCell(FAN, 'D11', 'ringEnBook3'); setCell(FAN, 'E11', 'ringEnPages3');
		setCell(FAN, 'D12', 'ringEnBook4'); setCell(FAN, 'E12', 'ringEnPages4');

		// 汇总统计
		setCell(FAN, 'A5', 'ringCnTotalBooks');
		setCell(FAN, 'B5', 'ringCnTotalPages', fmtNumber);
		setCell(FAN, 'C5', 'ringCnTotalWords');
		setCell(FAN, 'B6', 'ringCnLeather');
		setCell(FAN, 'B7', 'ringCnEdge');
		setCell(FAN, 'D5', 'ringEnTotalBooks');
		setCell(FAN, 'E5', 'ringEnTotalPages', fmtNumber);
		setCell(FAN, 'E6', 'ringEnLeather');
		setCell(FAN, 'E7', 'ringEnEdge');
		
		// ===== 冰与火之歌 =====
		const ICE = '奇幻&英文版&漫画';

		// 中文书目
		setCell(ICE, 'F10', 'iceCnBook1'); setCell(ICE, 'G10', 'iceCnPages1'); setCell(ICE, 'H10', 'iceCnWords1');
		setCell(ICE, 'F11', 'iceCnBook2'); setCell(ICE, 'G11', 'iceCnPages2'); setCell(ICE, 'H11', 'iceCnWords2');
		setCell(ICE, 'F12', 'iceCnBook3'); setCell(ICE, 'G12', 'iceCnPages3'); setCell(ICE, 'H12', 'iceCnWords3');
		setCell(ICE, 'F13', 'iceCnBook4'); setCell(ICE, 'G13', 'iceCnPages4'); setCell(ICE, 'H13', 'iceCnWords4');
		setCell(ICE, 'F14', 'iceCnBook5'); setCell(ICE, 'G14', 'iceCnPages5'); setCell(ICE, 'H14', 'iceCnWords5');
		setCell(ICE, 'F15', 'iceCnBook6'); setCell(ICE, 'G15', 'iceCnPages6'); setCell(ICE, 'H15', 'iceCnWords6');
		setCell(ICE, 'F16', 'iceCnBook7'); setCell(ICE, 'G16', 'iceCnPages7'); setCell(ICE, 'H16', 'iceCnWords7');
		setCell(ICE, 'F17', 'iceCnBook8'); setCell(ICE, 'G17', 'iceCnPages8'); setCell(ICE, 'H17', 'iceCnWords8');
		setCell(ICE, 'F18', 'iceCnBook9'); setCell(ICE, 'G18', 'iceCnPages9'); setCell(ICE, 'H18', 'iceCnWords9');
		setCell(ICE, 'F19', 'iceCnBook10'); setCell(ICE, 'G19', 'iceCnPages10'); setCell(ICE, 'H19', 'iceCnWords10');
		setCell(ICE, 'F20', 'iceCnBook11'); setCell(ICE, 'G20', 'iceCnPages11'); setCell(ICE, 'H20', 'iceCnWords11');
		setCell(ICE, 'F21', 'iceCnBook12'); setCell(ICE, 'G21', 'iceCnPages12'); setCell(ICE, 'H21', 'iceCnWords12');
		setCell(ICE, 'F22', 'iceCnBook13'); setCell(ICE, 'G22', 'iceCnPages13'); setCell(ICE, 'H22', 'iceCnWords13');
		setCell(ICE, 'F23', 'iceCnBook14'); setCell(ICE, 'G23', 'iceCnPages14'); setCell(ICE, 'H23', 'iceCnWords14');
		setCell(ICE, 'F24', 'iceCnBook15'); setCell(ICE, 'G24', 'iceCnPages15'); setCell(ICE, 'H24', 'iceCnWords15');
		setCell(ICE, 'F25', 'iceCnBook16'); setCell(ICE, 'G25', 'iceCnPages16'); setCell(ICE, 'H25', 'iceCnWords16');
		setCell(ICE, 'F26', 'iceCnBook17'); setCell(ICE, 'G26', 'iceCnPages17'); setCell(ICE, 'H26', 'iceCnWords17');
		setCell(ICE, 'F27', 'iceCnBook18'); setCell(ICE, 'G27', 'iceCnPages18'); setCell(ICE, 'H27', 'iceCnWords18');
		setCell(ICE, 'F28', 'iceCnBook19'); setCell(ICE, 'G28', 'iceCnPages19'); setCell(ICE, 'H28', 'iceCnWords19');
		setCell(ICE, 'F29', 'iceCnBook20'); setCell(ICE, 'G29', 'iceCnPages20'); setCell(ICE, 'H29', 'iceCnWords20');
		setCell(ICE, 'F30', 'iceCnBook21'); setCell(ICE, 'G30', 'iceCnPages21'); setCell(ICE, 'H30', 'iceCnWords21');
		setCell(ICE, 'F31', 'iceCnBook22'); setCell(ICE, 'G31', 'iceCnPages22'); setCell(ICE, 'H31', 'iceCnWords22');

		// 英文书目
		setCell(ICE, 'I9', 'iceEnBook1'); setCell(ICE, 'J9', 'iceEnPages1');
		setCell(ICE, 'I10', 'iceEnBook2'); setCell(ICE, 'J10', 'iceEnPages2');
		setCell(ICE, 'I11', 'iceEnBook3'); setCell(ICE, 'J11', 'iceEnPages3');
		setCell(ICE, 'I12', 'iceEnBook4'); setCell(ICE, 'J12', 'iceEnPages4');
		setCell(ICE, 'I15', 'iceEnBook5'); setCell(ICE, 'J15', 'iceEnPages5');
		setCell(ICE, 'I18', 'iceEnBook6'); setCell(ICE, 'J18', 'iceEnPages6');
		setCell(ICE, 'I21', 'iceEnBook7'); setCell(ICE, 'J21', 'iceEnPages7');
		setCell(ICE, 'I24', 'iceEnBook8'); setCell(ICE, 'J24', 'iceEnPages8');

		// 汇总统计
		setCell(ICE, 'F5', 'iceCnTotalBooks');
		setCell(ICE, 'G5', 'iceCnTotalPages', fmtNumber);
		setCell(ICE, 'H5', 'iceCnTotalWords');
		setCell(ICE, 'G6', 'iceCnLeather');
		setCell(ICE, 'G7', 'iceCnEdge');
		setCell(ICE, 'I5', 'iceEnTotalBooks');
		setCell(ICE, 'J5', 'iceEnTotalPages', fmtNumber);
		setCell(ICE, 'J6', 'iceEnLeather');
		setCell(ICE, 'J7', 'iceEnEdge');

		// ===== 哈利波特 =====
		const HP = '奇幻&英文版&漫画';

		// 中文书目
		setCell(HP, 'K9', 'hpCnBook1'); setCell(HP, 'L9', 'hpCnPages1'); setCell(HP, 'M9', 'hpCnWords1');
		setCell(HP, 'K10', 'hpCnBook2'); setCell(HP, 'L10', 'hpCnPages2'); setCell(HP, 'M10', 'hpCnWords2');
		setCell(HP, 'K11', 'hpCnBook3'); setCell(HP, 'L11', 'hpCnPages3'); setCell(HP, 'M11', 'hpCnWords3');
		setCell(HP, 'K12', 'hpCnBook4'); setCell(HP, 'L12', 'hpCnPages4'); setCell(HP, 'M12', 'hpCnWords4');
		setCell(HP, 'K13', 'hpCnBook5'); setCell(HP, 'L13', 'hpCnPages5'); setCell(HP, 'M13', 'hpCnWords5');
		setCell(HP, 'K14', 'hpCnBook6'); setCell(HP, 'L14', 'hpCnPages6'); setCell(HP, 'M14', 'hpCnWords6');
		setCell(HP, 'K15', 'hpCnBook7'); setCell(HP, 'L15', 'hpCnPages7'); setCell(HP, 'M15', 'hpCnWords7');

		// 英文书目
		setCell(HP, 'N9', 'hpEnBook1'); setCell(HP, 'O9', 'hpEnPages1');
		setCell(HP, 'N10', 'hpEnBook2'); setCell(HP, 'O10', 'hpEnPages2');
		setCell(HP, 'N11', 'hpEnBook3'); setCell(HP, 'O11', 'hpEnPages3');
		setCell(HP, 'N12', 'hpEnBook4'); setCell(HP, 'O12', 'hpEnPages4');
		setCell(HP, 'N13', 'hpEnBook5'); setCell(HP, 'O13', 'hpEnPages5');
		setCell(HP, 'N14', 'hpEnBook6'); setCell(HP, 'O14', 'hpEnPages6');
		setCell(HP, 'N15', 'hpEnBook7'); setCell(HP, 'O15', 'hpEnPages7');

		// 汇总统计
		setCell(HP, 'K5', 'hpCnTotalBooks');
		setCell(HP, 'L5', 'hpCnTotalPages', fmtNumber);
		setCell(HP, 'M5', 'hpCnTotalWords');
		setCell(HP, 'L6', 'hpCnLeather');
		setCell(HP, 'L7', 'hpCnEdge');
		setCell(HP, 'N5', 'hpEnTotalBooks');
		setCell(HP, 'O5', 'hpEnTotalPages', fmtNumber);
		setCell(HP, 'O6', 'hpEnLeather');
		setCell(HP, 'O7', 'hpEnEdge');
		
		// ===== 英文（其他经典） =====
		setCell(FAN, 'S9', 'otherEnBook1'); setCell(FAN, 'T9', 'otherEnPages1');
		setCell(FAN, 'S10', 'otherEnBook2'); setCell(FAN, 'T10', 'otherEnPages2');
		setCell(FAN, 'S11', 'otherEnBook3'); setCell(FAN, 'T11', 'otherEnPages3');
		setCell(FAN, 'S12', 'otherEnBook4'); setCell(FAN, 'T12', 'otherEnPages4');
		setCell(FAN, 'S13', 'otherEnBook5'); setCell(FAN, 'T13', 'otherEnPages5');
		setCell(FAN, 'S14', 'otherEnBook6');
		setCell(FAN, 'T14', 'otherEnPages6');
		setCell(FAN, 'T15', 'otherEnPages7');
		setCell(FAN, 'T16', 'otherEnPages8');
		setCell(FAN, 'T17', 'otherEnPages9');
		setCell(FAN, 'S18', 'otherEnBook7'); setCell(FAN, 'T18', 'otherEnPages10');

		setCell(FAN, 'S5', 'otherEnTotalBooks');
		setCell(FAN, 'T5', 'otherEnTotalPages', fmtNumber);
		setCell(FAN, 'T6', 'otherEnLeather');
		setCell(FAN, 'T7', 'otherEnEdge');
		
		// ===== 漫画 =====
		setCell(FAN, 'P6', 'comicBook1');
		setCell(FAN, 'Q6', 'comicBooks1');
		setCell(FAN, 'R6', 'comicPrice1', fmtNumber);

		setCell(FAN, 'P7', 'comicBook2');
		setCell(FAN, 'Q7', 'comicBooks2');
		setCell(FAN, 'R7', 'comicPrice2', fmtNumber);

		setCell('统计', 'D7', 'comicTotalBooks');
		setCell('统计', 'C7', 'comicTotalPrice', fmtNumber);

		// ===== 3.2作家系列 全盘统计 =====
		const WRITER = '作家系列';

		setCell(WRITER, 'D1', 'writerTotalBooks');
		setCell(WRITER, 'F1', 'writerTotalPages', fmtNumber);
		setCell(WRITER, 'H1', 'writerTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'L1', 'writerEdge');
		setCell(WRITER, 'R1', 'writerEdgePattern');
		setCell(WRITER, 'T1', 'writerEdgeGold');
		setCell(WRITER, 'V1', 'writerEdgeOther');
		setCell(WRITER, 'X1', 'writerEdgeTopOnly');
		setCell(WRITER, 'J1', 'writerLeather');
		setCell(WRITER, 'N1', 'writerSheep');
		setCell(WRITER, 'P1', 'writerCow');
		
		// ===== 陀思妥耶夫斯基 =====
		setCell(WRITER, 'A8', 'dostSeries1');
		setCell(WRITER, 'B8', 'dostBook1'); setCell(WRITER, 'C8', 'dostPages1');
		setCell(WRITER, 'B9', 'dostBook2'); setCell(WRITER, 'C9', 'dostPages2');
		setCell(WRITER, 'B10', 'dostBook3'); setCell(WRITER, 'C10', 'dostPages3');
		setCell(WRITER, 'B11', 'dostBook4'); setCell(WRITER, 'C11', 'dostPages4');
		setCell(WRITER, 'B12', 'dostBook5'); setCell(WRITER, 'C12', 'dostPages5');
		setCell(WRITER, 'B13', 'dostBook6'); setCell(WRITER, 'C13', 'dostPages6');
		setCell(WRITER, 'B14', 'dostBook7'); setCell(WRITER, 'C14', 'dostPages7');
		setCell(WRITER, 'B15', 'dostBook8'); setCell(WRITER, 'C15', 'dostPages8');
		setCell(WRITER, 'D8', 'dostWords1');

		setCell(WRITER, 'A8', 'dostSeries2');
		setCell(WRITER, 'B16', 'dostBook9'); setCell(WRITER, 'C16', 'dostPages9'); setCell(WRITER, 'D16', 'dostWords2');
		setCell(WRITER, 'A17', 'dostSeries3');
		setCell(WRITER, 'B17', 'dostBook10'); setCell(WRITER, 'C17', 'dostPages10'); setCell(WRITER, 'D17', 'dostWords3');

		setCell(WRITER, 'A4', 'dostTotalBooks');
		setCell(WRITER, 'C4', 'dostTotalPages', fmtNumber);
		setCell(WRITER, 'D4', 'dostTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'B5', 'dostLeather');
		setCell(WRITER, 'B6', 'dostEdge');
		
		// ===== 屠格涅夫 =====
		setCell(WRITER, 'E8', 'turSeries1');
		setCell(WRITER, 'F8', 'turBook1'); setCell(WRITER, 'G8', 'turPages1');
		setCell(WRITER, 'F9', 'turBook2'); setCell(WRITER, 'G9', 'turPages2');
		setCell(WRITER, 'F10', 'turBook3'); setCell(WRITER, 'G10', 'turPages3');
		setCell(WRITER, 'F11', 'turBook4'); setCell(WRITER, 'G11', 'turPages4');
		setCell(WRITER, 'F12', 'turBook5'); setCell(WRITER, 'G12', 'turPages5');
		setCell(WRITER, 'F13', 'turBook6'); setCell(WRITER, 'G13', 'turPages6');
		setCell(WRITER, 'F14', 'turBook7'); setCell(WRITER, 'G14', 'turPages7');
		setCell(WRITER, 'H8', 'turWords1');

		setCell(WRITER, 'E15', 'turSeries2');
		setCell(WRITER, 'F15', 'turBook8'); setCell(WRITER, 'G15', 'turPages8'); setCell(WRITER, 'H15', 'turWords2');

		setCell(WRITER, 'E4', 'turTotalBooks');
		setCell(WRITER, 'G4', 'turTotalPages', fmtNumber);
		setCell(WRITER, 'H4', 'turTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'F5', 'turLeather');
		setCell(WRITER, 'F6', 'turEdge');

		// ===== 普希金 =====
		setCell(WRITER, 'I8', 'pushSeries1');
		setCell(WRITER, 'J8', 'pushBook1'); setCell(WRITER, 'K8', 'pushPages1');
		setCell(WRITER, 'J9', 'pushBook2'); setCell(WRITER, 'K9', 'pushPages2');
		setCell(WRITER, 'J10', 'pushBook3'); setCell(WRITER, 'K10', 'pushPages3');
		setCell(WRITER, 'J11', 'pushBook4'); setCell(WRITER, 'K11', 'pushPages4');
		setCell(WRITER, 'J12', 'pushBook5'); setCell(WRITER, 'K12', 'pushPages5');
		setCell(WRITER, 'J13', 'pushBook6'); setCell(WRITER, 'K13', 'pushPages6');
		setCell(WRITER, 'J14', 'pushBook7'); setCell(WRITER, 'K14', 'pushPages7');
		setCell(WRITER, 'J15', 'pushBook8'); setCell(WRITER, 'K15', 'pushPages8');
		setCell(WRITER, 'J16', 'pushBook9'); setCell(WRITER, 'K16', 'pushPages9');
		setCell(WRITER, 'J17', 'pushBook10'); setCell(WRITER, 'K17', 'pushPages10');
		setCell(WRITER, 'J18', 'pushBook11'); setCell(WRITER, 'K18', 'pushPages11');
		setCell(WRITER, 'J19', 'pushBook12'); setCell(WRITER, 'K19', 'pushPages12');
		setCell(WRITER, 'L8', 'pushWords1');

		setCell(WRITER, 'I4', 'pushTotalBooks');
		setCell(WRITER, 'K4', 'pushTotalPages', fmtNumber);
		setCell(WRITER, 'L4', 'pushTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'J5', 'pushLeather');
		setCell(WRITER, 'J6', 'pushEdge');

		// ===== 契诃夫 =====
		setCell(WRITER, 'M8', 'cheSeries1');
		setCell(WRITER, 'N8', 'cheBook1'); setCell(WRITER, 'O8', 'chePages1');
		setCell(WRITER, 'N9', 'cheBook2'); setCell(WRITER, 'O9', 'chePages2');
		setCell(WRITER, 'N10', 'cheBook3'); setCell(WRITER, 'O10', 'chePages3');
		setCell(WRITER, 'N11', 'cheBook4'); setCell(WRITER, 'O11', 'chePages4');
		setCell(WRITER, 'N12', 'cheBook5'); setCell(WRITER, 'O12', 'chePages5');
		setCell(WRITER, 'N13', 'cheBook6'); setCell(WRITER, 'O13', 'chePages6');
		setCell(WRITER, 'N14', 'cheBook7'); setCell(WRITER, 'O14', 'chePages7');
		setCell(WRITER, 'N15', 'cheBook8'); setCell(WRITER, 'O15', 'chePages8');
		setCell(WRITER, 'P8', 'cheWords1');

		setCell(WRITER, 'M16', 'cheSeries2');
		setCell(WRITER, 'N16', 'cheBook9'); setCell(WRITER, 'O16', 'chePages9');
		setCell(WRITER, 'N17', 'cheBook10'); setCell(WRITER, 'O17', 'chePages10');
		setCell(WRITER, 'N18', 'cheBook11'); setCell(WRITER, 'O18', 'chePages11');
		setCell(WRITER, 'N19', 'cheBook12'); setCell(WRITER, 'O19', 'chePages12');
		setCell(WRITER, 'P16', 'cheWords2');

		setCell(WRITER, 'M20', 'cheSeries3');
		setCell(WRITER, 'N20', 'cheBook13'); setCell(WRITER, 'O20', 'chePages13'); setCell(WRITER, 'P20', 'cheWords3');

		setCell(WRITER, 'M4', 'cheTotalBooks');
		setCell(WRITER, 'O4', 'cheTotalPages', fmtNumber);
		setCell(WRITER, 'P4', 'cheTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'N5', 'cheLeather');
		setCell(WRITER, 'N6', 'cheEdge');

		// ===== 莫泊桑 + 爱伦坡 + 欧亨利 =====
		setCell(WRITER, 'Q8', 'mauSeries1');
		setCell(WRITER, 'R8', 'mauBook1'); setCell(WRITER, 'S8', 'mauPages1');
		setCell(WRITER, 'R9', 'mauBook2'); setCell(WRITER, 'S9', 'mauPages2');
		setCell(WRITER, 'R10', 'mauBook3'); setCell(WRITER, 'S10', 'mauPages3');
		setCell(WRITER, 'R11', 'mauBook4'); setCell(WRITER, 'S11', 'mauPages4');
		setCell(WRITER, 'R12', 'mauBook5'); setCell(WRITER, 'S12', 'mauPages5');
		setCell(WRITER, 'T8', 'mauWords1');

		setCell(WRITER, 'Q13', 'mauSeries2');
		setCell(WRITER, 'R13', 'mauBook6'); setCell(WRITER, 'S13', 'mauPages6'); setCell(WRITER, 'T13', 'mauWords2');
		setCell(WRITER, 'R14', 'mauBook7'); setCell(WRITER, 'S14', 'mauPages7'); setCell(WRITER, 'T14', 'mauWords3');
		setCell(WRITER, 'R15', 'mauBook8'); setCell(WRITER, 'S15', 'mauPages8'); setCell(WRITER, 'T15', 'mauWords4');
		setCell(WRITER, 'R16', 'mauBook9'); setCell(WRITER, 'S16', 'mauPages9'); setCell(WRITER, 'T16', 'mauWords5');
		setCell(WRITER, 'R17', 'mauBook10'); setCell(WRITER, 'S17', 'mauPages10'); setCell(WRITER, 'T17', 'mauWords6');

		setCell(WRITER, 'Q18', 'mauSeries3');
		setCell(WRITER, 'R18', 'mauBook11'); setCell(WRITER, 'S18', 'mauPages11'); setCell(WRITER, 'T18', 'mauWords7');
		setCell(WRITER, 'R19', 'mauBook12'); setCell(WRITER, 'S19', 'mauPages12'); setCell(WRITER, 'T19', 'mauWords8');
		setCell(WRITER, 'R20', 'mauBook13'); setCell(WRITER, 'S20', 'mauPages13'); setCell(WRITER, 'T20', 'mauWords9');
		setCell(WRITER, 'R21', 'mauBook14'); setCell(WRITER, 'S21', 'mauPages14'); setCell(WRITER, 'T21', 'mauWords10');
		setCell(WRITER, 'R22', 'mauBook15'); setCell(WRITER, 'S22', 'mauPages15'); setCell(WRITER, 'T22', 'mauWords11');

		setCell(WRITER, 'Q23', 'mauSeries4');
		setCell(WRITER, 'R23', 'mauBook16'); setCell(WRITER, 'S23', 'mauPages16'); setCell(WRITER, 'T23', 'mauWords12');

		setCell(WRITER, 'Q25', 'mauSeries5');
		setCell(WRITER, 'R25', 'mauBook17'); setCell(WRITER, 'S25', 'mauPages17'); setCell(WRITER, 'T25', 'mauWords13');

		setCell(WRITER, 'Q26', 'mauSeries6');
		setCell(WRITER, 'R26', 'mauBook18'); setCell(WRITER, 'S26', 'mauPages18'); setCell(WRITER, 'T26', 'mauWords14');

		setCell(WRITER, 'Q4', 'mauTotalBooks');
		setCell(WRITER, 'S4', 'mauTotalPages', fmtNumber);
		setCell(WRITER, 'T4', 'mauTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'R5', 'mauLeather');
		setCell(WRITER, 'R6', 'mauEdge');

		// ===== 卡夫卡 =====
		setCell(WRITER, 'U8', 'kafSeries1');
		setCell(WRITER, 'V8', 'kafBook1'); setCell(WRITER, 'W8', 'kafPages1');
		setCell(WRITER, 'V9', 'kafBook2'); setCell(WRITER, 'W9', 'kafPages2');
		setCell(WRITER, 'V10', 'kafBook3'); setCell(WRITER, 'W10', 'kafPages3');
		setCell(WRITER, 'V11', 'kafBook4'); setCell(WRITER, 'W11', 'kafPages4');
		setCell(WRITER, 'V12', 'kafBook5'); setCell(WRITER, 'W12', 'kafPages5');
		setCell(WRITER, 'V13', 'kafBook6'); setCell(WRITER, 'W13', 'kafPages6');
		setCell(WRITER, 'V14', 'kafBook7'); setCell(WRITER, 'W14', 'kafPages7');
		setCell(WRITER, 'V15', 'kafBook8'); setCell(WRITER, 'W15', 'kafPages8');
		setCell(WRITER, 'V16', 'kafBook9'); setCell(WRITER, 'W16', 'kafPages9');
		setCell(WRITER, 'X8', 'kafWords1');

		setCell(WRITER, 'U17', 'kafSeries2');
		setCell(WRITER, 'V17', 'kafBook10'); setCell(WRITER, 'W17', 'kafPages10'); setCell(WRITER, 'X17', 'kafWords2');

		setCell(WRITER, 'U4', 'kafTotalBooks');
		setCell(WRITER, 'W4', 'kafTotalPages', fmtNumber);
		setCell(WRITER, 'X4', 'kafTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'V5', 'kafLeather');
		setCell(WRITER, 'V6', 'kafEdge');

		// ===== 莎士比亚 =====
		setCell(WRITER, 'Y8', 'shkSeries1');
		setCell(WRITER, 'Z8', 'shkBook1'); setCell(WRITER, 'AA8', 'shkPages1');
		setCell(WRITER, 'Z9', 'shkBook2'); setCell(WRITER, 'AA9', 'shkPages2');
		setCell(WRITER, 'Z10', 'shkBook3'); setCell(WRITER, 'AA10', 'shkPages3');
		setCell(WRITER, 'Z11', 'shkBook4'); setCell(WRITER, 'AA11', 'shkPages4');
		setCell(WRITER, 'Z12', 'shkBook5'); setCell(WRITER, 'AA12', 'shkPages5');
		setCell(WRITER, 'Z13', 'shkBook6'); setCell(WRITER, 'AA13', 'shkPages6');
		setCell(WRITER, 'Z14', 'shkBook7'); setCell(WRITER, 'AA14', 'shkPages7');
		setCell(WRITER, 'Z15', 'shkBook8'); setCell(WRITER, 'AA15', 'shkPages8');
		setCell(WRITER, 'Z16', 'shkBook9'); setCell(WRITER, 'AA16', 'shkPages9');
		setCell(WRITER, 'Z17', 'shkBook10'); setCell(WRITER, 'AA17', 'shkPages10');
		setCell(WRITER, 'AB8', 'shkWords1');

		setCell(WRITER, 'Y4', 'shkTotalBooks');
		setCell(WRITER, 'AA4', 'shkTotalPages', fmtNumber);
		setCell(WRITER, 'AB4', 'shkTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'Z5', 'shkLeather');
		setCell(WRITER, 'Z6', 'shkEdge');

		// ===== 加缪 =====
		setCell(WRITER, 'AC8', 'camSeries1');
		setCell(WRITER, 'AD8', 'camBook1'); setCell(WRITER, 'AE8', 'camPages1'); setCell(WRITER, 'AF8', 'camWords1');
		setCell(WRITER, 'AD9', 'camBook2'); setCell(WRITER, 'AE9', 'camPages2'); setCell(WRITER, 'AF9', 'camWords2');
		setCell(WRITER, 'AD10', 'camBook3'); setCell(WRITER, 'AE10', 'camPages3'); setCell(WRITER, 'AF10', 'camWords3');
		setCell(WRITER, 'AD11', 'camBook4'); setCell(WRITER, 'AE11', 'camPages4'); setCell(WRITER, 'AF11', 'camWords4');
		setCell(WRITER, 'AD12', 'camBook5'); setCell(WRITER, 'AE12', 'camPages5'); setCell(WRITER, 'AF12', 'camWords5');
		setCell(WRITER, 'AD13', 'camBook6'); setCell(WRITER, 'AE13', 'camPages6'); setCell(WRITER, 'AF13', 'camWords6');
		setCell(WRITER, 'AD14', 'camBook7'); setCell(WRITER, 'AE14', 'camPages7'); setCell(WRITER, 'AF14', 'camWords7');
		setCell(WRITER, 'AD15', 'camBook8'); setCell(WRITER, 'AE15', 'camPages8'); setCell(WRITER, 'AF15', 'camWords8');
		setCell(WRITER, 'AD16', 'camBook9'); setCell(WRITER, 'AE16', 'camPages9'); setCell(WRITER, 'AF16', 'camWords9');

		setCell(WRITER, 'AC17', 'camSeries2');
		setCell(WRITER, 'AD17', 'camBook10'); setCell(WRITER, 'AE17', 'camPages10'); setCell(WRITER, 'AF17', 'camWords10');
		setCell(WRITER, 'AD18', 'camBook11'); setCell(WRITER, 'AE18', 'camPages11'); setCell(WRITER, 'AF18', 'camWords11');

		setCell(WRITER, 'AC4', 'camTotalBooks');
		setCell(WRITER, 'AE4', 'camTotalPages', fmtNumber);
		setCell(WRITER, 'AF4', 'camTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'AD5', 'camLeather');
		setCell(WRITER, 'AD6', 'camEdge');

		// ===== 帕尔·拉格奎斯特 =====
		setCell(WRITER, 'AG8', 'lagSeries1');
		setCell(WRITER, 'AH8', 'lagBook1'); setCell(WRITER, 'AI8', 'lagPages1'); setCell(WRITER, 'AJ8', 'lagWords1');
		setCell(WRITER, 'AH9', 'lagBook2'); setCell(WRITER, 'AI9', 'lagPages2'); setCell(WRITER, 'AJ9', 'lagWords2');
		setCell(WRITER, 'AH10', 'lagBook3'); setCell(WRITER, 'AI10', 'lagPages3'); setCell(WRITER, 'AJ10', 'lagWords3');
		setCell(WRITER, 'AH11', 'lagBook4'); setCell(WRITER, 'AI11', 'lagPages4'); setCell(WRITER, 'AJ11', 'lagWords4');
		setCell(WRITER, 'AH12', 'lagBook5'); setCell(WRITER, 'AI12', 'lagPages5'); setCell(WRITER, 'AJ12', 'lagWords5');
		setCell(WRITER, 'AH13', 'lagBook6'); setCell(WRITER, 'AI13', 'lagPages6'); setCell(WRITER, 'AJ13', 'lagWords6');
		setCell(WRITER, 'AH14', 'lagBook7'); setCell(WRITER, 'AI14', 'lagPages7'); setCell(WRITER, 'AJ14', 'lagWords7');
		setCell(WRITER, 'AH15', 'lagBook8'); setCell(WRITER, 'AI15', 'lagPages8'); setCell(WRITER, 'AJ15', 'lagWords8');
		setCell(WRITER, 'AH16', 'lagBook9'); setCell(WRITER, 'AI16', 'lagPages9'); setCell(WRITER, 'AJ16', 'lagWords9');

		setCell(WRITER, 'AG4', 'lagTotalBooks');
		setCell(WRITER, 'AI4', 'lagTotalPages', fmtNumber);
		setCell(WRITER, 'AJ4', 'lagTotalWords', n => fmtFixed(n, 1));
		setCell(WRITER, 'AH5', 'lagLeather');
		setCell(WRITER, 'AH6', 'lagEdge');

		// ===== 3.3文学经典 全盘统计 =====
		const LIT = '文学经典';

		setCell(LIT, 'D1', 'litTotalBooks');
		setCell(LIT, 'F1', 'litTotalPages', fmtNumber);
		setCell(LIT, 'H1', 'litTotalWords', n => fmtFixed(n, 1));
		setCell(LIT, 'L1', 'litEdge');
		setCell(LIT, 'R1', 'litEdgePattern');
		setCell(LIT, 'T1', 'litEdgeGold');
		setCell(LIT, 'V1', 'litEdgeOther');
		setCell(LIT, 'X1', 'litEdgeTopOnly');
		setCell(LIT, 'J1', 'litLeather');
		setCell(LIT, 'N1', 'litSheep');
		setCell(LIT, 'P1', 'litCow');
		
		// ===== 上海译文 =====
		// 插图珍藏 17行
		setCell(LIT, 'A8', 'shSeries1');
		setCell(LIT, 'B8', 'shBook1'); setCell(LIT, 'C8', 'shPages1'); setCell(LIT, 'D8', 'shWords1');
		setCell(LIT, 'B9', 'shBook2'); setCell(LIT, 'C9', 'shPages2'); setCell(LIT, 'D9', 'shWords2');
		setCell(LIT, 'B10', 'shBook3'); setCell(LIT, 'C10', 'shPages3'); setCell(LIT, 'D10', 'shWords3');
		setCell(LIT, 'B11', 'shBook4'); setCell(LIT, 'C11', 'shPages4'); setCell(LIT, 'D11', 'shWords4');
		setCell(LIT, 'B12', 'shBook5'); setCell(LIT, 'C12', 'shPages5'); setCell(LIT, 'D12', 'shWords5');
		setCell(LIT, 'B13', 'shBook6'); setCell(LIT, 'C13', 'shPages6'); setCell(LIT, 'D13', 'shWords6');
		setCell(LIT, 'B14', 'shBook7'); setCell(LIT, 'C14', 'shPages7');
		setCell(LIT, 'B15', 'shBook8'); setCell(LIT, 'C15', 'shPages8'); setCell(LIT, 'D15', 'shWords7');
		setCell(LIT, 'B16', 'shBook9'); setCell(LIT, 'C16', 'shPages9'); setCell(LIT, 'D16', 'shWords8');
		setCell(LIT, 'B17', 'shBook10'); setCell(LIT, 'C17', 'shPages10'); setCell(LIT, 'D17', 'shWords9');
		setCell(LIT, 'B18', 'shBook11'); setCell(LIT, 'C18', 'shPages11'); setCell(LIT, 'D18', 'shWords10');
		setCell(LIT, 'B19', 'shBook12'); setCell(LIT, 'C19', 'shPages12'); setCell(LIT, 'D19', 'shWords11');
		setCell(LIT, 'B20', 'shBook13'); setCell(LIT, 'C20', 'shPages13'); setCell(LIT, 'D20', 'shWords12');
		setCell(LIT, 'B21', 'shBook14'); setCell(LIT, 'C21', 'shPages14'); setCell(LIT, 'D21', 'shWords13');
		setCell(LIT, 'B22', 'shBook15'); setCell(LIT, 'C22', 'shPages15'); setCell(LIT, 'D22', 'shWords14');
		setCell(LIT, 'B23', 'shBook16'); setCell(LIT, 'C23', 'shPages16'); setCell(LIT, 'D23', 'shWords15');
		setCell(LIT, 'B24', 'shBook17'); setCell(LIT, 'C24', 'shPages17'); setCell(LIT, 'D24', 'shWords16');

		// 普通 10行
		setCell(LIT, 'A25', 'shSeries2');
		setCell(LIT, 'B25', 'shBook18'); setCell(LIT, 'C25', 'shPages18'); setCell(LIT, 'D25', 'shWords17');
		setCell(LIT, 'B26', 'shBook19'); setCell(LIT, 'C26', 'shPages19'); setCell(LIT, 'D26', 'shWords18');
		setCell(LIT, 'B27', 'shBook20'); setCell(LIT, 'C27', 'shPages20'); setCell(LIT, 'D27', 'shWords19');
		setCell(LIT, 'B28', 'shBook21'); setCell(LIT, 'C28', 'shPages21'); setCell(LIT, 'D28', 'shWords20');
		setCell(LIT, 'B29', 'shBook22'); setCell(LIT, 'C29', 'shPages22'); setCell(LIT, 'D29', 'shWords21');
		setCell(LIT, 'B30', 'shBook23'); setCell(LIT, 'C30', 'shPages23'); setCell(LIT, 'D30', 'shWords22');
		setCell(LIT, 'B31', 'shBook24'); setCell(LIT, 'C31', 'shPages24'); setCell(LIT, 'D31', 'shWords23');
		setCell(LIT, 'B32', 'shBook25'); setCell(LIT, 'C32', 'shPages25'); setCell(LIT, 'D32', 'shWords24');
		setCell(LIT, 'B33', 'shBook26'); setCell(LIT, 'C33', 'shPages26'); setCell(LIT, 'D33', 'shWords25');
		setCell(LIT, 'B34', 'shBook27'); setCell(LIT, 'C34', 'shPages27'); setCell(LIT, 'D34', 'shWords26');

		// 布脊玲珑 11行
		setCell(LIT, 'A35', 'shSeries3');
		setCell(LIT, 'B35', 'shBook28'); setCell(LIT, 'C35', 'shPages28'); setCell(LIT, 'D35', 'shWords27');
		setCell(LIT, 'B36', 'shBook29'); setCell(LIT, 'C36', 'shPages29'); setCell(LIT, 'D36', 'shWords28');
		setCell(LIT, 'B37', 'shBook30'); setCell(LIT, 'C37', 'shPages30'); setCell(LIT, 'D37', 'shWords29');
		setCell(LIT, 'B38', 'shBook31'); setCell(LIT, 'C38', 'shPages31'); setCell(LIT, 'D38', 'shWords30');
		setCell(LIT, 'B39', 'shBook32'); setCell(LIT, 'C39', 'shPages32'); setCell(LIT, 'D39', 'shWords31');
		setCell(LIT, 'B40', 'shBook33'); setCell(LIT, 'C40', 'shPages33'); setCell(LIT, 'D40', 'shWords32');
		setCell(LIT, 'B41', 'shBook34'); setCell(LIT, 'C41', 'shPages34'); setCell(LIT, 'D41', 'shWords33');
		setCell(LIT, 'B42', 'shBook35'); setCell(LIT, 'C42', 'shPages35'); setCell(LIT, 'D42', 'shWords34');
		setCell(LIT, 'B43', 'shBook36'); setCell(LIT, 'C43', 'shPages36'); setCell(LIT, 'D43', 'shWords35');
		setCell(LIT, 'B44', 'shBook37'); setCell(LIT, 'C44', 'shPages37'); setCell(LIT, 'D44', 'shWords36');
		setCell(LIT, 'B45', 'shBook38'); setCell(LIT, 'C45', 'shPages38'); setCell(LIT, 'D45', 'shWords37');

		// 汇总统计
		setCell(LIT, 'A4', 'shTotalBooks');
		setCell(LIT, 'C4', 'shTotalPages', fmtNumber);
		setCell(LIT, 'D4', 'shTotalWords', n => fmtFixed(n, 1));
		setCell(LIT, 'B5', 'shLeather');
		setCell(LIT, 'B6', 'shEdge');
		
		// ===== 草鹭文化 =====
		setCell(LIT, 'E8', 'herSeries1');

		setCell(LIT, 'F8', 'herBook1'); setCell(LIT, 'G8', 'herPages1'); setCell(LIT, 'H8', 'herWords1');
		setCell(LIT, 'F9', 'herBook2'); setCell(LIT, 'G9', 'herPages2'); setCell(LIT, 'H9', 'herWords2');
		setCell(LIT, 'F10', 'herBook3'); setCell(LIT, 'G10', 'herPages3'); setCell(LIT, 'H10', 'herWords3');
		setCell(LIT, 'F11', 'herBook4'); setCell(LIT, 'G11', 'herPages4'); setCell(LIT, 'H11', 'herWords4');
		setCell(LIT, 'F12', 'herBook5'); setCell(LIT, 'G12', 'herPages5'); setCell(LIT, 'H12', 'herWords5');
		setCell(LIT, 'F13', 'herBook6'); setCell(LIT, 'G13', 'herPages6'); setCell(LIT, 'H13', 'herWords6');
		setCell(LIT, 'F14', 'herBook7'); setCell(LIT, 'G14', 'herPages7'); setCell(LIT, 'H14', 'herWords7');
		setCell(LIT, 'F15', 'herBook8'); setCell(LIT, 'G15', 'herPages8'); setCell(LIT, 'H15', 'herWords8');
		setCell(LIT, 'F16', 'herBook9'); setCell(LIT, 'G16', 'herPages9'); setCell(LIT, 'H16', 'herWords9');

		setCell(LIT, 'E4', 'herTotalBooks');
		setCell(LIT, 'G4', 'herTotalPages', fmtNumber);
		setCell(LIT, 'H4', 'herTotalWords', n => fmtFixed(n, 1));
		setCell(LIT, 'F5', 'herLeather');
		setCell(LIT, 'F6', 'herEdge');

		// ===== 后浪经典 =====
		// 刷边特装 14行
		setCell(LIT, 'I8', 'houlangSeries1');
		setCell(LIT, 'J8', 'houlangBook1'); setCell(LIT, 'K8', 'houlangPages1'); setCell(LIT, 'L8', 'houlangWords1');

		setCell(LIT, 'J9', 'houlangBook2');setCell(LIT, 'K9', 'houlangPages2');setCell(LIT, 'K10', 'houlangPages3');
		setCell(LIT, 'L9', 'houlangWords2');

		setCell(LIT, 'J11', 'houlangBook4'); setCell(LIT, 'K11', 'houlangPages4'); setCell(LIT, 'L11', 'houlangWords3');
		setCell(LIT, 'J12', 'houlangBook5'); setCell(LIT, 'K12', 'houlangPages5'); setCell(LIT, 'L12', 'houlangWords4');
		setCell(LIT, 'J13', 'houlangBook6'); setCell(LIT, 'K13', 'houlangPages6'); setCell(LIT, 'L13', 'houlangWords5');
		setCell(LIT, 'J14', 'houlangBook7'); setCell(LIT, 'K14', 'houlangPages7'); setCell(LIT, 'L14', 'houlangWords6');
		setCell(LIT, 'J15', 'houlangBook8'); setCell(LIT, 'K15', 'houlangPages8'); setCell(LIT, 'L15', 'houlangWords7');
		setCell(LIT, 'J16', 'houlangBook9'); setCell(LIT, 'K16', 'houlangPages9'); setCell(LIT, 'L16', 'houlangWords8');
		setCell(LIT, 'J17', 'houlangBook10'); setCell(LIT, 'K17', 'houlangPages10'); setCell(LIT, 'L17', 'houlangWords9');
		setCell(LIT, 'J18', 'houlangBook11'); setCell(LIT, 'K18', 'houlangPages11'); setCell(LIT, 'L18', 'houlangWords10');
		setCell(LIT, 'J19', 'houlangBook12'); setCell(LIT, 'K19', 'houlangPages12'); setCell(LIT, 'L19', 'houlangWords11');
		setCell(LIT, 'J20', 'houlangBook13'); setCell(LIT, 'K20', 'houlangPages13'); setCell(LIT, 'L20', 'houlangWords12');
		setCell(LIT, 'J21', 'houlangBook14'); setCell(LIT, 'K21', 'houlangPages14'); setCell(LIT, 'L21', 'houlangWords13');

		// 普通 3行
		setCell(LIT, 'I22', 'houlangSeries2');
		setCell(LIT, 'J22', 'houlangBook15'); setCell(LIT, 'K22', 'houlangPages15'); setCell(LIT, 'L22', 'houlangWords14');
		setCell(LIT, 'J23', 'houlangBook16'); setCell(LIT, 'K23', 'houlangPages16'); setCell(LIT, 'L23', 'houlangWords15');
		setCell(LIT, 'J24', 'houlangBook17'); setCell(LIT, 'K24', 'houlangPages17'); setCell(LIT, 'L24', 'houlangWords16');

		// 汇总统计
		setCell(LIT, 'I4', 'houlangTotalBooks');
		setCell(LIT, 'K4', 'houlangTotalPages', fmtNumber);
		setCell(LIT, 'L4', 'houlangTotalWords', n => fmtFixed(n, 1));
		setCell(LIT, 'J5', 'houlangLeather');
		setCell(LIT, 'J6', 'houlangEdge');
		
		// ===== 刷边珍藏 =====
		// 诺奖作家 7行
		setCell(LIT, 'M8', 'sbedSeries1');
		setCell(LIT, 'N8', 'sbedBook1'); setCell(LIT, 'O8', 'sbedPages1'); setCell(LIT, 'P8', 'sbedWords1');
		setCell(LIT, 'N9', 'sbedBook2'); setCell(LIT, 'O9', 'sbedPages2'); setCell(LIT, 'P9', 'sbedWords2');
		setCell(LIT, 'N10', 'sbedBook3'); setCell(LIT, 'O10', 'sbedPages3'); setCell(LIT, 'P10', 'sbedWords3');
		setCell(LIT, 'N11', 'sbedBook4'); setCell(LIT, 'O11', 'sbedPages4'); setCell(LIT, 'P11', 'sbedWords4');
		setCell(LIT, 'N12', 'sbedBook5'); setCell(LIT, 'O12', 'sbedPages5'); setCell(LIT, 'P12', 'sbedWords5');
		setCell(LIT, 'N13', 'sbedBook6'); setCell(LIT, 'O13', 'sbedPages6'); setCell(LIT, 'P13', 'sbedWords6');
		setCell(LIT, 'N14', 'sbedBook7'); setCell(LIT, 'O14', 'sbedPages7'); setCell(LIT, 'P14', 'sbedWords7');

		// 其他 15行
		setCell(LIT, 'M15', 'sbedSeries2');
		setCell(LIT, 'N15', 'sbedBook8'); setCell(LIT, 'O15', 'sbedPages8'); setCell(LIT, 'P15', 'sbedWords8');
		setCell(LIT, 'N16', 'sbedBook9'); setCell(LIT, 'O16', 'sbedPages9'); setCell(LIT, 'P16', 'sbedWords9');
		setCell(LIT, 'N17', 'sbedBook10'); setCell(LIT, 'O17', 'sbedPages10'); setCell(LIT, 'P17', 'sbedWords10');
		setCell(LIT, 'N18', 'sbedBook11'); setCell(LIT, 'O18', 'sbedPages11'); setCell(LIT, 'P18', 'sbedWords11');
		setCell(LIT, 'N19', 'sbedBook12'); setCell(LIT, 'O19', 'sbedPages12'); setCell(LIT, 'P19', 'sbedWords12');
		setCell(LIT, 'N20', 'sbedBook13'); setCell(LIT, 'O20', 'sbedPages13'); setCell(LIT, 'P20', 'sbedWords13');
		setCell(LIT, 'N21', 'sbedBook14'); setCell(LIT, 'O21', 'sbedPages14'); setCell(LIT, 'P21', 'sbedWords14');
		setCell(LIT, 'N22', 'sbedBook15'); setCell(LIT, 'O22', 'sbedPages15'); setCell(LIT, 'P22', 'sbedWords15');
		setCell(LIT, 'N23', 'sbedBook16'); setCell(LIT, 'O23', 'sbedPages16'); setCell(LIT, 'P23', 'sbedWords16');
		setCell(LIT, 'N24', 'sbedBook17'); setCell(LIT, 'O24', 'sbedPages17'); setCell(LIT, 'P24', 'sbedWords17');
		setCell(LIT, 'N25', 'sbedBook18'); setCell(LIT, 'O25', 'sbedPages18'); setCell(LIT, 'P25', 'sbedWords18');
		setCell(LIT, 'N26', 'sbedBook19'); setCell(LIT, 'O26', 'sbedPages19'); setCell(LIT, 'P26', 'sbedWords19');
		setCell(LIT, 'N27', 'sbedBook20'); setCell(LIT, 'O27', 'sbedPages20'); setCell(LIT, 'P27', 'sbedWords20');
		setCell(LIT, 'N28', 'sbedBook21'); setCell(LIT, 'O28', 'sbedPages21'); setCell(LIT, 'P28', 'sbedWords21');
		setCell(LIT, 'N29', 'sbedBook22'); setCell(LIT, 'O29', 'sbedPages22'); setCell(LIT, 'P29', 'sbedWords22');

		// 汇总统计
		setCell(LIT, 'M4', 'sbedTotalBooks');
		setCell(LIT, 'O4', 'sbedTotalPages', fmtNumber);
		setCell(LIT, 'P4', 'sbedTotalWords', n => fmtFixed(n, 1));
		setCell(LIT, 'N5', 'sbedLeather');
		setCell(LIT, 'N6', 'sbedEdge');
				
		// ===== 其他经典 =====
		// 第一段：其他经典 11本，行8-18
		setCell(LIT, 'Q8', 'ocSeries1');
		setCell(LIT, 'R8', 'ocBook1'); setCell(LIT, 'S8', 'ocPages1'); setCell(LIT, 'T8', 'ocWords1');
		setCell(LIT, 'R9', 'ocBook2'); setCell(LIT, 'S9', 'ocPages2'); setCell(LIT, 'T9', 'ocWords2');
		setCell(LIT, 'R10', 'ocBook3'); setCell(LIT, 'S10', 'ocPages3'); setCell(LIT, 'T10', 'ocWords3');
		setCell(LIT, 'R11', 'ocBook4'); setCell(LIT, 'S11', 'ocPages4'); setCell(LIT, 'T11', 'ocWords4');
		setCell(LIT, 'R12', 'ocBook5'); setCell(LIT, 'S12', 'ocPages5'); setCell(LIT, 'T12', 'ocWords5');
		setCell(LIT, 'R13', 'ocBook6'); setCell(LIT, 'S13', 'ocPages6'); setCell(LIT, 'T13', 'ocWords6');
		setCell(LIT, 'R14', 'ocBook7'); setCell(LIT, 'S14', 'ocPages7'); setCell(LIT, 'T14', 'ocWords7');
		setCell(LIT, 'R15', 'ocBook8'); setCell(LIT, 'S15', 'ocPages8'); setCell(LIT, 'T15', 'ocWords8');
		setCell(LIT, 'R16', 'ocBook9'); setCell(LIT, 'S16', 'ocPages9'); setCell(LIT, 'T16', 'ocWords9');
		setCell(LIT, 'R17', 'ocBook10'); setCell(LIT, 'S17', 'ocPages10'); setCell(LIT, 'T17', 'ocWords10');
		setCell(LIT, 'R18', 'ocBook11'); setCell(LIT, 'S18', 'ocPages11'); setCell(LIT, 'T18', 'ocWords11');

		// 第二段：教父 3本，行19-21
		setCell(LIT, 'Q19', 'ocSeries2');
		setCell(LIT, 'R19', 'ocBook12'); setCell(LIT, 'S19', 'ocPages12'); setCell(LIT, 'T19', 'ocWords12');
		setCell(LIT, 'R20', 'ocBook13'); setCell(LIT, 'S20', 'ocPages13'); setCell(LIT, 'T20', 'ocWords13');
		setCell(LIT, 'R21', 'ocBook14'); setCell(LIT, 'S21', 'ocPages14'); setCell(LIT, 'T21', 'ocWords14');

		// 第三段：其他经典 7本，行22-28
		setCell(LIT, 'Q22', 'ocSeries3');
		setCell(LIT, 'R22', 'ocBook15'); setCell(LIT, 'S22', 'ocPages15'); setCell(LIT, 'T22', 'ocWords15');
		setCell(LIT, 'R23', 'ocBook16'); setCell(LIT, 'S23', 'ocPages16'); setCell(LIT, 'T23', 'ocWords16');
		setCell(LIT, 'R24', 'ocBook17'); setCell(LIT, 'S24', 'ocPages17'); setCell(LIT, 'T24', 'ocWords17');
		setCell(LIT, 'R25', 'ocBook18'); setCell(LIT, 'S25', 'ocPages18'); setCell(LIT, 'T25', 'ocWords18');
		setCell(LIT, 'R26', 'ocBook19'); setCell(LIT, 'S26', 'ocPages19'); setCell(LIT, 'T26', 'ocWords19');
		setCell(LIT, 'R27', 'ocBook20'); setCell(LIT, 'S27', 'ocPages20'); setCell(LIT, 'T27', 'ocWords20');
		setCell(LIT, 'R28', 'ocBook21'); setCell(LIT, 'S28', 'ocPages21'); setCell(LIT, 'T28', 'ocWords21');

		// 第四段：巨人的陨落 3本，行29-31
		setCell(LIT, 'Q29', 'ocSeries4');
		setCell(LIT, 'R29', 'ocBook22'); setCell(LIT, 'S29', 'ocPages22'); setCell(LIT, 'T29', 'ocWords22');
		setCell(LIT, 'R30', 'ocBook23'); setCell(LIT, 'S30', 'ocPages23');
		setCell(LIT, 'R31', 'ocBook24'); setCell(LIT, 'S31', 'ocPages24');

		// 第五段：其他经典 13本，行32-44
		setCell(LIT, 'Q32', 'ocSeries5');
		setCell(LIT, 'R32', 'ocBook25'); setCell(LIT, 'S32', 'ocPages25'); setCell(LIT, 'T32', 'ocWords23');
		setCell(LIT, 'R33', 'ocBook26'); setCell(LIT, 'S33', 'ocPages26'); setCell(LIT, 'T33', 'ocWords24');
		setCell(LIT, 'R34', 'ocBook27'); setCell(LIT, 'S34', 'ocPages27'); setCell(LIT, 'T34', 'ocWords25');
		setCell(LIT, 'R35', 'ocBook28'); setCell(LIT, 'S35', 'ocPages28'); setCell(LIT, 'T35', 'ocWords26');
		setCell(LIT, 'R36', 'ocBook29'); setCell(LIT, 'S36', 'ocPages29'); setCell(LIT, 'T36', 'ocWords27');
		setCell(LIT, 'R37', 'ocBook30'); setCell(LIT, 'S37', 'ocPages30'); setCell(LIT, 'T37', 'ocWords28');
		setCell(LIT, 'R38', 'ocBook31'); setCell(LIT, 'S38', 'ocPages31'); setCell(LIT, 'T38', 'ocWords29');
		setCell(LIT, 'R39', 'ocBook32'); setCell(LIT, 'S39', 'ocPages32'); setCell(LIT, 'T39', 'ocWords30');
		setCell(LIT, 'R40', 'ocBook33'); setCell(LIT, 'S40', 'ocPages33'); setCell(LIT, 'T40', 'ocWords31');
		setCell(LIT, 'R41', 'ocBook34'); setCell(LIT, 'S41', 'ocPages34'); setCell(LIT, 'T41', 'ocWords32');
		setCell(LIT, 'R42', 'ocBook35'); setCell(LIT, 'S42', 'ocPages35'); setCell(LIT, 'T42', 'ocWords33');
		setCell(LIT, 'R43', 'ocBook36'); setCell(LIT, 'S43', 'ocPages36'); setCell(LIT, 'T43', 'ocWords34');
		setCell(LIT, 'R44', 'ocBook37'); setCell(LIT, 'S44', 'ocPages37'); setCell(LIT, 'T44', 'ocWords35');

		// 第六段：明朝那些事儿 6本，行45-50
		setCell(LIT, 'Q45', 'ocSeries6');
		setCell(LIT, 'R45', 'ocBook38'); setCell(LIT, 'S45', 'ocPages38'); setCell(LIT, 'T45', 'ocWords36');
		setCell(LIT, 'R46', 'ocBook39'); setCell(LIT, 'S46', 'ocPages39'); setCell(LIT, 'T46', 'ocWords37');
		setCell(LIT, 'R47', 'ocBook40'); setCell(LIT, 'S47', 'ocPages40'); setCell(LIT, 'T47', 'ocWords38');
		setCell(LIT, 'R48', 'ocBook41'); setCell(LIT, 'S48', 'ocPages41'); setCell(LIT, 'T48', 'ocWords39');
		setCell(LIT, 'R49', 'ocBook42'); setCell(LIT, 'S49', 'ocPages42'); setCell(LIT, 'T49', 'ocWords40');
		setCell(LIT, 'R50', 'ocBook43'); setCell(LIT, 'S50', 'ocPages43'); setCell(LIT, 'T50', 'ocWords41');

		// 汇总统计
		setCell(LIT, 'Q4', 'ocTotalBooks');
		setCell(LIT, 'S4', 'ocTotalPages', fmtNumber);
		setCell(LIT, 'T4', 'ocTotalWords', n => fmtFixed(n, 1));
		setCell(LIT, 'R5', 'ocLeather');
		setCell(LIT, 'R6', 'ocEdge');

		// ===== 3.4科幻小说 全盘统计 =====
		const SCIFI = '科幻小说';

		setCell(SCIFI, 'D1', 'scifiTotalBooks');
		setCell(SCIFI, 'F1', 'scifiTotalPages', fmtNumber);
		setCell(SCIFI, 'H1', 'scifiTotalWords', n => fmtFixed(n, 1));
		setCell(SCIFI, 'L1', 'scifiEdge');
		setCell(SCIFI, 'R1', 'scifiEdgePattern');
		setCell(SCIFI, 'T1', 'scifiEdgeGold');
		setCell(SCIFI, 'V1', 'scifiEdgeOther');
		setCell(SCIFI, 'X1', 'scifiEdgeTopOnly');
		setCell(SCIFI, 'J1', 'scifiLeather');
		setCell(SCIFI, 'N1', 'scifiSheep');
		setCell(SCIFI, 'P1', 'scifiCow');

		// ===== 阿西莫夫 =====
		setCell(SCIFI, 'A8', 'asiSeries1');

		setCell(SCIFI, 'B8', 'asiBook1'); setCell(SCIFI, 'C8', 'asiPages1'); setCell(SCIFI, 'D8', 'asiWords1');
		setCell(SCIFI, 'B9', 'asiBook2'); setCell(SCIFI, 'C9', 'asiPages2'); setCell(SCIFI, 'D9', 'asiWords2');
		setCell(SCIFI, 'B10', 'asiBook3'); setCell(SCIFI, 'C10', 'asiPages3'); setCell(SCIFI, 'D10', 'asiWords3');
		setCell(SCIFI, 'B11', 'asiBook4'); setCell(SCIFI, 'C11', 'asiPages4'); setCell(SCIFI, 'D11', 'asiWords4');
		setCell(SCIFI, 'B12', 'asiBook5'); setCell(SCIFI, 'C12', 'asiPages5'); setCell(SCIFI, 'D12', 'asiWords5');
		setCell(SCIFI, 'B13', 'asiBook6'); setCell(SCIFI, 'C13', 'asiPages6'); setCell(SCIFI, 'D13', 'asiWords6');
		setCell(SCIFI, 'B14', 'asiBook7'); setCell(SCIFI, 'C14', 'asiPages7'); setCell(SCIFI, 'D14', 'asiWords7');
		setCell(SCIFI, 'B15', 'asiBook8'); setCell(SCIFI, 'C15', 'asiPages8'); setCell(SCIFI, 'D15', 'asiWords8');
		setCell(SCIFI, 'B16', 'asiBook9'); setCell(SCIFI, 'C16', 'asiPages9'); setCell(SCIFI, 'D16', 'asiWords9');
		setCell(SCIFI, 'B17', 'asiBook10'); setCell(SCIFI, 'C17', 'asiPages10'); setCell(SCIFI, 'D17', 'asiWords10');
		setCell(SCIFI, 'B18', 'asiBook11'); setCell(SCIFI, 'C18', 'asiPages11'); setCell(SCIFI, 'D18', 'asiWords11');
		setCell(SCIFI, 'B19', 'asiBook12'); setCell(SCIFI, 'C19', 'asiPages12'); setCell(SCIFI, 'D19', 'asiWords12');
		setCell(SCIFI, 'B20', 'asiBook13'); setCell(SCIFI, 'C20', 'asiPages13'); setCell(SCIFI, 'D20', 'asiWords13');
		setCell(SCIFI, 'B21', 'asiBook14'); setCell(SCIFI, 'C21', 'asiPages14'); setCell(SCIFI, 'D21', 'asiWords14');
		setCell(SCIFI, 'B22', 'asiBook15'); setCell(SCIFI, 'C22', 'asiPages15'); setCell(SCIFI, 'D22', 'asiWords15');

		setCell(SCIFI, 'A23', 'asiSeries2');
		setCell(SCIFI, 'B23', 'asiBook16'); setCell(SCIFI, 'C23', 'asiPages16'); setCell(SCIFI, 'D23', 'asiWords16');
		setCell(SCIFI, 'B24', 'asiBook17'); setCell(SCIFI, 'C24', 'asiPages17');

		setCell(SCIFI, 'A25', 'asiSeries3');
		setCell(SCIFI, 'B25', 'asiBook18'); setCell(SCIFI, 'C25', 'asiPages18'); setCell(SCIFI, 'D25', 'asiWords17');
		setCell(SCIFI, 'B26', 'asiBook19'); setCell(SCIFI, 'C26', 'asiPages19');

		setCell(SCIFI, 'A27', 'asiSeries4');
		setCell(SCIFI, 'B27', 'asiBook20'); setCell(SCIFI, 'C27', 'asiPages20'); setCell(SCIFI, 'D27', 'asiWords18');
		setCell(SCIFI, 'B28', 'asiBook21'); setCell(SCIFI, 'C28', 'asiPages21'); setCell(SCIFI, 'D28', 'asiWords19');
		setCell(SCIFI, 'B29', 'asiBook22'); setCell(SCIFI, 'C29', 'asiPages22'); setCell(SCIFI, 'D29', 'asiWords20');

		setCell(SCIFI, 'A4', 'asiTotalBooks');
		setCell(SCIFI, 'C4', 'asiTotalPages', fmtNumber);
		setCell(SCIFI, 'D4', 'asiTotalWords', n => fmtFixed(n, 1));
		setCell(SCIFI, 'B5', 'asiLeather');
		setCell(SCIFI, 'B6', 'asiEdge');

		// ===== 阿瑟·克拉克 =====
		setCell(SCIFI, 'E8', 'claSeries1');
		setCell(SCIFI, 'F8', 'claBook1'); setCell(SCIFI, 'G8', 'claPages1'); setCell(SCIFI, 'H8', 'claWords1');
		setCell(SCIFI, 'F9', 'claBook2'); setCell(SCIFI, 'G9', 'claPages2'); setCell(SCIFI, 'H9', 'claWords2');
		setCell(SCIFI, 'F10', 'claBook3'); setCell(SCIFI, 'G10', 'claPages3'); setCell(SCIFI, 'H10', 'claWords3');
		setCell(SCIFI, 'F11', 'claBook4'); setCell(SCIFI, 'G11', 'claPages4'); setCell(SCIFI, 'H11', 'claWords4');

		setCell(SCIFI, 'E12', 'claSeries2');
		setCell(SCIFI, 'F12', 'claBook5'); setCell(SCIFI, 'G12', 'claPages5'); setCell(SCIFI, 'H12', 'claWords5');
		setCell(SCIFI, 'F13', 'claBook6'); setCell(SCIFI, 'G13', 'claPages6'); setCell(SCIFI, 'H13', 'claWords6');
		setCell(SCIFI, 'F14', 'claBook7'); setCell(SCIFI, 'G14', 'claPages7'); setCell(SCIFI, 'H14', 'claWords7');

		setCell(SCIFI, 'E15', 'claSeries3');
		setCell(SCIFI, 'F15', 'claBook8'); setCell(SCIFI, 'G15', 'claPages8'); setCell(SCIFI, 'H15', 'claWords8');
		setCell(SCIFI, 'F16', 'claBook9'); setCell(SCIFI, 'G16', 'claPages9'); setCell(SCIFI, 'H16', 'claWords9');
		setCell(SCIFI, 'F17', 'claBook10'); setCell(SCIFI, 'G17', 'claPages10'); setCell(SCIFI, 'H17', 'claWords10');
		setCell(SCIFI, 'F18', 'claBook11'); setCell(SCIFI, 'G18', 'claPages11'); setCell(SCIFI, 'H18', 'claWords11');
		setCell(SCIFI, 'F19', 'claBook12'); setCell(SCIFI, 'G19', 'claPages12'); setCell(SCIFI, 'H19', 'claWords12');

		setCell(SCIFI, 'E4', 'claTotalBooks');
		setCell(SCIFI, 'G4', 'claTotalPages', fmtNumber);
		setCell(SCIFI, 'H4', 'claTotalWords', n => fmtFixed(n, 1));
		setCell(SCIFI, 'F5', 'claLeather');
		setCell(SCIFI, 'F6', 'claEdge');
		
		// ===== 其他科幻 =====
		// 沙丘
		setCell(SCIFI, 'I8', 'osfSeries1');
		setCell(SCIFI, 'J8', 'osfBook1'); setCell(SCIFI, 'K8', 'osfPages1'); setCell(SCIFI, 'L8', 'osfWords1');
		setCell(SCIFI, 'J9', 'osfBook2'); setCell(SCIFI, 'K9', 'osfPages2'); setCell(SCIFI, 'L9', 'osfWords2');
		setCell(SCIFI, 'J10', 'osfBook3'); setCell(SCIFI, 'K10', 'osfPages3'); setCell(SCIFI, 'L10', 'osfWords3');
		setCell(SCIFI, 'J11', 'osfBook4'); setCell(SCIFI, 'K11', 'osfPages4'); setCell(SCIFI, 'L11', 'osfWords4');
		setCell(SCIFI, 'J12', 'osfBook5'); setCell(SCIFI, 'K12', 'osfPages5'); setCell(SCIFI, 'L12', 'osfWords5');
		setCell(SCIFI, 'J13', 'osfBook6'); setCell(SCIFI, 'K13', 'osfPages6'); setCell(SCIFI, 'L13', 'osfWords6');

		// 安迪威尔
		setCell(SCIFI, 'I14', 'osfSeries2');
		setCell(SCIFI, 'J14', 'osfBook7'); setCell(SCIFI, 'K14', 'osfPages7'); setCell(SCIFI, 'L14', 'osfWords7');
		setCell(SCIFI, 'J15', 'osfBook8'); setCell(SCIFI, 'K15', 'osfPages8'); setCell(SCIFI, 'L15', 'osfWords8');
		setCell(SCIFI, 'J16', 'osfBook9'); setCell(SCIFI, 'K16', 'osfPages9'); setCell(SCIFI, 'L16', 'osfWords9');

		// 星之继承者
		setCell(SCIFI, 'I17', 'osfSeries3');
		setCell(SCIFI, 'J17', 'osfBook10'); setCell(SCIFI, 'K17', 'osfPages10'); setCell(SCIFI, 'L17', 'osfWords10');
		setCell(SCIFI, 'J18', 'osfBook11'); setCell(SCIFI, 'K18', 'osfPages11'); setCell(SCIFI, 'L18', 'osfWords11');
		setCell(SCIFI, 'J19', 'osfBook12'); setCell(SCIFI, 'K19', 'osfPages12'); setCell(SCIFI, 'L19', 'osfWords12');

		// 卡尔萨根
		setCell(SCIFI, 'I20', 'osfSeries4');
		setCell(SCIFI, 'J20', 'osfBook13'); setCell(SCIFI, 'K20', 'osfPages13'); setCell(SCIFI, 'L20', 'osfWords13');
		setCell(SCIFI, 'J21', 'osfBook14'); setCell(SCIFI, 'K21', 'osfPages14'); setCell(SCIFI, 'L21', 'osfWords14');

		// 道格拉斯亚当斯
		setCell(SCIFI, 'I22', 'osfSeries5');
		setCell(SCIFI, 'J22', 'osfBook15'); setCell(SCIFI, 'K22', 'osfPages15'); setCell(SCIFI, 'L22', 'osfWords15');
		setCell(SCIFI, 'J23', 'osfBook16'); setCell(SCIFI, 'K23', 'osfPages16'); setCell(SCIFI, 'L23', 'osfWords16');

		// 阿尔弗雷德贝斯特
		setCell(SCIFI, 'I24', 'osfSeries6');
		setCell(SCIFI, 'J24', 'osfBook17'); setCell(SCIFI, 'K24', 'osfPages17'); setCell(SCIFI, 'L24', 'osfWords17');
		setCell(SCIFI, 'J25', 'osfBook18'); setCell(SCIFI, 'K25', 'osfPages18'); setCell(SCIFI, 'L25', 'osfWords18');

		// 三体
		setCell(SCIFI, 'I26', 'osfSeries7');
		setCell(SCIFI, 'J26', 'osfBook19'); setCell(SCIFI, 'K26', 'osfPages19'); setCell(SCIFI, 'L26', 'osfWords19');
		setCell(SCIFI, 'J27', 'osfBook20'); setCell(SCIFI, 'K27', 'osfPages20'); setCell(SCIFI, 'L27', 'osfWords20');
		setCell(SCIFI, 'J28', 'osfBook21'); setCell(SCIFI, 'K28', 'osfPages21'); setCell(SCIFI, 'L28', 'osfWords21');

		// 其他科幻 5本
		setCell(SCIFI, 'I29', 'osfSeries8');
		setCell(SCIFI, 'J29', 'osfBook22'); setCell(SCIFI, 'K29', 'osfPages22'); setCell(SCIFI, 'L29', 'osfWords22');
		setCell(SCIFI, 'J30', 'osfBook23'); setCell(SCIFI, 'K30', 'osfPages23'); setCell(SCIFI, 'L30', 'osfWords23');
		setCell(SCIFI, 'J31', 'osfBook24'); setCell(SCIFI, 'K31', 'osfPages24'); setCell(SCIFI, 'L31', 'osfWords24');
		setCell(SCIFI, 'J32', 'osfBook25'); setCell(SCIFI, 'K32', 'osfPages25'); setCell(SCIFI, 'L32', 'osfWords25');
		setCell(SCIFI, 'J33', 'osfBook26'); setCell(SCIFI, 'K33', 'osfPages26'); setCell(SCIFI, 'L33', 'osfWords26');

		// 汇总统计
		setCell(SCIFI, 'I4', 'osfTotalBooks');
		setCell(SCIFI, 'K4', 'osfTotalPages', fmtNumber);
		setCell(SCIFI, 'L4', 'osfTotalWords', n => fmtFixed(n, 1));
		setCell(SCIFI, 'J5', 'osfLeather');
		setCell(SCIFI, 'J6', 'osfEdge');

      console.log('Excel 数据已更新');
  })
  .catch(err => {
      console.error(err);
  });