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

		// ===== 作家系列 全盘统计 =====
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
		
		
		
      console.log('Excel 数据已更新');
  })
  .catch(err => {
      console.error(err);
  });