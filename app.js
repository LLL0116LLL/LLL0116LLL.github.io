// LLLLLL的书架：页面交互与数据渲染。数据来自 data.json（tools/build-data.py 生成）。
        // 分类表统一包裹层（2026-12-24）：整表圆角裁切+外框1px，collapse合并内边防粗细不一
        document.querySelectorAll('#categories .real-table').forEach(t=>{const w=document.createElement('div');w.className='cat-tbl-wrap';t.parentNode.insertBefore(w,t);w.appendChild(t);});
        // ----------------- 主导航切换（支持 hash 记忆） -----------------
        const navBtns = document.querySelectorAll('.nav-btn');
        const tabContents = document.querySelectorAll('.tab-content');

        // 四界面状态保持：每页独立保存滚动位置，离开再回来恢复原处、状态不刷新
        const tabScrollPos = {};
        let currentTab = null;

        // 刷新行为：点标题=整体刷新（回总览初始）；浏览器刷新=只刷当前界面，
        // 仍停留在当前界面且该页状态重置，其他界面状态/滚动位置保持（sessionStorage 快照）
        const REFRESH_KEY = 'llllll-refresh-state-v1';
        const OVERALL_KEY = 'llllll-overall-refresh';
        const VALID_TABS = ['overview', 'ranking', 'categories', 'reading'];
        let overallRefresh = false;
        let overallResetting = false;
        let reloadSnapshot = null;
        let returningFromV2 = false;
        try {
            returningFromV2 = sessionStorage.getItem('llllll-returning-from-ranking-v2') === '1';
            if (returningFromV2) sessionStorage.removeItem('llllll-returning-from-ranking-v2');
            overallRefresh = sessionStorage.getItem(OVERALL_KEY) === '1';
            if (overallRefresh) sessionStorage.removeItem(OVERALL_KEY);
            const navType = ((performance.getEntriesByType('navigation')[0] || {}).type) || 'navigate';
            if (!overallRefresh && (navType === 'reload' || returningFromV2)) {
                reloadSnapshot = JSON.parse(sessionStorage.getItem(REFRESH_KEY) || 'null');
                if (!reloadSnapshot || !VALID_TABS.includes(reloadSnapshot.currentTab)) reloadSnapshot = null;
            }
            if (overallRefresh || navType !== 'reload') sessionStorage.removeItem(REFRESH_KEY);
        } catch (e) { reloadSnapshot = null; }
        if ('scrollRestoration' in history) history.scrollRestoration = 'manual';
        const hashTab = location.hash.slice(1);
        const initialTab = reloadSnapshot ? reloadSnapshot.currentTab : (VALID_TABS.includes(hashTab) ? hashTab : 'overview');
        if (reloadSnapshot && reloadSnapshot.scroll) {
            // 普通刷新只保留其他页滚动；从新版返回属于页间往返，四页滚动位置均恢复。
            VALID_TABS.forEach(t => { if (returningFromV2 || t !== initialTab) tabScrollPos[t] = reloadSnapshot.scroll[t] || 0; });
        }
        let restoringScroll = false;
        let scrollRestoreToken = 0;
        window.addEventListener('scroll', () => {
            if (currentTab && !restoringScroll) tabScrollPos[currentTab] = Math.max(tabScrollPos[currentTab] || 0, window.scrollY);
        }, { passive: true });

        function switchTab(target, opts) {
            opts = opts || {};
            if (currentTab && currentTab !== target) tabScrollPos[currentTab] = Math.max(tabScrollPos[currentTab] || 0, window.scrollY);
            navBtns.forEach(b => b.classList.remove('active'));
            tabContents.forEach(c => c.classList.remove('active'));

            const btn = document.querySelector(`.nav-btn[data-target="${target}"]`);
            const content = document.getElementById(target);
            if (btn) btn.classList.add('active');
            if (content) content.classList.add('active');
            currentTab = target;

            if (location.hash.slice(1) !== target) {
                history.replaceState(null, '', '#' + target);
            }
            // 恢复该页离开时的滚动位置（首次进入为顶部；opts.top 强制回顶部）
            const y = opts.top ? 0 : (tabScrollPos[target] || 0);
            if (opts.top) tabScrollPos[target] = 0;
            const restoreToken = ++scrollRestoreToken;
            restoringScroll = true;
            // Keep the original per-tab target while layout temporarily clamps scrollY.
            let restoreObserver = null;
            let restoreFinished = false;
            let restoreTimeout = 0;
            const finishRestore = () => {
                if (restoreFinished || restoreToken !== scrollRestoreToken) return;
                restoreFinished = true;
                if (restoreObserver) restoreObserver.disconnect();
                if (restoreTimeout) clearTimeout(restoreTimeout);
                tabScrollPos[target] = y;
                restoringScroll = false;
            };
            const attemptRestore = () => {
                if (restoreFinished || restoreToken !== scrollRestoreToken) return;
                const maxY = Math.max(0, document.documentElement.scrollHeight - window.innerHeight);
                if (maxY + 2 < y) return;
                window.scrollTo({ top: y, behavior: opts.behavior || 'instant' });
                if (Math.abs(window.scrollY - y) <= 2) finishRestore();
            };
            requestAnimationFrame(() => requestAnimationFrame(attemptRestore));
            if (typeof ResizeObserver !== 'undefined') {
                restoreObserver = new ResizeObserver(() => requestAnimationFrame(attemptRestore));
                if (content) restoreObserver.observe(content);
                restoreObserver.observe(document.documentElement);
            }
            restoreTimeout = window.setTimeout(finishRestore, 3000);
        }

        navBtns.forEach(btn => {
            btn.addEventListener('click', () => {
                const target = btn.getAttribute('data-target');
                if (target === currentTab) return; // 点当前页不刷新、不动位置
                switchTab(target); // 不重置任何状态：筛选/搜索/排序/展开项全保持
            });
        });

        // 首次打开/点标题整体刷新：总览+顶部初始；浏览器刷新：停留在当前界面、回该页顶部
        switchTab(initialTab, { top: !returningFromV2 });
        window.addEventListener('load', () => {
            if (!returningFromV2) window.scrollTo({ top: 0, behavior: 'instant' });

        });

        // 点页眉标题区（标题+副标题）= 整体刷新：清快照后重载，回总览初始状态
        document.querySelectorAll('header h1, header p').forEach(el => {
            el.style.cursor = 'pointer';
            el.title = '点击整体刷新';
            el.addEventListener('click', () => {
                overallResetting = true;
                try {
                    sessionStorage.removeItem(REFRESH_KEY);
                    sessionStorage.setItem(OVERALL_KEY, '1');
                } catch (e) {}
                location.reload();
            });
        });

        // 分类默认展开第一个模块（电脑端/手机端同小程序）
        function openFirstCategoryItem(panelId) {
            const panel = document.getElementById(panelId);
            const item = panel && panel.querySelector('.accordion-item');
            if (item && !item.classList.contains('active')) {
                const hdr = item.querySelector('.accordion-header');
                if (hdr) hdr.click();
            }
        }

        // 总览卡片点击跳转到分类明细
        function jumpToCategory(panelId) {
            switchTab('categories', { top: true });

            document.querySelectorAll('.cat-tab-btn').forEach(b => {
                if (b.getAttribute('data-cat') === panelId) b.classList.add('active');
                else b.classList.remove('active');
            });
            document.querySelectorAll('.cat-panel').forEach(p => {
                if (p.id === panelId) p.style.setProperty('display', 'grid', 'important');
                else p.style.setProperty('display', 'none', 'important');
            });
            // 从总览进哪个分类，就展开该分类第一个模块表格
            openFirstCategoryItem(panelId);
        }

        // 藏书规模三卡：与小程序一致，中文进排行榜，英文/漫画进入奇幻/漫画/英文并展开指定子项。
        const SCALE_CARD_TARGETS = {
            ranking: { tab: 'ranking' },
            english: { tab: 'categories', panel: 'cat-fantasy', itemIndex: 3, title: '英文 (其他经典)' },
            manga: { tab: 'categories', panel: 'cat-fantasy', itemIndex: 4, title: '漫画 (火影/海贼王)' }
        };

        function scrollToScaleTarget(element) {
            if (!element) return;
            const top = Math.max(0, window.scrollY + element.getBoundingClientRect().top - 84);
            window.scrollTo({ top, behavior: 'smooth' });
        }

        function jumpToScaleCard(targetKey) {
            const config = SCALE_CARD_TARGETS[targetKey];
            if (!config) return;
            if (config.tab === 'ranking') {
                switchTab('ranking', { top: true, behavior: 'smooth' });
                requestAnimationFrame(() => requestAnimationFrame(() => {
                    scrollToScaleTarget(document.querySelector('#ranking > .section-title'));
                }));
                return;
            }

            switchTab('categories', { top: true, behavior: 'smooth' });
            document.querySelectorAll('#categories .cat-tab-btn').forEach(btn => {
                btn.classList.toggle('active', btn.getAttribute('data-cat') === config.panel);
            });
            document.querySelectorAll('#categories .cat-panel').forEach(panel => {
                panel.style.setProperty('display', panel.id === config.panel ? 'grid' : 'none', 'important');
            });

            const panel = document.getElementById(config.panel);
            const items = panel ? panel.querySelectorAll('.accordion-item') : [];
            const item = items[config.itemIndex];
            const header = item && item.querySelector('.accordion-header');
            if (!item || !header) return;
            // 只在目标项尚未展开时触发原有点击逻辑，避免重复点击把它收起。
            if (!item.classList.contains('active')) header.click();
            requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(() => {
                scrollToScaleTarget(header);
            })));
        }

        document.querySelectorAll('#overview .scale-nav-card[data-scale-target]').forEach(card => {
            card.addEventListener('click', () => jumpToScaleCard(card.dataset.scaleTarget));
            card.addEventListener('keydown', event => {
                if (event.key === 'Enter' || event.key === ' ') {
                    event.preventDefault();
                    jumpToScaleCard(card.dataset.scaleTarget);
                }
            });
        });

		// 跳转到书籍排行榜
		function jumpToRanking() {
			switchTab('ranking', { top: true });
		}

		// 跳到书籍排行榜，并自动选中某标签维度的「总」（__has__）
		function jumpToRankingTag(dim) {
			// 切到排行榜页并回顶部看筛选结果；之后离开再回来保持筛选与位置
			switchTab('ranking', { top: true });

			// 设置对应标签下拉为 __has__，并应用筛选
			const selectAndFilter = () => {
				const sel = document.querySelector(`#rankingTable .col-filter[data-tag="${dim}"]`);
				if (!sel) return false;
				if (!Array.from(sel.options).some(o => o.value === '__has__')) return false;
				// 三个标签维度独立组合 AND：快捷入口只设置当前维度为“总”，
				// 真表与吸顶克隆条同步当前维度，其他维度已选条件保持不变。
				document.querySelectorAll('select[data-tag]').forEach(s => {
					if (s.dataset.tag === dim) s.value = '__has__';
				});
				applyAllColumnFilters();
				return true;
			};

			if (!selectAndFilter()) {
				let tries = 0;
				const timer = setInterval(() => {
					if (selectAndFilter() || ++tries > 30) clearInterval(timer);
				}, 120);
			}

		}

        // 初始化分类明细，默认显示第一个
        document.querySelectorAll('.cat-tab-btn').forEach(b => b.classList.remove('active'));
        const defaultBtn = document.querySelector('.cat-tab-btn[data-cat="cat-fantasy"]');
        if (defaultBtn) defaultBtn.classList.add('active');

        // ----------------- 分类大按钮切换 -----------------
        const catTabBtns = document.querySelectorAll('#categories .cat-tab-btn');
        const catPanels = document.querySelectorAll('#categories .cat-panel');
        catTabBtns.forEach(btn => {
            btn.addEventListener('click', () => {
                catTabBtns.forEach(b => b.classList.remove('active'));
                btn.classList.add('active');

                const targetId = btn.getAttribute('data-cat');
                catPanels.forEach(p => {
                    if (p.id === targetId) {
                        p.style.setProperty('display', 'grid', 'important');
                    } else {
                        p.style.setProperty('display', 'none', 'important');
                    }
                });
                // 分类内切换同样展开该分类第一个模块（点已展开项仍可收起）
                openFirstCategoryItem(targetId);
            });
        });

        // ----------------- 内部折叠：卡片不动，内容显示在下方详情区 -----------------
        document.querySelectorAll('.cat-panel').forEach(panel => {
            const detail = document.createElement('div');
            detail.className = 'cat-detail-panel';
            panel.appendChild(detail);

            panel.querySelectorAll('.accordion-item').forEach(item => {
                const header = item.querySelector('.accordion-header');
                const content = item.querySelector('.accordion-content');
                const arrow = item.querySelector('.arrow');
                content.style.setProperty('display', 'none', 'important');

                header.addEventListener('click', () => {
                    const isOpen = item.classList.contains('active');

                    panel.querySelectorAll('.accordion-item').forEach(it => {
                        it.classList.remove('active');
                        const a = it.querySelector('.arrow');
                        if (a) a.style.transform = '';
                    });

                    if (isOpen) {
                        detail.innerHTML = '';
                        return;
                    }

                    item.classList.add('active');
                    if (arrow) arrow.style.transform = 'rotate(180deg)';

                    detail.innerHTML = '';
                    content.style.setProperty('display', 'block', 'important');
                    detail.appendChild(content);
                });
            });
        });

        // 浏览器刷新且当前界面不是分类明细时，恢复分类明细的页签与展开项（当前页则保持默认重置）
        if (reloadSnapshot && (returningFromV2 || initialTab !== 'categories') && reloadSnapshot.categories) {
            const cs = reloadSnapshot.categories;
            catTabBtns.forEach(b => b.classList.toggle('active', b.getAttribute('data-cat') === cs.activeCat));
            catPanels.forEach(p => {
                p.style.setProperty('display', p.id === cs.activeCat ? 'grid' : 'none', 'important');
                const idx = cs.expanded ? cs.expanded[p.id] : -1;
                if (idx >= 0) {
                    const item = p.querySelectorAll('.accordion-item')[idx];
                    const hdr = item && item.querySelector('.accordion-header');
                    if (hdr) hdr.click();
                }
            });
        }

        // 默认展开指环王表格（同小程序）；浏览器刷新恢复了分类状态时不覆盖恢复结果
        if (!(reloadSnapshot && initialTab !== 'categories' && reloadSnapshot.categories)) {
            openFirstCategoryItem('cat-fantasy');
        }

        // ================= 排行榜逻辑 =================
        const rBody = document.getElementById('rankingBody');

        // ===== 排行榜分类规则 =====
        const RANK_CATEGORY_RANGES = {
            all: null,
            fantasy: [[1, 47]],
            poetry: [[57, 57], [64, 64], [66, 106], [110, 126], [135, 137], [146, 147]],
            literature: [
                [48, 56], [58, 63], [65, 65],
                [107, 109], [127, 134], [138, 145],
                [148, 274]
            ],
            scifi: [[275, 334]]
        };

        function isInRanges(num, ranges) {
            if (!ranges) return true;
            return ranges.some(([start, end]) => num >= start && num <= end);
        }

        function filterRankingByCategory(data, category) {
            const ranges = RANK_CATEGORY_RANGES[category];
            if (!ranges) return data;
            return data.filter(row => {
                const no = parseInt(row.no, 10);
                return !isNaN(no) && isInRanges(no, ranges);
            });
        }

        let currentRankCategory = 'all';
        let allRankingData = [];
        let sortState = {};
        let lastSortCol = null;

        // ===== 行取值：18 列，含标签列 =====
        function getRowValues(row) {
            const tagVal = `${row.edgeType || ''}${row.leatherType || ''}${row.readStatus || ''}`;
            return [
                row.no, row.name, row.vol,
                tagVal,
                row.nat, row.author,
                row.words, row.pages, row.price, row.wpp, row.ppw,
                row.wRatio, row.pRatio, row.prRatio, row.wppRatio, row.ppwRatio,
                row.total, row.rank
            ].map(v => v === undefined || v === null ? '' : String(v));
        }

        // ===== 标签三维度独立取值 =====
        function getTagValues(row) {
            return { edge: row.edgeType || '', leather: row.leatherType || '', read: row.readStatus || '' };
        }
        const RANK_NUMERIC_COLUMNS=new Set([0,6,7,8,9,10,11,12,13,14,15,16,17]);
        function sortFilteredRankingRows(rows){
            if(lastSortCol===null||!sortState[lastSortCol])return rows;
            const col=lastSortCol,dir=sortState[col]==='asc'?1:-1;
            return rows.map((row,index)=>({row,index})).sort((a,b)=>{
                const av=getRowValues(a.row)[col],bv=getRowValues(b.row)[col],ae=av===''||av==null,be=bv===''||bv==null;
                if(ae!==be)return ae?1:-1;if(ae)return a.index-b.index;
                let cmp=0;
                if(RANK_NUMERIC_COLUMNS.has(col)){const x=Number(av),y=Number(bv);cmp=Number.isFinite(x)&&Number.isFinite(y)?x-y:String(av).localeCompare(String(bv),'zh-Hans-CN',{numeric:true});}
                else cmp=String(av).localeCompare(String(bv),'zh-Hans-CN',{numeric:true,sensitivity:'base'});
                return cmp===0?a.index-b.index:dir*cmp;
            }).map(x=>x.row);
        }
        function syncRankingSortIndicators(){
            document.querySelectorAll('#rankingTable thead tr:first-child th').forEach((th,i)=>{
                const label=th.dataset.sortLabel||th.textContent.replace(/\s*[↕↑↓]\s*$/,'').trim();
                th.dataset.sortLabel=label;const active=lastSortCol===i&&sortState[i];
                th.textContent=label+(active?(sortState[i]==='asc'?' ↑':' ↓'):' ↕');
                if(active)th.setAttribute('aria-sort',sortState[i]==='asc'?'ascending':'descending');else th.removeAttribute('aria-sort');
            });
        }

        // ===== 排行榜 5 个模块按钮点击 =====
        document.querySelectorAll('.ranking-tab-btn').forEach(btn => {
            btn.addEventListener('click', () => {
                document.querySelectorAll('.ranking-tab-btn').forEach(b => b.classList.remove('active'));
                btn.classList.add('active');
                currentRankCategory = btn.dataset.rankCat;

                // 计数跟随当前大分类动态刷新
                const base = filterRankingByCategory(allRankingData, currentRankCategory);
                initColumnFilters(base);
                applyAllColumnFilters();
            });
        });

        // ===== 渲染（只负责画表，不再重复过滤大分类） =====
        function renderRanking(data) {
            if (!rBody) return;
            if(!data.length){rBody.innerHTML='<tr class="rank-empty-row"><td colspan="18">当前筛选条件下没有符合条件的书籍（0 本）</td></tr>';return;}
            rBody.innerHTML = data.map(row => {
                const isGreen = row.green === true;
                const greenClass = isGreen ? 'green-cell' : '';
                const formatNum = (val) => { const n = parseFloat(val); return isNaN(n) ? val : n; };
                const formatPercent = (val) => { const n = parseFloat(val); return isNaN(n) ? val : (n * 100).toFixed(4) + '%'; };

                return `
                    <tr>
                        <td class="sticky-col col-a ${greenClass}" data-v="${row.no}">${row.no}</td>
                        <td class="sticky-col col-b" data-v="${row.name}">${row.name}</td>
                        <td class="sticky-col col-c" data-v="${row.vol}">${row.vol}</td>
                        <td data-v="${row.edgeType || ''}${row.leatherType || ''}${row.readStatus || ''}">
                            <div class="tag-list">
                                ${row.edgeType ? `<span class="tag tag-edge">${row.edgeType}</span>` : ''}
                                ${row.leatherType ? `<span class="tag tag-leather">${row.leatherType}</span>` : ''}
                                ${row.readStatus ? `<span class="tag ${row.readStatus === '已读' ? 'tag-read' : 'tag-unread'}">${row.readStatus}</span>` : ''}
                            </div>
                        </td>
                        <td data-v="${row.nat}">${row.nat}</td>
                        <td data-v="${row.author}">${row.author}</td>
                        <td data-v="${formatNum(row.words)}">${row.words}</td>
                        <td data-v="${formatNum(row.pages)}">${row.pages}</td>
                        <td data-v="${formatNum(row.price)}">${row.price}</td>
                        <td data-v="${formatNum(row.wpp)}">${row.wpp}</td>
                        <td data-v="${formatNum(row.ppw)}">${row.ppw}</td>
                        <td data-v="${formatNum(row.wRatio)}">${formatPercent(row.wRatio)}</td>
                        <td data-v="${formatNum(row.pRatio)}">${formatPercent(row.pRatio)}</td>
                        <td data-v="${formatNum(row.prRatio)}">${formatPercent(row.prRatio)}</td>
                        <td data-v="${formatNum(row.wppRatio)}">${formatPercent(row.wppRatio)}</td>
                        <td data-v="${formatNum(row.ppwRatio)}">${formatPercent(row.ppwRatio)}</td>
                        <td data-v="${formatNum(row.total)}">${row.total}</td>
                        <td data-v="${formatNum(row.rank)}">${row.rank}</td>
                    </tr>
                `;
            }).join('');
        }

        // Fit the selected option inside its existing fixed-width filter cell.
        function fitRankingSelectText(sel) {
            if (!sel) return;
            const option = sel.options[sel.selectedIndex];
            if (!option) return;
            if (!option.dataset.fullLabel) option.dataset.fullLabel = option.textContent;
            const value = sel.value;
            const fullLabel = option.dataset.fullLabel || option.textContent;
            const label = value === '__has__' ? fullLabel.replace(/\s+\(\d+\)$/, '') : value === '__green__' ? '绿色行' : value === '__white__' ? '白色行' : (value || '全部');
            option.textContent = label;
            const landscapePhone = window.matchMedia('(orientation:landscape) and (max-height:520px) and (max-width:1024px)').matches;
            if (landscapePhone) {
                // Phone landscape is a fixed 10px typography contract. Never run
                // the legacy min-5px shrink-to-fit path for any filter, including tags.
                const style = window.getComputedStyle(sel);
                const canvas = fitRankingSelectText.canvas || (fitRankingSelectText.canvas = document.createElement('canvas'));
                const ctx = canvas.getContext && canvas.getContext('2d');
                let measured = 0;
                if (ctx) {
                    ctx.font = (style.fontWeight || '400') + ' 10px ' + (style.fontFamily || 'sans-serif');
                    measured = ctx.measureText(label).width;
                } else {
                    measured = Array.from(label).reduce((sum, ch) => sum + 10 * (ch.charCodeAt(0) > 255 ? 1 : 0.55), 0);
                }
                sel.style.setProperty('font-size', '10px', 'important');
                sel.style.setProperty('background-position', 'calc(50% + ' + (measured / 2 + 0.75).toFixed(2) + 'px) center', 'important');
                return;
            }
            sel.style.fontSize = '';
            const style = window.getComputedStyle(sel);
            const base = parseFloat(style.fontSize) || 12;
            const canvas = fitRankingSelectText.canvas || (fitRankingSelectText.canvas = document.createElement('canvas'));
            const ctx = canvas.getContext && canvas.getContext('2d');
            const available = Math.max(8, sel.clientWidth - 8);
            let measured;
            if (ctx) { ctx.font = (style.fontWeight || '400') + ' ' + base + 'px ' + (style.fontFamily || 'sans-serif'); measured = ctx.measureText(label).width; }
            else measured = Array.from(label).reduce((sum, ch) => sum + base * (ch.charCodeAt(0) > 255 ? 1 : 0.55), 0);
            const fitted = Math.max(5, Math.min(base, base * available / Math.max(1, measured)));
            sel.style.setProperty('font-size', fitted.toFixed(2) + 'px', 'important');
            sel.style.setProperty('background-position', 'calc(50% + ' + (measured * fitted / base / 2 + 0.75).toFixed(2) + 'px) center', 'important');
        }
        function restoreRankingSelectOptions(sel) {
            if (!sel) return;
            Array.from(sel.options).forEach(option => {
                if (option.dataset.fullLabel) option.textContent = option.dataset.fullLabel;
            });
        }

        // Tag controls keep content-proportional widths inside the fixed tag column.
        // Their combined width never feeds back into the table's BASE/colgroup track.
        function fitLandscapeTagFilterControls() {
            const table = document.getElementById('rankingTable');
            const filterRow = document.getElementById('filterRow');
            if (!table || !filterRow ||
                !window.matchMedia('(orientation:landscape) and (max-height:520px) and (max-width:1024px)').matches) return;
            const cell = filterRow.querySelector('th.tag-filter-cell');
            if (!cell || table.classList.contains('rk-hide-' + (cell.cellIndex + 1))) return;
            const selects = Array.from(cell.querySelectorAll('select.tag-filter'));
            if (!selects.length) return;
            const canvas = fitLandscapeTagFilterControls.canvas ||
                (fitLandscapeTagFilterControls.canvas = document.createElement('canvas'));
            const ctx = canvas.getContext && canvas.getContext('2d');
            const needs = selects.map(sel => {
                const option = sel.options[sel.selectedIndex];
                if (!option) return 1;
                const full = option.dataset.fullLabel || option.textContent;
                const label = sel.value === '__has__' ? full.replace(/\s+\(\d+\)$/, '')
                    : (sel.value === '__green__' ? '绿色行' : sel.value === '__white__' ? '白色行' : (sel.value || '全部'));
                const style = window.getComputedStyle(sel);
                let width = 0;
                if (ctx) {
                    ctx.font = (style.fontWeight || '400') + ' 10px ' + (style.fontFamily || 'sans-serif');
                    width = ctx.measureText(label).width;
                } else {
                    width = Array.from(label).reduce((sum, ch) => sum + 10 * (ch.charCodeAt(0) > 255 ? 1 : 0.55), 0);
                }
                return Math.max(1, width + 10);
            });
            const total = needs.reduce((sum, width) => sum + width, 0);
            selects.forEach((sel, i) => {
                const ratio = total > 0 ? needs[i] / total : 1 / selects.length;
                sel.style.setProperty('width', 'calc(' + (ratio * 100).toFixed(4) + '% - ' +
                    (ratio * 2).toFixed(4) + 'px)', 'important');
                sel.style.setProperty('min-width', '0px', 'important');
                sel.style.setProperty('max-width', 'none', 'important');
            });
        }
        window.__rkFitLandscapeTagFilters = fitLandscapeTagFilterControls;
        function updateRankingFilterColumnWidths() {
            const table = document.getElementById('rankingTable');
            const filterRow = document.getElementById('filterRow');
            if (!table || !filterRow) return;

            // 先撤销上一次动态扩宽，再从当前断点下的真实 CSS 几何重新测基准。
            // 不再把首次加载时的 data-filter-base-width 永久当成桌面/手机共用基准。
            // One colgroup controls header, filter row and every body row.
            const landscape = window.matchMedia('(orientation:landscape) and (max-height:520px) and (max-width:1024px)').matches;
            let widthGroup = table.querySelector('colgroup');
            if (!widthGroup) {
                widthGroup = document.createElement('colgroup');
                table.insertBefore(widthGroup, table.tHead);
            }
            widthGroup.setAttribute('data-rk-widths', '1');
            while (widthGroup.children.length < 18) widthGroup.appendChild(document.createElement('col'));
            while (widthGroup.children.length > 18) widthGroup.removeChild(widthGroup.lastElementChild);
            // Landscape writes final track widths once; avoid clear-then-write table reflow.
            if (!landscape) Array.from(widthGroup.children).forEach(col => col.style.removeProperty('width'));
            const selects = Array.from(filterRow.querySelectorAll('select.col-filter'));
            selects.forEach(sel => {
                sel.style.removeProperty('width');
                sel.style.removeProperty('min-width');
                sel.style.removeProperty('max-width');
            });

            if (landscape) {
                // The landscape controller remains the sole colgroup owner, but
                // receives 10px measured minimums for the currently selected labels.
                // This prevents the old font shrinker from hiding long values in narrow tracks.
                const canvas = updateRankingFilterColumnWidths.canvas ||
                    (updateRankingFilterColumnWidths.canvas = document.createElement('canvas'));
                const ctx = canvas.getContext && canvas.getContext('2d');
                const minWidths = Array(18).fill(0);
                const labelFor = sel => {
                    const option = sel.options[sel.selectedIndex];
                    if (!option) return '';
                    const full = option.dataset.fullLabel || option.textContent;
                    return sel.value === '__has__' ? full.replace(/\s+\(\d+\)$/, '')
                        : (sel.value === '__green__' ? '绿色行' : sel.value === '__white__' ? '白色行' : (sel.value || '全部'));
                };
                const measure10 = sel => {
                    const label = labelFor(sel);
                    const style = window.getComputedStyle(sel);
                    if (ctx) {
                        ctx.font = (style.fontWeight || '400') + ' 10px ' + (style.fontFamily || 'sans-serif');
                        return ctx.measureText(label).width;
                    }
                    return Array.from(label).reduce((sum, ch) => sum + 10 * (ch.charCodeAt(0) > 255 ? 1 : 0.55), 0);
                };
                selects.forEach(sel => {
                    const index = Number(sel.dataset.col);
                    if (!Number.isInteger(index) || index < 0 || index >= 18 || index === 3) return;
                    minWidths[index] = Math.max(minWidths[index], Math.ceil(measure10(sel) + 14));
                });
                const tagCell = filterRow.querySelector('th.tag-filter-cell');
                // Selected tag labels are fitted inside the fixed shared tag track.
                // Their intrinsic text widths must not resize the track and shift
                // every following body column away from its header/filter column.
                window.__rkLandFilterMinWidths = minWidths;
                for (let i = 1; i <= 18; i++) table.style.removeProperty('--rk-filter-w' + i);
                table.__rankingDynamicWidthCols = [];
                if (typeof window.__rkLandApply === 'function') window.__rkLandApply();
            } else {
                window.__rkLandFilterMinWidths = null;
            const measure = sel => {
                const option = sel.options[sel.selectedIndex];
                if (!option) return 0;
                const full = option.dataset.fullLabel || option.textContent;
                const label = sel.value === '__has__' ? full.replace(/\s+\(\d+\)$/, '')
                    : (sel.value === '__green__' ? '绿色行' : sel.value === '__white__' ? '白色行' : (sel.value || '全部'));
                sel.style.fontSize = '';
                const style = window.getComputedStyle(sel);
                const base = parseFloat(style.fontSize) || 10;
                const canvas = updateRankingFilterColumnWidths.canvas || (updateRankingFilterColumnWidths.canvas = document.createElement('canvas'));
                const ctx = canvas.getContext && canvas.getContext('2d');
                let width = 0;
                if (ctx) { ctx.font = (style.fontWeight || '400') + ' ' + base + 'px ' + (style.fontFamily || 'sans-serif'); width = ctx.measureText(label).width; }
                else width = Array.from(label).reduce((sum, ch) => sum + base * (ch.charCodeAt(0) > 255 ? 1 : 0.55), 0);
                return width + 10;
            };

            const headerCells = table.tHead && table.tHead.rows[0]
                ? Array.from(table.tHead.rows[0].cells) : [];
            // Phone-landscape columns have fixed integer baselines in __rkLandApply;
            // reading 18 old responsive cells here only forces a stale layout pass.
            const baseWidths = landscape ? [] : headerCells.map(cell => cell.getBoundingClientRect().width);
            if (!landscape) {
                const priorBaseWidths = table.__rkBaseWidths || [];
                table.__rkBaseWidths = baseWidths.map((width, index) => width || priorBaseWidths[index] || 0);
            }
            const widths = new Map();
            selects.forEach(sel => {
                const cell = sel.closest('th');
                if (!cell) return;
                const index = cell.cellIndex;
                // Hidden table columns must not retain a select min-content width.
                // Three 42px tag selects otherwise keep a 126px track alive.
                if (table.classList.contains('rk-hide-' + (index + 1))) {
                    sel.style.setProperty('width', '0px', 'important');
                    sel.style.setProperty('min-width', '0px', 'important');
                    sel.style.setProperty('max-width', '0px', 'important');
                    return;
                }
                const need = measure(sel);
                if (sel.classList.contains('tag-filter')) {
                    sel.style.setProperty('width', 'calc((100% - 6px) / 3)', 'important');
                    sel.style.setProperty('min-width', '0px', 'important');
                    sel.style.setProperty('max-width', '100%', 'important');
                } else {
                    sel.style.setProperty('width', need.toFixed(1) + 'px', 'important');
                    sel.style.setProperty('min-width', need.toFixed(1) + 'px', 'important');
                    sel.style.setProperty('max-width', 'none', 'important');
                    widths.set(index, Math.max(widths.get(index) || 0, need));
                }
            });
            const tagCell = filterRow.querySelector('th.tag-filter-cell');
            if (tagCell) {
                // Three tag controls share one fixed track. Only their internal
                // widths respond to labels; the column grid remains common to
                // header, filter row and every body row.
                Array.from(tagCell.querySelectorAll('select.tag-filter')).forEach(sel => {
                    sel.style.setProperty('width', 'calc((100% - 6px) / 3)', 'important');
                    sel.style.setProperty('min-width', '0px', 'important');
                    sel.style.setProperty('max-width', '100%', 'important');
                });
            }

            // 供横屏整数列宽控制器读取；先清全量旧值，避免筛选文字变短后残留扩宽。
            for (let i = 0; i < 18; i++) table.style.removeProperty('--rk-filter-w' + (i + 1));
            widths.forEach((need, index) => {
                table.style.setProperty('--rk-filter-w' + (index + 1), need.toFixed(1) + 'px');
            });
            table.__rankingDynamicWidthCols = Array.from(widths.keys());

            if (landscape && typeof window.__rkLandApply === 'function') {
                // 横屏以 --w1..--w18 作为唯一列宽源；控制器会把动态筛选宽度纳入整数几何。
                window.__rkLandApply();
            } else {
                // Explicit zero for hidden columns; visible widths live on col elements, not 334 rows.
                for (let index = 0; index < 18; index++) {
                    const col = widthGroup.children[index];
                    if (table.classList.contains('rk-hide-' + (index + 1))) {
                        col.style.width = '0px';
                        continue;
                    }
                    const width = Math.max(baseWidths[index] || 0, widths.get(index) || 0);
                    col.style.width = width > 0 ? width.toFixed(1) + 'px' : '';
                }
            }

            // 冻结列 left 始终引用表级几何变量，而不是把某次渲染的 34/86px
            // 写进每个格子的内联 !important。旋转时横屏控制器重测并更新同一组变量，
            // 已渲染的表头、筛选行和所有数据行无需重建即可同步换算。
            // 竖屏拖动量与横屏拖动量仍分别由 --rk-shift / --rk-lshift 叠加。
            if (!landscape) {
                const head = table.tHead && table.tHead.rows[0];
                if (head) {
                    const a = head.querySelector('th.col-a');
                    const b = head.querySelector('th.col-b');
                    const c = head.querySelector('th.col-c');
                    if (a && b && c) {
                        const aWidth = a.getBoundingClientRect().width;
                        const bWidth = table.classList.contains('rk-hide-2') ? 0 : b.getBoundingClientRect().width;
                        if (aWidth > 0) {
                            table.style.setProperty('--rk-freeze-left-b', aWidth.toFixed(2) + 'px');
                            table.style.setProperty('--rk-freeze-left-c', (aWidth + bWidth).toFixed(2) + 'px');
                            const leftB = 'calc(var(--rk-freeze-left-b) + var(--rk-shift, 0px) + var(--rk-lshift, 0px))';
                            const leftC = 'calc(var(--rk-freeze-left-c) + var(--rk-shift, 0px) + var(--rk-lshift, 0px))';
                            table.querySelectorAll('.col-b').forEach(cell => cell.style.setProperty('left', leftB, 'important'));
                            table.querySelectorAll('.col-c').forEach(cell => cell.style.setProperty('left', leftC, 'important'));
                        }
                    }
                }
            }
            // 列显示切换会改变序号/书/分册的真实宽度；同步重算 left 与横屏 slide 基准。
            if (!table.__rankingClassObserver && window.MutationObserver) {
                const structuralClass = value => String(value||'').split(/\s+/)
                    .filter(name => name && !/^rk-hide-\d+$/.test(name)).sort().join(' ');
                let lastStructuralClass = structuralClass(table.className);
                let lastHideSignature = Array.from({length:18},(_,i)=>table.classList.contains('rk-hide-'+(i+1))?'1':'0').join('');
                table.__rankingClassObserver = new MutationObserver(() => {
                    const nextHideSignature = Array.from({length:18},(_,i)=>table.classList.contains('rk-hide-'+(i+1))?'1':'0').join('');
                    const hideChanged = nextHideSignature !== lastHideSignature;
                    if (hideChanged) lastHideSignature = nextHideSignature;
                    const nextStructuralClass = structuralClass(table.className);
                    if (!hideChanged && nextStructuralClass === lastStructuralClass) return;
                    lastStructuralClass = nextStructuralClass;
                    updateRankingFilterColumnWidths();
                });
                table.__rankingClassObserver.observe(table, { attributes: true, attributeFilter: ['class'] });
            }
            // 筛选项宽度可能刚更新；让列显隐宽度缓存下一帧采样，不阻塞当前交互帧。
            if (typeof window.__rkRefreshColMetrics === 'function') {
                requestAnimationFrame(() => window.__rkRefreshColMetrics());
            }
            }
            if (!table.__rankingClassObserver && window.MutationObserver) {
                const structuralClass = value => String(value||'').split(/\s+/)
                    .filter(name => name && !/^rk-hide-\d+$/.test(name)).sort().join(' ');
                let lastStructuralClass = structuralClass(table.className);
                table.__rankingClassObserver = new MutationObserver(() => {
                    const nextStructuralClass = structuralClass(table.className);
                    if (nextStructuralClass === lastStructuralClass) return;
                    lastStructuralClass = nextStructuralClass;
                    updateRankingFilterColumnWidths();
                });
                table.__rankingClassObserver.observe(table, { attributes: true, attributeFilter: ['class'] });
            }
        }

        function fitAllRankingSelects() {
            document.querySelectorAll('#rankingTable .col-filter').forEach(fitRankingSelectText);
        }

        // ===== 初始化下拉：每个 select 只初始化一次，change 用 onclick 防重复绑定 =====
        let filtersInitialized = false;
        window.addEventListener('resize', () => { updateRankingFilterColumnWidths(); fitAllRankingSelects(); }, { passive: true });
        function initColumnFilters(data) {
            const selects = document.querySelectorAll('#rankingTable .col-filter');

            selects.forEach(sel => {
                const colIdx = parseInt(sel.dataset.col, 10);
                const tagDim = sel.dataset.tag;
                const counts = {};

                if (tagDim) {
					data.forEach(row => {
						const v = getTagValues(row)[tagDim];
						if (v) counts[v] = (counts[v] || 0) + 1;
					});
					// 该维度「有值」的总数
					counts['__has__'] = data.filter(row => (getTagValues(row)[tagDim] || '') !== '').length;
                    if(tagDim==='read'&&!Object.prototype.hasOwnProperty.call(counts,'在读'))counts['在读']=0;
				} else {
                    data.forEach(row => {
                        const v = getRowValues(row)[colIdx];
                        if (v !== '' && v !== undefined && v !== null) {
                            counts[v] = (counts[v] || 0) + 1;
                        }
                    });
                }

                if (colIdx === 0 && !tagDim) {
                    counts['__green__'] = data.filter(r => r.green === true).length;
                    counts['__white__'] = data.filter(r => r.green === false).length;
                }

                // 保留当前选中值 & 首个「全部」文案
                const currentVal = sel.value;
                const firstOpt = sel.querySelector('option');
                const allText = firstOpt ? firstOpt.textContent : '全部';
                sel.innerHTML = `<option value="">${allText}</option>`;

                const hasLabel = tagDim === 'edge' ? '刷边总'
               : tagDim === 'leather' ? '真皮总'
               : tagDim === 'read' ? '阅读总' : '总';

				Object.keys(counts).sort((a, b) => {
					if (a === '__has__') return -1;
					if (b === '__has__') return 1;
					const order = { '__green__': 0, '__white__': 1 };
					if (a in order || b in order) {
						return (a in order ? order[a] : 99) - (b in order ? order[b] : 99);
					}
					const na = parseFloat(a), nb = parseFloat(b);
					return !isNaN(na) && !isNaN(nb) ? na - nb : a.localeCompare(b, 'zh-Hans-CN');
				}).forEach(v => {
					const opt = document.createElement('option');
					opt.value = v;
					opt.textContent = v === '__has__' ? `${hasLabel} (${counts[v]})`
									: v === '__green__' ? `绿色行 (${counts[v]})`
									: v === '__white__' ? `白色行 (${counts[v]})`
									: `${v} (${counts[v]})`;
					sel.appendChild(opt);
				});

                // 尽量恢复原选中值（若仍在选项中）
                if (currentVal && Array.from(sel.options).some(o => o.value === currentVal)) {
                    sel.value = currentVal;
                }

                // Keep the native select and its column width fixed; fit only its label font.
                fitRankingSelectText(sel);
                // 只绑定一次
                if (!sel.dataset.bound) {
                    sel.dataset.bound = '1';
                    sel.addEventListener('pointerdown', () => restoreRankingSelectOptions(sel));
                    sel.addEventListener('mousedown', () => restoreRankingSelectOptions(sel));
                    sel.addEventListener('blur', () => fitRankingSelectText(sel));
                    sel.addEventListener('change', () => {
                        if (sel.dataset.tag && sel.value === '') {
                            // 标签三维度独立组合：选“全部”只清当前维度，保留另外两个维度的筛选。
                            const allSelects = Array.from(document.querySelectorAll('#rankingTable .col-filter'));
                            const currentIndex = allSelects.indexOf(sel);
                            try {
                                const snapshot = JSON.parse(sessionStorage.getItem(REFRESH_KEY) || 'null');
                                if (snapshot && snapshot.ranking && Array.isArray(snapshot.ranking.filters) && currentIndex >= 0) {
                                    snapshot.ranking.filters[currentIndex] = '';
                                    sessionStorage.setItem(REFRESH_KEY, JSON.stringify(snapshot));
                                }
                                if (reloadSnapshot && reloadSnapshot.ranking && Array.isArray(reloadSnapshot.ranking.filters) && currentIndex >= 0) {
                                    reloadSnapshot.ranking.filters[currentIndex] = '';
                                }
                            } catch (e) {}
                        }
                        applyAllColumnFilters();
                    });
                }
            });
            updateRankingFilterColumnWidths();
            fitAllRankingSelects();
            filtersInitialized = true;
        }

        // ===== 应用全部筛选（大分类 + 标签三维度 AND + 其它列） =====
        function applyAllColumnFilters() {
            fitAllRankingSelects();
            const filters = {};
            const tagFilters = {};
            document.querySelectorAll('#rankingTable .col-filter').forEach(sel => {
                const colIdx = parseInt(sel.dataset.col, 10);
                const tagDim = sel.dataset.tag;
                if (tagDim) {
                    if (sel.value !== '') tagFilters[tagDim] = sel.value;
                } else if (sel.value !== '') {
                    filters[colIdx] = sel.value;
                }
            });

            const baseData = filterRankingByCategory(allRankingData, currentRankCategory);
            const searchInput = document.getElementById('rankingSearch');
            const keyword = searchInput ? searchInput.value.trim().toLowerCase() : '';
            // 连续片段匹配：输入字符串作为连续子串出现在书名、分册或作者中即显示；去首尾空格，空输入全显
            const filtered = baseData.filter(row => {
                if (keyword && !row.name.toLowerCase().includes(keyword) && !String(row.vol || '').toLowerCase().includes(keyword) && !row.author.toLowerCase().includes(keyword)) return false;
                const vals = getRowValues(row);
                const tags = getTagValues(row);

                for (const [dim, val] of Object.entries(tagFilters)) {
					if (val === '__has__') {
						if ((tags[dim] || '') === '') return false;
					} else {
						if (tags[dim] !== val) return false;
					}
				}

                return Object.entries(filters).every(([colStr, val]) => {
                    const colIdx = Number(colStr);
                    if (colIdx === 0) {
                        if (val === '__green__') return row.green === true;
                        if (val === '__white__') return row.green === false;
                        return String(vals[0]).trim() === String(val).trim();
                    }
                    return String(vals[colIdx]).trim() === String(val).trim();
                });
            });

            renderRanking(sortFilteredRankingRows(filtered));
            // renderRanking 会重建 tbody；必须在重建后重新应用列宽与冻结列偏移，
            // 否则新数据行仍是旧宽度，横向滚动时表头/筛选行/表体错位。
            updateRankingFilterColumnWidths();
            fitAllRankingSelects();
        }
        function sortRanking(colIdx){
            if(lastSortCol!==colIdx){lastSortCol=colIdx;sortState={[colIdx]:'asc'};}
            else if(sortState[colIdx]==='asc')sortState={[colIdx]:'desc'};
            else{lastSortCol=null;sortState={};}
            syncRankingSortIndicators();applyAllColumnFilters();
        }

        // ===== 加载 data.json（由 tools/build-data.py 从 书.xlsx / 排名.csv 预先生成） =====
        const dataStatus = document.getElementById('dataStatus');
        function showDataStatus(text, isError) {
            if (!dataStatus) return;
            dataStatus.textContent = text;
            dataStatus.style.display = text ? 'block' : 'none';
            dataStatus.style.color = isError ? '#c0392b' : '#888';
        }
        showDataStatus('数据加载中…', false);

        fetch('./data.json')
            .then(r => { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
            .then(data => {
                // 总览 / 分类 / 阅读记录等数值（按元素 id 填充）
                for (const [id, value] of Object.entries(data.values || {})) {
                    const el = document.getElementById(id);
                    if (el) el.textContent = value;
                }
                // 硬件总支出卡与书房总投入里的硬件设施投入同值
                const furnitureTotal = document.getElementById('furnitureTotal');
                if (furnitureTotal && data.values) furnitureTotal.textContent = data.values.grandHardwareCost || '';
                // 阅读甘特条位置
                for (const [id, pos] of Object.entries(data.bars || {})) {
                    const el = document.getElementById(id);
                    if (el) { el.style.left = pos.left; el.style.width = pos.width; }
                }
                // 排行榜
                allRankingData = data.ranking || [];
                window.allRankingData = allRankingData;
                // 浏览器刷新且当前界面不是排行榜时，恢复排行榜的分类/筛选/搜索/排序（当前页则默认重置）
                const rs = (reloadSnapshot && (returningFromV2 || initialTab !== 'ranking')) ? reloadSnapshot.ranking : null;
                if (rs && rs.cat) {
                    currentRankCategory = rs.cat;
                    document.querySelectorAll('.ranking-tab-btn').forEach(b =>
                        b.classList.toggle('active', b.dataset.rankCat === rs.cat));
                }
                const base = filterRankingByCategory(allRankingData, currentRankCategory);
                initColumnFilters(base);syncRankingSortIndicators();
                if (rs) {
                    document.querySelectorAll('#rankingTable .col-filter').forEach((sel, i) => {
                        const v = (rs.filters || [])[i] || '';
                        if (v && Array.from(sel.options).some(o => o.value === v)) sel.value = v;
                    });
                    const si = document.getElementById('rankingSearch');
                    if (si) si.value = rs.search || '';
                    lastSortCol=null;sortState={};
                    if(rs.sortCol!==null&&rs.sortCol!==undefined&&rs.sortState&&(rs.sortState[rs.sortCol]==='asc'||rs.sortState[rs.sortCol]==='desc')){
                        lastSortCol=Number(rs.sortCol);sortState={[lastSortCol]:rs.sortState[rs.sortCol]};
                    }
                    syncRankingSortIndicators();applyAllColumnFilters();
                } else {
                    renderRanking(base);
                }
                showDataStatus('', false);
                if (returningFromV2) {
                    const returnY = tabScrollPos[initialTab] || 0;
                    requestAnimationFrame(() => requestAnimationFrame(() => {
                        window.scrollTo({ top: returnY, behavior: 'instant' });
                    }));
                }
            })
            .catch(err => {
                console.error('数据加载失败:', err);
                showDataStatus('数据加载失败：' + err.message + '，请刷新页面重试。', true);
                if (rBody) rBody.innerHTML = `<tr><td colspan="18" style="color:red;">数据加载失败：${err.message}</td></tr>`;
            });

        // 排行榜搜索（书名 / 作者）
        const rankingSearch = document.getElementById('rankingSearch');
        if (rankingSearch) {
            rankingSearch.addEventListener('input', applyAllColumnFilters);
        }

        // ================= 鼠标拖拽滑动功能 =================
        const slider = document.getElementById('rankingContainer');
        let isDown = false; let startX; let scrollLeft;
        if (slider) {
            slider.addEventListener('mousedown', (e) => { isDown = true; startX = e.pageX - slider.offsetLeft; scrollLeft = slider.scrollLeft; });
            slider.addEventListener('mouseleave', () => { isDown = false; });
            slider.addEventListener('mouseup', () => { isDown = false; });
            slider.addEventListener('mousemove', (e) => {
                if (!isDown) return;
                e.preventDefault();
                const x = e.pageX - slider.offsetLeft;
                slider.scrollLeft = scrollLeft - (x - startX);
            });
        }
    

        // 离开/刷新前保存四界面状态快照（点标题整体刷新时不保存）
        function captureRefreshState() {
            if (overallResetting || !currentTab) return;
            tabScrollPos[currentTab] = window.scrollY;
            const expanded = {};
            document.querySelectorAll('.cat-panel').forEach(p => {
                expanded[p.id] = Array.from(p.querySelectorAll('.accordion-item'))
                    .findIndex(i => i.classList.contains('active'));
            });
            const activeCatBtn = document.querySelector('.cat-tab-btn.active');
            const snap = {
                currentTab,
                scroll: { ...tabScrollPos },
                ranking: {
                    cat: currentRankCategory,
                    search: rankingSearch ? rankingSearch.value : '',
                    filters: Array.from(document.querySelectorAll('#rankingTable .col-filter')).map(sel => sel.value),
                    sortState: { ...sortState },
                    sortCol: lastSortCol
                },
                categories: {
                    activeCat: activeCatBtn ? activeCatBtn.getAttribute('data-cat') : 'cat-fantasy',
                    expanded
                }
            };
            try { sessionStorage.setItem(REFRESH_KEY, JSON.stringify(snap)); } catch (e) {}
        }
        window.addEventListener('beforeunload', captureRefreshState);
        window.addEventListener('pagehide', captureRefreshState);
        // 打开新版前先落盘四页快照；新版返回时按普通页间往返恢复，而非按刷新重置。
        document.querySelectorAll('a[href*="ranking-v2.html"]').forEach(link => {
            link.addEventListener('click', () => {
                captureRefreshState();
                try { sessionStorage.setItem('llllll-opening-ranking-v2', '1'); } catch (e) {}
            });
        });


// 阅读记录展示：状态只由首段开始日期与末段结束日期是否齐全决定；不改源记录/统计。
(function initReadingRecordPresentation(){
    function init(){
        var nav=document.querySelector('#reading .reading-year-nav');
        var buttons=nav?Array.prototype.slice.call(nav.querySelectorAll('[data-year]')):[];
        function activate(year){
            buttons.forEach(function(btn){var active=btn.getAttribute('data-year')===String(year);btn.classList.toggle('is-active',active);btn.setAttribute('aria-pressed',active?'true':'false');});
        }
        var currentYear=String(new Date().getFullYear());
        activate(buttons.some(function(btn){return btn.getAttribute('data-year')===currentYear;})?currentYear:'2027');
        buttons.forEach(function(btn){btn.addEventListener('click',function(){var year=btn.getAttribute('data-year');activate(year);var target=document.getElementById('read-'+year);if(target)target.scrollIntoView({behavior:'smooth',block:'start'});});});
        fetch('reading-records.json').then(function(response){if(!response.ok)throw new Error('reading records unavailable');return response.json();}).then(function(data){
            Object.keys(data.years||{}).forEach(function(year){
                var records=(data.years[year]&&data.years[year].records)||[];
                records.forEach(function(record,index){
                    var periods=Array.isArray(record.periods)?record.periods:[];
                    var first=periods.length?periods[0]:[];
                    var last=periods.length?periods[periods.length-1]:[];
                    function hasDate(value){return !!value&&String(value).trim()!=='-';}
                    var complete=hasDate(first[0])&&hasDate(last[1]);
                    var node=document.getElementById('g'+year.slice(-2)+'book'+(index+1)+'Status');
                    if(node){node.textContent=complete?'':'在读';node.hidden=complete;}
                });
            });
        }).catch(function(error){console.warn('阅读记录状态展示加载失败:',error);});
    }
    if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init,{once:true});else init();
})();
