const d=require('../../data.js');
// 列宽按内容长短收紧（18rpx字）：书/分册可两行故大幅收窄，其余列一行完整显示、
// 两边不留空；标签列放得下最长胶囊组合「侧书口花纹+牛皮+已读」，表头含排序箭头完整
const COLS=[
 {t:'序号',w:76,k:'no'},{t:'书',w:162,k:'name'},{t:'分册',w:141,k:'vol'},{t:'标签',w:228,k:'tag'},
 {t:'国籍',w:84,k:'nat'},{t:'作者',w:164,k:'author'},{t:'字数-w',w:92,k:'words'},{t:'页数',w:64,k:'pages'},
 {t:'价格',w:64,k:'price'},{t:'每页字数',w:94,k:'wpp'},{t:'每个字价格',w:112,k:'ppw'},
 {t:'字数占比',w:94,k:'wRatio',pct:1},{t:'页数占比',w:94,k:'pRatio',pct:1},{t:'价格占比',w:94,k:'prRatio',pct:1},
 {t:'每页字数占比',w:132,k:'wppRatio',pct:1},{t:'每个字价格占比',w:148,k:'ppwRatio',pct:1},
 {t:'总比例',w:80,k:'total'},{t:'排名',w:64,k:'rank'}];
const SLIDE_MAX=COLS[1].w+COLS[2].w; // 书+分册可滑动隐藏的总宽，序号不动
// 几何 CSS 变量串：挂在 page-root，WXSS 里 slide 裁切区/表宽、右列容器宽、
// 右列各列宽都读变量。setData 改变量即时生效（首屏恢复隐藏列、面板勾选后
// 列宽立刻变），不给 WXS 独占的六个节点绑 inline style，transform 不受影响；
// WXS 拖动时写的 inline width 仍优先，面板关闭时由 drag.refresh 同步（见 WXML）
function geoStyle(slideW,restW,colW,d){
 d=d||1;const r2=v=>Math.round(v*100)/100;
 let s='--slidew:'+slideW+'rpx;--restw:'+restW+'rpx;--d:'+r2(d);
 for(let i=0;i<COLS.length;i++)s+=';--cw'+i+':'+colW[i]+'rpx';
 // 横屏行高/表头/字号按手机端横屏固定值(2026-12-25纠错:1rpx=1.136px,
 // 目标rpx=px*0.880;行24px/表头26/筛选24/表字9.7/头字9/筛选字10);
 // 列宽仍走密度d不变,竖屏d=1走原公式不变
 if(d<1){s+=';--rowh:21.1rpx;--rowh2:42.2rpx;--headh:22.9rpx;--filterh:21.1rpx;--headsum:44rpx;--headbarh:46.6rpx;--cellh:22rpx;--tfont:8.5rpx;--hfont:7.9rpx;--ffont:8.8rpx;--tagfont:8.5rpx;--fpickh:17.6rpx;--fpickh2:18.5rpx;--fpad:2.6rpx';}
 else{s+=';--rowh:'+r2(46*d)+'rpx;--rowh2:'+r2(92*d)+'rpx;--headh:'+r2(44*d)+'rpx;--filterh:'+r2(40*d)+
  'rpx;--headsum:'+r2(84*d)+'rpx;--headbarh:'+r2(84*d+3)+'rpx;--cellh:'+r2(48*d)+'rpx;--tfont:'+r2(20*d)+
  'rpx;--hfont:'+r2(18*d)+'rpx;--ffont:'+r2(17*d)+'rpx;--tagfont:'+r2(19*d)+'rpx;--fpickh:'+r2(32*d)+'rpx;--fpickh2:'+r2(34*d)+'rpx;--fpad:'+r2(4*d)+'rpx';}
 return s;}
const ROW_H=46; // 行高rpx（横屏按密度缩放，见onResize）；虚拟列表大缓冲槽位回收，见renderSlots
const RANGES={all:null,fantasy:[[1,47]],poetry:[[57,57],[64,64],[66,106],[110,126],[135,137],[146,147]],
 literature:[[48,56],[58,63],[65,65],[107,109],[127,134],[138,145],[148,274]],scifi:[[275,334]]};
const NUMERIC_KEYS=new Set(['words','pages','price','wpp','ppw','wRatio','pRatio','prRatio','wppRatio','ppwRatio','total','rank']);
function inRanges(n,rs){return !rs||rs.some(r=>n>=r[0]&&n<=r[1])}
function val(row,i){if(i===3)return (row.edgeType||'')+(row.leatherType||'')+(row.readStatus||'');const v=row[COLS[i].k];return v==null?'':String(v)}
function disp(row,i){const v=val(row,i),n=parseFloat(v);
 if(COLS[i].pct)return isNaN(n)?v:(n*100).toFixed(4)+'%';
 if(isNaN(n))return v;
 const k=COLS[i].k;
 if(k==='wpp')return n.toFixed(1);
 if(k==='ppw')return n.toFixed(4);
 if(k==='total')return n.toFixed(4);
 if(k==='words')return n.toFixed(1);
 return v}
// 文字换行可变行高(2026-12-25):按可见列宽估算每格行数(CJK=1em、
// 数字字母约0.55em、点0.3em,乘1.06安全系数),行高=max(基准行高,
// 最大行数*行距+内边距);tops为前缀和,虚拟列表槽位top/h、bodyH、
// 滚动首行二分查找都走它。列显隐/横竖屏变化时重算
function textW(str,fs){let w=0;for(const ch of String(str)){const c=ch.codePointAt(0);
 w+=fs*(c>0x2e7f?1:(ch==='.'?0.3:ch==='%'?0.9:ch==='-'?0.4:0.55));}return w*1.06;}
Page({data:{theme:'light',themeMode:'auto',themeLabel:'🌓 自动',cols:COLS,
 tabs:[{k:'all',n:'📊 总排行'},{k:'fantasy',n:'🐉 奇幻'},{k:'poetry',n:'🖋️ 诗&戏剧&中短篇&书信集'},{k:'literature',n:'🏛️ 文学'},{k:'scifi',n:'🚀 科幻'}],
 cat:'all',keyword:'',noSlots:[],slideSlots:[],restSlots:[],bodyH:0,count:0,sortCol:-1,sortDir:'',shift:0,slideW:SLIDE_MAX,
 rpxFactor:0.5,restView0Px:0,restContentPx:0,landscape:false,density:1,noW:76,safeRpx:0,safeStyle:'',landFix:false,geoShow:true,
 restW:COLS.slice(3).reduce((s,c)=>s+c.w,0),
 geometryVersion:0,
 geoStyle:geoStyle(SLIDE_MAX,COLS.slice(3).reduce((s,c)=>s+c.w,0),COLS.map(c=>c.w)),
 filters:{},tagFilters:{},filterDisplay:COLS.map(()=> '全部'),tagFilterDisplay:{edge:'刷边·全部',leather:'真皮·全部',read:'阅读·全部'},colVis:COLS.map(()=>true),hiddenCount:0,colPanelShow:false,hintShow:false,selShow:false,selTitle:'',selOptions:[],selKeyword:'',selValue:'',stuck:false},
 onLoad(){const sys=wx.getSystemInfoSync();
  this._screenShort=Math.min(sys.screenWidth||sys.windowWidth,sys.screenHeight||sys.windowHeight);
  this._screenLong=Math.max(sys.screenWidth||sys.windowWidth,sys.screenHeight||sys.windowHeight);
  this.applyWindow(sys.windowWidth,sys.windowHeight,sys);
  // 窗口=一屏可见行+80行缓冲（上下各约40行）：快速下滑时渲染延迟也追不上缓冲，
  // 不再露空白；槽位回收使滑动时setData量与窗口大小无关，只更新被回收的少数槽位
  this._busy=false;this._pendingStart=null;
  this._allRows=[];this._start=0;this._slotRow=[];this._processedFirst=-999;this._scrollTop=0;this._tableTop=null;
  this._hiddenCols=[11,12,13,14,15];try{wx.removeStorageSync('rkHiddenColsV2');}catch(e){} // 每次进入默认隐藏五占比列，不记上次
  this.applyColVis(this._hiddenCols,true);
  this.buildOptions();this.apply();},
 // 横竖屏（2026-12-24取消双指放大改自由横屏）：rpx以屏宽为750，横屏
 // 若不处理只是等比放大、看不到更多列。横屏按短边/长边密度缩放表格
 // 几何（列宽/行高/字号），物理大小与竖屏一致、横向多看约一倍列；
 // 竖屏密度1与原来完全一致。旋转时重置横滑位置（shift/restX归零并
 // 重建表头/表体节点清WXS inline几何），防旧px几何残留露空白/错位
 applyWindow(w,h,sys){const land=w>h;
  const d=land?Math.max(0.34,Math.min(1,(this._screenShort||h)/(this._screenLong||w)*0.91)):1; // ×0.91横屏密度(2026-12-25用户指字太小,由0.82提高,物理约竖屏91%)
  this._rpx=w/750;this._winW=w;this._winH=h;this._landscape=land;this._d=d;this._rowH=land?21.1:ROW_H; // 横屏行高21.1rpx同geoStyle--rowh
  this._win=Math.min(160,Math.ceil(h/(this._rowH*this._rpx))+80);
  // 横屏安全区（灵动岛）：page-root左右padding=env(safe-area-inset-*)，
  // 几何公式必须扣掉这段（rpx），否则右列视窗算宽、列错位露空白。
  // safeArea与CSS env同源；竖屏左右为0不扣。旋转另一侧岛在右同样扣总和
  const si=getApp().safeInfo();const safePx=land?si.L+si.R:0; // 与CSS --safeL/--safeR同源，env为0也不错位
  this._safeRpx=Math.round(safePx/this._rpx*100)/100;
  this.setData({rpxFactor:this._rpx,landscape:land,density:d,noW:Math.round(76*d*100)/100,safeRpx:this._safeRpx,safeStyle:si.style});},
 onResize(res){const wasLand=this._landscape;this.handleResize(res.size.windowWidth,res.size.windowHeight);if(wasLand!=null&&(res.size.windowWidth>res.size.windowHeight)!==wasLand&&!(this._pendingRow>0))getApp().restoreScrollFrac(this,this._scrollFrac||0);this._land=res.size.windowWidth>res.size.windowHeight;getApp().checkRpxBase(this,'/pages/ranking/ranking');},
 // 旋转重建：记录当前首行→重算密度/安全区/列宽→销毁表头表体节点清WXS
 // inline几何→虚拟列表全量重渲染→实测后滚回原行。onShow也会调（在别的
 // tab旋转时本页onResize可能不触发，切回来靠尺寸比对补上）
 handleResize(w,h){
  if(!w||!h||(Math.abs(w-this._winW)<2&&Math.abs(h-this._winH)<2))return;
  const wasLand=this._landscape;
  let sys=null;try{sys=wx.getSystemInfoSync();}catch(e){}
  if(sys&&sys.screenWidth){this._screenShort=Math.min(sys.screenWidth,sys.screenHeight);
   this._screenLong=Math.max(sys.screenWidth,sys.screenHeight);}
  const rowPxOld=(this._rowH||ROW_H)*(this._rpx||0.5);
  this._pendingRow=((w>h)!==wasLand&&this._tableTop!=null&&rowPxOld>0)?
   Math.max(0,this.rowAtPx(this._scrollTop-this._tableTop)):null;
  this.applyWindow(w,h,sys);
  if(this._landscape!==wasLand){
   this._tableTop=null;this._headTop=null;this._processedFirst=-999;
   this.setData({shift:0,geoShow:false,stuck:false,restView0Px:0,restContentPx:0},()=>{
    this.applyColVis(this._hiddenCols||[11,12,13,14,15],true);
    this.setData({geoShow:true},()=>{if(this._allRows&&this._allRows.length)this.renderAll();this.measureTable();});});
  }else{this.applyColVis(this._hiddenCols||[11,12,13,14,15],true);
   if(this._allRows&&this._allRows.length)this.renderAll();}},
 onReady(){this.measureTable();},
 onHide(){ // 切 tab 时关闭自绘筛选面板并清定时器，绝不残留到别的界面
  if(this.data.selShow)this.setData({selShow:false,selOptions:[]});
  if(this.data.colPanelShow)this.setData({colPanelShow:false});
  clearTimeout(this._searchTimer);},
 noop(){},
 onShow(){try{const tb=this.getTabBar&&this.getTabBar();if(tb)tb.setData({selected:1});}catch(e){}if(this.data.selShow)this.setData({selShow:false});this.setData({theme:getApp().globalData.theme,themeMode:getApp().globalData.themeMode,themeLabel:getApp().themeLabel()});
  if(this._nonce!==getApp().globalData.refreshNonce){this._nonce=getApp().globalData.refreshNonce;
   if(!getApp().globalData.rankFilter)this.applyColVis([11,12,13,14,15],true);this.setData({cat:'all',keyword:'',filters:{},tagFilters:{},sortCol:-1,sortDir:''},()=>{this.buildOptions();this.apply();});}
  const f=getApp().globalData.rankFilter;
  if(f){getApp().globalData.rankFilter=null;
   const tf={};tf[f]='__has__';
   this.setData({cat:'all',keyword:'',filters:{},tagFilters:tf},()=>{this.buildOptions();this.apply();});}
  try{const sys=wx.getSystemInfoSync();this.handleResize(sys.windowWidth,sys.windowHeight);}catch(e){}
  this.measureTable();setTimeout(()=>this.measureTable(),300);getApp().checkRpxBase(this,'/pages/ranking/ranking');getApp().consumeScrollRestore(this,'/pages/ranking/ranking');},
 measureTable(){ // 表体/吸顶条绝对位置（px）：同一次查询拿视口滚动量，避免用过期_scrollTop算偏
  const q=wx.createSelectorQuery();
  q.selectViewport().scrollOffset();
  q.select('.table-wrap').boundingClientRect();
  q.select('.head-bar').boundingClientRect();
  // 右列滑动上限实测锚定（2026-12-23排名后空白两种状态都有）：公式按
  // 750-30-76-(303-shift)算视窗、1568算内容宽，真机仍多滑出约20rpx
  // 空白，说明实际渲染几何与公式有差。改量真实节点：视窗取表头/表体
  // 裁切区较宽者、内容右缘取排名格右缘相对内层左缘的较小者，上限=
  // 内容右缘-当前视窗，隐藏/不隐藏都贴边停住。shift只在手势结束同步，
  // 测量都在onReady/onShow（非拖动中），view0=当前视窗-shift*rpx
  q.select('.rest-clip').boundingClientRect();
  q.select('.rest-head').boundingClientRect();
  q.select('.rest-head-inner').boundingClientRect();
  q.select('.rest-table').boundingClientRect();
  const lastVis=COLS.map((c,i)=>i).filter(i=>i>=3&&this.data.colVis[i]).pop()||17;
  q.select('.rest-head-inner .rth.c'+lastVis).boundingClientRect();
  q.select('.rest-table .rtd.c'+lastVis).boundingClientRect();
  q.exec(res=>{if(res&&res[0]&&res[1]){
   this._scrollTop=res[0].scrollTop;
   if(res[3]&&res[4]&&res[5]&&res[6]&&res[7]&&res[8]){
    const view0=Math.max(res[3].width,res[4].width)-this.data.shift*this._rpx;
    const content=Math.min(res[7].width,res[8].width); // width 不受 translateX(transform) 影响，避免把 restX 误算进内容宽
    if(view0>50&&content>50&&content<2000&&
       (Math.abs(view0-this.data.restView0Px)>0.5||Math.abs(content-this.data.restContentPx)>0.5))
     this.setData({restView0Px:view0,restContentPx:content});
    // 列少放大填满的实测校准：竖版保持只收缩（内容比视窗宽>1.5px
    // 记负校准，_fillExtraRpx恒<=0，至多2次），不动竖版。横版双向
    // 精确对齐且死区不对称（2026-12-28排名旁一点点缝）：diff=视窗
    // -内容，diff>0即有缝必须继续补回不清零不罢休；只在内容比视窗
    // 宽0~0.5px（diff在[-0.5,0]）时停，目标diff=-0.5px，即最多宽
    // 出0.5px藏在右边框底下、排名数字不裁；偏宽超0.5px则收缩回
    // 该目标。至多4次；防重入——校准后同一布局签名（视窗|内容
    // 取整）的重复量测直接跳过，等新布局量测签名变化才允许下一次，
    // 防多入口叠加收缩/放大
    if(this._restScaled&&this._rpx>0){
     const viewPx=Math.max(res[3].width,res[4].width);
     const diff=viewPx-content;
     if(this._landscape){
      const sig=Math.round(viewPx*2)+'|'+Math.round(content*2);
      if(this._fillPendingSig&&sig===this._fillPendingSig){/*同布局重复量测，跳过*/}
      else{this._fillPendingSig=null;
       if((diff>0.02||diff<-0.5)&&(this._fillTries||0)<4){
        this._fillTries=(this._fillTries||0)+1;
        this._fillPendingSig=sig;
        this._fillExtraRpx=Math.max(-40,Math.min(40,(this._fillExtraRpx||0)+(diff+0.5)/this._rpx));
        this.applyColVis(this._hiddenCols||[],true,true);}}}
     else if((this._fillTries||0)<2&&diff<-1.5){
      this._fillTries=(this._fillTries||0)+1;
      this._fillExtraRpx=Math.min(0,(this._fillExtraRpx||0)+diff/this._rpx);
      this.applyColVis(this._hiddenCols||[],true,true);}}}
   this._tableTop=res[1].top+res[0].scrollTop;
   if(res[2]){this._headTop=res[2].top+res[0].scrollTop;
    const stuck=this._scrollTop>=this._headTop-1;
    if(stuck!==this.data.stuck)this.setData({stuck});}
   if(this._pendingRow!=null){const r=this._pendingRow;this._pendingRow=null;
    if(r>0&&this._tableTop!=null){const top=this._tableTop+((this._rowTops&&this._rowTops[r])||r*this._rowH)*this._rpx;
     this._scrollTop=top;wx.pageScrollTo({scrollTop:top,duration:0});
     this._processedFirst=-999;setTimeout(()=>this.onPageScroll({scrollTop:top}),60);}}}});},
 onPageScroll(e){const st=e.scrollTop;this._scrollTop=st;getApp().noteScroll(this,st);
  const stuck=this._headTop!=null&&st>=this._headTop-1;
  if(stuck!==this.data.stuck)this.setData({stuck});
  if(this._tableTop==null||!this._allRows.length)return;
  const rowPx=this._rowH*this._rpx;
  const first=this.rowAtPx(st-this._tableTop);
  // 滚动不到2行不处理；setData合并（见renderSlots）防队列积压
  if(Math.abs(first-this._processedFirst)<2)return;
  this._processedFirst=first;
  const count=this._allRows.length,win=Math.min(this._win,count);
  const maxStart=Math.max(0,count-win);
  // 目标窗口：可见区上方留约40行缓冲；按速度预判200ms后位置提前到位（上限35行）
  let start=first-40;
  const now=Date.now();
  if(this._lastScroll&&now>this._lastScroll.t){
   const v=(st-this._lastScroll.top)/(now-this._lastScroll.t); // px/ms
   start+=Math.max(-35,Math.min(35,Math.round(v*200/rowPx)));}
  this._lastScroll={top:st,t:now};
  // 安全钳制：窗口必须覆盖可见区上下各至少6行，快速甩动也不露空白
  const visible=Math.ceil((this._winH||667)/rowPx);
  const lo=Math.max(0,Math.min(maxStart,first+visible+6-win));
  const hi=Math.max(0,Math.min(maxStart,first-6));
  start=Math.max(lo,Math.min(Math.max(lo,hi),start));
  if(start!==this._start)this.renderSlots(start);},
 computeHeights(){
  const land=this._landscape,fs=land?8.5:20,lineH=fs*1.2,base=this._rowH||ROW_H;
  const colW=this._colW||COLS.map(c=>c.w*(this._d||1)),colVis=this.data.colVis;
  const hs=[],tops=[];let acc=0;
  (this._allRows||[]).forEach(r=>{
   let lines=1;
   for(let i=0;i<COLS.length;i++){
    if(!colVis[i])continue;
    if(i===3){const tags=[r.edge,r.leather,r.read].filter(Boolean);
     if(tags.length){const tfs=land?8.5:19;
      const tw=tags.reduce((a,t)=>a+textW(t,tfs)+tfs*0.7,0)+(tags.length-1)*4;
      const tl=Math.ceil(tw/Math.max(10,colW[i]-6));
      lines=Math.max(lines,Math.ceil(tl*(tfs*1.2+2)/lineH));}
     continue;}
    const txt=i===0?r.no:(i<=2?r.slide[i-1]:r.cells[i-3]);
    const pad=(i===1||i===2)?(land?5.6:12):(land?2.5:6);
    const cw=Math.max(8,colW[i]-pad);
    lines=Math.max(lines,Math.ceil(textW(txt,fs)/cw));}
   const h=Math.round(Math.max(base,lines*lineH+(land?1:4))*10)/10;
   hs.push(h);tops.push(Math.round(acc*10)/10);acc+=h;});
  this._rowHs=hs;this._rowTops=tops;this._bodyH=Math.round(acc*10)/10;},
 rowAtPx(px){ // 表体相对px -> 行号(二分查找前缀和)
  const tops=this._rowTops||[];if(!tops.length)return 0;
  const y=px/(this._rpx||0.5);let lo=0,hi=tops.length-1;
  while(lo<hi){const mid=(lo+hi+1)>>1;if(tops[mid]<=y)lo=mid;else hi=mid-1;}
  return lo;},
 refreshSlots(){ // 行高/列宽变化后原地刷新当前窗口槽位与bodyH,不重置滚动
  if(!this._allRows||!this._allRows.length)return;
  const upd={bodyH:this._bodyH};
  (this._slotRow||[]).forEach((idx,sIdx)=>{if(idx==null||idx<0)return;
   const d=this.slotData(idx);d.no.slot=sIdx;d.slide.slot=sIdx;d.rest.slot=sIdx;
   upd['noSlots['+sIdx+']']=d.no;upd['slideSlots['+sIdx+']']=d.slide;upd['restSlots['+sIdx+']']=d.rest;});
  this.setData(upd);},
 slotData(idx){const r=this._allRows[idx];
  const top=this._rowTops?this._rowTops[idx]:idx*this._rowH;
  const h=this._rowHs?this._rowHs[idx]:this._rowH;
  return {no:{slot:0,top,h,alt:r.alt,green:r.green,no:r.no},
   slide:{slot:0,top,h,alt:r.alt,cells:r.slide},
   rest:{slot:0,top,h,alt:r.alt,edge:r.edge,leather:r.leather,read:r.read,cells:r.cells}};},
 // 槽位回收虚拟列表：固定WIN个行节点循环复用（wx:key=槽位号，节点不销毁重建），
 // 滑动时只setData被回收的少数槽位（路径更新），而不是整窗90行——这是不变白不卡的关键
 renderSlots(start){
  // setData合并：上一帧未渲染完时只记最新目标，不排队——旧版快速下滑时
  // setData逐帧积压、渲染越来越滞后，是空白好一会儿才出现的根源之一
  if(this._busy){this._pendingStart=start;return;}
  const count=this._allRows.length,win=Math.min(this._win,count);
  start=Math.max(0,Math.min(Math.max(0,count-win),start));
  const need={};for(let i=start;i<start+win;i++)need[i]=1;
  const present={};this._slotRow.forEach(r=>{if(need[r])present[r]=1});
  const missing=[];for(let i=start;i<start+win;i++)if(!present[i])missing.push(i);
  const upd={};let mi=0;
  for(let sIdx=0;sIdx<win;sIdx++){
   if(need[this._slotRow[sIdx]])continue;
   const idx=missing[mi++];if(idx==null)break;
   this._slotRow[sIdx]=idx;
   const d=this.slotData(idx);d.no.slot=sIdx;d.slide.slot=sIdx;d.rest.slot=sIdx;
   upd['noSlots['+sIdx+']']=d.no;upd['slideSlots['+sIdx+']']=d.slide;upd['restSlots['+sIdx+']']=d.rest;}
  this._start=start;
  if(mi>0){this._busy=true;
   this.setData(upd,()=>{this._busy=false;
    if(this._pendingStart!=null&&this._pendingStart!==this._start){
     const ps=this._pendingStart;this._pendingStart=null;this.renderSlots(ps);}
    else this._pendingStart=null;});}},
 renderAll(){const count=this._allRows.length,win=Math.min(this._win,count);
  this._slotRow=[];const noSlots=[],slideSlots=[],restSlots=[];
  for(let sIdx=0;sIdx<win;sIdx++){this._slotRow.push(sIdx);
   const d=this.slotData(sIdx);d.no.slot=sIdx;d.slide.slot=sIdx;d.rest.slot=sIdx;
   noSlots.push(d.no);slideSlots.push(d.slide);restSlots.push(d.rest);}
  this._start=0;this._processedFirst=-999;this._pendingStart=null;this._busy=true;
  this.setData({noSlots,slideSlots,restSlots,bodyH:this._bodyH||count*this._rowH,count},()=>{this._busy=false;this.measureTable();
   if(this._pendingStart!=null&&this._pendingStart!==this._start){
    const ps=this._pendingStart;this._pendingStart=null;this.renderSlots(ps);}
   else this._pendingStart=null;});},
 base(){return d.ranking.filter(r=>inRanges(parseInt(r.no,10),RANGES[this.data.cat]))},
 buildOptions(){
  const base=this.base(),options=[];
  COLS.forEach((c,i)=>{
   if(i===3){options.push([]);return;}
   const counts={};
   base.forEach(r=>{const v=val(r,i);if(v!=='')counts[v]=(counts[v]||0)+1});
   if(i===0){counts.__green__=base.filter(r=>r.green).length;counts.__white__=base.filter(r=>!r.green).length;}
   const keys=Object.keys(counts).sort((a,b)=>{
    const ord={__green__:0,__white__:1};
    if(a in ord||b in ord)return (a in ord?ord[a]:99)-(b in ord?ord[b]:99);
    const na=parseFloat(a),nb=parseFloat(b);
    return !isNaN(na)&&!isNaN(nb)?na-nb:a.localeCompare(b,'zh-Hans-CN');});
   options.push([{v:'',label:'全部'}].concat(keys.map(k=>({v:k,label:(k==='__green__'?'绿色行':k==='__white__'?'白色行':k)+' ('+counts[k]+')'}))));
  });
  const tagOptions={};
  [['edge','edgeType','刷边','刷边总'],['leather','leatherType','真皮','真皮总'],['read','readStatus','阅读','阅读总']].forEach(([dim,key,all,has])=>{
   const counts={};base.forEach(r=>{const v=r[key]||'';if(v)counts[v]=(counts[v]||0)+1});
   const hasN=base.filter(r=>(r[key]||'')!=='').length;
   if(dim==='read'&&!Object.prototype.hasOwnProperty.call(counts,'在读'))counts['在读']=0;
   tagOptions[dim]=[{v:'',label:all},{v:'__has__',label:has+' ('+hasN+')'}]
    .concat(Object.keys(counts).sort((a,b)=>a.localeCompare(b,'zh-Hans-CN')).map(k=>({v:k,label:k+' ('+counts[k]+')'})));
  });
  this._options=options;this._tagOptions=tagOptions;
 },
 apply(){
  // 连续片段搜索：输入作为连续子串出现在书名或作者中即保留（如搜「利波」出哈利波特）；
  // 去首尾空格，空/纯空格全显。只改搜索条件，筛选/排序逻辑不变
  const kw=(this.data.keyword||'').trim().toLowerCase();
  const F=this.data.filters,TF=this.data.tagFilters;
  let rows=this.base().filter(r=>{
   if(kw&&r.name.toLowerCase().indexOf(kw)<0&&r.author.toLowerCase().indexOf(kw)<0)return false;
   const tags={edge:r.edgeType||'',leather:r.leatherType||'',read:r.readStatus||''};
   for(const dim in TF){const v=TF[dim];if(v==='__has__'){if(!tags[dim])return false;}else if(tags[dim]!==v)return false;}
   for(const ci in F){const v=F[ci],i=+ci;
    if(i===0){if(v==='__green__'){if(!r.green)return false;}else if(v==='__white__'){if(r.green)return false;}else if(val(r,0)!==v)return false;}
    else if(val(r,i)!==v)return false;}
   return true;});
  if(this.data.sortCol>=0){
   const i=this.data.sortCol,dir=this.data.sortDir==='asc'?1:-1,key=COLS[i].k;
   rows=rows.map((row,index)=>({row,index})).sort((x,y)=>{
    const av=val(x.row,i),bv=val(y.row,i),ae=av==null||String(av).trim()==='',be=bv==null||String(bv).trim()==='';
    if(ae!==be)return ae?1:-1;if(ae)return x.index-y.index;
    let cmp=0;
    if(NUMERIC_KEYS.has(key)){const an=Number(av),bn=Number(bv);cmp=Number.isFinite(an)&&Number.isFinite(bn)?an-bn:String(av).localeCompare(String(bv),'zh-Hans-CN',{numeric:true});}
    else if(key==='no'){const an=Number(av),bn=Number(bv);cmp=Number.isFinite(an)&&Number.isFinite(bn)?an-bn:String(av).localeCompare(String(bv),'zh-Hans-CN',{numeric:true});}
    else cmp=String(av).localeCompare(String(bv),'zh-Hans-CN',{numeric:true,sensitivity:'base'});
    return cmp===0?x.index-y.index:dir*cmp;
   }).map(x=>x.row);
  }
  const filterDisplay=COLS.map((c,i)=>{const v=F[i];if(!v)return '全部';if(v==='__green__')return '绿色行';if(v==='__white__')return '白色行';return String(v);});
  const tagFilterDisplay={};[['edge','刷边','刷边总'],['leather','真皮','真皮总'],['read','阅读','阅读总']].forEach(([dim,label,hasLabel])=>{const v=TF[dim]||'';tagFilterDisplay[dim]=v==='__has__'?hasLabel:(v||label+'·全部');});
  const d=this._d||1,baseFont=d<1?8.5:20*d,minFont=Math.max(4.5,5.5*d);
  const filterTextWidth=(label,fs)=>textW(label,fs)+textW('▼',fs*.68)+1*d;
  const fitFont=(label,width)=>{const measured=filterTextWidth(label,baseFont),available=Math.max(8,width);return Math.max(minFont,Math.min(baseFont,baseFont*available/Math.max(1,measured)));};
  const filterColWidths=COLS.map((c,i)=>Math.max(c.w*d,filterTextWidth(filterDisplay[i],baseFont)+6*d));
  const tagRequired=['edge','leather','read'].reduce((sum,dim)=>sum+filterTextWidth(tagFilterDisplay[dim],baseFont),0)+18*d;
  filterColWidths[3]=Math.max(filterColWidths[3],tagRequired);
  const filterFontSizes=COLS.map((c,i)=>fitFont(filterDisplay[i],filterColWidths[i]-6*d));
  const tagAvail=(filterColWidths[3]-18*d)/3;
  const tagFilterFontSizes={edge:fitFont(tagFilterDisplay.edge+'▼',tagAvail),leather:fitFont(tagFilterDisplay.leather+'▼',tagAvail),read:fitFont(tagFilterDisplay.read+'▼',tagAvail)};
  const oldWidths=this._filterColWidths||[];
  const filterWidthsChanged=filterColWidths.some((w,i)=>Math.abs(w-(oldWidths[i]||0))>0.5);
  this._filterColWidths=filterColWidths;
  this.setData({filterDisplay,tagFilterDisplay,filterFontSizes,tagFilterFontSizes});
  this._allRows=rows.map((r,idx)=>({id:r.no,alt:idx%2===1,green:r.green,
   edge:r.edgeType||'',leather:r.leatherType||'',read:r.readStatus||'',
   no:disp(r,0),slide:[disp(r,1),disp(r,2)],cells:COLS.slice(3).map((c,j)=>disp(r,j+3))}));
  if(filterWidthsChanged)this.applyColVis(this._hiddenCols||[],true,false,true);
  this.computeHeights();
  this.renderAll();
  // 筛选/排序后若已滚到表格深处，回到表格顶部，避免停在空白占位区
  if(this._headTop!=null&&this._scrollTop>this._headTop+200){
   wx.pageScrollTo({scrollTop:this._headTop,duration:0});}
 },
 // 列显示/隐藏：序号常显，书/分册与其余列都可勾选隐藏，选择存本地。
 // 书/分册隐藏后 slideW 只剩可见那列宽（都隐藏为 0），裁切区宽随
 // --slidew 变量变、左拖隐藏的 shift 钳到新 slideW，两机制兼容；
 // 右列可见宽和小于当前视窗（720-76d-slideW+shift，d=横屏密度）
 // 时各列等比放大填满视窗，restW=max(可见宽和,视窗宽)，表头/筛选/
 // 表体同读 --cw* 变量同步变宽，横滑上限随 restW/实测锚定钳到约 0，
 // 不露右侧空白；列多时保持原宽可横滑。keepFill=实测校准重算时保留
 // 已记的填充差值（见 measureTable），用户勾选/拖动结束则清零重校
 applyColVis(hidden,silent,keepFill,resetGeometry){
  hidden=Array.from(new Set((hidden||[]).filter(n=>Number.isInteger(n)&&n>=1&&n<COLS.length)));
  if(!keepFill){this._fillExtraRpx=0;this._fillTries=0;this._fillPendingSig=null;}
  const d=this._d||1,r2=v=>Math.round(v*100)/100;
  const fd=this.data.filterDisplay,td=this.data.tagFilterDisplay;
  if(fd&&td&&!resetGeometry){
   const fs=d<1?8.5:20*d;
   const filterTextWidth=(label,size)=>textW(label,size)+textW('▼',size*.68)+1*d;
   this._filterColWidths=COLS.map((c,i)=>Math.max(c.w*d,filterTextWidth(fd[i]||'全部',fs)+6*d));
   this._filterColWidths[3]=Math.max(this._filterColWidths[3],
    ['edge','leather','read'].reduce((sum,dim)=>sum+filterTextWidth(td[dim]||'全部',fs),0)+18*d);
  }
  const baseWidths=COLS.map((c,i)=>r2(Math.max(c.w*d,(this._filterColWidths||[])[i]||0)));
  const colVis=COLS.map((c,i)=>i===0||hidden.indexOf(i)<0);
  const slideW=r2((colVis[1]?baseWidths[1]:0)+(colVis[2]?baseWidths[2]:0));
  const shift=resetGeometry?0:Math.max(0,Math.min(slideW,this.data.shift||0));
  const sumW=baseWidths.slice(3).reduce((sum,w,j)=>sum+(colVis[j+3]?w:0),0);
  const viewRpx=(this._landscape?704.4:687.4)-(this._safeRpx||0)-76*d-slideW+shift;
  const restW=Math.max(sumW,r2(viewRpx+(this._landscape?(this._fillExtraRpx||0):Math.min(0,this._fillExtraRpx||0))));
  const colW=baseWidths.slice();
  const scaled=sumW>0&&restW>sumW;
  if(scaled){const scale=restW/sumW;let acc=0,last=-1;
   COLS.forEach((c,i)=>{if(i>=3&&colVis[i]){colW[i]=Math.round(baseWidths[i]*scale*100)/100;acc+=colW[i];last=i;}});
   if(last>=0)colW[last]=Math.round((colW[last]+restW-acc)*100)/100;}
  this._hiddenCols=hidden.slice();this._restScaled=scaled;this._colW=colW;
  const geometryVersion=resetGeometry?((this.data.geometryVersion||0)+1):(this.data.geometryVersion||0);
  const keepTop=resetGeometry&&this._headTop!=null&&this._scrollTop>this._headTop+200
   ?this._headTop:(this._scrollTop||0);
  const payload={colVis,hiddenCount:hidden.length,slideW,shift,restW,
   geoStyle:geoStyle(slideW,restW,colW,d),restContentPx:0};
  if(resetGeometry){payload.geoShow=false;payload.geometryVersion=geometryVersion;payload.restView0Px=0;}
  const afterRender=()=>{
   const finish=()=>{
    if(this._allRows&&this._allRows.length){this.computeHeights();this.refreshSlots();}
    if(resetGeometry&&keepTop>0){
     this._scrollTop=keepTop;wx.pageScrollTo({scrollTop:keepTop,duration:0});
     setTimeout(()=>{wx.pageScrollTo({scrollTop:keepTop,duration:0});this.onPageScroll({scrollTop:keepTop});this.measureTable();},80);
    }else this.measureTable();
   };
   if(resetGeometry)this.setData({geoShow:true},finish);else finish();
  };
  this.setData(payload,afterRender);
 },
 toggleHint(){this.setData({hintShow:!this.data.hintShow});},
 openColPanel(){this.setData({colPanelShow:true});},
 closeColPanel(){this.setData({colPanelShow:false},()=>this.measureTable());},
 toggleCol(e){const i=+e.currentTarget.dataset.i;if(i<1)return;
  const h=(this._hiddenCols||[]).slice();const at=h.indexOf(i);
  if(at>=0)h.splice(at,1);else h.push(i);
  this.applyColVis(h);},
 showAllCols(){this.applyColVis([]);},
 // 隐藏书/隐藏分册按钮（2026-12-25三端新增）：与列显示勾选同一状态机，
 // 文案随colVis变；点按后销毁重建表头/表体节点清WXS inline几何（同旋转
 // 路径），shift归零、WXS侧resetShift同步归零，防旧宽/旧偏移残留错位。
 // 拖动隐藏保留不变
 toggleColBtn(e){const i=+e.currentTarget.dataset.i;if(i!==1&&i!==2)return;
  const h=(this._hiddenCols||[]).slice();const at=h.indexOf(i);
  if(at>=0)h.splice(at,1);else h.push(i);
  // 保持当前滚动位置(2026-12-25用户指出点按钮刷新到最顶):销毁重建表格
  // 期间页面高度塌陷、scrollTop被钳到顶部,重建后按记录位置滚回并重算
  // 虚拟列表窗口;表格位置/行高不变,原scrollTop仍对应同一行
  const keepTop=this._scrollTop||0;
  this.setData({shift:0,geoShow:false},()=>{
   this.applyColVis(h);
   this.setData({geoShow:true},()=>{
    this._processedFirst=-999;
    if(keepTop>0){this._scrollTop=keepTop;wx.pageScrollTo({scrollTop:keepTop,duration:0});
     setTimeout(()=>{wx.pageScrollTo({scrollTop:keepTop,duration:0});
      this.onPageScroll({scrollTop:keepTop});this.measureTable();},80);}
    else this.measureTable();});});},
 cycleTheme(){getApp().cycleTheme();},
 overallRefresh(){getApp().overallRefresh();},
 onPullDownRefresh(){
  this.applyColVis([11,12,13,14,15],true);this.setData({cat:'all',keyword:'',filters:{},tagFilters:{},sortCol:-1,sortDir:'',selShow:false},()=>{this.buildOptions();this.apply();wx.pageScrollTo({scrollTop:0,duration:0});wx.stopPullDownRefresh();});},
 switchTab(e){this.setData({cat:e.currentTarget.dataset.k},()=>{this.buildOptions();this.apply();})},
 onSearch(e){const v=e.detail.value;this.setData({keyword:v});
  clearTimeout(this._searchTimer); // 输入防抖，避免每敲一字全表重渲染
  this._searchTimer=setTimeout(()=>this.apply(),200);},
 openFilter(e){if(Date.now()-(this._dragAt||0)<400)return;const i=+e.currentTarget.dataset.i;
  this.openSelector('col',i,'',COLS[i].t+' 筛选',(this._options||[])[i]||[],this.data.filters[i]||'');},
 openTagFilter(e){if(Date.now()-(this._dragAt||0)<400)return;const dim=e.currentTarget.dataset.dim;
  const names={edge:'刷边筛选',leather:'真皮筛选',read:'阅读筛选'};
  this.openSelector('tag',-1,dim,names[dim],(this._tagOptions||{})[dim]||[],this.data.tagFilters[dim]||'');},
 openSelector(kind,i,dim,title,all,value){
  this._selKind=kind;this._selCol=i;this._selDim=dim;this._selAll=all;
  this.setData({selShow:true,selTitle:title,selKeyword:'',selValue:value,selOptions:all.slice(0,300)});},
 onSelectorSearch(e){const kw=e.detail.value.trim().toLowerCase();
  const list=kw?this._selAll.filter(o=>o.label.toLowerCase().indexOf(kw)>=0):this._selAll;
  this.setData({selKeyword:e.detail.value,selOptions:list.slice(0,300)});},
 closeSelector(){this.setData({selShow:false,selOptions:[]});},
 onSelectorPick(e){const v=e.currentTarget.dataset.v;
  this.closeSelector();
  if(this._selKind==='tag'){
   // 三个标签维度互斥；任一维度选“全部”即清空整组标签筛选。
   const TF=v?Object.assign({},this.data.tagFilters,{[this._selDim]:v}):{};
   const F=Object.assign({},this.data.filters);delete F[3];
   this.setData({tagFilters:TF,filters:F,selValue:v||''},()=>this.apply());
  }
  else{const F=Object.assign({},this.data.filters);
   if(!v)delete F[this._selCol];else F[this._selCol]=v;
   this.setData({filters:F},()=>this.apply());}},
 onSort(e){if(Date.now()-(this._dragAt||0)<400)return;const i=+e.currentTarget.dataset.i;
  let sortCol=i,sortDir='asc';
  if(this.data.sortCol===i&&this.data.sortDir==='asc')sortDir='desc';
  else if(this.data.sortCol===i&&this.data.sortDir==='desc'){sortCol=-1;sortDir='';}
  this.setData({sortCol,sortDir},()=>this.apply());},
 // 横滑几何由 WXS (hdrag.wxs) 独占，拖动全程零 setData，WXML style
 // 不绑 shift；松手后 WXS 回调同步 shift 仅供切换按钮文案
 syncShift(e){const shift=Math.max(0,Math.min(this.data.slideW,Math.round(e.shift)));
  // 拖动/切换结束 shift 变了，右列视窗随之变宽/变窄：重算列宽几何，
  // 列少时按新视窗重新放大填满（拖动中不重算，松手一次到位）
  if(shift!==this.data.shift)this.setData({shift},()=>this.applyColVis(this._hiddenCols||[],true));},
 // 横拖结束标记（书/分册与右列都报）：抑制紧随的 tap，避免拖完误触排序/筛选
 dragEnded(){this._dragAt=Date.now();},
});
