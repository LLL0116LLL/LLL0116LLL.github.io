App({globalData:{rankFilter:null,catTarget:null,theme:'light',systemTheme:'light',themeMode:'auto',refreshNonce:0},
 onLaunch(){try{const i=wx.getSystemInfoSync();if(i.theme){this.globalData.systemTheme=i.theme;this.globalData.theme=i.theme}}catch(e){}
  if(wx.onThemeChange)wx.onThemeChange(res=>{this.globalData.systemTheme=res.theme;
   if(this.globalData.themeMode==='auto')this.applyTheme();})},
 // 横屏安全区实测注入（2026-12-24真机：CSS env(safe-area-inset-*)在微信里为0，
 // 灵动岛仍挡内容且与JS公式扣的安全区不一致、排行榜右侧露空白）。改JS读
 // safeArea注入--safeL/--safeR变量，CSS与几何公式同源；safeArea也为0的iOS
 // 横屏兜底59px（灵动岛机型横屏安全区）。竖屏左右0不影响原样
 safeInfo(){let i={};try{i=(wx.getWindowInfo?wx.getWindowInfo():wx.getSystemInfoSync())||{}}catch(e){}
  try{const s2=wx.getSystemInfoSync();i=Object.assign({},s2,i)}catch(e){}
  const w=i.windowWidth||0,h=i.windowHeight||0,land=w>h,sa=i.safeArea||{};
  let L=land?Math.max(0,sa.left||0):0,R=land?Math.max(0,w-(sa.right||w)):0;
  if(land&&(i.platform==='ios')&&L<20&&R<20){L=59;R=59}
  return {w,h,land,L,R,style:'--safeL:'+L+'px;--safeR:'+R+'px'};},
 themeLabel(){return this.globalData.themeMode==='auto'?'🌓 自动':(this.globalData.themeMode==='light'?'☀️ 浅色':'🌙 深色')},
 applyTheme(){const g=this.globalData;g.theme=g.themeMode==='auto'?g.systemTheme:g.themeMode;
  const dark=g.theme==='dark';
  try{wx.setNavigationBarColor({frontColor:'#ffffff',backgroundColor:dark?'#1c130e':'#3b2416'});
   wx.setBackgroundColor({backgroundColor:dark?'#171310':'#f5efe3'});}catch(e){}
  getCurrentPages().forEach(p=>{if(p.setData)p.setData({theme:g.theme,themeMode:g.themeMode,themeLabel:this.themeLabel()});try{const tb=p.getTabBar&&p.getTabBar();if(tb&&tb.refresh)tb.refresh();}catch(e){}});},
 cycleTheme(){const g=this.globalData;
  g.themeMode=g.themeMode==='auto'?'light':(g.themeMode==='light'?'dark':'auto');this.applyTheme();},
 // 点页眉标题=整体刷新（同网页/移动端）：清跨页状态、回总览初始，各页凭 refreshNonce 重置
 // 横版打开先小、刷新才正常（2026-12-25真机）：页面在竖版视口创建后转横版，
 // @media横版布局已生效但rpx换算基准仍停留在竖版宽，整体约缩小一半。
 // 探针750rpx实测应等于窗口宽；不一致先切换根类强制样式重算，仍不一致
 // 则reLaunch重建页面（同手动刷新效果），带冷却防循环。
 checkRpxBase(page,url,retried){
  const measure=cb=>{try{wx.createSelectorQuery().in(page).select('.rpx-probe').boundingClientRect(r=>cb(r&&r.width)).exec();}catch(e){cb(0)}};
  setTimeout(()=>measure(w=>{
   let win=0;try{win=(wx.getWindowInfo?wx.getWindowInfo():wx.getSystemInfoSync()).windowWidth||0;}catch(e){}
   if(!w||!win||Math.abs(w-win)/win<0.08)return;
   if(!retried){page.setData({landFix:!page.data.landFix},()=>this.checkRpxBase(page,url,true));return;}
   const now=Date.now(),g=this.globalData;
   if(now-(g._rpxRelaunchAt||0)<8000)return;
   g._rpxRelaunchAt=now;
   // 重建页面会回顶：先存滚动比例，目标页onShow恢复（2026-12-25旋转保持位置）
   if(page._scrollFrac>0){g._scrollRestore=g._scrollRestore||{};g._scrollRestore[url]=page._scrollFrac;}
   try{wx.reLaunch({url});}catch(e){}
  }),retried?150:60);
 },
 // 旋转保持滚动位置（2026-12-25用户：横过来回最顶上，要求与竖过来位置一致）：
 // 各页onPageScroll节流记录滚动比例（scrollTop/可滚动高），横竖切换后按新
 // 文档高同比例恢复；rpx基准重建(reLaunch)时经globalData跨页传递同样恢复。
 noteScroll(page,st){
  page._scrollTopVal=st;
  const now=Date.now();
  if(now-(page._scrollNoteAt||0)<250)return;
  page._scrollNoteAt=now;
  try{wx.createSelectorQuery().in(page).select('.page-root').boundingClientRect(r=>{
   if(!r)return;
   let winH=0;try{winH=(wx.getWindowInfo?wx.getWindowInfo():wx.getSystemInfoSync()).windowHeight||0;}catch(e){}
   const denom=r.height-winH;
   page._scrollFrac=denom>10?Math.max(0,Math.min(1,(page._scrollTopVal||0)/denom)):0;
  }).exec();}catch(e){}
 },
 restoreScrollFrac(page,frac){
  if(!(frac>0))return;
  const go=()=>{
   try{wx.createSelectorQuery().in(page).select('.page-root').boundingClientRect(r=>{
    if(!r)return;
    let winH=0;try{winH=(wx.getWindowInfo?wx.getWindowInfo():wx.getSystemInfoSync()).windowHeight||0;}catch(e){}
    const target=Math.max(0,frac*(r.height-winH));
    page._scrollTopVal=target;
    wx.pageScrollTo({scrollTop:target,duration:0});
    if(page.onPageScroll)setTimeout(()=>page.onPageScroll({scrollTop:target}),60);
    if(page.measureTable)setTimeout(()=>page.measureTable(),120);
   }).exec();}catch(e){}
  };
  setTimeout(go,120);setTimeout(go,380);
 },
 // onResize里调用：方向变了才恢复，尺寸微调不打扰
 handleRotate(page,res){
  if(!res||!res.size)return;
  const land=res.size.windowWidth>res.size.windowHeight;
  if(page._land!=null&&land!==page._land)this.restoreScrollFrac(page,page._scrollFrac||0);
  page._land=land;
 },
 consumeScrollRestore(page,url){
  const g=this.globalData,m=g._scrollRestore||{};
  if(m[url]>0){const f=m[url];delete m[url];page._scrollFrac=f;this.restoreScrollFrac(page,f);}
 },
 overallRefresh(){const g=this.globalData;g.rankFilter=null;g.catTarget=null;g.refreshNonce++;
  wx.switchTab({url:'/pages/overview/overview',complete:()=>{wx.pageScrollTo({scrollTop:0,duration:0});}});}});
