const d=require('../../data.js'),v=d.values;
Page({data:{theme:'light',themeMode:'auto',themeLabel:'🌓 自动',safeStyle:'',landFix:false,v,
 scale:[
  {t:'中文书籍',n:v.cnBooksNum,c:'var(--accent)',rows:[['总页数',v.cnPagesNum+' 页'],['平均页数',v.cnAvgPagesNum+' 页/本'],['总字数',v.cnWordsNum+' 万'],['平均字数',v.cnAvgWordsNum+' 万/本'],['平均每页字数',v.cnAvgWordsPerPageNum+' 字']]},
  {t:'英文书籍',n:v.enBooksNum,c:'#81b29a',rows:[['总页数',v.enPagesNum+' 页'],['平均页数',v.enAvgPagesNum+' 页/本'],['总字数','-'],['平均字数','-'],['平均每页字数','-']]},
  {t:'漫画收藏',n:v.mnBooksMoneyNum,c:'#b8862f',rows:[['总花费',v.mnNumberNum+' 元'],['平均单价',v.mnAvgPagesNum+' 元/本']]}],
 themes:[
  {k:'cat-fantasy',icon:'🐉',n:'奇幻',s:'奇幻 · 漫画 · 英文',c:'#14532d'},
  {k:'cat-writer',icon:'✒️',n:'作家系列',s:'以作家为纲',c:'#7f1d2d'},
  {k:'cat-classic',icon:'🏛️',n:'文学经典',s:'历久弥新',c:'#243b5a'},
  {k:'cat-scifi',icon:'🚀',n:'科幻小说',s:'星辰大海',c:'#3b2f63'}],
 edgeHead:['语言','侧书口花纹','侧书口金边','侧书口其他','只刷上书口','总计'],
 edgeRows:[['中文',v.edgeCnPattern,v.edgeCnGold,v.edgeCnOther,v.edgeCnTopOnly,v.edgeCnTotal],['英文',v.edgeEnPattern,v.edgeEnGold,v.edgeEnOther,v.edgeEnTopOnly,v.edgeEnTotal]],
 leatherHead:['语言','羊皮','牛皮','总计'],
 leatherRows:[['中文',v.leatherCnSheep,v.leatherCnCow,v.leatherCnTotal],['英文',v.leatherEnSheep,v.leatherEnCow,v.leatherEnTotal]],
 prices:[
  {t:'中文书籍',b:v.priceCnBooks,total:v.priceCnTotal,avg:v.priceCnAvg},
  {t:'英文书籍',b:v.priceEnBooks,total:v.priceEnTotal,avg:v.priceEnAvg},
  {t:'漫画书籍',b:v.priceMnBooks,total:v.priceMnTotal,avg:v.priceMnAvg},
  {t:'买书总支出',b:v.priceAllBooks,total:v.priceAllTotal,avg:v.priceAllAvg}],
 furniture:[['书桌',v.furnitureDesk],['书柜',v.furnitureBookcase],['书柜左',v.furnitureLeft],['书柜上',v.furnitureTop],['书柜顶',v.furnitureRoof],['灯带',v.furnitureLight]]},
 onResize(res){getApp().handleRotate(this,res);this.setData({safeStyle:getApp().safeInfo().style});getApp().checkRpxBase(this,'/pages/overview/overview');},
 onPageScroll(e){getApp().noteScroll(this,e.scrollTop);},
 onShow(){const _l=getApp().safeInfo().land;if(this._land!=null&&this._land!==_l)getApp().restoreScrollFrac(this,this._scrollFrac||0);this._land=_l;try{const tb=this.getTabBar&&this.getTabBar();if(tb)tb.setData({selected:0});}catch(e){}this.setData({safeStyle:getApp().safeInfo().style,theme:getApp().globalData.theme,themeMode:getApp().globalData.themeMode,themeLabel:getApp().themeLabel()});getApp().checkRpxBase(this,'/pages/overview/overview');getApp().consumeScrollRestore(this,'/pages/overview/overview');},
 cycleTheme(){getApp().cycleTheme();},
 overallRefresh(){getApp().overallRefresh();},
 onPullDownRefresh(){wx.pageScrollTo({scrollTop:0,duration:0});wx.stopPullDownRefresh();},
 goCat(e){getApp().globalData.catTarget=e.currentTarget.dataset.k;wx.switchTab({url:'/pages/categories/categories'})},
 goFilter(e){getApp().globalData.rankFilter=e.currentTarget.dataset.f;wx.switchTab({url:'/pages/ranking/ranking'})}});
