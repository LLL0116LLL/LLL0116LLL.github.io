const d=require('../../data.js'),v=d.values;
function cards(p){const avg=p==='readTotal'?v.readAvgPages:v[p+'AvgPages'];
 return [
 {t:p==='readTotal'?'总阅读量':'年度总阅读量',n:v[p+'Pages'],u:'页'},
 {t:p==='readTotal'?'总字数':'年度总字数',n:v[p+'Words'],u:'万字'},
 {t:p==='readTotal'?'总本数':'年度总本数',n:v[p+'Books'],u:'本'},
 {t:'平均每天阅读',n:avg,u:'页',sub:'约 '+(p==='readTotal'?v.readAvgWordsSub:v[p+'AvgWords'])+' 万字'}];}
// 与网页移动端一致的甘特条位置（left/width %，按起止日期比例）
const BARS={'25':[[62.19,4.39],[66.58,8.22],[62.19,32.33],[74.79,2.74,94.52,2.74],[97.53,2.2]],
 '26':[[0,13.15],[13.15,5.48],[18.63,13.7],[32.33,33.15,70.96,29.04],[32.33,33.15,70.96,21.09],[65.48,5.48],[92.05,7.95]],'27':[]};
function fixGantt(rows,year){return rows.map((r,i)=>{const b=(BARS[year]||[])[i]||[];
 const start=v['g'+year+'book'+(i+1)+'Date1'];const end=v['g'+year+'book'+(i+1)+'Date'+(r.bars.length*2)];const status=start&&String(start).trim()!=='-'&&end&&String(end).trim()!=='-'?'':'在读';return Object.assign({},r,{status,bars:r.bars.map((bar,j)=>{
  const left=b[j*2]!=null?b[j*2]:bar.left,width=b[j*2+1]!=null?b[j*2+1]:bar.width;
  const labelCls=''; // 日期始终彩框下方居中(同移动端)；时间轴左右留边距防超框,不再贴边对齐(2026-12-25贴边致12/22~12/30偏左)
  return Object.assign({},bar,{left,width,labelCls,
   label:(v['g'+year+'book'+(i+1)+'Date'+(j*2+1)]||'')+'~'+(v['g'+year+'book'+(i+1)+'Date'+(j*2+2)]||'')});})});});}
Page({data:{activeYear:String(new Date().getFullYear()),theme:'light',themeMode:'auto',themeLabel:'🌓 自动',safeStyle:'',landFix:false,months:[1,2,3,4,5,6,7,8,9,10,11,12],
 total:cards('readTotal'),y25:cards('read25'),y26:cards('read26'),y27:cards('read27'),
 g25:fixGantt(d.reading['25'],'25'),g26:fixGantt(d.reading['26'],'26'),g27:fixGantt(d.reading['27'],'27')},
 onResize(res){getApp().handleRotate(this,res);this.setData({safeStyle:getApp().safeInfo().style});getApp().checkRpxBase(this,'/pages/reading/reading');},
 onPageScroll(e){getApp().noteScroll(this,e.scrollTop);},
 jumpYear(e){const y=e.currentTarget.dataset.year;this.setData({activeYear:String(y)});wx.createSelectorQuery().select('#read-year-'+y).boundingClientRect().selectViewport().scrollOffset().exec(r=>{if(r[0]&&r[1])wx.pageScrollTo({scrollTop:r[0].top+r[1].scrollTop,duration:250});});},
 onShow(){const _l=getApp().safeInfo().land;if(this._land!=null&&this._land!==_l)getApp().restoreScrollFrac(this,this._scrollFrac||0);this._land=_l;try{const tb=this.getTabBar&&this.getTabBar();if(tb)tb.setData({selected:3});}catch(e){}this.setData({safeStyle:getApp().safeInfo().style,theme:getApp().globalData.theme,themeMode:getApp().globalData.themeMode,themeLabel:getApp().themeLabel()});getApp().checkRpxBase(this,'/pages/reading/reading');getApp().consumeScrollRestore(this,'/pages/reading/reading');}, cycleTheme(){getApp().cycleTheme();},
 overallRefresh(){getApp().overallRefresh();},
 onPullDownRefresh(){wx.pageScrollTo({scrollTop:0,duration:0});wx.stopPullDownRefresh();}});