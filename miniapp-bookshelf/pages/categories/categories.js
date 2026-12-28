const d=require('../../data.js');
// 数据提取时合并单元格被压扁：后续行只剩非合并列的值、尾部补空，导致列错位。
// 按表头语义把值放回正确列，空位即合并延续，之后再还原 rowspan 跨行合并居中。
function isNum(v){return /^[0-9][0-9,.\-]*$/.test(String(v||''))}
function normalizeRows(head,rows){
const n=head.length;
return rows.map(r=>{
const row=head.map((h,i)=>{const v=r[i]==null?'':String(r[i]);return v.replace(/^元([0-9][0-9,.]*)$/,'$1元')}); // 价格「元1,500」→「1,500元」
if(n===4&&head[1]==='书名'){ // [书(系列),书名,页数,字数-w]
if(isNum(row[0])&&row[1]===''&&row[2]==='')return ['','',row[0],'']; // 书名+系列双合并、只有页数压到首列（后浪642续册）
if(row[0]===''&&isNum(row[1])&&row[2]==='')return ['','',row[1],'']; // 书名合并、只有页数（多册续册）
if(isNum(row[1])&&row[3]==='')return ['',row[0],row[1],row[2]]; // 系列合并：[书名,页数,字数,'']
return row;
}
if(n===2&&head[1]==='页数'){ // [书/英文,页数]
if(isNum(row[0])&&row[1]==='')return ['',row[0]]; // 书名合并、只有页数
return row;
}
return row;
});
}
// 文字显示宽度（以一个汉字为1），列宽按最长内容定，两侧只留少量空白
function dispW(s){let w=0;
for(const ch of String(s||'')){
if(/[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef·《》〈〉「」『』]/.test(ch))w+=1;
else if(ch===' ')w+=0.3;
else w+=0.55;
}
return w;
}
function gridTable(table,fit){const FIT=fit||646; // 详情表可用宽：750-46外边距-54内边距-4边框，同移动端留边距
const head=table.head,rows=normalizeRows(head,table.rows),ncol=head.length;
const span={},skip={};
for(let c=0;c<ncol;c++){let start=-1;
for(let r=0;r<=rows.length;r++){
const v=r<rows.length?rows[r][c]:'x';
if(v!==''){if(start>=0&&r-start>1){span[start+'_'+c]=r-start;for(let k=start+1;k<r;k++)skip[k+'_'+c]=1;}start=r;}}}
const cells=[];
head.forEach((h,c)=>cells.push({t:h,head:1,col:c+1,row:1,span:1,first:c===0,last:c===ncol-1}));
rows.forEach((row,r)=>row.forEach((v,c)=>{
if(skip[r+'_'+c])return;
cells.push({t:v,head:0,col:c+1,row:r+2,span:span[r+'_'+c]||1,first:c===0,last:c===ncol-1,alt:r%2===1,merged:(span[r+'_'+c]||1)>1,lastRow:(r+(span[r+'_'+c]||1))===rows.length});}));
// 列宽按每列最长内容算，再按比例撑满卡片宽度（参考网页移动端，表格占满红框），
// 字号随撑满幅度适当放大（上限26rpx）；列多超宽时保持横滑、不压缩文字
const maxW=head.map((h,c)=>Math.max(dispW(h)*1.05,...rows.map(r=>dispW(r[c]))));
let font=22; // 2026-12-28竖版所有表字统一22rpx同阿西莫夫详细书目,不再随列数放大
const widthsAt=f=>maxW.map(w=>Math.ceil(w*f)+12);
const sum=a=>a.reduce((x,y)=>x+y,0);
let colW=widthsAt(font),total=sum(colW);
if(total<FIT){ // 内容比卡片窄：先放大字号，再等比拉宽列撑满
/* 字号固定22,只拉宽列撑满 */
colW=widthsAt(font);total=sum(colW);
/* 超宽横滑保全文,字号不缩 */
}
else if(ncol<=6){ // 窄表超宽：先缩字号一屏完整显示，最小18rpx，仍超宽则横滑保全文
/* 超宽横滑保全文,字号不缩 */
}
if(total<FIT){const k=FIT/total;colW=colW.map(w=>Math.floor(w*k));
colW[colW.length-1]+=FIT-sum(colW);total=FIT;}
const wide=total>FIT;
// 横屏（2026-12-24）：可用宽约610rpx（750-安全区约104-边距），旧版宽表按total×0.38只占左半、字太小不协调。
// 现横屏一律铺满卡片宽（列按fr等比拉宽）、字号×0.5放大；极宽表（total×0.38>620）仍横滑保全文不挤压。
const widthL=(wide&&total*0.38>620)?Math.round(total*38)/100+'rpx':'100%';
return {cells,ncol,width:wide?total+'rpx':'100%',widthL,font,fontL:12.7,cols:colW.map(w=>(w/total*100).toFixed(3)+'fr').join(' ')}; // 横屏表字12.7rpx=14.4px同手机端横屏(1rpx=1.136px,旧font*0.5约11rpx偏小)
}
const cats=d.categories.map(cat=>Object.assign({},cat,{
statsGrid:gridTable(cat.stats,670),
items:cat.items.map(it=>Object.assign({theme:cat.theme},it,{
blocks:it.blocks.map(b=>Object.assign({},b,{grid:b.table?gridTable(b.table):null}))}))}));
Page({data:{theme:'light',themeMode:'auto',themeLabel:'🌓 自动',cats,active:0,open:0,landscape:false,safeStyle:'',landFix:false},
 onLoad(){this.checkLandscape();},
 onResize(res){getApp().handleRotate(this,res);this.checkLandscape();getApp().checkRpxBase(this,'/pages/categories/categories');},
 onPageScroll(e){getApp().noteScroll(this,e.scrollTop);},
 checkLandscape(){try{const i=wx.getSystemInfoSync();const land=i.windowWidth>i.windowHeight;const ss=getApp().safeInfo().style;
  if(land!==this.data.landscape||ss!==this.data.safeStyle)this.setData({landscape:land,safeStyle:ss});}catch(e){}},
onShow(){const _l=getApp().safeInfo().land;if(this._land!=null&&this._land!==_l)getApp().restoreScrollFrac(this,this._scrollFrac||0);this._land=_l;try{const tb=this.getTabBar&&this.getTabBar();if(tb)tb.setData({selected:2});}catch(e){}this.checkLandscape();getApp().checkRpxBase(this,'/pages/categories/categories');this.setData({theme:getApp().globalData.theme,themeMode:getApp().globalData.themeMode,themeLabel:getApp().themeLabel()});
if(this._nonce!==getApp().globalData.refreshNonce){this._nonce=getApp().globalData.refreshNonce;this.setData({active:0,open:0});}
const t=getApp().globalData.catTarget;
if(t){const i=cats.findIndex(c=>c.id===t);if(i>=0)this.setData({active:i,open:0});getApp().globalData.catTarget=null;}getApp().consumeScrollRestore(this,'/pages/categories/categories');},
 cycleTheme(){getApp().cycleTheme();},
 overallRefresh(){getApp().overallRefresh();},
 onPullDownRefresh(){this.setData({active:0,open:0});wx.pageScrollTo({scrollTop:0,duration:0});wx.stopPullDownRefresh();},
switchCat(e){this.setData({active:+e.currentTarget.dataset.i,open:0})},
toggle(e){const i=+e.currentTarget.dataset.i;this.setData({open:this.data.open===i?-1:i})}});
