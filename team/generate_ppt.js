const pptxgen = require('pptxgenjs');

const pptx = new pptxgen();
pptx.layout = 'LAYOUT_WIDE';
pptx.author = '续保团队';
pptx.subject = '续保团队薄弱指标改善与产能提升举措';
pptx.title = '抓过程、提产能——续保团队精细化管理实践';
pptx.company = '中国人民保险';
pptx.lang = 'zh-CN';
pptx.theme = {
  headFontFace: 'Microsoft YaHei',
  bodyFontFace: 'Microsoft YaHei',
  lang: 'zh-CN'
};
pptx.defineSlideMaster({
  title: 'CONTENT',
  background: { color: 'F7F7F5' },
  objects: [
    { rect: { x: 0, y: 0, w: 13.333, h: 0.08, fill: { color: 'D71920' }, line: { color: 'D71920' } } },
    { text: { text: '续保团队精细化管理', options: { x: 0.55, y: 7.12, w: 3.2, h: 0.18, fontFace: 'Microsoft YaHei', fontSize: 8, color: 'A6A6A6', margin: 0 } } },
    { text: { text: '续保团队管理汇报', options: { x: 10.4, y: 7.12, w: 2.35, h: 0.18, fontFace: 'Microsoft YaHei', fontSize: 8, color: 'A6A6A6', align: 'right', margin: 0 } } }
  ],
  slideNumber: { x: 12.82, y: 7.1, color: 'A6A6A6', fontSize: 8 }
});

const C = { red:'D71920', red2:'F04A45', dark:'252525', gray:'6D6D6D', mid:'D8D8D5', bg:'F7F7F5', white:'FFFFFF', pale:'FCEBEC', gold:'C99A3D', green:'52A36A', yellow:'E6B64A', light:'EFEFEC' };
const S = pptx.ShapeType;

function tx(slide, text, x, y, w, h, size=18, color=C.dark, opts={}) {
  slide.addText(text, { x,y,w,h, fontFace:'Microsoft YaHei', fontSize:size, color, margin:0, fit:'shrink', valign:opts.valign||'mid', bold:opts.bold||false, align:opts.align||'left', lineSpacingMultiple:1.22, bullet:opts.bullet, isTextBox:true, ...opts });
}
function title(slide, kicker, main, desc='') {
  tx(slide, kicker, .58, .35, 2.5, .25, 10, C.red, { bold:true, charSpacing:1.3 });
  tx(slide, main, .58, .7, 11.8, .55, 26, C.dark, { bold:true });
  if(desc) tx(slide, desc, .6, 1.28, 11.6, .32, 11, C.gray);
}
function rect(slide,x,y,w,h,fill=C.white,r=0.08,line='none') {
  slide.addShape(r ? S.roundRect : S.rect,{x,y,w,h,rectRadius:r,fill:{color:fill},line:line==='none'?{color:fill,transparency:100}:{color:line,width:1}});
}
function line(slide,x,y,w,h,color=C.mid,width=1,dash='solid') { slide.addShape(S.line,{x,y,w,h,line:{color,width,dashType:dash,beginArrowType:'none',endArrowType:'none'}}); }
function pill(slide,text,x,y,w,fill=C.pale,color=C.red) { rect(slide,x,y,w,.34,fill,.17); tx(slide,text,x,y,w,.34,10,color,{bold:true,align:'center'}); }
function num(slide,n,x,y,color=C.red) { tx(slide,String(n).padStart(2,'0'),x,y,.5,.35,11,color,{bold:true}); }
function card(slide,x,y,w,h,heading,body,accent=C.red) { rect(slide,x,y,w,h,C.white,.12); slide.addShape(S.rect,{x,y,w:.06,h,fill:{color:accent},line:{color:accent}}); tx(slide,heading,x+.22,y+.18,w-.38,.4,16,C.dark,{bold:true,align:'center'}); tx(slide,body,x+.22,y+.63,w-.38,h-.76,11,C.gray,{valign:'mid',align:'center'}); }

// 1 cover
{
 const s=pptx.addSlide(); s.background={color:C.white};
 s.addShape(S.rect,{x:0,y:0,w:3.05,h:7.5,fill:{color:C.red},line:{color:C.red}});
 s.addShape(S.rect,{x:3.05,y:0,w:.12,h:7.5,fill:{color:C.gold},line:{color:C.gold}});
 tx(s,'TEAM\nMANAGEMENT',.55,.7,1.9,1.1,13,C.white,{bold:true,charSpacing:2.5,valign:'top'});
 tx(s,'抓过程 · 提产能',3.85,1.65,8.6,.7,30,C.dark,{bold:true});
 tx(s,'续保团队精细化管理实践',3.85,2.42,8.6,.7,28,C.red,{bold:true});
 line(s,3.88,3.35,7.7,0,C.mid,1.2);
 tx(s,'续保团队薄弱指标改善与产能提升举措',3.88,3.62,7.8,.4,16,C.gray);
 tx(s,'汇报人：________    团队：________',3.88,6.38,5.4,.3,11,C.gray);
}

// 2
{
 const s=pptx.addSlide('CONTENT'); title(s,'01  业务变化','业务要求变了，团队打法也要跟着变','续保工作已经从“只做车险”转向“车险与多险种一起做”');
 const xs=[.65,3.75,6.85,9.95]; const heads=['以前怎么做','现在要做什么','目前的状态','差距在哪里']; const bodies=['主要做车险续保\n报价 · 跟进 · 签单','车险之外，还要做好\n驾乘险、安康险等','老办法用得顺\n新产品带得不自然','考核项目增加了\n团队打法还没跟上'];
 xs.forEach((x,i)=>{rect(s,x,2.05,2.55,2.45,i===3?C.red:C.white,.12); tx(s,String(i+1).padStart(2,'0'),x,2.28,2.55,.3,11,i===3?C.white:C.red,{bold:true,align:'center'}); tx(s,heads[i],x+.18,2.78,2.19,.4,18,i===3?C.white:C.dark,{bold:true,align:'center'}); tx(s,bodies[i],x+.2,3.3,2.15,.82,12,i===3?C.white:C.gray,{align:'center'}); if(i<3){tx(s,'→',x+2.62,2.93,.45,.35,20,C.red,{bold:true,align:'center'});}});
 rect(s,.65,5.15,11.85,.95,C.dark,.12); tx(s,'车险续保大家都会做，当前要补的是综合产品和客户需求分析能力。',1.05,5.39,11.05,.42,17,C.white,{bold:true,align:'center'});
}

// 3
{
 const s=pptx.addSlide('CONTENT'); title(s,'02  对照考核','问题主要集中在三项','先看数据差距，再决定管理动作');
 card(s,.65,1.9,3.7,2.2,'基础产能','保费计划 · 自续 · 协续\n转入 · 续保率',C.dark);
 card(s,4.82,1.9,3.7,2.2,'过程效率','跨月渗透 · 提前30天签单\n通时 · 通次',C.red);
 card(s,8.99,1.9,3.7,2.2,'综合经营','驾意险 · 车上人员保障\n安康险等非车产品',C.gold);
 tx(s,'当前三项薄弱指标',.65,4.58,2.3,.35,14,C.dark,{bold:true});
 const vals=[['五十几','跨月进度','目标70%+'],['偏低','安康推动','产品转化不足'],['不深','客户问诊','需求挖掘不足']];
 vals.forEach((v,i)=>{const x=.65+i*4.17;rect(s,x,5.05,3.7,1.25,i===0?C.pale:C.white,.1);tx(s,v[0],x+.2,5.16,3.3,.38,21,C.red,{bold:true,align:'center'});tx(s,v[1],x+.2,5.55,3.3,.27,12,C.dark,{bold:true,align:'center'});tx(s,v[2],x+.2,5.84,3.3,.22,10,C.gray,{align:'center'});});
}

// 4
{
 const s=pptx.addSlide('CONTENT'); title(s,'03  问题分析','跨月进度偏慢，月底任务容易扎堆','根源是客户联系得不够早，过程跟得不够紧');
 const labels=['当月车\n当月做','名单\n不分层','过程\n少纠偏','月底\n集中追单'];
 labels.forEach((v,i)=>{const x=.8+i*3.05;rect(s,x,2.0,2.45,1.35,i===3?C.red:C.white,.15);tx(s,v,x+.15,2.28,2.15,.72,18,i===3?C.white:C.dark,{bold:true,align:'center'});if(i<3)tx(s,'›',x+2.55,2.45,.35,.4,26,C.red,{bold:true,align:'center'});});
 const items=[['前置意识不足','续保动作没有进入客户到期前的黄金窗口'],['节奏不可见','管理更关注最终结果，缺少阶段检查'],['压力后置','月底追单、议价、服务压力同时集中']];
 items.forEach((v,i)=>card(s,.8+i*4.05,4.15,3.65,1.45,v[0],v[1],i===2?C.red:C.dark));
}

// 5
{
 const s=pptx.addSlide('CONTENT'); title(s,'03  问题分析','员工会做车险，综合产品还不能自然带出','除了产品知识，还要解决“不敢问、不会接、不好开口”');
 rect(s,.72,1.85,5.35,4.55,C.white,.16); pill(s,'旧模式',1.05,2.15,1.05,C.light,C.gray); tx(s,'报价',1.05,2.85,1.05,.45,22,C.dark,{bold:true}); tx(s,'→',2.28,2.85,.55,.45,22,C.mid,{align:'center'}); tx(s,'跟进',3.03,2.85,1.05,.45,22,C.dark,{bold:true}); tx(s,'→',4.23,2.85,.55,.45,22,C.mid,{align:'center'}); tx(s,'签单',4.85,2.85,1.05,.45,22,C.dark,{bold:true});
 tx(s,'少问 · 漏问 · 不主动推荐',1.05,4.12,4.65,.42,16,C.gray,{bold:true,align:'center'}); tx(s,'担心拒绝，产品转介依赖个人经验',1.05,4.72,4.65,.32,11,C.gray,{align:'center'});
 rect(s,6.47,1.85,6.1,4.55,C.red,.16); pill(s,'新角色',6.82,2.15,1.15,C.white,C.red); tx(s,'了解场景',6.85,2.9,1.45,.42,20,C.white,{bold:true}); tx(s,'→',8.43,2.9,.45,.42,22,C.white,{align:'center'}); tx(s,'识别风险',9.0,2.9,1.45,.42,20,C.white,{bold:true}); tx(s,'→',10.55,2.9,.45,.42,22,C.white,{align:'center'}); tx(s,'组合方案',11.08,2.9,1.25,.42,20,C.white,{bold:true});
 tx(s,'先问清楚，再给建议',6.87,4.15,5.3,.45,18,C.white,{bold:true,align:'center'}); tx(s,'把产品放进客户的实际用车和家庭场景里讲',6.87,4.75,5.3,.32,11,'FFE5E6',{align:'center'});
}

// 6
{
 const s=pptx.addSlide('CONTENT'); title(s,'03  问题分析','客户问得不细，产品就很难推荐到位','先把四个问题问清楚，再谈适合客户的保障');
 const qs=[['01','谁在开','驾驶人、乘车人\n与家庭成员'],['02','怎么开','通勤、营运\n长途与频次'],['03','保什么','车辆、医疗\n意外保障现状'],['04','缺什么','医疗、意外\n责任风险缺口']];
 qs.forEach((q,i)=>{const x=.68+i*3.12;rect(s,x,2.05,2.72,3.38,C.white,.14);tx(s,q[0],x+.22,2.28,.5,.3,11,C.red,{bold:true});tx(s,q[1],x+.22,2.86,2.2,.45,22,C.dark,{bold:true});line(s,x+.22,3.55,2.28,0,C.mid,1);tx(s,q[2],x+.22,3.9,2.25,.7,12,C.gray,{valign:'top'});});
 rect(s,.68,5.8,12.08,.55,C.dark,.12);tx(s,'同一套话术面对所有客户  ×      根据真实场景给出建议  ✓',.9,5.91,11.62,.3,14,C.white,{bold:true,align:'center'});
}

// 7
{
 const s=pptx.addSlide('CONTENT'); title(s,'04  管理办法','日常管理重点抓四件事','目标分到每天，问题当天发现、当天处理');
 const arr=[['一表','个人KPI日清表'],['一图','跨月客户作战地图'],['一会','每日短会推进'],['一复盘','每周分析偏差']];
 arr.forEach((a,i)=>{const x=.7+i*3.12;rect(s,x,1.95,2.7,1.35,i===1?C.red:C.white,.14);tx(s,a[0],x+.2,2.18,2.3,.4,20,i===1?C.white:C.red,{bold:true,align:'center'});tx(s,a[1],x+.2,2.7,2.3,.28,11,i===1?C.white:C.gray,{align:'center'});});
 const flow=['目标拆解','名单分层','过程跟踪','现场辅导','结果复盘'];
 flow.forEach((f,i)=>{const x=.72+i*2.43;rect(s,x,4.35,1.9,.68,i===4?C.red:C.light,.34);tx(s,f,x,4.35,1.9,.68,13,i===4?C.white:C.dark,{bold:true,align:'center'});if(i<4)tx(s,'→',x+1.92,4.49,.48,.35,18,C.red,{bold:true,align:'center'});});
 tx(s,'持续循环',5.65,5.55,2,.32,12,C.red,{bold:true,align:'center'});line(s,3.1,5.72,2.6,0,C.red,1.5);line(s,7.65,5.72,2.6,0,C.red,1.5);
}

// 8
{
 const s=pptx.addSlide('CONTENT'); title(s,'05  具体做法','名单提前分，客户分层跟','先按到期时间排顺序，再按成交可能性安排跟进');
 const pools=[['A池','次月1—15日到期','优先触达 · 优先报价',C.red],['B池','次月16—24日到期','持续跟进 · 提前锁定',C.gold],['C池','次月月底到期','提前培育 · 建立联系',C.dark]];
 pools.forEach((p,i)=>{const x=.72+i*4.12;rect(s,x,1.95,3.72,2.15,C.white,.14);slide=s; slide.addShape(S.rect,{x,y:1.95,w:.65,h:2.15,fill:{color:p[3]},line:{color:p[3]}});tx(s,p[0],x+.08,2.56,.5,.5,18,C.white,{bold:true,align:'center'});tx(s,p[1],x+.82,2.25,2.72,.48,17,C.dark,{bold:true,align:'center'});tx(s,p[2],x+.82,2.92,2.72,.5,11,C.gray,{align:'center'});});
 tx(s,'成交概率标记',.72,4.65,2,.32,14,C.dark,{bold:true});
 const probs=[['绿色','意向明确，可快速签单',C.green],['黄色','需要比较，重点跟进',C.yellow],['红色','高流失风险，主管介入',C.red]];
 probs.forEach((p,i)=>{const x=.72+i*4.12;rect(s,x,5.15,3.72,.85,C.white,.42);s.addShape(S.ellipse,{x:x+.28,y:5.485,w:.18,h:.18,fill:{color:p[2]},line:{color:p[2]}});tx(s,p[0]+'　'+p[1],x+.52,5.15,2.9,.85,11,C.dark,{bold:true,align:'center'});});
}

// 9
{
 const s=pptx.addSlide('CONTENT'); title(s,'05  具体做法','月目标拆到每个阶段、每周、每天','奖罚标准讲清楚，更要把每天的差额盯清楚');
 line(s,1.1,3.2,10.85,0,C.mid,6);
 const stages=[['53%','第一阶段','守住基础进度'],['60%','第二阶段','修复前期缺口'],['70%','全月目标','达到管理要求'],['75%','冲刺目标','争取更高产能']];
 stages.forEach((a,i)=>{const x=1.05+i*3.03;s.addShape(S.ellipse,{x,y:2.75,w:.9,h:.9,fill:{color:i>=2?C.red:C.white},line:{color:C.red,width:2}});tx(s,a[0],x,2.75,.9,.9,16,i>=2?C.white:C.red,{bold:true,align:'center'});tx(s,a[1],x-.48,3.9,1.85,.35,14,C.dark,{bold:true,align:'center'});tx(s,a[2],x-.55,4.4,2,.28,10,C.gray,{align:'center'});});
 rect(s,.72,5.35,11.96,.72,C.dark,.12);tx(s,'每日四看：完成量  ·  差额量  ·  预计达成率  ·  高风险客户',1.0,5.53,11.4,.32,15,C.white,{bold:true,align:'center'});
}

// 10
{
 const s=pptx.addSlide('CONTENT'); title(s,'05  具体做法','每通电话做到“四问一荐”','问题不求多，但要问到客户的实际情况');
 const steps=[['1','问驾驶人与乘车人'],['2','问日常用车场景'],['3','问现有保障情况'],['4','问最担心的风险'],['荐','推荐一项匹配保障']];
 steps.forEach((v,i)=>{const x=.62+i*2.51;rect(s,x,2.0,2.15,1.55,i===4?C.red:C.white,.14);s.addShape(S.ellipse,{x:x+.75,y:2.2,w:.64,h:.64,fill:{color:i===4?C.white:C.pale},line:{color:i===4?C.white:C.pale}});tx(s,v[0],x+.75,2.2,.64,.64,15,C.red,{bold:true,align:'center'});tx(s,v[1],x+.2,3.02,1.75,.32,11,i===4?C.white:C.dark,{bold:true,align:'center'});if(i<4)tx(s,'›',x+2.16,2.56,.34,.4,24,C.red,{bold:true,align:'center'});});
 const dos=[['不强推','尊重客户选择'],['不堆产品','一次讲清重点'],['适需推荐','方案与场景匹配']];
 dos.forEach((v,i)=>card(s,.75+i*4.13,4.4,3.7,1.35,v[0],v[1],i===2?C.red:C.dark));
}

// 11
{
 const s=pptx.addSlide('CONTENT'); title(s,'05  具体做法','按客户情况搭配“车险＋X”','客户是什么情况，就重点讲什么风险、推荐什么保障');
 const colX=[.72,3.82,7.02,10.02], colW=[2.55,2.72,2.55,2.62];
 ['客户场景','识别出的风险','推荐保障','沟通重点'].forEach((h,i)=>{rect(s,colX[i],1.82,colW[i],.55,i===2?C.red:C.dark,.08);tx(s,h,colX[i],1.82,colW[i],.55,12,C.white,{bold:true,align:'center'});});
 const rows=[
  ['家庭多人用车','多人乘车，意外责任增加','驾乘险','补足驾乘人员保障'],
  ['医疗保障不足','大额医疗支出压力','安康险','补充百万医疗保障'],
  ['经常骑电动车','骑行意外与第三者风险','绿牌电动车险','覆盖骑行常见风险'],
  ['家庭意外保障薄弱','家庭成员意外保障缺口','闽意保','完善个人意外保障'],
  ['高责任风险客户','三者责任与车内人员保额不足','三者险＋车上人员','提高责任与人员保额']
 ];
 rows.forEach((r,i)=>{
   const y=2.55+i*.77, fill=i%2===0?C.white:'F1F1EE';
   colX.forEach((x,j)=>rect(s,x,y,colW[j],.62,fill,.04));
   tx(s,r[0],colX[0]+.12,y+.05,colW[0]-.24,.5,11,C.dark,{bold:true,align:'center'});
   tx(s,'→',3.35,y+.1,.34,.4,15,C.red,{bold:true,align:'center'});
   tx(s,r[1],colX[1]+.12,y+.04,colW[1]-.24,.52,10,C.gray,{align:'center'});
   tx(s,'→',6.58,y+.1,.34,.4,15,C.red,{bold:true,align:'center'});
   tx(s,r[2],colX[2]+.12,y+.04,colW[2]-.24,.52,11,C.red,{bold:true,align:'center'});
   tx(s,'→',9.62,y+.1,.3,.4,15,C.red,{bold:true,align:'center'});
   tx(s,r[3],colX[3]+.12,y+.04,colW[3]-.24,.52,10,C.gray,{align:'center'});
 });
 pill(s,'先问场景',3.22,6.55,1.35,C.pale,C.red);tx(s,'→',4.62,6.54,.35,.35,15,C.red,{bold:true,align:'center'});pill(s,'识别缺口',5.0,6.55,1.35,C.pale,C.red);tx(s,'→',6.4,6.54,.35,.35,15,C.red,{bold:true,align:'center'});pill(s,'匹配产品',6.78,6.55,1.35,C.pale,C.red);tx(s,'→',8.18,6.54,.35,.35,15,C.red,{bold:true,align:'center'});pill(s,'讲清价值',8.56,6.55,1.35,C.pale,C.red);
}

// 12
{
 const s=pptx.addSlide('CONTENT'); title(s,'06  团队带教','7个人7种状态，带教不能只用一个办法','根据工作年限、性格和执行特点，分别安排管理动作');
 const types=[['稳健执行型','任务拆细 · 节点提醒','发挥稳定产能',C.dark],['情绪波动型','先沟通 · 小目标','强化即时肯定',C.gold],['潜力突破型','专项挑战 · 示范输出','发挥带动优势',C.red],['新人成长型','话术模板 · 跟听陪练','快速建立信心',C.green]];
 types.forEach((t,i)=>{const x=.68+i*3.12;rect(s,x,1.92,2.75,3.5,C.white,.14);s.addShape(S.rect,{x,y:1.92,w:2.75,h:.13,fill:{color:t[3]},line:{color:t[3]}});tx(s,t[0],x+.2,2.35,2.35,.45,17,C.dark,{bold:true,align:'center'});line(s,x+.35,3.08,2.05,0,C.mid,1);tx(s,t[1],x+.25,3.5,2.25,.55,12,C.gray,{bold:true,align:'center'});pill(s,t[2],x+.38,4.55,1.98,C.light,C.dark);});
 rect(s,.68,5.8,12.05,.54,C.dark,.12);tx(s,'老员工：推动思想转型与经验复制     |     新员工：强化产品知识与标准流程',.9,5.9,11.62,.3,13,C.white,{bold:true,align:'center'});
}

// 13
{
 const s=pptx.addSlide('CONTENT'); title(s,'06  团队带教','短会解决进度，陪练解决能力','会议尽量短，问题讲具体，训练贴近日常通话');
 const timeline=[['08:30','晨会','目标 · 差距\n重点客户'],['12:00','午间校准','触达进度\n调整名单'],['17:30','夕会','成功案例\n客户异议'],['每周','专项训练','产品学习\n问诊演练'],['随时','主管陪访','高价值\n高风险客户']];
 line(s,1.0,3.22,11.2,0,C.mid,4);
 timeline.forEach((t,i)=>{const x=.75+i*2.48;s.addShape(S.ellipse,{x:x+.72,y:2.8,w:.78,h:.78,fill:{color:i===4?C.red:C.white},line:{color:C.red,width:2}});tx(s,String(i+1),x+.72,2.8,.78,.78,14,i===4?C.white:C.red,{bold:true,align:'center'});tx(s,t[0],x,1.82,2.2,.3,11,C.red,{bold:true,align:'center'});tx(s,t[1],x,2.18,2.2,.38,16,C.dark,{bold:true,align:'center'});tx(s,t[2],x,3.95,2.2,.65,11,C.gray,{align:'center',valign:'top'});});
 pill(s,'会议少而精',3.2,5.43,1.7,C.pale,C.red);pill(s,'训练贴近实战',5.65,5.43,1.9,C.pale,C.red);pill(s,'问题当天解决',8.35,5.43,1.9,C.pale,C.red);
}

// 14
{
 const s=pptx.addSlide('CONTENT'); title(s,'07  跟踪检查','看板每天看，问题及时改','不等月底看结果，平时就把差距找出来');
 const blocks=[['结果指标','保费 · 跨月率\n续保率 · 转入量',C.dark],['过程指标','触达 · 有效问诊\n报价 · 跟进及时率',C.red],['综合指标','驾意险渗透\n安康转化 · 人员保障',C.gold]];
 blocks.forEach((b,i)=>card(s,.7+i*4.12,1.82,3.72,1.75,b[0],b[1],b[2]));
 tx(s,'阶段目标',.72,4.02,1.2,.35,14,C.dark,{bold:true});
 rect(s,.72,4.5,4.0,1.45,C.red,.14);tx(s,'五十几  →  70%+',.98,4.78,3.5,.45,23,C.white,{bold:true,align:'center'});tx(s,'跨月率',.98,5.28,3.5,.28,11,'FFE4E5',{align:'center'});
 rect(s,4.98,4.5,3.55,1.45,C.white,.14);tx(s,'人人会讲',5.2,4.74,3.1,.35,17,C.dark,{bold:true,align:'center'});tx(s,'单单必问 · 适需推荐',5.2,5.22,3.1,.3,11,C.gray,{align:'center'});
 rect(s,8.78,4.5,3.9,1.45,C.white,.14);tx(s,'全月均衡释放',9.0,4.74,3.45,.35,17,C.dark,{bold:true,align:'center'});tx(s,'告别月底集中突击',9.0,5.22,3.45,.3,11,C.gray,{align:'center'});
}

// 15
{
 const s=pptx.addSlide();s.background={color:C.dark};s.addShape(S.rect,{x:0,y:0,w:.15,h:7.5,fill:{color:C.red},line:{color:C.red}});
 tx(s,'把目标落到每天',.85,.8,5.6,.62,29,C.white,{bold:true});tx(s,'把办法教给每个人',.85,1.5,9.5,.7,29,C.red2,{bold:true});
 const end=[['01','精细化管理','改变工作节奏'],['02','标准化问诊','提升经营深度'],['03','差异化带教','激活团队潜能'],['04','全过程闭环','保障目标达成']];
 end.forEach((e,i)=>{const x=.85+i*3.0;tx(s,e[0],x,3.0,.5,.3,10,C.red2,{bold:true});tx(s,e[1],x,3.48,2.5,.38,16,C.white,{bold:true});tx(s,e[2],x,4.02,2.5,.3,11,'BDBDBD');});
 line(s,.85,5.15,11.55,0,'555555',1);
 tx(s,'目标要有人盯，方法要有人教，\n问题要及时改，团队产能才能稳步提升。',.85,5.5,10.8,.9,19,C.white,{bold:true,valign:'top'});
 tx(s,'谢谢聆听',11.0,6.55,1.35,.3,11,C.red2,{bold:true,align:'right'});
}

(async () => {
  await pptx.writeFile({ fileName: __dirname + '/精耕续保过程管理-团队管理比赛汇报.pptx' });
})().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
