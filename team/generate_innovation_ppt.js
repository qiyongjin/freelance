const pptxgen = require('pptxgenjs');
const pptx = new pptxgen();
pptx.layout='LAYOUT_WIDE'; pptx.author='续保团队'; pptx.company='中国人民保险';
pptx.title='抓早、问深、带到人——续保团队薄弱指标提升实践'; pptx.subject='团队管理比赛汇报'; pptx.lang='zh-CN';
pptx.theme={headFontFace:'Microsoft YaHei',bodyFontFace:'Microsoft YaHei',lang:'zh-CN'};
const S=pptx.ShapeType;
const C={red:'D91E28',red2:'B91520',ink:'252525',gray:'6F6B66',line:'D9D3CB',paper:'F4F0E8',white:'FFFFFF',cream:'FBF8F2',pink:'F8E5E4',gold:'C69A42',green:'4E9B70',amber:'E2AA3B'};
function tx(s,t,x,y,w,h,fs=16,c=C.ink,o={}){s.addText(t,{x,y,w,h,fontFace:'Microsoft YaHei',fontSize:fs,color:c,margin:0,fit:'shrink',valign:o.valign||'mid',align:o.align||'left',bold:o.bold||false,lineSpacingMultiple:1.22,...o});}
function box(s,x,y,w,h,fill=C.white,r=.1,line=null){s.addShape(r?S.roundRect:S.rect,{x,y,w,h,fill:{color:fill},line:line?{color:line,width:1}:{color:fill,transparency:100}});}
function rule(s,x,y,w,color=C.line,width=1){s.addShape(S.line,{x,y,w,h:0,line:{color,width}});}
function pill(s,t,x,y,w,fill=C.pink,c=C.red){box(s,x,y,w,.34,fill,.17);tx(s,t,x,y,w,.34,10,c,{bold:true,align:'center'});}
function head(s,no,section,title,sub=''){tx(s,String(no).padStart(2,'0'),.55,.36,.55,.28,10,C.red,{bold:true});tx(s,section,1.12,.36,2,.28,10,C.red,{bold:true});tx(s,title,.55,.78,12,.54,25,C.ink,{bold:true});if(sub)tx(s,sub,.56,1.35,11.9,.32,11,C.gray);rule(s,.55,1.74,12.2,C.line,1);}
function footer(s,n){tx(s,'续保团队管理比赛汇报',.55,7.15,2.8,.18,8,'9C968E');tx(s,String(n).padStart(2,'0'),12.18,7.12,.55,.2,8,'9C968E',{align:'right'});}
function slide(no,section,title,sub=''){const s=pptx.addSlide();s.background={color:C.paper};head(s,no,section,title,sub);footer(s,no);return s;}
function label(s,t,x,y,w,fill=C.ink,c=C.white){box(s,x,y,w,.42,fill,.06);tx(s,t,x,y,w,.42,11,c,{bold:true,align:'center'});}
function centeredCard(s,x,y,w,h,title,body,accent=C.red){box(s,x,y,w,h,C.cream,.12);s.addShape(S.rect,{x,y,w,h:.08,fill:{color:accent},line:{color:accent}});tx(s,title,x+.18,y+.22,w-.36,.4,16,C.ink,{bold:true,align:'center'});tx(s,body,x+.22,y+.72,w-.44,h-.9,11,C.gray,{align:'center'});}
function arrow(s,x,y,w=.4){tx(s,'→',x,y,w,.3,17,C.red,{bold:true,align:'center'});}

// 1 封面
{
 const s=pptx.addSlide();s.background={color:C.paper};
 s.addShape(S.rect,{x:0,y:0,w:.22,h:7.5,fill:{color:C.red},line:{color:C.red}});
 tx(s,'TEAM MANAGEMENT',.7,.6,3.2,.25,10,C.red,{bold:true,charSpacing:2});
 tx(s,'抓早 · 问深 · 带到人',.7,1.55,10.8,.75,31,C.ink,{bold:true});
 tx(s,'续保团队薄弱指标提升实践',.7,2.42,10.8,.72,29,C.red,{bold:true});
 rule(s,.7,3.42,8.7,C.gold,2);
 tx(s,'从跨月、安康、客户问诊三个薄弱点入手',.72,3.73,8.2,.38,15,C.gray);
 const tags=[['抓早','名单提前分'],['问深','客户情况问清楚'],['带到人','7人分类带教']];
 tags.forEach((a,i)=>{const x=.72+i*3.15;box(s,x,4.65,2.75,.92,C.cream,.12);tx(s,a[0],x+.16,4.78,.78,.35,16,C.red,{bold:true,align:'center'});rule(s,x+.98,4.82,0,C.line);tx(s,a[1],x+1.02,4.75,1.52,.42,11,C.ink,{bold:true,align:'center'});});
 tx(s,'汇报人：________     团队：________',.72,6.55,5.4,.3,11,C.gray);
}
// 2
{
 const s=slide(2,'业务变化','以前只做车险，现在还要把保障做全','业务项目增加了，团队工作方法也要跟着调整');
 const a=[['以前','车险续保','报价、跟进、签单'],['现在','车险＋多险种','驾乘险、安康险、绿牌电动车险、闽意保'],['当前难点','老办法比较顺手','新产品不会自然带出']];
 a.forEach((v,i)=>{const x=.65+i*4.15;box(s,x,2.12,3.7,2.45,i===2?C.red:C.cream,.15);pill(s,v[0],x+1.22,2.38,1.25,i===2?C.white:C.pink,i===2?C.red:C.red);tx(s,v[1],x+.25,3.05,3.2,.42,20,i===2?C.white:C.ink,{bold:true,align:'center'});tx(s,v[2],x+.3,3.7,3.1,.65,11,i===2?'FFE8E8':C.gray,{align:'center'});if(i<2)arrow(s,x+3.78,3.12,.32);});
 box(s,.65,5.15,12.05,.78,C.ink,.1);tx(s,'车险续保大家都会做，当前要补的是综合产品和客户需求分析能力。',.9,5.15,11.55,.78,16,C.white,{bold:true,align:'center'});
}
// 3
{
 const s=slide(3,'对照考核','KPI很多，管理上先看三组','把考核项目归类，才能看清问题落在哪里');
 const groups=[['基础产能','保费计划 · 自续 · 协续\n转入 · 续保率','20%＋18%＋8%＋6%＋7%',C.ink],['过程效率','跨月渗透 · 提前30天签单\n通时 · 通次','10%＋6%＋5%',C.red],['综合产品','驾意险 · 车上人员保障\n安康险等非车产品','10%＋5%＋相关考核',C.gold]];
 groups.forEach((g,i)=>{const x=.65+i*4.15;box(s,x,2.15,3.7,3.15,C.cream,.14);s.addShape(S.rect,{x,y:2.15,w:.12,h:3.15,fill:{color:g[3]},line:{color:g[3]}});tx(s,g[0],x+.3,2.5,3.1,.45,19,C.ink,{bold:true,align:'center'});tx(s,g[1],x+.3,3.25,3.1,.75,12,C.gray,{align:'center'});rule(s,x+.5,4.25,2.7,C.line);tx(s,g[2],x+.3,4.48,3.1,.38,11,g[3],{bold:true,align:'center'});});
 pill(s,'管理重点不是平均用力，而是先补短板',4.3,5.75,4.75,C.pink,C.red);
}
// 4
{
 const s=slide(4,'当前差距','三个问题最需要先解决','资料只提供跨月基线，其余指标不补造数据');
 const ds=[['五十几','跨月进度','目标70%以上','联系客户偏晚'],['偏低','安康推动','具体基线待补充','产品带出不自然'],['不深','客户问诊','具体基线待补充','需求没有问出来']];
 ds.forEach((d,i)=>{const x=.65+i*4.15;box(s,x,2.08,3.7,3.45,i===0?C.red:C.cream,.15);tx(s,d[0],x+.2,2.45,3.3,.65,27,i===0?C.white:C.red,{bold:true,align:'center'});tx(s,d[1],x+.2,3.22,3.3,.38,16,i===0?C.white:C.ink,{bold:true,align:'center'});pill(s,d[2],x+.78,3.88,2.15,i===0?C.white:C.pink,C.red);tx(s,d[3],x+.3,4.55,3.1,.32,11,i===0?'FFE7E8':C.gray,{align:'center'});});
}
// 5
{
 const s=slide(5,'原因分析','问题不只在结果，更在平时怎么做','把原因说具体，后面的措施才能落地');
 const rows=[['思想转得慢','过去以车险为主，新险种容易产生排斥','讲清为什么做＋先从一项产品练起'],['名单分得晚','习惯“当月车、当月做”，压力集中到月底','客户池提前建＋每天检查差额'],['产品接不顺','直接报价，缺少从客户情况切入的话术','四问一荐＋通话陪练'],['管理一刀切','7人年限和性格不同，却用同一种推动方式','根据特点分类带教']];
 label(s,'表现',.65,2.03,2.18);label(s,'背后原因',3.05,2.03,4.12);label(s,'对应调整',7.4,2.03,5.3,C.red);
 rows.forEach((r,i)=>{const y=2.62+i*.82,fill=i%2?C.paper:C.cream;box(s,.65,y,2.18,.66,fill,.05);box(s,3.05,y,4.12,.66,fill,.05);box(s,7.4,y,5.3,.66,fill,.05);tx(s,r[0],.78,y,1.92,.66,12,C.ink,{bold:true,align:'center'});tx(s,r[1],3.22,y,3.78,.66,11,C.gray,{align:'center'});tx(s,r[2],7.58,y,4.94,.66,11,C.red,{bold:true,align:'center'});});
}
// 6
{
 const s=slide(6,'目标设置','先定三项看得见的改变','目标既看结果，也看员工每天是否按要求做');
 const goals=[['跨月率','五十几 → 70%以上','提前做、分阶段追'],['综合产品','单单必问','根据客户情况推荐'],['团队节奏','月底集中 → 全月均衡','每天清差额']];
 goals.forEach((g,i)=>{const x=.65+i*4.15;box(s,x,2.15,3.7,2.65,C.cream,.14);tx(s,String(i+1).padStart(2,'0'),x,2.4,3.7,.28,10,C.red,{bold:true,align:'center'});tx(s,g[0],x+.2,2.85,3.3,.38,16,C.ink,{bold:true,align:'center'});tx(s,g[1],x+.2,3.38,3.3,.45,20,C.red,{bold:true,align:'center'});tx(s,g[2],x+.25,4.05,3.2,.3,11,C.gray,{align:'center'});});
 box(s,.65,5.28,12.05,.7,C.ink,.1);tx(s,'结果目标定方向，过程动作保达成。',.9,5.28,11.55,.7,16,C.white,{bold:true,align:'center'});
}
// 7
{
 const s=slide(7,'跨月管理','名单提前分，客户分层跟','先按到期时间排顺序，再按成交可能性安排精力');
 const pools=[['A池','次月1—15日到期','优先触达 · 优先报价',C.red],['B池','次月16—24日到期','持续跟进 · 提前锁定',C.gold],['C池','次月月底到期','提前培育 · 建立联系',C.ink]];
 pools.forEach((p,i)=>{const x=.65+i*4.15;box(s,x,2.05,3.7,2.35,C.cream,.15);box(s,x,2.05,.78,2.35,p[3],.15);tx(s,p[0],x,2.05,.78,2.35,17,C.white,{bold:true,align:'center'});tx(s,p[1],x+.95,2.45,2.55,.5,17,C.ink,{bold:true,align:'center'});tx(s,p[2],x+.95,3.25,2.55,.4,11,C.gray,{align:'center'});});
 tx(s,'成交可能性',.66,4.9,1.4,.28,13,C.ink,{bold:true});
 const ps=[['绿','意向明确，可快速签单',C.green],['黄','需要比较，重点跟进',C.amber],['红','流失风险高，主管介入',C.red]];
 ps.forEach((p,i)=>{const x=2.15+i*3.5;box(s,x,4.72,3.1,.66,C.cream,.33);s.addShape(S.ellipse,{x:x+.22,y:4.94,w:.2,h:.2,fill:{color:p[2]},line:{color:p[2]}});tx(s,p[0]+'色｜'+p[1],x+.5,4.72,2.38,.66,10,C.ink,{bold:true,align:'center'});});
}
// 8
{
 const s=slide(8,'阶段推进','月目标拆到阶段、周和每天','不等月底算结果，平时就把差额找出来');
 rule(s,1.2,3.22,10.9,C.line,5);
 const stages=[['53%','第一阶段','守住基础进度'],['60%','第二阶段','修复前期缺口'],['70%','全月目标','达到管理要求'],['75%','冲刺目标','争取更高产能']];
 stages.forEach((a,i)=>{const x=1.05+i*3.18;s.addShape(S.ellipse,{x,y:2.75,w:.92,h:.92,fill:{color:i>=2?C.red:C.paper},line:{color:C.red,width:2}});tx(s,a[0],x,2.75,.92,.92,16,i>=2?C.white:C.red,{bold:true,align:'center'});tx(s,a[1],x-.42,3.92,1.76,.32,13,C.ink,{bold:true,align:'center'});tx(s,a[2],x-.62,4.35,2.15,.3,10,C.gray,{align:'center'});});
 box(s,.65,5.25,12.05,.72,C.ink,.1);tx(s,'每天四看：完成量｜差额量｜预计达成率｜高风险客户',.9,5.25,11.55,.72,15,C.white,{bold:true,align:'center'});
}
// 9
{
 const s=slide(9,'客户问诊','每通电话先把四个问题问清楚','问题不求多，但要问到客户的实际情况');
 const qs=[['1','谁在开','驾驶人与乘车人'],['2','怎么开','通勤、营运、长途'],['3','保什么','车辆、医疗、意外'],['4','缺什么','医疗、意外、责任']];
 qs.forEach((q,i)=>{const x=.65+i*3.1;box(s,x,2.1,2.7,2.4,C.cream,.15);s.addShape(S.ellipse,{x:x+.95,y:2.42,w:.8,h:.8,fill:{color:C.pink},line:{color:C.pink}});tx(s,q[0],x+.95,2.42,.8,.8,17,C.red,{bold:true,align:'center'});tx(s,q[1],x+.2,3.38,2.3,.38,17,C.ink,{bold:true,align:'center'});tx(s,q[2],x+.2,3.88,2.3,.3,10,C.gray,{align:'center'});if(i<3)arrow(s,x+2.74,3.05,.34);});
 box(s,.65,5.12,12.05,.82,C.red,.1);tx(s,'问清情况 → 找到风险 → 推荐一项最匹配的保障',.9,5.12,11.55,.82,17,C.white,{bold:true,align:'center'});
}
// 10
{
 const s=slide(10,'场景推荐','客户是什么情况，就重点讲什么保障','不堆产品，用明确对应关系帮助员工开口');
 const xs=[.65,3.2,6.2,9.15],ws=[2.3,2.75,2.7,3.55];['客户情况','风险缺口','推荐保障','沟通重点'].forEach((h,i)=>label(s,h,xs[i],2.0,ws[i],i===2?C.red:C.ink));
 const rs=[['家庭多人用车','多人乘车意外责任','驾乘险','补足驾乘人员保障'],['医疗保障不足','大额医疗支出压力','安康险','补充百万医疗保障'],['经常骑电动车','骑行及第三者风险','绿牌电动车险','覆盖常见骑行风险'],['意外保障薄弱','家庭成员保障缺口','闽意保','完善个人意外保障'],['责任风险较高','责任与车内人员保额不足','三者＋车上人员','提高责任和人员保额']];
 rs.forEach((r,i)=>{const y=2.58+i*.7,fill=i%2?C.paper:C.cream;xs.forEach((x,j)=>box(s,x,y,ws[j],.56,fill,.04));r.forEach((t,j)=>tx(s,t,xs[j]+.1,y,ws[j]-.2,.56,j===2?11:10,j===2?C.red:(j===0?C.ink:C.gray),{bold:j===0||j===2,align:'center'}));});
 pill(s,'先问场景',3.15,6.28,1.4);arrow(s,4.62,6.3,.3);pill(s,'识别缺口',4.98,6.28,1.4);arrow(s,6.45,6.3,.3);pill(s,'匹配产品',6.82,6.28,1.4);arrow(s,8.28,6.3,.3);pill(s,'讲清价值',8.65,6.28,1.4);
}
// 11
{
 const s=slide(11,'日常管理','管理动作固定下来，执行才不会忽松忽紧','用简单工具把目标、名单、进度和问题放到桌面上');
 const m=[['一张表','个人KPI日清表','每天知道完成多少、还差多少'],['一张清单','跨月客户名单','到期时间、意向、下次跟进一目了然'],['一次短会','每日10分钟','只讲目标、差额和重点客户'],['一次复盘','每周回看','找成功做法，也找没有跟到位的环节']];
 m.forEach((a,i)=>{const x=.65+(i%2)*6.15,y=2.02+Math.floor(i/2)*1.72;box(s,x,y,5.9,1.4,C.cream,.13);pill(s,a[0],x+.25,y+.26,1.05,i===2?C.red:C.pink,i===2?C.white:C.red);tx(s,a[1],x+1.55,y+.2,3.95,.38,16,C.ink,{bold:true,align:'center'});tx(s,a[2],x+1.55,y+.68,3.95,.42,10,C.gray,{align:'center'});});
 box(s,.65,5.75,12.05,.52,C.ink,.08);tx(s,'目标拆清楚｜名单分清楚｜问题讲清楚｜责任落到人',.9,5.75,11.55,.52,13,C.white,{bold:true,align:'center'});
}
// 12
{
 const s=slide(12,'团队画像','7个人的状态不同，管理难点也不同','仅按资料匿名归纳，不展示姓名与聊天截图');
 const people=[['A','6年','家庭照顾压力','加班安排较抵触'],['B','9年','容易抱怨并影响他人','最后仍会完成'],['C','10年','表达直接、易起哄','个非业务有潜力'],['D','10年','性格较固执','能分清主次配合'],['E','12年','接任务先反驳','之后会默默完成'],['F','1年','沟通能力较好','对其他险种排斥'],['G','1年','性格老实、主见弱','容易受老员工影响']];
 label(s,'成员',.65,2.0,.78);label(s,'年限',1.58,2.0,1.05);label(s,'工作特点',2.78,2.0,4.2);label(s,'管理关注点',7.13,2.0,5.57,C.red);
 people.forEach((p,i)=>{const y=2.55+i*.55,fill=i%2?C.paper:C.cream;box(s,.65,y,.78,.43,fill,.03);box(s,1.58,y,1.05,.43,fill,.03);box(s,2.78,y,4.2,.43,fill,.03);box(s,7.13,y,5.57,.43,fill,.03);tx(s,p[0],.65,y,.78,.43,10,C.red,{bold:true,align:'center'});tx(s,p[1],1.58,y,1.05,.43,10,C.ink,{align:'center'});tx(s,p[2],2.9,y,3.96,.43,10,C.gray,{align:'center'});tx(s,p[3],7.28,y,5.27,.43,10,C.ink,{bold:true,align:'center'});});
}
// 13
{
 const s=slide(13,'分类带教','不贴标签，只选择更合适的带法','同一个目标，可以用不同方法推动');
 const types=[['稳健执行型','任务拆细、节点提醒','让稳定产能持续发挥',C.ink],['抱怨波动型','先听意见、再定小目标','及时肯定已完成动作',C.gold],['潜力突破型','安排专项任务和示范','把表达能力用在业务上',C.red],['新人成长型','话术模板、跟听、陪练','减少被动跟随，建立主见',C.green]];
 types.forEach((t,i)=>{const x=.65+i*3.1;box(s,x,2.05,2.72,3.55,C.cream,.14);s.addShape(S.rect,{x,y:2.05,w:2.72,h:.1,fill:{color:t[3]},line:{color:t[3]}});tx(s,t[0],x+.18,2.48,2.36,.42,16,C.ink,{bold:true,align:'center'});rule(s,x+.38,3.15,1.96,C.line);tx(s,t[1],x+.2,3.48,2.32,.72,11,C.gray,{bold:true,align:'center'});pill(s,t[2],x+.28,4.62,2.16,C.paper,C.ink);});
 tx(s,'管理要求一致，沟通方式和辅导重点因人而异。',.65,6.02,12.05,.35,13,C.red,{bold:true,align:'center'});
}
// 14
{
 const s=slide(14,'数据看板','每天看三类数据，发现问题及时调整','不只看月底结果，也要看过程动作有没有做到');
 const k=[['结果数据','保费 · 跨月率\n续保率 · 转入量',C.ink],['过程数据','客户触达 · 有效问诊\n报价 · 跟进及时率',C.red],['综合产品','驾意险 · 安康险\n车上人员保障',C.gold]];
 k.forEach((a,i)=>centeredCard(s,.65+i*4.15,2.02,3.7,1.72,a[0],a[1],a[2]));
 label(s,'阶段目标',.65,4.12,1.45,C.ink);rule(s,2.22,4.33,10.48,C.line);
 const target=[['跨月率','五十几 → 70%+'],['综合产品','单单必问'],['工作节奏','全月均衡']];
 target.forEach((a,i)=>{const x=.65+i*4.15;box(s,x,4.72,3.7,1.15,i===0?C.red:C.cream,.12);tx(s,a[0],x+.2,4.9,3.3,.3,11,i===0?C.white:C.gray,{bold:true,align:'center'});tx(s,a[1],x+.2,5.27,3.3,.38,19,i===0?C.white:C.red,{bold:true,align:'center'});});
}
// 15
{
 const s=pptx.addSlide();s.background={color:C.ink};s.addShape(S.rect,{x:0,y:0,w:.22,h:7.5,fill:{color:C.red},line:{color:C.red}});
 tx(s,'最后，抓好三件事',.75,.72,6.5,.55,26,C.white,{bold:true});
 const end=[['抓早','名单提前分\n进度每天看'],['问深','客户情况问清楚\n产品按需推荐'],['带到人','7人分类辅导\n问题及时解决']];
 end.forEach((a,i)=>{const x=.75+i*4.0;box(s,x,1.72,3.55,2.55,i===1?C.red:'343434',.14);tx(s,String(i+1).padStart(2,'0'),x,1.98,3.55,.28,10,i===1?C.white:C.red,{bold:true,align:'center'});tx(s,a[0],x+.2,2.48,3.15,.48,23,C.white,{bold:true,align:'center'});tx(s,a[1],x+.25,3.22,3.05,.62,12,i===1?'FFE8E8':'C9C6C0',{align:'center'});});
 rule(s,.75,5.05,11.55,'555555');tx(s,'目标有人盯，方法有人教，问题及时改。',.75,5.42,11.55,.52,21,C.white,{bold:true,align:'center'});tx(s,'谢谢聆听',10.85,6.55,1.45,.3,11,C.red,{bold:true,align:'right'});
}

(async()=>{await pptx.writeFile({fileName:__dirname+'/抓早问深带到人-续保团队管理创新版.pptx'});})().catch(e=>{console.error(e);process.exitCode=1;});
