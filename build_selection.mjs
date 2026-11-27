import fs from 'node:fs/promises';
import path from 'node:path';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const out = path.resolve('outputs/selection');
await fs.mkdir(out, {recursive:true});
const wb=Workbook.create();
const sheet=wb.worksheets.add('器件选型');
const mass=wb.worksheets.add('质量预算');
// category, part, quantity, unit, confirmed model, constraints, source
const rows=[
 ['动力','关节电机',4,'台','4310（60T、32KV）','直驱；111.9 g/台；扭矩与温升待测','S1、用户确定'],
 ['动力','车轮电机',2,'台','2808（125KV、85g版）','直驱；0.1 N·m堵转，持续扭矩未知','S2、用户确定'],
 ['行走','轮胎',2,'只','待定','外径已定50 mm；宽度、材质、硬度待定','用户确定外径'],
 ['行走','轮毂及电机转接件',2,'套','待定','匹配2808安装孔；Φ35 mm电机与50 mm轮胎','设计需求'],
 ['反馈','关节磁编码器',4,'套','待定','MT6701/AS5047等仅候选；接口、延迟及供电待定','设计候选'],
 ['反馈','轮电机磁编码器',2,'套','待定','适配2808径向磁铁；不视为电机自带','S2、设计需求'],
 ['反馈','关节编码器磁铁',4,'只','待定','磁化方向、尺寸、安装气隙待核对','设计需求'],
 ['反馈','轮电机磁铁适配件','待定','套','待定','2808带径向磁铁；兼容时不另购磁铁','S2、条件项'],
 ['反馈','编码器固定板与防护罩',6,'套','待定','覆盖4关节＋2轮；按电机结构设计','设计需求'],
 ['反馈','IMU模块',1,'块','待定','BMI088/ICM42688仅候选；优先SPI接口','设计候选'],
 ['反馈','电机温度检测组件','待定','套','待定','建议覆盖6台电机；传感器/安装点待定','设计需求'],
 ['反馈','驱动温度检测组件','待定','套','待定','可使用板载传感器，避免重复采购','设计需求'],
 ['控制','主控板/主控MCU',1,'套','待定','ESP32-S3仅候选；控制周期与通信需验证','设计候选'],
 ['控制','遥控/无线通信组件',1,'套','待定','可由主控集成；独立模块是否需要待定','设计需求'],
 ['控制','调试与日志接口',1,'套','待定','USB/UART/CAN具体方案待定','设计需求'],
 ['驱动','关节FOC驱动通道',4,'路','待定','耐6S母线及尖峰；有电流采样；成品/自研待定','设计需求'],
 ['驱动','车轮FOC驱动通道',2,'路','待定','匹配2808；电流采样、低速换向及温升验证','设计需求'],
 ['驱动子件','驱动MCU','待定','颗','待定','STM32G431仅候选；自研时按通道架构确定','条件项：自研驱动'],
 ['驱动子件','三相栅极驱动芯片','待定','颗','待定','DRV8323S仅候选；集成驱动方案另核算','条件项：自研驱动'],
 ['驱动子件','功率MOSFET','待定','颗','待定','60 V级为候选；核对导通损耗与开关损耗','条件项：自研驱动'],
 ['驱动子件','相电流采样电阻','待定','只','待定','毫欧值、额定功率、采样拓扑待定','条件项：自研驱动'],
 ['驱动子件','电流采样放大器','待定','颗','待定','可由栅极驱动集成；不重复采购','条件项：自研驱动'],
 ['驱动子件','栅极/自举/滤波电阻电容','待定','批','待定','数值和数量待原理图；不能作为生产BOM','条件项：自研驱动'],
 ['驱动子件','母线储能电容','待定','只','待定','50 V级为候选；容量、纹波、回生裕量待定','条件项：板级设计'],
 ['驱动子件','驱动PCB及连接器','待定','套','待定','数量由单路/多路布局决定','条件项：自研驱动'],
 ['驱动子件','散热片/导热垫','待定','套','待定','根据实际热测试确定，不预先叠加重量','条件项：热设计'],
 ['通信','CAN收发器/模块','待定','套','待定','若1主控＋6独立驱动节点，按7节点核算','候选通信架构'],
 ['通信','CAN终端电阻',2,'只','待定','总线两端120 Ω；已有板载终端不重复安装','候选通信架构'],
 ['通信','CAN线束与接插件',1,'套','待定','拓扑、长度、引脚定义待布置确认','设计需求'],
 ['电源','动力电池',1,'组','待定','6S约1000 mAh仅候选；重量目标200 g','设计候选'],
 ['电源','电池固定座/绑带',1,'套','待定','固定可靠；质量计入整机','设计需求'],
 ['电源','电源分配板/线束',1,'套','待定','4关节＋2轮及低压电源；电流由实测确定','设计需求'],
 ['电源','5 V降压电源',1,'路','待定','输入耐6S及母线尖峰；电流按负载核算','设计需求'],
 ['电源','3.3 V稳压电源','待定','路','待定','分布在主控/驱动/编码器板，按原理图确定','设计需求'],
 ['电源','主电源开关/急停断电组件',1,'套','待定','直流额定、电流与故障动作方式待定','设计需求'],
 ['电源','保险丝与底座',1,'套','待定','额定值按实测电流、线径及浪涌选择','设计需求'],
 ['电源','反接/浪涌保护组件',1,'套','待定','器件和拓扑待定；避免启动压降与过热','设计需求'],
 ['电源','母线过压/TVS保护组件',1,'套','待定','不能沿用SMBJ18A；结合4310电压上限协调','设计需求'],
 ['电源','回生能量吸收/制动组件',1,'套','待定','主动泄放/储能/电池吸收方案待定；TVS不作持续制动','设计需求'],
 ['电源','母线电压/总电流检测',1,'套','待定','量程、分流或霍尔方式待定','设计需求'],
 ['电源','动力线与电池连接器',1,'套','待定','线径、接头、分支长度按实际电流选择','设计需求'],
 ['电源','电机三相线与接插件',6,'套','待定','含随电机附件时不重复采购；锁止与弯折保护','设计需求'],
 ['电源','信号线束与接插件',1,'套','待定','编码器、IMU、控制、温度信号及接地','设计需求'],
 ['机械','主动连杆',4,'件','待定','中心距35 mm候选；材料、厚度、孔位待CAD验证','设计候选'],
 ['机械','从动连杆',4,'件','待定','中心距100 mm候选；材料、截面待定','设计候选'],
 ['机械','关节电机安装支架',4,'件','待定','每腿两轴间距60 mm候选；匹配4310','设计候选'],
 ['机械','轮电机支架/末端连接座',2,'套','待定','匹配2808与五杆机构末端','设计需求'],
 ['机械','机身板与连接横梁',1,'套','待定','轮距、重心布置、材料厚度待定','设计需求'],
 ['机械','关节独立支撑轴承','待定','只','待定','避免电机轴单独承受落地弯矩','设计需求'],
 ['机械','连杆被动关节轴承/衬套','待定','只','待定','数量按单/双轴承布局与CAD确定','设计需求'],
 ['机械','轮端独立支撑轴承','待定','只','待定','按轴径、载荷、跨距与装配结构选择','设计需求'],
 ['机械','关节轴/销轴/隔套','待定','套','待定','配合、公差、轴向定位待定','设计需求'],
 ['机械','连杆与电机连接盘',4,'套','待定','紧固、防松及独立支撑配合','设计需求'],
 ['机械','螺钉/螺母/垫片/挡圈',1,'批','待定','按最终CAD生成尺寸与数量清单','设计需求'],
 ['机械','机械限位件',2,'套','待定','两条腿各1套；位置由可用运动范围确定','设计需求'],
 ['机械','落地缓冲件',1,'套','待定','轮胎弹性、限位缓冲及结构共同设计','设计需求'],
 ['机械','外壳/线束固定/应力释放件',1,'套','待定','包含打印小件、扎带等；称重计入','设计需求'],
 ['可选反馈','触地检测传感器','待定','套','待定','是否增加由接触状态估计试验决定','可选，非已定方案'],
 ['测试外设','6S兼容平衡充电器',1,'台','待定','根据最终电池体系和充电条件选，不计整机质量','测试外设'],
 ['测试外设','可限流直流电源',1,'台','待定','24 V级台架；核对回生吸收能力','测试外设'],
 ['测试外设','程序下载器/调试器',1,'套','待定','适配最终主控/驱动MCU；可共用','测试外设'],
 ['测试外设','扭矩加载夹具/测力计',1,'套','待定','用于静态及带载测试，量程与分辨率待定','测试外设'],
 ['测试外设','温度测量工具',1,'套','待定','热电偶等；与板载测温交叉核对','测试外设'],
 ['测试外设','称重工具',1,'台','待定','用于BOM称重和整机质量核对','测试外设'],
 ['测试外设','保护架/单腿导向测试架',1,'套','待定','允许测量并防倾倒；导轨摩擦单独计入','测试外设'],
 ['测试外设','高速视频与标尺',1,'套','待定','测两轮同时离地间隙，可使用已有设备','测试外设']
];
sheet.showGridLines=false; sheet.tabColor='#17365D';
sheet.getRange(`A1:J${rows.length+13}`).format.font={name:'Microsoft YaHei',size:10,color:'#243449'};
sheet.getRange('A2').values=[['轮腿机器人器件选型']]; sheet.getRange('A2').format.font={size:15,bold:true};
sheet.getRange('A3').values=[['已确定型号']]; sheet.getRange('C3').formulas=[[`=COUNTIFS(G7:G${rows.length+6},"已确定")`]];
sheet.getRange('D3').values=[['待定型号']]; sheet.getRange('F3').formulas=[[`=COUNTIFS(G7:G${rows.length+6},"待定")`]];
sheet.getRange('H3').values=[['已定型不等于已验证性能']];
sheet.getRange('A4').values=[['方案：4310关节＋2808车轮，轮胎外径50 mm。目标质量1.30 kg，预算见“质量预算”。']];
sheet.getRange('A5').values=[['这是整机选型清单；自研板子件为条件项，不与成品驱动重复采购。具体阻容数值、封装和数量待原理图。']];
sheet.getRange('A6:H6').values=[['编号','系统','器件','数量','单位','已确定型号','状态','规格 / 待确认内容']];
sheet.getRange('J6').values=[['依据 / 适用条件']];
const data=rows.map((x,i)=>[`P${String(i+1).padStart(2,'0')}`,x[0],x[1],x[2],x[3],x[4],x[4]==='待定'?'待定':'已确定',x[5]]);
sheet.getRange(`A7:H${rows.length+6}`).values=data;
sheet.getRange(`J7:J${rows.length+6}`).values=rows.map(x=>[x[6]]);
const widths={A:64,B:100,C:205,D:60,E:50,F:205,G:82,H:430,I:18,J:210};
for(const [c,w] of Object.entries(widths)) sheet.getRange(`${c}1:${c}${rows.length+13}`).format.columnWidthPx=w;
sheet.getRange(`A7:H${rows.length+6}`).format.rowHeight=32;
sheet.getRange(`C7:C${rows.length+6}`).format.wrapText=true;
sheet.getRange(`F7:H${rows.length+6}`).format.wrapText=true;
sheet.getRange(`A6:H${rows.length+6}`).format.verticalAlignment='center';
sheet.getRange('A6:H6').format={fill:'#17365D',font:{bold:true,color:'#FFFFFF'},rowHeight:28,horizontalAlignment:'center',verticalAlignment:'center'};
sheet.getRange('A2:H2').format.borders={bottom:{style:'thin',color:'#17365D'}};
sheet.getRange(`D7:D${rows.length+6}`).setNumberFormat('0');
sheet.getRange(`G7:G${rows.length+6}`).dataValidation={rule:{type:'list',values:['已确定','待定']}};
sheet.getRange(`G7:G${rows.length+6}`).conditionalFormats.add('containsText',{text:'待定',format:{fill:'#FFF0C2',font:{color:'#855A00'}}});
sheet.getRange(`G7:G${rows.length+6}`).conditionalFormats.add('containsText',{text:'已确定',format:{fill:'#DDEBE0',font:{color:'#245633'}}});
sheet.tables.add(`A6:H${rows.length+6}`,true,'ComponentSelection');
sheet.freezePanes.freezeRows(6);
for(let i=0;i<rows.length;i++) if(i===0||rows[i][0]!==rows[i-1][0]) sheet.getRange(`A${i+7}:H${i+7}`).format.borders={top:{style:'thin',color:'#A6B4C4'}};
const end=rows.length+8;
sheet.getRange(`A${end}`).values=[['S1：用户提供4310商家参数图。S2：用户提供2808参数图与客服回复，0.1 N·m为堵转扭矩，无持续扭矩数据。']];
sheet.getRange(`A${end+1}`).values=[['S2商品链接：https://item.taobao.com/item.htm?id=1084250169032&skuId=6137403248711']];
sheet.getRange(`A${end+2}`).values=[['来源说明：网页未独立读取成功，采用用户截图；其余为《初步设计.md》候选与工程需求，非已采购清单。']];

mass.showGridLines=false; mass.tabColor='#597999';
mass.getRange('A1:F23').format.font={name:'Microsoft YaHei',size:10,color:'#243449'};
mass.getRange('A2').values=[['质量预算']]; mass.getRange('A2').format.font={size:15,bold:true};
mass.getRange('A3').values=[['目标质量（g）']]; mass.getRange('B3').values=[[1300]];
mass.getRange('C3').values=[['当前预算（g）']]; mass.getRange('D3').formulas=[['=SUM(D8:D17)']];
mass.getRange('A4').values=[['剩余余量（g）']]; mass.getRange('B4').formulas=[['=B3-D3']];
mass.getRange('C4').values=[['至少减重（g）']]; mass.getRange('D4').formulas=[['=MAX(0,D3-B3)']];
mass.getRange('F4').values=[['负余量表示超出目标，仍需另留装配余量。']];
mass.getRange('A5').values=[['电机为商家标称质量；其他为分配估算。成品板与子器件不得重复计重，测试外设不计入整机。']];
mass.getRange('A7:D7').values=[['部件分组','数量','单件/组质量（g）','小计（g）']]; mass.getRange('F7').values=[['质量来源 / 范围']];
const budget=[
 ['4310关节电机',4,111.9,'S1：标称重量，待称重'],
 ['2808轮电机',2,85,'S2：标称重量，待称重'],
 ['六路驱动与编码器',1,72,'分配目标；含所需磁铁附件，避免重复'],
 ['主控与IMU',1,40,'分配目标'],
 ['动力电池',1,200,'6S约1000 mAh候选，非已验证商品'],
 ['连杆/机身/电机支架',1,190,'分配目标，材料和CAD待定'],
 ['轮毂与轮胎',1,60,'两轮合计；50 mm实物待称重'],
 ['轴承/轴/紧固件',1,70,'分配目标'],
 ['线束/保护/低压电源',1,45,'分配目标；包括所需母线保护'],
 ['其他安装件',1,50,'分配目标；定型时分解，避免漏算']
];
mass.getRange('A8:C17').values=budget.map(x=>x.slice(0,3));
mass.getRange('F8:F17').values=budget.map(x=>[x[3]]);
mass.getRange('D8').formulas=[['=B8*C8']]; mass.getRange('D8:D17').fillDown();
mass.getRange('A19').values=[['相对1.3 kg增幅']]; mass.getRange('B19').formulas=[['=D3/B3-1']]; mass.getRange('B19').setNumberFormat('0.00%');
mass.getRange('A21').values=[['保持1.30 kg目标时，需落实真实减重方案。文档另列1.3446 kg预算质量下的跳跃与车轮计算。']];
mass.getRange('A22').values=[['蓝色底为可更新的数量、质量估算；公式自动汇总。此表不是实物称重报告。']];
for(const [c,w] of Object.entries({A:240,B:115,C:180,D:130,E:22,F:390})) mass.getRange(`${c}1:${c}23`).format.columnWidthPx=w;
mass.getRange('A7:D17').format.rowHeight=29;
mass.getRange('A7:D7').format={fill:'#17365D',font:{bold:true,color:'#FFFFFF'},horizontalAlignment:'center',verticalAlignment:'center'};
mass.getRange('B8:C17').format.fill='#EAF2FA'; mass.getRange('B3').format.fill='#EAF2FA';
mass.getRange('B8:B17').setNumberFormat('0'); mass.getRange('C8:D17').setNumberFormat('0.0');
for(const cell of ['B3','D3','B4','D4']) mass.getRange(cell).setNumberFormat('0.0');
mass.getRange('B4').conditionalFormats.add('cellIs',{operator:'lessThan',formula:0,format:{fill:'#FBE3E1',font:{color:'#A52A2A',bold:true}}});
mass.getRange('D4').conditionalFormats.add('cellIs',{operator:'greaterThan',formula:0,format:{fill:'#FBE3E1',font:{color:'#A52A2A',bold:true}}});

// Check actual dependency updates, then restore the input before final export.
wb.recalculate();
const initial=mass.getRange('D3').values[0][0];
if(Math.abs(initial-1344.6)>1e-7) throw new Error('Budget total mismatch: '+initial);
mass.getRange('C9').values=[[90]];
if(Math.abs(mass.getRange('D3').values[0][0]-1354.6)>1e-7) throw new Error('Budget did not update');
mass.getRange('C9').values=[[85]];
wb.recalculate();
if(sheet.getRange('C3').values[0][0]!==2) throw new Error('Only the two motor models should be fixed');
console.log((await wb.inspect({kind:'table',range:'质量预算!A3:D4',include:'values,formulas',tableMaxRows:2,tableMaxCols:4})).ndjson);
console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:20},summary:'Formula errors'})).ndjson);
for(const [name,range,file] of [['器件选型','A1:J14','selection_top.png'],['器件选型',`A${end-8}:J${end+2}`,'selection_bottom.png'],['质量预算','A1:F22','mass_budget.png']]){
 const blob=await wb.render({sheetName:name,range,scale:1.5,format:'png'});
 await fs.writeFile(path.join(out,file),new Uint8Array(await blob.arrayBuffer()));
}
const file=await SpreadsheetFile.exportXlsx(wb); await file.save(path.join(out,'选型.xlsx'));
await fs.writeFile(path.join(out,'selection_rows.json'),JSON.stringify(rows,null,2));
console.log(JSON.stringify({output:path.join(out,'选型.xlsx'),items:rows.length,confirmed:2,pending:rows.length-2,budget_g:mass.getRange('D3').values[0][0],deficit_g:mass.getRange('D4').values[0][0]}));
