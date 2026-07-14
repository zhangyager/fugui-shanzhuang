# 围栏施工合同 V0.8 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 以V0.7为唯一底稿生成一份可签署的V0.8合同，把J-01、J-02、J-03报审深化图有条件纳入，并闭合材料、基础、结构复核、价款签证和验收规则。

**Architecture:** 采用单文件版本化修订，V0.8正文负责图纸地位、价款和履约条件，附件1负责报价边界，附件2负责三张报审图的身份、固定参数和转施工版条件，附件3负责资料交付。三张PDF保持只读并用SHA256绑定；报审参数只有经试坑、结构复核和施工版签章后才转化为施工参数。

**Tech Stack:** Markdown、PowerShell只读验证、`apply_patch`文件修改、SHA256文件校验。

## Global Constraints

- 源合同固定为`围栏工程/围栏施工合同V0.7.md`，输出固定为`围栏工程/围栏施工合同V0.8.md`，不得覆盖任何旧版本。
- V0.7初始SHA256为`293416D2E58D0CCD22CE6E39EF7D0E01A62D958893515067A1655CE202C92FE4`。
- 甲方为个人；固定含税价、默认A口径、两条付款路径和3%质量保证金方案保持不变。
- J-01/J-02/J-03当前均为V0.7-D1“报审深化图—非施工版”，不得写成可直接施工图。
- 普通FD-01原则上纳入原价；P2/P3、FD-02至FD-05及超出普通基准的增量必须事前签证。
- ha、Lp、Hf、Zb必须分别定义、记录和验收，不得相互替代。
- 工作目录不是Git仓库，不执行提交、分支合并或清理；使用独立文件和哈希验证。

---

### Task 1: 建立V0.8并绑定新图纸身份

**Files:**
- Read: `围栏工程/围栏施工合同V0.7.md`
- Create: `围栏工程/围栏施工合同V0.8.md`
- Read: `output/pdf/J-01_围栏标准立面及材料构造图.pdf`
- Read: `output/pdf/J-02_普通基础及连接节点图.pdf`
- Read: `output/pdf/J-03_特殊节点环境输入及验收控制图.pdf`
- Read: `output/pdf/西戈壁镇围栏三张深化图_报审版.pdf`

**Interfaces:**
- Consumes: V0.7合同、三张V0.7-D1单图PDF及合并阅览PDF。
- Produces: V0.8基础文件、图纸附件身份表及不可替换的哈希记录。

- [ ] **Step 1: 验证源合同、图纸和输出状态**

Run:
```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath `
  '围栏工程\围栏施工合同V0.7.md', `
  'output\pdf\J-01_围栏标准立面及材料构造图.pdf', `
  'output\pdf\J-02_普通基础及连接节点图.pdf', `
  'output\pdf\J-03_特殊节点环境输入及验收控制图.pdf', `
  'output\pdf\西戈壁镇围栏三张深化图_报审版.pdf'
Test-Path -LiteralPath '围栏工程\围栏施工合同V0.8.md'
```

Expected:
```text
V0.7  293416D2E58D0CCD22CE6E39EF7D0E01A62D958893515067A1655CE202C92FE4
J-01  46FDDFE0F0E35F33CDCD61B4BB30E617AE60D2D67F5A271E6606E342DA63E900
J-02  61DA560A59EA96AC4BD2FDEB08969E7FD57128E5BDA93383970624134C5DABEF
J-03  E22C475A1BDEE560EA0F973E7AAF6BA967F106218283571EF6296FE7149B7C3F
合并  DDE8BBB5BFA67AD58A7774298F29E501AD5C541D877A52F19D505DD8AC408592
False
```

- [ ] **Step 2: 以V0.7全文建立V0.8并更新版本说明**

版本说明使用：
```markdown
**V0.8修订版（有条件纳入J-01/J-02/J-03报审深化图，固定材料与构造控制值，新增试坑、结构复核、特殊基础签证及施工版关闭机制）**
```

- [ ] **Step 3: 在附件2建立图纸身份表**

表内逐一写入图号、文件名、版本V0.7-D1、日期2026-07-15、状态“报审深化图—非施工版”、上述SHA256和相对链接`../output/pdf/<文件名>`。合并PDF标明“仅供阅览，不替代三个单图文件”。

- [ ] **Step 4: 验证哈希文本和文件链接齐全**

Run:
```powershell
$p='围栏工程\围栏施工合同V0.8.md'
Select-String -LiteralPath $p -Pattern '46FDDFE0|61DA560A|E22C475A|DDE8BBB5|报审深化图—非施工版|仅供阅览'
```

Expected: 四个哈希前缀、三图状态和合并PDF用途均至少出现一次。

### Task 2: 重写图纸地位、文件优先顺序和开工条件

**Files:**
- Modify: `围栏工程/围栏施工合同V0.8.md` 第一条、第四条、第十六条、附件2。

**Interfaces:**
- Consumes: Task 1的图纸身份表。
- Produces: 报审图、施工版、结构复核资料及历史示意图之间的明确边界。

- [ ] **Step 1: 将三张报审图有条件纳入合同文件**

正文必须同时写明：报审图可用于报审、封样、试坑、复核、签证和施工版出图；不得直接用于开工、关键采购、下料、隐蔽施工或验收。

- [ ] **Step 2: 调整文件优先顺序**

按以下顺序写入，且声明强制性标准不受顺序限制：后续补充协议和有效签证；V0.8正文；签章施工版J-01/J-02/J-03及结构复核资料；V0.8附件技术要求；V0.7-D1报审三图；附件1报价；历史`围栏设计图.jpg`。

- [ ] **Step 3: 增加转施工版及开工前置条件**

开工前必须关闭：每200～250m至少一处试坑及特殊位置加点；土质、fak和地下水核实；有资格人员结构计算；材料封样；特殊柱位统计；必要价款签证；施工版三图由甲方本人签字、乙方盖章。

- [ ] **Step 4: 降级旧示意图**

附件2中删除旧图作为当前主技术图的嵌入，改列为历史造型参考；与V0.8及新图不一致时不得用于计价、采购、施工或验收。

- [ ] **Step 5: 扫描误用报审图的表述**

Run:
```powershell
$p='围栏工程\围栏施工合同V0.8.md'
Select-String -LiteralPath $p -Pattern '报审深化图.*直接施工|以报审图施工|报审图作为施工图'
```

Expected: 无匹配。

### Task 3: 固定新图材料、构造和安装参数

**Files:**
- Modify: `围栏工程/围栏施工合同V0.8.md` 第五条、第九条、附件2。

**Interfaces:**
- Consumes: J-01和J-02固定几何、材料及节点编号。
- Produces: 可用于封样、施工版复核和验收的固定控制值。

- [ ] **Step 1: 写入标准几何**

必须包括：总高3000、主体2600、顶部400、中横梁+2.000、柱距不超过3000、面板宽2880、两侧间隙各约20、底隙50±20且局部最大100、顶部外挑约300及R450。

- [ ] **Step 2: 写入P1/P2/P3及框架横梁**

必须逐项写入：P1 80×80×2.5；P2/P3 100×100×3.0；F1 40×40×2.5；B1 40×80×2.5且80方向竖向；B2 40×40×2.5。

- [ ] **Step 3: 写入网体和连接件**

必须逐项写入：M1 φ4.0、净孔50×50、透风率≥75%；M2板厚1.2、30×60；C1 50×80×6；BL1 M12、8.8级；CP1镀锌钢板t=2.0。禁止擅自附加降低透风率的实体面层。

- [ ] **Step 4: 固定颜色、封口、防腐和边界规则**

报审样色RAL 6005墨绿色，最终以甲方封样为准；顶部外倾不得侵入道路、邻地或净空；门洞P3不承担门体荷载；现场焊接/切割按CN-07顺序修补。

- [ ] **Step 5: 验证固定参数**

Run:
```powershell
$p='围栏工程\围栏施工合同V0.8.md'
foreach($t in @('2880','50±20','R450','100×100×3.0','φ4.0','50×50','30×60','50×80×6','M12','8.8级','RAL 6005')){
  '{0}: {1}' -f $t,(Select-String -LiteralPath $p -SimpleMatch $t).Count
}
```

Expected: 每项计数大于0。

### Task 4: 建立基础、环境输入和结构复核闭环

**Files:**
- Modify: `围栏工程/围栏施工合同V0.8.md` 第五条、第七条、第九条、第十一条、附件2、附件3。

**Interfaces:**
- Consumes: J-02、J-03报审基础值和适用条件。
- Produces: 报审值转施工值的条件、特殊基础停用/重设计规则和可执行隐蔽验收。

- [ ] **Step 1: 写入P1/FD-01报审参数**

分别定义D300、Hf1900、ha1200、Lp4200、Zb=-1.800、垫层200、垫层底-2.000、压实系数≥0.95、2根φ12×240抗转横销、上部1.20m隔离套膜、基础顶+0.100及2%排水坡。

- [ ] **Step 2: 写入P2/P3及特殊基础报审参数**

分别定义D500、Hf2000、ha1300、Lp4300、6Φ12、Φ8@200、保护层50和垫层200；写明转角、端柱、门洞、冲沟、坡地/高差、软弱/回填/有水位置的适用边界。

- [ ] **Step 3: 写入报审环境输入**

写入但明确为待核实：粗糙度B类、基本风压0.60kN/m²、敏感性0.70kN/m²、基本雪压0.80kN/m²、温度-42℃～+43℃、冻深1.80m、fak≥150kPa、开挖范围未见水、透风率≥75%。

- [ ] **Step 4: 写入结构复核和停用规则**

P1/P2/P3、M1/M2、连接、焊缝/螺栓及FD-01至FD-05均须逐项计算并与图号对应。砂砾土、fak≥150、无地下水任一条件不满足时，FD-01自动停用并重新设计。

- [ ] **Step 5: 扩展隐蔽验收和资料清单**

每个FD编号分别记录D或长宽、Hf、Zb、ha、Lp、垫层、钢筋/横销、柱距、混凝土和适用土质；照片同框显示对象和读数。附件3增加试坑、计算书、施工/竣工版三图、封样检测、特殊柱统计和签证。

- [ ] **Step 6: 验证基础变量和条件**

Run:
```powershell
$p='围栏工程\围栏施工合同V0.8.md'
foreach($t in @('D=300','Hf=1900','ha=1200','Lp=4200','Zb=-1.800','D=500','Hf=2000','ha=1300','Lp=4300','每200～250m','FD-01自动停用')){
  '{0}: {1}' -f $t,(Select-String -LiteralPath $p -SimpleMatch $t).Count
}
```

Expected: 每项计数大于0；ha、Lp、Hf、Zb分别定义。

### Task 5: 修订价款、付款条件和变更签证

**Files:**
- Modify: `围栏工程/围栏施工合同V0.8.md` 第二条、第三条、第四条、第十一条、附件1、附件2。

**Interfaces:**
- Consumes: Task 3、4的固定值、普通基准和潜在特殊增量。
- Produces: 不重复计价、可事前签证且不降低安全标准的商业闭环。

- [ ] **Step 1: 保持基准价及原商业方案**

保留294,523.16元固定含税基准、331.67元/米调整价、默认A口径和两条付款路径，不改变质量保证金规则。

- [ ] **Step 2: 明确普通FD-01原价范围**

写明普通P1/FD-01理论混凝土约39.9m³，P1足长管材、普通基础C30、抗转横销、碎石垫层、隔离套膜、排水坡及常规措施原则上包含在原40m³计划量和合同价中，不重复计价。

- [ ] **Step 3: 明确特殊基础增量**

P2/P3管材补差、FD-02至FD-05、钢筋、护脚反滤、软弱地基处理及超出普通FD-01基准的混凝土和措施，应在采购/施工前共同统计并签证。

- [ ] **Step 4: 写入计价方法和同步核减**

C30增量使用取费前360元/m³并按1.27取费口径；减少或未发生部分同步核减。无适用单价的钢筋、加强柱、机械和措施由乙方提交依据，双方事前确认固定含税综合价。

- [ ] **Step 5: 将关闭条件绑定付款节点**

材料款前须施工版材料表、封样及特殊增量签证关闭；进度款前全部基础按对应FD隐蔽验收合格；竣工款前提交竣工版图纸、计算书、试坑和完整签证资料。

- [ ] **Step 6: 重新验证付款比例和旧价款条款**

Run:
```powershell
$total=[decimal]294523.16
[pscustomobject]@{
 Standard=[decimal]0.30+[decimal]0.30+[decimal]0.20+[decimal]0.17+[decimal]0.03
 NoGuarantee=[decimal]0.20+[decimal]0.30+[decimal]0.20+[decimal]0.27+[decimal]0.03
 Retention=[math]::Round($total*[decimal]0.03,2)
}
Select-String -LiteralPath '围栏工程\围栏施工合同V0.8.md' -Pattern '固定含税|默认适用A|2年期满后一次返还|360元/m³|1.27|同步核减'
```

Expected: 两路径均为1，质量保证金8,835.69元，关键价款术语均存在。

### Task 6: 全文验证和交付

**Files:**
- Verify: `围栏工程/围栏施工合同V0.7.md`
- Verify: `围栏工程/围栏施工合同V0.8.md`
- Verify: `output/pdf/*.pdf`

**Interfaces:**
- Consumes: 完成修改的V0.8及全部只读来源。
- Produces: 经过冲突、哈希、金额、附件及格式检查的最终合同。

- [ ] **Step 1: 扫描冲突和危险表述**

Run:
```powershell
$p='围栏工程\围栏施工合同V0.8.md'
Select-String -LiteralPath $p -Pattern 'V0.7修订版|预埋0.3米作为最终|暂定不小于0.5米|报审深化图可直接施工|40m³为最终基础量|P3承担门扇|分两笔返还|兼具履约担保'
```

Expected: 无匹配；若“预埋0.3米”作为历史失效值出现，须明确“失效/不得采用”。

- [ ] **Step 2: 验证章节、附件和关键条款**

Run:
```powershell
Select-String -LiteralPath '围栏工程\围栏施工合同V0.8.md' -Pattern '^#|^## |报审深化图—非施工版|试坑|结构复核|FD-01自动停用|普通FD-01|特殊基础|SHA256'
```

Expected: 正文16条、附件1至3和所有关键新条款均可定位。

- [ ] **Step 3: 验证旧合同及图纸未改变**

Run:
```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath `
  '围栏工程\围栏施工合同V0.7.md', `
  'output\pdf\J-01_围栏标准立面及材料构造图.pdf', `
  'output\pdf\J-02_普通基础及连接节点图.pdf', `
  'output\pdf\J-03_特殊节点环境输入及验收控制图.pdf', `
  'output\pdf\西戈壁镇围栏三张深化图_报审版.pdf'
```

Expected: 与Task 1五个初始哈希完全一致。

- [ ] **Step 4: 审阅V0.7/V0.8差异及Markdown格式**

Run:
```powershell
$git='C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\native\git\cmd\git.exe'
& $git -c core.autocrlf=false diff --no-index --check -- `
  '围栏工程\围栏施工合同V0.7.md' `
  '围栏工程\围栏施工合同V0.8.md'
& $git -c core.quotepath=false diff --no-index --stat -- `
  '围栏工程\围栏施工合同V0.7.md' `
  '围栏工程\围栏施工合同V0.8.md'
```

Expected: 无尾随空格或表格格式错误；差异只涉及本计划范围。

- [ ] **Step 5: 运行最终综合断言**

综合脚本必须验证：V0.8存在；V0.7和四个PDF哈希不变；两条付款路径各100%；3%金额正确；全部固定参数存在；全部报审输入带条件；无旧冲突语句；正文16条完整；Markdown表格行结构正常；相对PDF文件均存在。输出`FAIL_COUNT=0`后方可交付。
