# 围栏施工合同 V0.9 耐久性整合实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 以已通过终审的V0.8为母版，形成吸收耐久性设计要求、完成商务与验收联动并按常规工程合同口吻润色的V0.9合同。

**Architecture:** V0.9仍为一份包含正文16条及附件1至3的Markdown合同。核心耐久性义务集中在正文第五条，费用、付款、验收、保修和变更条款只建立必要联动；附件2负责采购前参数关闭，附件3负责分阶段资料交付。V0.8、耐久性源文件、确认清单和全部图纸保持只读不变。

**Tech Stack:** Markdown、PowerShell静态断言、Python `unittest`、Git。

## Global Constraints

- V0.9工作分支必须从`contract-v08`的`13758a3d97fe7ee01a11420198b7279aee7c8ddb`建立。
- 执行时使用项目内已忽略目录`.worktrees/contract-v09`；不得在主工作区直接修改合同。
- 将主分支中新增本规格和本计划的提交带入V0.9分支，但不得把主工作区两个未跟踪源文件加入Git。
- 设计规格：`docs/superpowers/specs/2026-07-15-fence-contract-v09-durability-design.md`。
- 仅新增`围栏工程/围栏施工合同V0.9.md`；不得修改V0.8、V0.7、耐久性源文件、确认清单、J-01至J-03、PDF、SVG或预览图。
- V0.8预期SHA256：`59D4DC1E42184AA61D7B8377D47A73A7A2431891AC3CBA3A5B6FC2500B45F03D`，预期482行。
- 耐久性源文件预期SHA256：`091732BB79E0A3F90EDD8F4E39374442588C687205089A87EA68586C8BA333F2`。
- 确认清单预期SHA256：`13FF7AFB27C673BBD294352DA666A81CE5574611A61208673B93726D429711CA`。
- J-01/J-02/J-03/合并PDF预期SHA256依次为`46FDDFE0F0E35F33CDCD61B4BB30E617AE60D2D67F5A271E6606E342DA63E900`、`61DA560A59EA96AC4BD2FDEB08969E7FD57128E5BDA93383970624134C5DABEF`、`E22C475A1BDEE560EA0F973E7AAF6BA967F106218283571EF6296FE7149B7C3F`、`DDE8BBB5BFA67AD58A7774298F29E501AD5C541D877A52F19D505DD8AC408592`。
- 合同基准含税总价`294,523.16元`及大写金额不变。
- 付款路径保持`30+30+20+17+3=100`和`20+30+20+27+3=100`。
- 甲方为自然人；固定含税及实际开票税率不调价规则不变。
- A口径仍默认适用且无需勾选；B口径仍须签署前书面改选并填齐补差参数。
- 整体缺陷责任期/保修期2年、防腐及浸塑层3年、质量保证金3%及返还规则不变。
- 耐久性升级必须按原做法核减、升级做法增加后的净差办理固定含税事前签证，不自动增加价款。
- Q355E为P1/P2/P3、F1、B1/B2和C1的合同材料基准，并须由结构复核人员结合−45℃环境确认适用性。
- 基础混凝土耐久性最低要求为C30、F200、引气、水胶比不大于0.50。
- 热浸镀锌层平均不低于85μm、局部不低于70μm；浸塑层不低于250μm。
- 25年是有维护前提的设计使用年限目标，不是25年免费保修或实际寿命保证。
- 所有合同文件编辑必须使用`apply_patch`。

---

### Task 1: 建立V0.9隔离分支与合同版本身份

**Files:**
- Create: `围栏工程/围栏施工合同V0.9.md`
- Verify only: `围栏工程/围栏施工合同V0.8.md`
- Verify only: `docs/superpowers/specs/2026-07-15-fence-contract-v09-durability-design.md`
- Verify only: `docs/superpowers/plans/2026-07-15-fence-contract-v09-durability.md`

**Interfaces:**
- Consumes: V0.8提交`13758a3d97fe7ee01a11420198b7279aee7c8ddb`及已确认规格/计划。
- Produces: 内容与V0.8一致但版本身份明确为V0.9的合同基线，供后续任务逐条修改。

- [ ] **Step 1: 建立隔离工作区并带入规格/计划**

在主工作区执行：

```powershell
git check-ignore -q .worktrees
git worktree add '.worktrees/contract-v09' -b contract-v09 contract-v08
$commits = @(git log main --format='%H' --reverse -- 'docs/superpowers/specs/2026-07-15-fence-contract-v09-durability-design.md' 'docs/superpowers/plans/2026-07-15-fence-contract-v09-durability.md')
git -C '.worktrees/contract-v09' cherry-pick $commits
```

Expected: 新工作区位于`D:/projectAAA/富贵山庄/.worktrees/contract-v09`，当前分支为`contract-v09`，规格与计划均存在。

- [ ] **Step 2: 运行基线测试**

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest discover -s tests -v
```

Expected: 6项测试全部`ok`，最终输出`OK`。

- [ ] **Step 3: 写入失败的版本身份断言**

```powershell
$p='围栏工程/围栏施工合同V0.9.md'
if(Test-Path -LiteralPath $p){ throw 'V0.9应在本步骤前不存在' }
```

Expected: 断言通过，证明V0.9尚未建立。

- [ ] **Step 4: 使用apply_patch新增V0.9**

通过`apply_patch`新增`围栏工程/围栏施工合同V0.9.md`，初始正文逐字采用V0.8内容；同时在同一补丁中只修改以下版本身份：

```markdown
# 围栏施工合同

**V0.9修订版（在V0.8基础上整合耐久性设计、采购关闭、净差签证、验收资料及维护要求）**
```

将正文中的“本合同V0.8正文”“V0.8附件2技术要求”等合同自身版本引用改为V0.9；图纸的`V0.7-D1`状态不得改动。

- [ ] **Step 5: 验证版本身份与母版保护**

```powershell
$v09=Get-Content -Raw -Encoding UTF8 -LiteralPath '围栏工程/围栏施工合同V0.9.md'
if(-not $v09.Contains('V0.9修订版')){ throw '缺少V0.9身份' }
if(-not $v09.Contains('本合同V0.9正文')){ throw '文件优先顺序未更新' }
if($v09.Contains('本合同V0.8正文')){ throw '残留V0.8合同自身引用' }
$h=(Get-FileHash -Algorithm SHA256 -LiteralPath '围栏工程/围栏施工合同V0.8.md').Hash
if($h -ne '59D4DC1E42184AA61D7B8377D47A73A7A2431891AC3CBA3A5B6FC2500B45F03D'){ throw 'V0.8被修改' }
```

Expected: 全部通过。

- [ ] **Step 6: 提交版本基线**

```powershell
git add -- '围栏工程/围栏施工合同V0.9.md'
git commit -m 'feat: establish contract v0.9 baseline'
```

---

### Task 2: 写入核心耐久性技术要求

**Files:**
- Modify: `围栏工程/围栏施工合同V0.9.md`，以V0.8行101—123的第五条及相关材料定义为主要落点。

**Interfaces:**
- Consumes: Task 1的V0.9基线、规格第3.3节和第4节。
- Produces: 可供附件2、验收和付款条款引用的Q355E、混凝土、防腐、土壤、温差和维护技术义务。

- [ ] **Step 1: 运行耐久性缺失断言并确认失败**

```powershell
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath '围栏工程/围栏施工合同V0.9.md'
$need=@('抗冻等级不低于F200','水胶比不大于0.50','平均厚度不低于85μm','浸塑层厚度不低于250μm','土壤电阻率','设计使用年限目标为25年')
$missing=@($need|Where-Object{-not $c.Contains($_)})
if($missing.Count -eq 0){ throw '耐久性断言应在修改前失败' }
$missing
```

Expected: 输出全部或部分缺失项。

- [ ] **Step 2: 更新低温钢材及焊接要求**

使用`apply_patch`在第五条修改P1/P2/P3、F1、B1/B2、C1材料定义，准确表达：

```markdown
P1、P2、P3立柱，F1边框，B1、B2横梁及C1耳板采用Q355E。Q355E及配套焊材、冷弯成形和焊接工艺须由结构复核人员结合−45℃环境、构件厚度、应力状态、连接形式和焊接热影响区确认适用；不能满足时，应采用经复核确认的更高或等效低温性能材料并按第十一条办理净差签证，不得退回Q235B、Q235C/D或Q355C/D。
```

同时为M1、M2、BL1等非Q355E牌号构件增加独立低温适用性复核和证明要求；薄壁成品无法直接制取标准冲击试样时，施工版明确母材炉批、供货协议或其他适用验证方法。

- [ ] **Step 3: 增加混凝土及土壤耐久要求**

使用`apply_patch`写入：

```markdown
基础混凝土采用C30，抗冻等级不低于F200，采用经配合比资料确认的引气措施，水胶比不大于0.50。结合代表性及异常位置试坑检测土壤电阻率、pH、氯离子和硫酸根；检测表明存在硫酸盐或其他腐蚀介质影响时，由设计/结构复核单位明确抗硫酸盐材料、掺合料、保护层或表面防护措施。
```

明确F200、引气、水胶比和腐蚀措施不能被C30抗压强度单独替代。

- [ ] **Step 4: 增加复合防腐、地面线和温差节点要求**

使用`apply_patch`写入以下最低指标和关闭规则：

```markdown
热浸镀锌层平均厚度不低于85μm、局部厚度不低于70μm；浸塑层厚度不低于250μm。耐中性盐雾、耐UV或人工老化、附着力、颜色保持的试验方法和合格判定值须在施工版材料表中明确，未关闭前不得批量采购或浸塑。
```

同时写入地面线干湿交替区专项防护、−45℃至+43℃温差计算、伸缩或滑动节点须经计算确定且不得预设未经计算间距。

- [ ] **Step 5: 增加25年目标和维护边界**

在第五条建立25年有条件设计目标，在第十条正式联动前先写技术定义：

```markdown
在规定使用条件、正常检查维护和易损件按期维修更换的前提下，围栏主结构设计使用年限目标为25年。该目标不构成25年无维修使用、实际寿命或免费保修承诺。网片和浸塑面层按15～20年计划性检查、翻新或更换，并纳入竣工维护手册。
```

- [ ] **Step 6: 运行耐久性技术断言**

```powershell
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath '围栏工程/围栏施工合同V0.9.md'
$need=@('P1、P2、P3立柱','F1边框','B1、B2横梁','C1耳板采用Q355E','−45℃环境','抗冻等级不低于F200','水胶比不大于0.50','土壤电阻率','氯离子','硫酸根','平均厚度不低于85μm','局部厚度不低于70μm','浸塑层厚度不低于250μm','耐中性盐雾','人工老化','地面线','伸缩或滑动','设计使用年限目标为25年','15～20年')
$missing=@($need|Where-Object{-not $c.Contains($_)})
if($missing.Count){ $missing; exit 1 }
if($c.Contains('现有图纸结构安全已闭合')){ throw '错误安全状态' }
```

Expected: 退出码0，无缺失项。

- [ ] **Step 7: 提交耐久性技术条款**

```powershell
git add -- '围栏工程/围栏施工合同V0.9.md'
git commit -m 'feat: add v0.9 durability requirements'
```

---

### Task 3: 闭合计价、付款、验收和保修责任

**Files:**
- Modify: `围栏工程/围栏施工合同V0.9.md`，重点为第二、三、九、十、十一、十六条及附件1说明。

**Interfaces:**
- Consumes: Task 2定义的耐久技术义务。
- Produces: 不自动增价、净差签证、分阶段付款资料、验收和保修责任闭环。

- [ ] **Step 1: 运行商务联动缺失断言并确认失败**

```powershell
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath '围栏工程/围栏施工合同V0.9.md'
$need=@('耐久性升级不自动增加价款','只报增加不报核减','耐久性维护手册')
$missing=@($need|Where-Object{-not $c.Contains($_)})
if($missing.Count -eq 0){ throw '商务联动断言应在修改前失败' }
$missing
```

- [ ] **Step 2: 更新第二条结算变量和附件1价格边界**

使用`apply_patch`使`V`包括经确认且未被原价覆盖的耐久性净增减签证；在附件1明确Q355E、F200、增强镀锌、增强浸塑、腐蚀检测、根部防护、温差节点和检测均不自动视为原价已含。

保留原公式：

```text
最终结算价 = 294,523.16 +（L - 888.00）×331.67 + V + T - D
```

- [ ] **Step 3: 更新第三条付款条件**

使用`apply_patch`按以下时点联动：

- 预付款：只要求耐久性复核、检测、采购和签证工作计划，不要求最终成果；
- 材料进场款：Q355E及其他低温材料、混凝土耐久配合比、防腐体系、温差节点、供应商资料和净差签证关闭；
- 进度款：提交相应F200、水胶比、引气、土壤检测、隐蔽和防腐过程资料；
- 竣工款：提交完整耐久性资料和维护手册。

- [ ] **Step 4: 更新第九条验收**

增加Q355E及低温适用资料、F200、引气、水胶比、土壤腐蚀检测、地面线防护、防腐层厚度、浸塑性能、温差节点和维护手册；保留甲方合理抽检权和不合格费用由乙方承担规则。

- [ ] **Step 5: 更新第十条保修**

明确25年目标、15～20年维护周期不等于免费保修；维持整体2年、防腐及浸塑层3年。正常当地低温、温差、冻融、风沙及经检测确认且设计应考虑的腐蚀环境不得当然免责。

- [ ] **Step 6: 更新第十一条净差签证**

将耐久性升级列为潜在增量，签证至少载明原做法、升级做法、原价核减、升级增加、固定含税综合单价、净额、工期影响、供应商和检测费；加入：

```markdown
只报增加不报核减的，不构成完整签证申请。未完成签证前不得采购、加工或施工受影响部分，但任何一方不得要求降低已确认的安全或耐久性标准。
```

- [ ] **Step 7: 运行金额、付款和责任回归断言**

```powershell
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath '围栏工程/围栏施工合同V0.9.md'
$must=@('294,523.16元','贰拾玖万肆仟伍佰贰拾叁元壹角陆分','30%预付款','20%预付款','质量保证金3%，2年期满后一次返还','防腐、浸塑层非人为脱落及非人为锈蚀保修期为3年','耐久性升级不自动增加价款','原价核减','固定含税综合单价','只报增加不报核减','不构成25年无维修使用、实际寿命或免费保修')
$missing=@($must|Where-Object{-not $c.Contains($_)})
if($missing.Count){ $missing; exit 1 }
if((30+30+20+17+3)-ne 100 -or (20+30+20+27+3)-ne 100){ throw '付款比例不闭合' }
```

Expected: 全部通过。

- [ ] **Step 8: 提交商务闭环**

```powershell
git add -- '围栏工程/围栏施工合同V0.9.md'
git commit -m 'feat: align v0.9 durability payment and pricing'
```

---

### Task 4: 完成附件2关闭表和附件3资料分期

**Files:**
- Modify: `围栏工程/围栏施工合同V0.9.md`，重点为附件2、附件3及第十六条引用。

**Interfaces:**
- Consumes: Task 2技术指标、Task 3付款与签证时点。
- Produces: 可签署、可核验且不造成预付款循环条件的耐久性执行表和资料清单。

- [ ] **Step 1: 运行附件缺失断言并确认失败**

```powershell
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath '围栏工程/围栏施工合同V0.9.md'
if($c.Contains('## 三、耐久性设计与采购关闭表')){ throw '附件表在修改前不应存在' }
```

- [ ] **Step 2: 在附件2增加耐久性关闭表**

使用`apply_patch`新增标题`## 三、耐久性设计与采购关闭表`。表头固定为：

```markdown
| 阶段及最迟关闭节点 | 控制项目 | 合同最低要求 | 设计/复核及产品结论 | 证明/报告编号 | 签证编号及双方确认 |
|---|---|---|---|---|---|
```

依次设置14行：25年目标、−45℃输入、Q355E主要构件、M1/M2/BL1低温适用、焊材与焊接、C30/F200/引气/水胶比、土壤四项检测、腐蚀介质处理、镀锌85/70、浸塑250及性能、地面线防护、温差节点、净差签证、维护手册。

盐雾、人工老化、附着力、颜色保持、供应商、报告编号和伸缩间距保留填写栏，但每行必须明确“相关采购/加工前”或“竣工验收前”等最迟节点及未关闭不得实施的后果。

- [ ] **Step 3: 更新附件2补充要求和签署栏**

增加表格解释：填写栏是履约阶段关闭参数，不是预付款前置条件；受影响采购、加工、施工或付款在关闭前不得视为条件成就。签署栏保持：

```markdown
甲方（本人签字）：__________________________
乙方（盖章）：______________________________
```

- [ ] **Step 4: 按四阶段更新附件3**

使用`apply_patch`增加：

- 第一阶段：耐久性复核、检测、采购、签证工作计划；
- 第二阶段：Q355E/低温材料、供货协议、焊接、耐久配合比、腐蚀检测、防腐体系、温差节点、净差签证和施工版材料表；
- 第三阶段：混凝土耐久、防腐层检测、浸塑性能、焊接修补、土壤及地面线隐蔽、温差节点安装记录；
- 第四阶段：最终耐久设计、检测复验、材料追溯、维护手册、修订和结算资料。

不得把第二至第四阶段成果倒置为申请预付款前置条件。

- [ ] **Step 5: 更新第十六条附件与关闭规则**

明确附件2耐久性表和附件3分阶段资料为合同组成部分；甲方本人签字、乙方盖章规则不变。

- [ ] **Step 6: 验证附件完整性与表格结构**

```powershell
$p='围栏工程/围栏施工合同V0.9.md'
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath $p
$must=@('## 三、耐久性设计与采购关闭表','25年设计使用年限目标','−45℃低温控制条件','Q355E主要受力构件','土壤电阻率、pH、氯离子、硫酸根','镀锌层平均/局部厚度','浸塑层及耐候性能','温差伸缩/滑动节点','耐久性净差签证','耐久性维护手册','后一阶段资料不倒置为申请预付款的前置条件')
$missing=@($must|Where-Object{-not $c.Contains($_)})
if($missing.Count){ $missing; exit 1 }
$lines=Get-Content -Encoding UTF8 -LiteralPath $p
$blocks=@(); for($i=0;$i -lt $lines.Count;){ if($lines[$i] -match '^\|'){ $start=$i+1; $n=@(); while($i -lt $lines.Count -and $lines[$i] -match '^\|'){ $n+=(($lines[$i].ToCharArray()|Where-Object{$_ -eq '|'}).Count); $i++ }; if(($n|Select-Object -Unique).Count-ne 1){$blocks+=$start} } else {$i++} }
if($blocks.Count){ throw ('表格管道数不一致：'+($blocks -join ',')) }
```

Expected: 无缺失项、表格全部一致。

- [ ] **Step 7: 提交附件闭环**

```powershell
git add -- '围栏工程/围栏施工合同V0.9.md'
git commit -m 'feat: add v0.9 durability approval records'
```

---

### Task 5: 按常规工程合同口吻完成全文润色

**Files:**
- Modify: `围栏工程/围栏施工合同V0.9.md`全文。

**Interfaces:**
- Consumes: Tasks 1—4全部实质条款。
- Produces: 术语一致、语句简洁且不改变商务或技术含义的可签署合同文本。

- [ ] **Step 1: 建立润色前保护清单**

```powershell
$p='围栏工程/围栏施工合同V0.9.md'
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath $p
$protected=@('294,523.16','331.67','58,904.63','79,521.25','8,835.69','A口径（默认适用，无需勾选）','最终结算价 = 294,523.16 +（L - 888.00）×331.67 + V + T - D','Q355E','F200','85μm','70μm','250μm','25年','15～20年')
$missing=@($protected|Where-Object{-not $c.Contains($_)})
if($missing.Count){$missing;exit 1}
```

- [ ] **Step 2: 使用apply_patch进行有界润色**

逐条处理正文和附件，执行以下规则：

- 用“应、不得、有权、须、视为”替换说明性口语；
- 删除“一页纸、短板、寿命级、务必、约30～50年”等宣传或估算表述；
- 合并同一条内部重复句，不跨条迁移责任；
- 保留全部金额、比例、期限、公式、图号、哈希、签章主体和关闭节点；
- 不把合同填写栏润色成已确认事实；
- 不把25年设计目标改写成保证或保修；
- 不删除Q355E的专业复核条件；
- 保持附件表格列数。

- [ ] **Step 3: 检查禁止表述和术语**

```powershell
$p='围栏工程/围栏施工合同V0.9.md'
$c=Get-Content -Raw -Encoding UTF8 -LiteralPath $p
$banned=@('一页纸','耐久短板','寿命级','务必','现有图纸结构安全已闭合','Q235C/D 或 Q355C/D','报审深化图可直接施工','25年免费保修')
$hits=@($banned|Where-Object{$c.Contains($_)})
if($hits.Count){$hits;exit 1}
$required=@('甲方本人签字','乙方盖章','报审深化图—非施工版','结构复核','施工版','固定含税','净差')
$missing=@($required|Where-Object{-not $c.Contains($_)})
if($missing.Count){$missing;exit 1}
```

- [ ] **Step 4: 运行商务与技术保护回归**

重复Task 2 Step 6、Task 3 Step 7和Task 4 Step 6全部断言；任何失败均须恢复准确含义后重新运行。

- [ ] **Step 5: 提交文字润色**

```powershell
git add -- '围栏工程/围栏施工合同V0.9.md'
git commit -m 'style: polish contract v0.9 language'
```

---

### Task 6: 全量验证、规格复核与交付门禁

**Files:**
- Verify: `围栏工程/围栏施工合同V0.9.md`
- Verify: `围栏工程/围栏施工合同V0.8.md`
- Verify: `D:/projectAAA/富贵山庄/围栏工程/耐久性设计补充要求.md`
- Verify: `D:/projectAAA/富贵山庄/围栏工程/转施工版前甲乙双方确认清单.md`
- Verify: `output/pdf/*.pdf`
- Report outside feature diff: `D:/projectAAA/富贵山庄/.superpowers/sdd/v09-final-verification-report.md`

**Interfaces:**
- Consumes: 完整V0.9与设计规格全部要求。
- Produces: 可复现的全量验证证据、最终SHA256、行数、提交号和零未解决Critical/Important审查结论。

- [ ] **Step 1: 验证Git范围与受保护文件**

```powershell
git status --short --branch
git -c core.quotePath=false diff --name-only 13758a3..HEAD
git -c core.autocrlf=false diff --check 13758a3..HEAD
Get-FileHash -Algorithm SHA256 -LiteralPath '围栏工程/围栏施工合同V0.8.md'
Get-FileHash -Algorithm SHA256 -LiteralPath 'D:/projectAAA/富贵山庄/围栏工程/耐久性设计补充要求.md'
Get-FileHash -Algorithm SHA256 -LiteralPath 'D:/projectAAA/富贵山庄/围栏工程/转施工版前甲乙双方确认清单.md'
```

Expected: 功能性合同差异仅为V0.9；规格/计划为已批准文档；V0.8及两个源文件哈希匹配Global Constraints；工作树干净，无空白错误。

- [ ] **Step 2: 执行不少于80项命名静态门禁**

门禁脚本逐项输出`PASS/FAIL`并覆盖：

- Git分支、HEAD、工作树和差异范围；
- V0.8、两个源文件、四个PDF哈希；
- 金额、大写金额、付款闭合、发票、A/B、质量保证金和保修；
- 图纸链接、版本、状态、哈希和非施工版边界；
- V0.8全部结构安全、基础、地下水、验收和计价门禁；
- Q355E构件范围、−45℃复核及M1/M2/BL1低温资料；
- C30/F200/引气/水胶比；
- 土壤四项检测、硫酸盐处理和地面线防护；
- 镀锌85/70、浸塑250及性能关闭；
- 温差节点、25年目标、15～20年维护；
- 净差固定含税签证、同步核减及各付款节点；
- 附件2耐久表、附件3四阶段资料；
- 16条正文、3个附件、Markdown表格、UTF-8和尾随空格。

Expected: `PASS_COUNT`不少于80，`FAIL_COUNT=0`。

- [ ] **Step 3: 执行图纸回归测试**

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest discover -s tests -v
```

Expected: 6/6通过，输出`OK`。

- [ ] **Step 4: 对照规格逐条复核**

逐节核对`docs/superpowers/specs/2026-07-15-fence-contract-v09-durability-design.md`第3至10节，报告中列出每节对应的V0.9条款和验证编号。不得仅以测试通过代替规格复核。

- [ ] **Step 5: 进行合同整体验收审查**

审查至少覆盖：技术指标是否互相冲突、预付款是否出现循环条件、耐久升级是否重复计价、Q355E是否被写成无条件适用、25年是否被误写成保修、维护义务是否转移乙方质量责任、填写栏是否有明确关闭节点。

发现Critical或Important必须回到对应任务修复、提交并重跑全部门禁；Minor应在签署前清理。

- [ ] **Step 6: 写入最终验证报告**

使用`apply_patch`创建`D:/projectAAA/富贵山庄/.superpowers/sdd/v09-final-verification-report.md`，记录：

- 最终分支、HEAD和提交列表；
- 80项以上门禁完整命令、编号和结果；
- 6项unittest完整结果；
- V0.9 SHA256和行数；
- V0.8、源文件、确认清单、PDF哈希；
- 规格逐条映射；
- 审查分级和剩余关注。

- [ ] **Step 7: 最终工作树检查**

```powershell
git status --short --branch
git log --oneline --decorate 13758a3..HEAD
```

Expected: `contract-v09`工作树干净，提交历史包含规格/计划和Tasks 1—5的合同提交，无未提交合同改动。

## 完成条件

只有同时满足以下条件才可声明V0.9完成：

1. V0.9合同存在且V0.8及全部受保护文件未修改；
2. 设计规格第3至10节全部映射到合同条款；
3. 不少于80项静态门禁全部通过；
4. 6项图纸回归测试全部通过；
5. 独立整体验收无Critical和Important，Minor已清理；
6. 最终工作树干净并记录V0.9 SHA256、行数和HEAD。
