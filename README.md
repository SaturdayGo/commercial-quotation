# commercial-quotation

> **一句话看懂这个 Skill 是干嘛用的：**  
> 当你手里只有一份粗糙的货代报关发票草稿（如 WPS `DISPIMG` 嵌入式图片 Excel、中英混杂的 `Commercial Invoice` 模板）或聊天记录里的零散报价信息时，直接丢给 AI —— 自动完成**WPS 图片无损提取与裁剪 → 币种冲突与“对/只”计价口径排雷 → 报关废字段清洗 → 单页 A4 商业级 PDF 报价单渲染与视觉自检**，一键输出可直接发给海外客户的正式商业报价单。

---

## 一、为什么需要这个 Skill？（传统报关草稿 vs 本 Skill 产出）

外贸业务日常常直接拿货代报关单模板改价格发给客户，极易出现拉低专业度甚至引发账目争议的硬伤；本 Skill 通过 **6 道商业门禁** 一次性解决：

| 高频痛点 | 原始 PI / 报关模板常见问题 | `commercial-quotation` 的标准化处理 |
| :--- | :--- | :--- |
| **币种混用冲突** | 单价列写 `USD`、总价列改成了 `AUD`、底部总计行又残留 `USD` | 自动扫描全表币种与税项（如 `AU GST`），触发 `CURRENCY CONFLICT` 告警并统一为单一明确币种，交付时主动向你汇报核对 |
| **“只”与“对”算术打架** | `Qty = 2`（左右各一只），`Unit = 459`，`Total = 459`，老外一看像算错账 | 自动识别按套/对计价模式，规范呈现为 `1 Pair (2 pcs · 1 Carton)` × `A$459.00 / pair` = `A$459.00`，账目 100% 自洽 |
| **中英混杂与空白烂尾行** | 顶着 `Commercial Invoice 商业发票`、`美国联邦专线发票` 和 5 行空白收件人栏位发给客户 | 彻底剥离中文报关模板残留与空白栏位，重构为纯英文 `QUOTATION` 商业布局，未填地址改为礼貌的下单确认提示 |
| **WPS 图片导出即破图** | 使用 WPS 专属 `=_xlfn.DISPIMG(...)` 函数，客户用 Excel / Numbers 打开直接报错 | 直接解析 `xl/cellimages.xml` 底层关系表提取原图，自动去除白边与阴影并等比压缩，PDF 清晰且体积控制在 ~1 MB |
| **排版拥挤或跨页断尾** | 2 个产品的报价单打印变成 2 页，或底部签章被截断 | Headless Chrome 精准 A4 渲染（深海蓝商务视觉 + 等宽对齐数字 + 独立包装/财务双卡片），渲染后强制转 PNG 视觉自检 |
| **公章与隐私防泄露** | 把公司红章和个人手机号硬编码在公开代码库里 | 真实公司信息与透明公章统一隔离在 `.gitignore` 的 `local_assets/` 目录，代码开源同步到 GitHub 零隐私风险 |

---

## 二、工作流架构

```text
输入（粗糙 Excel PI/CI 草稿 或 聊天报价信息）
  │
  ├─► Stage 1: scripts/parse_draft_pi.py
  │     ├── 解析 WPS DISPIMG / 标准图片，去白边阴影并压缩为高清 JPG
  │     ├── 提取产品、材质、HS 编码、箱规重量体积、运费、税费与交期
  │     └── 运行商业门禁自检（币种冲突 / 数量×单价≠总价 / 缺失地址）
  │
  ├─► Stage 2: 商业口径确认与 JSON 校准
  │     └── 统一币种、补齐车型/有效期/条款、确认计价单位（Pair / Set）
  │
  ├─► Stage 3: scripts/render_quotation.py
  │     ├── 自动合并本地 local_assets/company_profile.json 与透明公章
  │     └── 调用 Headless Chrome 输出单页 A4 印刷级 PDF + 自检预览图
  │
  └─► Stage 4: 视觉验收门禁
        └── 核查零截断、零孤字换行、印章不遮挡标题、金额算术核对后交付
```

---

## 三、快速上手

### 1. 安装依赖

```bash
pip3 install openpyxl pillow pymupdf
```
*(需要本机安装 Google Chrome 或 Chromium，用于 Headless A4 PDF 渲染。)*

### 2. 配置本地公司信息与公章（仅本机保存，不入库）

在 Skill 目录下创建 `local_assets/`（已在 `.gitignore` 中排除）：

- `local_assets/company_profile.json`：公司名称、简称徽标、英文地址、联系人、国际格式电话/WhatsApp
- `local_assets/company_stamp.png`：透明背景公司红章（可选）

### 3. CLI 运行示例

```bash
# Step 1: 解析原始 Excel PI/CI 草稿并输出审计告警
python3 scripts/parse_draft_pi.py "/path/to/PI_draft.xlsx" \
  --out-json "/tmp/quote.json" \
  --media-dir "/tmp/quote_media"

# Step 2: 生成正式 A4 商业报价单 PDF + 第 1 页视觉验收图
python3 scripts/render_quotation.py "/tmp/quote.json" \
  --out-pdf "/path/to/Quotation_Client.pdf" \
  --verify-png "/tmp/quote_verify.png"
```

也可以直接用内置脱敏样例测试渲染效果：

```bash
python3 scripts/render_quotation.py examples/sample_quotation.json \
  --out-pdf /tmp/demo_quotation.pdf \
  --no-stamp
```

---

## 四、日常怎么一句话调用？

- **直接改造现成 Excel 草稿**：
  > 用 `commercial-quotation` 把这份文件变成正式的英文商业报价单 PDF：`/path/to/PI for xxx.xlsx`
- **直接口述/粘贴询盘信息出报价**：
  > 帮我给澳洲客户 John 出一份正式报价单 PDF：LC200 尾灯 1 对 A$320，DDP 运费 A$110，加 10% AU GST，发货 2 天内，预计 30–45 工作日到达。

---

## 五、目录结构

```text
commercial-quotation/
├── SKILL.md                      # AI Agent 执行规范与 6 道商业门禁
├── README.md                     # 使用文档
├── .gitignore                    # 屏蔽 local_assets/（公章/私密信息）与临时输出
├── scripts/
│   ├── parse_draft_pi.py         # Excel / WPS DISPIMG 解析器与审计排雷脚本
│   └── render_quotation.py       # A4 商业报价单 PDF 渲染引擎
├── examples/
│   └── sample_quotation.json     # 脱敏示例 JSON
└── local_assets/                 # (本地私有，不提交 Git) 公司资料与透明公章
    ├── company_profile.json
    └── company_stamp.png
```
