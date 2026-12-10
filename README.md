# 医学生跨科室病历助手

**从零散问诊，到有依据的中文病历教学作业与A4 Word。**

`medical-student-casework` · 稳定版 `v1.0.0` · 维护者 [Emmamam](https://github.com/Emmamam)

面向医学生问诊练习和轮转作业：把症状、就诊经过、既往史、查体和检查结果整理为入院记录与首次病程记录，并围绕现有证据写出诊断依据、鉴别诊断、病情评估和诊疗计划。资料缺失时保留未知，不把模板示例或未询问内容写成患者事实。

这是给支持技能的AI助手使用的写作规则和配套资源；不自带模型，不是独立诊疗软件。所有示例完全虚构，结果是教学草稿，须由使用者及带教核对。

## 看看效果

[零散输入](examples/respiratory/input.md) → [完整文本](examples/respiratory/output.md) → [Word示例](examples/respiratory/output.docx)

![虚构病例完整作业包预览](examples/respiratory/preview.png)

示例A用一段发热、咳嗽、局部查体和CT资料，展示：

| 输入特点 | 本次演示的处理 |
| --- | --- |
| 问诊、查体和检验混在一起 | 按时间整理现病史，分别记录病史、体征和检查 |
| 发热、黄痰、右下肺实变 | 结合三类证据归纳社区获得性肺炎，保留病原未知 |
| 只做了部分查体 | 记录实测生命体征和右下肺湿啰音，其他不填正常 |
| 缺尿素氮等资料 | 不生成完整CURB-65评分 |
| 需要完整作业 | 分别撰写入院记录、首次病程记录，最后集中列缺项 |

另有[示例B](examples/missing-data/input.md)：面对侧别不清、仅转述“结石”、没有查体的输入，输出[分析片段](examples/missing-data/output.md)，保留腰痛待查，不补造输尿管部位或肾区叩击痛。

以上是本次按技能整理的示例，不是独立盲测、临床验证或诊断准确率报告。验证方法和实际结果见[验证记录](docs/VALIDATION.md)。

## 能帮助完成什么

- 根据资料识别主导专科，突出相关问诊、查体和诊断问题。
- 写入院记录、首次病程记录或完整作业包，也可仅列补充问诊清单或修改点评。
- 诊断依据结合病史、查体、辅助检查；鉴别说明支持点、不支持点或未知点及区分方法。
- 现病史自然叙述；保留独立病史栏目；常规缺项合并，详细缺项放附注。
- 更正侧别、大小、日期等信息时同步相关栏目，避免新旧事实矛盾。
- 按统一A4版式输出Word，保留书写与审核位置，不代签。

技能不能保证诊断正确、替代真实问诊和查体、生成缺失检查结果或绕过正式医疗文书审核。推荐和计划必须与已实施的检查治疗区分。

## 什么时候触发

明确输入 `$medical-student-casework`，或请求整理中文入院记录、首次病程记录、轮转病历及病历教学作业。一般医学问答不应自动扩展成完整病历。

```text
使用 $medical-student-casework。
科室：呼吸内科
作业类型：完整作业包
要求：入院记录、首次病程记录、诊断依据、鉴别诊断、
病情评估、诊疗计划和待补充信息，输出Word。
病例资料：粘贴已脱敏或虚构的问诊、查体和检查资料。
模板：无额外模板，使用通用栏目；不采用教学预设。
```

没有自己的模板也能用。公开包提供[通用栏目提纲](assets/admission-record-outline.md)；有权使用的学校或教师模板可另行提供。第三方原始模板不随仓库分发。

## 安装与运行

### 方法一：在 Codex 中直接安装

在支持技能安装器的 Codex 会话中发送：

```text
请使用 skill-installer 安装 GitHub 技能：仓库 Emmamam/medical-student-casework，技能目录路径是 .，安装名称 medical-student-casework。
```

安装完成后开启新会话，输入 `$medical-student-casework` 调用。安装器不可用时使用下面的手动方法。

### 方法二：下载 ZIP 手动安装（Windows）

1. 下载[最新版 ZIP](https://github.com/Emmamam/medical-student-casework/releases/latest)并解压。
2. 将解压出的文件放入 `%USERPROFILE%\.codex\skills\medical-student-casework\`。最终应是 `...\medical-student-casework\SKILL.md`，不要多套一层目录。
3. 开启新的 Codex 会话，输入 `$medical-student-casework`。

也可在仓库页面选择 **Code → Download ZIP**，但手动安装时要确认 `SKILL.md` 位于技能目录第一层。其他支持技能的客户端请按其自己的技能目录配置安装。安装技能不需要把 GitHub 凭据写入技能文件。

### 先看效果再安装

可先阅读上面的虚构病例[输入](examples/respiratory/input.md)、[整理结果](examples/respiratory/output.md)和[Word预览](examples/respiratory/preview.png)，也可直接下载示例Word。完整限制和验证范围见[验证记录](docs/VALIDATION.md)。

生成Word需要当前运行环境具备文档导出能力。随包的可选导出脚本需要Python 3.10或更新版本及 `python-docx`：

```shell
python -m pip install -r requirements.txt
python scripts/render_casework.py examples/respiratory/casework.json --docx local-output/demo.docx --markdown local-output/demo.md
python scripts/check_release.py
```

`render_casework.py`只把**已经整理好的文字JSON**排成Word或Markdown，不会把原始问诊自动推理成病历，也不调用模型。示例JSON与Word用于复核导出一致性。实际使用先由助手按技能完成临床整理，再用文档工具或脚本导出；脚本不负责渲染预览，需用可用的Word/LibreOffice等查看每页。

## 文件结构

```text
medical-student-casework/
├── SKILL.md                 核心规则与触发条件
├── VERSION                  版本号
├── README.md                介绍、安装、使用与效果
├── CHANGELOG.md             发布记录
├── assets/                  通用栏目提纲
├── references/              规范、模板、专科与排版参考
├── examples/                两组完全虚构的输入与输出
├── scripts/                 Word导出和静态发布检查
└── docs/                    隐私、授权状态和验证说明
```

## 写作规则与可配置内容

主要依据为国家卫生健康委官网公布的[《病历书写基本规范》](https://www.nhc.gov.cn/wjw/gfxwj/201002/79d42b9c8b3f47ee91000d31de116784.shtml)，[摘要](references/national-guideline.md)不替代规范原文或机构要求。教学作业不要求模拟真实病历的8小时/24小时完成时限，仍保持事实、内容、结构和医学语言要求。

A4纵向、四边2.5 cm、正文宋体五号和自动页码是项目约定，不宣称为国家规范逐项规定的参数。教师模板、专科重点、输出类型和字号可按任务明确调整。

默认严格区分阳性、明确阴性、未知和教学预设。普通未知可写“无特殊记载”，重要未知写“不详”；两者均不等同正常。个人史等教学预设仅在用户允许时调用并标识，不能用于诊断。公开示例不使用预设。

## 隐私与授权

示例独立虚构，不是将实际病例换名后的副本；未包含真实病例文档和第三方原始模板。详见[隐私说明](docs/PRIVACY.md)。

本包原创内容使用[MIT License](LICENSE)，版权声明为 2026 Emmamam；规范与引用材料归其来源方，见[来源与授权状态](docs/RIGHTS.md)。欢迎通过 GitHub Issues 提交错误、兼容性问题或改进建议；反馈时请勿粘贴真实可识别的病例资料。
