项目：综测表解析与模板写回脚本（精简）

快速安装（PowerShell）

```powershell
python -m pip install pandas openpyxl "numpy<2"
```

文件

- `summary_generator.py`：主脚本（原 `1.py` 已重命名，入口为 `main()`）。
- `requirements.txt`：可选，供参考。
- 两个示例 xlsx（张三的表1 / 表2）用于本地验证。

文件要求与运行（最小契约）

- 输入：一个源文件（表1）和一个模板文件（表2），均为 xlsx，且放在同一目录。脚本会在当前目录智能搜索包含“表1/表2”的 xlsx（忽略以 "~$" 开头的临时文件）。
- 源文件必须包含 `Sheet1` 和 `Sheet2`（`Sheet1` 包含学生信息与活动行，`Sheet2` 包含评分规则/系数）。
- 输出：把汇总结果写回模板 xlsx 的第5行（如果模板被占用，会保存为带时间戳的备份文件）；默认不生成 CSV（可按需恢复）。
- 运行：在脚本所在目录执行（PowerShell）：

```powershell
Set-Location -Path 'D:\Users\s7073\Desktop\睿信书院2024-2025-2综测材料说明(23级)(1)\submission_repo'
python .\summary_generator.py
```

功能说明（契约 / 输入输出 / 行为）

- 输入数据形状与定位规则：
	- `Sheet1`：无表头读取（pandas header=None），脚本假定第3行（index=2）包含学生信息：年级 (col 2)、班级 (col 4)、专业 (col 7)、姓名 (col 10)、学号 (col 13)。
	- `Sheet2`：包含“系数/评分规则”两列，用于将排名/等级映射为系数。

- 类别解析与优先列（要点）：
	- B1/B2：识别实践/创新赛事行并计算分数。B2 在缺失日期时会在整行文本中搜索 YYYY 年/月/日 或 YYYY-MM 并回填。B2 的得分使用 level_to_score × rank_coeff × 参与系数。
	- C1（社会组织/职务）：
		- 名称取第3列，职务优先读取同一行的 I 列（index=8）；如为空会回退在表中按姓名或前几行查找。脚本还会从 F/G/H 合并区域（index 5/6/7）中匹配关键字（如 部长团/书记处/主席团/优秀干事/班长/团支书/其他班团委员/层长），并把规范职务（部长/主席/优秀干事/班长/班委/层长）直接追加到组织名称后。
	- C2：实践类，若证明字段为空则在整行中寻找证明关键词。
	- C3（文体/文艺类）：
		- 参与分优先读取 F 列（index=5）作为 Participation_Score；
		- 证明字段优先读取 L 列（index=11）；若 L 列为空则在整行中搜索证明关键词；
		- 若单项 Score 缺失或为 0，则使用 Participation_Score + Award_Score 作为回退分。
	- C4（志愿服务）：优先从 H/I 列（index 7/8）读取小时数，若无法解析则使用 score*2 估算小时数；最终以整数小时写回。

- 证据/证明识别规则：
	- 视包含关键词（证明、证书、扫描件、有电子证明、纸质证明）为“有证明”，对于 C3 专门显示为“有证明”。

- 得分与上限：
	- 各子项汇总后按固定上限裁剪：B1≤40、B2≤100、C1≤40、C2≤20、C3≤30、C4≤10；B总 = min(B1+B2,100)，C总 = min(C1+C2+C3+C4,100)。

- 模板写回行为：
	- 读取模板的第3行作为列标题（pandas.read_excel(header=2 对应 Excel 第3行），建立列名->Excel列的映射；优先使用位置索引（例如 E/M/V 的固定列索引）写回；若写回失败会打印必要的警告并跳过对应列；
	- 写入目标行为 Excel 的第5行（1-based）；若保存时报 PermissionError（模板被打开），会另存为带时间戳的文件并写入该备份。

错误和边界情况（简要）
- 未找到源/模板文件：脚本会报错并退出，请确认文件名或放在同一目录下。脚本在搜索时会优先匹配包含“综合/测评/汇总/成绩”等关键词并支持包含年份的候选名。
- 模板列名不匹配：脚本会尝试基于列名的规范化匹配（去空格、小写匹配）；若仍然找不到，会打印 [WARN] 并跳过该列的写入。
- 数据格式异常（例如日期/数字解析失败）：脚本包含多重回退（文本搜索、Excel序列号解析、score 回退），但极端异常仍可能导致部分字段写入“日期未提供”或 0 分。

验证步骤（推荐）
1. 关闭所有 Excel。2. 进入 `submission_repo`：
```powershell
Set-Location -Path 'D:\Users\s7073\Desktop\睿信书院2024-2025-2综测材料说明(23级)(1)\submission_repo'
```
3. 安装依赖并运行脚本：
```powershell
python -m pip install pandas openpyxl "numpy<2"
python .\summary_generator.py
```
4. 打开示例模板（张三的表2）查看第5行是否写入期望的值（姓名/学号/年级、B/M/V等列）。

如何贡献或调整规则
- 若需调整评分规则、奖项规范化、或列映射关键词，请在 `summary_generator.py` 中查看并修改对应函数：`level_to_score`、`rank_to_coeff` 的读取（Sheet2 解析）、`normalize_award()`、以及 `find_template_col()` 的关键词列表。

