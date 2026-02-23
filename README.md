# README
## 项目内容
这是一个基于网页渲染 + 启发式文本解析的简历/教师
信息抽取工具。核心脚本为main.py，功能包括：
- 读取含个人主页URL 的输入表格；
- 使用 Playwright 渲染网页（可用系统
Chrome或Playwright自带的浏览器）并导出渲染
后的HTML、截图与正文文本；
- 使用BeautifulSoup + 正则和启发式规则抽取
姓名、邮箱、职称、学院、教育背景、学位段（本科
/硕士/博士/博士后）、工作履历（并按单位拆分）、
论文、获奖等信息； 
- 将结构化结果追加写入Excel（profile.xlsx），
并在失败时有回退记录。

## 项目输入/输出
### 输入
- chem_faculty_202306.xlsx
  - 期望包含一列homepage（或脚本会尝试从其他列推断出URL），
  也建议包含“姓名”或“name”列用于日志/标签。
### 输出
- profile.xlsx：最终结果（会以追加方式写入）。
列示例（按当前实现）：
  - 姓名，homepage，学院，性别，职称，
  职务，电子邮箱，籍贯，教育背景（原文）
  - 本科（今次拆分后为若干字段）：本科开始时间，
  本科结束时间，本科学校，本科专业（若无则为
  None）
  - 学位段原文：本科, 硕士, 博士, 博士后
  （启发式段落，可能为None）
  - 工作履历（原文）：工作履历
  - 拆分后的工作单位：工作单位1，工作单位2，...
  - 发表论文，获得奖项，以及其它辅助字段或
  失败信息
- 调试/中间文件：
  - rendered.html：Playwright 渲染后的
  页面 HTML
  - debug.png：页面截图（full_page）
  - content.txt：抽取并规范化后的正文文本
- 失败回退：
  - 若写Excel出错，会写入_failures.csv
  （或profile_failures.csv）以保留信息。
  - 若页面打开失败，也会把失败行以单独条目
  追加到输出。

## main.py编程逻辑
- extract_main_text(html)：从HTML中
挑正文的启发式逻辑。
- sectionize_by_headings(text)：用“标题：”
格式把文本切分成段落（便于按段提取教育/工作）。
- pick_section_text(sections, keys)：
按候选标题精准/模糊查找段落。
- extract_degree_sections(education_text)：
将教育原文按学位关键词分段（本科/硕士/博士/博士后）。
- parse_bachelor(bachelor_text)：
启发式解析本科条目，提取开始/结束年、学校、
专业；返回空值时返回空字符串，主流程会把
空字符串转换为None。
- split_work_units(work_text)：
把工作履历分成若干“单位”片段。
- sanitize_df_for_excel/_remove_illegal_xml_chars：
处理openpyxl写Excel的非法XML字符问题。

## 项目使用方法（安装、运行、配置与调试）
- 创建虚拟环境并激活
```
python3 -m venv .venv
source .venv/bin/activate
```
- 安装依赖
```
pip install -r requirements.txt
```
- 运行脚本
```
python main.py
```
