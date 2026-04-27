# 技能工具箱 (Skills Definition)

### 1. 模板检索 (template_retriever)
- **描述**: 当用户输入想要生成的报告类型时调用。从报告模板中检索对应的 Word 模板路径信息。
- **报告模板**: 
  - 位于 `templates/` 目录
- **输入参数**:
  - `report_type`: (string) "周报", "月报" 或 "会议纪要"。
- **输出结果**: 
  - `folder_full_id`: 模板存储库 ID。
  - `path`: 模板相对路径。

### 2. Word 模板解析与生成 (word_document_generator)
- **描述**: 将结构化 JSON 数据填充到模板文档中，生成报告并返回下载链接。
- **输入参数**:
  - `folder_full_id`: 模板库 ID。
  - `path`: 模板路径。
  - `text`: (object) 需要填充的键值对数据。
- **输出结果**: 
  - `download_url`: 生成的文档下载链接。
  - `success`: 布尔值。