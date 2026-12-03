从语法层面看，Pandoc 默认输出的 HTML 是良构的 XML，`System.Xml.XmlDocument` 或 `XDocument` 理论上可以加载。

### 关键前提：默认的 HTML5 输出是“Polyglot”标记
### 实际使用建议

虽然默认输出设计上就是兼容 XML 的，但为了确保 System.Xml 解析顺利，建议：

1. **使用 `-s` 生成完整文档**：不加 `-s` 时 Pandoc 输出的是片段，可能缺少 XML 声明或根元素，直接喂给 System.Xml 可能报错。加上 `-s` 会生成包含 `<html>` 根节点的完整文档。
2. **优先用 `XmlDocument.Load` 而非 `LoadXml`**：如果从文件加载，直接 `Load` 路径即可；如果从字符串加载，注意确认字符串以 `<?xml` 或 `<html` 开头，避免空白字符干扰。

