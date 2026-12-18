# ConfigTools

将 Excel 配置表导出为客户端和服务端的 JSON、MessagePack，以及 Unity 客户端的强类型 C# 绑定。运行工具需要 Node.js 20 或更高版本。

## 运行示例

仓库根目录的 [ConfigExamples.xlsx](ConfigExamples.xlsx) 包含两张工作表。`Base` 按行筛选导出端，`Normal` 按列筛选。两张表分别覆盖全部八种字段类型和 `c`、`s`、`sc` 三种端标记。

```sh
npm ci
npm run validate
npm run export:client -- --no-unity-sync
npm run export:server
npm test
```

生成的文件位于 `Client/json`、`Client/bytes`、`Client/generated`、`Server/json` 和 `Server/bytes`。校验不修改导出产物。使用 `node Tools/create-example-workbook.js` 可以重新生成示例工作簿，该命令会覆盖现有示例文件。

## Excel 协议

| 单元格 | 内容 |
| --- | --- |
| A1 / B1 | `Name` / 导出表名 |
| C1 / D1 | `Type` / `base` 或 `normal` |
| A2 / B2 | `Key` / 正整数键层数 |
| C2 / D2 | 可留空，默认必需。也可填 `Required` / Excel 布尔值。 |

- `base` 的 `Key` 固定为 1。第 3 行为 `KeyName / Target / ValueType / Value`，第 4 行开始填数据。输出是一个键值对象。
- `normal` 的第 4 行填端标记，第 5 行填字段名，第 6 行填字段类型，第 7 行开始填数据。最左侧的 `Key` 列形成嵌套主键。这些列必须标记为 `sc`，类型只允许 `int`、`long`、`string`。键字段也保留在记录内。
- `c` 只导出到客户端，`s` 只导出到服务端，`sc` 同时导出。客户端 C# 只包含客户端可见字段。校验会检查表里的所有字段。
- `Required=false` 的 `normal` 表可只保留字段定义，双端均输出空对象 `{}`。必需的 `normal` 和所有 `base` 表至少需要一条数据。

| 类型 | Excel 填写示例 | 导出规则 |
| --- | --- | --- |
| `int` | 数字 `42` | 有符号 32 位整数 |
| `long` | 文本 `9223372036854775807` | 有符号 64 位整数，以十进制字符串导出。超出 JavaScript 安全整数范围的值必须用文本。 |
| `float` | 数字 `1.25` | 有限数字，检查单精度范围 |
| `double` | 数字 `0.123456789012345` | 有限数字 |
| `string` | 文本 `Demo` | 非空文本 |
| `string?` | 留空或填写文本 | 空白输出 `null` |
| `bool` | Excel 布尔值 `TRUE` 或 `FALSE` | 布尔值 |
| `json` | 文本 `{mode:"auto", limits:[1,2],}` 或 `[1,2,]` | JSON5 对象或数组，序列化为结构化数据 |

例如，`ExampleNormal` 的 `Group / Id / Version` 是三列联合主键。两端都可以在 `["alpha"]["101"]["9223372036854775807"]` 找到同一行。客户端包含 `Scale` 和 `Note`，服务端包含 `Ratio`。

## 集成 Unity

运行 `npm run export:client -- --unity-root <Unity工程目录>` 可将客户端产物同步到 Unity。也可以设置 `MATCHINGGO_UNITY_ROOT`。`ExportClient.bat` 执行带 Unity 同步的客户端导出，`ExportServer.bat` 执行服务端导出。

- JSON 同步到 `Assets/_GameRes/Config/Editor/json`。
- MessagePack 同步到 `Assets/_GameRes/Config/Runtime/bytes`。
- C# 绑定同步到 `Assets/Scripts/Config/Generated`，依赖 Unity 宿主提供兼容的 `GameConfig` 运行时类型。

同步目录以本次导出结果为准。用示例工作簿试跑时传入 `--no-unity-sync`，可将产物留在工具仓库中。
