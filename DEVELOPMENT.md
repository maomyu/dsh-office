# 构建与测试

用 Node.js 安装锁定的构建依赖，再执行 `npm run build` 和 `npm run check`。在安装了 DeepSeek Harness SDK 的开发环境执行 `npm test`。宿主测试会实际导入 `package.json` 中的 DSH peer，请使兼容版本的 `@deepseek-ai/cordis`、`@deepseek-ai/dsh-tools`、`@deepseek-ai/dsh-sandbox` 可通过 Node.js 模块解析找到。桌面插件从宿主取得这些模块。

源代码仓库中的测试成绩表使用示例编号作为姓名，以相同的工作簿结构测试公式、编辑和撤销。GitHub Release 的安装包与社区目录的 SHA-256 一致。
