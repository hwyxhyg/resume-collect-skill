# 📥 Resume Downloader

> **一键批量下载 Excel 表格中的简历文件**  
> 自动识别、智能重命名、告别手动下载的繁琐

## 💡 这是什么？

Resume Downloader 是一个 [Claude Code](https://claude.ai/code) skill，专为 HR、招聘人员、教务老师等需要批量处理简历的人群设计。

**核心功能**：自动从 Excel 招聘表格中识别简历链接，批量下载并按照应聘者姓名重命名文件。

## 🎯 适用场景

- ✅ **招聘场景**：处理求职者投递的简历表格
- ✅ **学生管理**：下载学生实习/实践报名表中的简历
- ✅ **活动报名**：收集活动参与者提交的个人简历
- ✅ **评审工作**：批量获取评审材料中的简历文件

**无需**手动复制链接、逐个下载、重命名文件——一句话搞定全部流程。

## ⚡ 快速开始

### 前置要求

- 安装 [Claude Code](https://claude.ai/code)（CLI、桌面应用或 IDE 插件）
- Windows 系统（需要 Excel COM 支持）

### 安装

1. 下载本仓库到 Claude Code 的 skills 目录：

```bash
# Windows
cd %USERPROFILE%\.claude\skills
git clone https://github.com/YOUR_USERNAME/resume-downloader.git

# 或者手动下载并解压到该目录
```

2. 重启 Claude Code 或重新加载 skills

### 使用方法

在 Claude Code 中直接对话：

```
下载这个表格里的简历：D:\招聘\应聘者信息.xlsx
```

或者手动调用 skill：

```
/resume-downloader D:\招聘\应聘者信息.xlsx
```

**就是这么简单！** ✨

## 📋 功能特性

### 🤖 智能识别

- 自动识别 Excel 中的"姓名"列（支持：姓名、name、学生、Name 等）
- 自动识别"简历链接"列（支持：简历、链接、url、附件、resume、cv 等）
- 无需手动指定列位置，开箱即用

### 📝 智能重命名

- 按照"姓名.pdf"或"姓名.docx"格式保存
- 自动处理重名：张三.pdf、张三_2.pdf、张三_3.pdf
- 保留原始文件格式（PDF、DOCX、DOC）

### 📊 实时反馈

- 显示下载进度和文件大小
- 成功/失败统计
- 错误时继续处理其他文件，不会中断整个流程

### 🛡️ 稳定可靠

- 自动识别文件扩展名
- 超时保护（60秒）
- 防止请求过快的限流机制
- 完善的错误处理

## 📖 使用示例

### 示例 1：基本使用

**Excel 表格结构**：
| 序号 | 姓名 | 联系方式 | 简历链接 |
|------|------|---------|---------|
| 1 | 张三 | 138... | https://example.com/resume1.pdf |
| 2 | 李四 | 139... | https://example.com/resume2.docx |

**使用命令**：
```
/resume-downloader D:\招聘\应聘者.xlsx
```

**结果**：
```
✓ 张三.pdf (245 KB)
✓ 李四.docx (36 KB)

下载完成！
成功: 2 个
```

### 示例 2：指定输出目录

```
/resume-downloader D:\招聘\应聘者.xlsx --output D:\简历文件夹
```

### 示例 3：手动指定列名

如果自动识别失败，可以手动指定：

```
/resume-downloader D:\招聘\应聘者.xlsx --name-column "申请人姓名" --url-column "个人简历"
```

## 🔧 高级用法

### 参数说明

| 参数 | 说明 | 必需 | 默认值 |
|------|------|------|--------|
| `excel_path` | Excel 文件路径 | ✅ 是 | - |
| `--output` | 保存目录 | ❌ 否 | Excel 所在目录 |
| `--name-column` | 姓名列的列名 | ❌ 否 | 自动识别 |
| `--url-column` | 链接列的列名 | ❌ 否 | 自动识别 |

### 支持的表格格式

- ✅ `.xlsx`（Excel 2007+）
- ✅ `.xls`（Excel 97-2003）

### 支持的简历格式

- ✅ `.pdf`
- ✅ `.docx`
- ✅ `.doc`

## ❓ 常见问题

### Q: 为什么无法识别姓名或链接列？

**A:** Skill 会自动查找包含关键词的列（姓名、name、简历、链接等）。如果你的列名比较特殊（如"申请人"、"附件"），可以使用 `--name-column` 和 `--url-column` 参数手动指定。

### Q: 下载失败怎么办？

**A:** Skill 会显示具体的错误信息。常见原因：
- 链接已过期或失效
- 网络连接问题
- 文件服务器访问限制

失败的文件不会影响其他文件的下载。

### Q: 支持 Mac 或 Linux 吗？

**A:** 当前版本依赖 Windows 的 Excel COM 对象，暂不支持 Mac/Linux。未来可能会添加跨平台支持（使用 Python pandas）。

### Q: 可以处理多个 Excel 文件吗？

**A:** 可以多次调用 skill 处理不同的表格，或者在对话中说"批量处理这些表格"，Claude 会自动循环处理。

## 🤝 贡献

欢迎贡献代码、报告 bug 或提出新功能建议！

1. Fork 本仓库
2. 创建你的功能分支 (`git checkout -b feature/AmazingFeature`)
3. 提交你的更改 (`git commit -m 'Add some AmazingFeature'`)
4. 推送到分支 (`git push origin feature/AmazingFeature`)
5. 开启一个 Pull Request

## 📄 开源协议

本项目采用 MIT 协议开源 - 查看 [LICENSE](LICENSE) 文件了解详情。

## 🙏 致谢

- 感谢 [Claude Code](https://claude.ai/code) 提供的强大 AI 辅助开发能力
- 感谢所有使用和贡献本项目的开发者

## 📮 联系方式

- 作者: 小黑
- Issue：[GitHub Issues](https://github.com/YOUR_USERNAME/resume-downloader/issues)

---

**如果这个工具帮到了你，请给个 ⭐️ Star 支持一下！**
