# Word Hello World 加载项项目说明

## 项目信息

- **路径**: `D:\ClaudeCodeProject\OfficeWordAddin`
- **类型**: Word 任务窗格加载项
- **功能**: 在文档开头插入 "Hello World"

## 项目结构

```
OfficeWordAddin/
├── taskpane.html           ← 核心页面（已修复兼容性）
├── manifest.xml            ← 共享文件夹使用的清单（指向 localhost:5001）
├── manifest-localhost.xml  ← 手动上载使用的清单（指向 localhost:5001）
├── server.js               ← 本地 HTTPS 服务器（端口 5001，禁用缓存）
├── localhost.crt/key       ← SSL 证书
├── assets/                 ← 图标
└── package.json            ← 占位文件
```

## 启动方式

### 1. 启动开发服务器
```bash
cd D:\ClaudeCodeProject\OfficeWordAddin
node server.js
```
看到 `Word Add-in: https://localhost:5001` 表示启动成功。

### 2. Word 中加载加载项
使用**共享文件夹**方式（不是"上载我的加载项"）：
- Word → 文件 → 选项 → 信任中心 → 受信任的加载项目录
- 添加共享路径 `\\127.0.0.1\OfficeWordAddin`（或你的机器名）
- 插入 → 我的加载项 → 共享文件夹 → 双击 Hello world

> **重要**: 共享文件夹方式读取的是 **`manifest.xml`**，不是 `manifest-localhost.xml`。

## 修复的问题

### 1. IE11 兼容性
原始代码使用箭头函数 `=>`，在旧版 Office（IE11 WebView）中会静默失败：
```javascript
// ❌ 原始（不兼容 IE11）
Office.onReady((info) => { ... });
Word.run((context) => { ... });

// ✅ 修复后
Office.onReady(function () { ... });
Word.run(function (context) { ... });
```

### 2. 缺少错误处理
原始代码没有 `.catch()`，API 调用失败时无任何提示。修复后添加了完整的错误处理和页面状态显示。

### 3. manifest 指向 GitHub
原始 `manifest.xml` 指向 `https://officedev.github.io/...`（GitHub 远程文件），改为指向 `https://localhost:5001`（本地开发服务器）。

## 当前端口分配

| 项目 | 端口 |
|---|---|
| Excel Hello World | 5000 |
| Word Hello World | 5001 |

## 修改代码后刷新

1. 保存 `taskpane.html`
2. Word 任务窗格右键 → **重新加载**

服务器已配置 `Cache-Control: no-store`，不需要手动清缓存。
