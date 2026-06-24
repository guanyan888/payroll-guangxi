# 广西工资合并工具 · 网页版

4 表输入 → 自动合并算工资 → 一键下载 Excel

## 这是什么

`payroll-guangxi` 的网页版，**纯前端**实现：

- 员工用浏览器上传 4 个 Excel
- JavaScript 在浏览器里读 Excel + 计算 + 生成结果
- 一键下载完整工资表（带公式 + 4 色 + 分组）

## 跟原 skill 的关系

- **逻辑跟 Python skill 一致**（v1.2 版本）
- **数据完全本地处理**（不上传服务器）
- **员工编号化**（不接触姓名/身份证/卡号）

## 本地测试

```bash
cd /Users/gy/hermes-workspace/payroll-guangxi-web
python3 -m http.server 8000
# 浏览器打开 http://localhost:8000
```

## 部署

**Cloudflare Pages**：
1. 推代码到 GitHub
2. Cloudflare Pages 连 GitHub
3. 自动部署，网址类似 `xxx.pages.dev`

## 文件

- `index.html` - 上传页面
- `style.css` - 样式
- `app.js` - JavaScript 核心逻辑（读 Excel + 计算 + 输出）
- `README.md` - 本文件

## 触发条件

员工使用：浏览器打开网址 → 上传 4 个 Excel → 点"生成工资表" → 下载

## 维护

- 修改计算逻辑 → 改 `app.js` 的 `CONFIG` 对象
- 修改列名 → 改 `CONFIG.outputColumns` 和 4 个表的列名配置
- 修改颜色 → 改 `CONFIG.colors`
- 修改分组 → 改 `CONFIG.groups`

## 版本

v1.0 - 2026-06-25 - 初版（与 Python skill v1.2 对齐）