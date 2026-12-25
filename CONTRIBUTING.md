# 参与优化与协作指南（Contributing Guide）

欢迎各位暖通工程师、数据中心规划设计师及开发者共同优化 **数据中心暖通负荷与六大冷源 8760h 全耦合计算平台（V4）**！

## 🔒 底稿保护机制
- `main` 分支为仓库拥有者 `@LEONLAI0926` 维护的**权威底稿分支**，已开启分支保护；
- 任何人均**不可直接修改或推送到 `main` 分支**；
- 所有优化均需通过 **Fork → 新建分支 → 提交 Pull Request（PR）** 流程，通过自动化 CI 验算并经 `@LEONLAI0926` 审阅批准后方可合入。

## 🛠 提交优化的标准步骤

1. **Fork 本仓库**：点击本页面右上角的 **`Fork`**，复制一份到您自己的 GitHub 账号下；
2. **克隆并新建优化分支**：
   ```bash
   git clone https://github.com/<你的用户名>/dc-hvac-v4.git
   cd dc-hvac-v4
   git checkout -b feat/优化说明
   ```
3. **本地运行与验证**：
   ```bash
   pip install -r requirements.txt
   python backend/app.py
   # 浏览器访问 http://127.0.0.1:8760 验证计算与 Excel 导出
   ```
4. **提交并推送到您的 Fork**：
   ```bash
   git add .
   git commit -m "feat: 简述您的优化内容"
   git push origin feat/优化说明
   ```
5. **发起 Pull Request**：在 GitHub 上向 `LEONLAI0926/dc-hvac-v4` 的 `main` 分支提交 PR，按审图单模板填写工程依据与自测结果，等待审核合并即可。

## ⚠️ 安全与脱敏红线
- 严禁提交任何客户涉密项目名称、真实商务底价、账号密码或私钥文件；
- 新增设备 COP 曲线请按 `data/cop_library_v4.json` 的标准结构补充，并注明测试工况基准。
