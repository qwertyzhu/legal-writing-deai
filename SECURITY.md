# 安全与隐私说明（Security Policy）

## 案件保密红线

- **严禁**在公开 Issue、Pull Request、Discussion 或测试样例中提交真实当事人的姓名、身份证号、手机号、银行账号、真实案号、涉密合同或未脱敏案卷材料。
- 本仓库所有本地脚本（`verify_deai.py`、`docx_track_changes.py`）均纯本机运行，不发起任何网络请求。
- 将待改稿件交给在线大模型前，建议先使用本地脱敏工具（如 [legal-redactor](https://github.com/qwertyzhu/legal-redactor)）进行前置去标识；本 Skill 与校验脚本会原样保护脱敏占位符以便本地还原。

## 报告安全问题

如发现脚本存在路径穿越、XML 实体注入（XXE）或意外泄露敏感数据的安全问题，请通过 GitHub Security Advisories 私密报告，不要直接公开发布利用细节。
