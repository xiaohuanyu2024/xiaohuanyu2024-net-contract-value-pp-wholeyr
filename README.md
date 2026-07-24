# 2026年人均净执行合同额 Streamlit 工具

规则版本：`v7_新签零比例审计口径`

## 功能

- 上传一个 `.xlsx` 文件，文件内必须包含 `input_实施进度表`、`input_26年新签项目`、`input_人员关系表` 三张工作表。
- 归并项目、计算公司及六大业务单元的人均净执行合同额。
- 下载带 `input / calculation / output` 三层、公式和颜色标识的审计工作簿。
- 导出前强制校验工作表、关键公式和三项汇总控制；校验失败不提供下载。

## 固定口径

- 合同额基数：实施表中标/合同金额 → 新签收入合同金额 → 实施表预估项目金额。
- 存在新签记录时，外委比例始终采用新签表；新签比例为 0 或空即按 0% 采信，不回退实施表比例。
- `25338` 的新签展开项目按收入合同金额加权合并上报比例。
- 六大业务单元：华东、华中、华北、东北、西部、直属；联合项目归入第一个出现的核心业务单元。

完整口径见：`02_方法与规则/01_现行规则/人均净执行合同额计算规则_v2_新签零比例审计.md`。

## 本地运行

```bash
python -m pip install -r requirements.txt
streamlit run app.py
```

## GitHub 与 Streamlit Community Cloud

1. 将本目录的 `app.py`、`calculation.py`、`requirements.txt`、`.gitignore`、`README.md` 和 `tests/` 提交到 GitHub 仓库根目录。
2. 在 Streamlit Community Cloud 选择该仓库、`main` 分支和 `app.py`。
3. 部署后先上传与 `26年人均净合同额表_v7_新签零比例审计版.xlsx` 相同的三张输入表，核对公司金额、人数、项目数和松原项目的 0% 外委结果。

不应提交真实项目数据、下载结果或密钥；`.gitignore` 已排除这些文件。
