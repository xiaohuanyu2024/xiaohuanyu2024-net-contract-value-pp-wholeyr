from __future__ import annotations

from pathlib import Path

import streamlit as st

from calculation import calculate_workbook, output_excel


st.set_page_config(page_title="2026年人均净执行合同额", page_icon="N", layout="wide")

st.title("2026年人均净执行合同额")
st.caption("上传一份含三张 input 工作表的 Excel，生成公司及六大业务单元的人均净执行合同额。")

with st.expander("输入要求与计算规则", expanded=True):
    st.markdown(
        """
        **上传文件必须包含以下三张工作表：**

        - `input_实施进度表`
        - `input_26年新签项目`
        - `input_人员关系表`

        字段可以调整列位置，但字段名称需保留。项目按 `项目编号` 合并；不再需要上传外委更新金额表。

        **核心口径：**

        - 仅统计华东事业部、华中业务部、华北业务部、东北业务部、西部业务部、直属业务部。联合项目全额归入其中第一个出现的业务单元；仅归属其他团队的项目不计入结果。
        - 项目同时存在于两张项目表时，日期、归属、人员、服务采购金额等信息优先取新签项目；合同金额基数优先级为：实施进度表中标金额、26年新签项目收入合同金额、实施进度表预估项目金额。
        - 新签项目缺少执行开始日期或验收日期时，不进入净合同额计算；仅保留在异常检查表中。
        - 服务采购金额优先取新签项目的服务采购上报金额；该金额为空或为 0 时，回退为实施进度表服务采购比例乘以净额取数基数；均无时按 0 处理。项目 `25338` 的多条新签记录会合并服务采购金额。
        - 26 年净执行合同额 = （净额取数基数 - 最终采信服务采购金额）x max(0, 26/12/31预计进度 - 26/1/1进度)。
        - 有效执行人数采用关系表的 `人员3/所属区域3`；也兼容 `人员/所属区域` 字段。
        """
    )

uploaded = st.file_uploader(
    "上传 Excel 输入文件",
    type=["xlsx", "xls"],
    help="文件仅在当前运行会话内处理，不会由本应用长期保存。",
)

if uploaded is not None:
    if st.button("开始计算", type="primary"):
        try:
            with st.spinner("正在合并项目、计算净执行合同额并生成结果..."):
                result = calculate_workbook(uploaded.getvalue())
            st.session_state["result"] = result
            st.session_state["file_name"] = uploaded.name
        except Exception as error:
            st.error(str(error))

result = st.session_state.get("result")
if result is not None:
    summary = result.summary
    cards = st.columns(4)
    cards[0].metric("公司26年净执行合同额", f"{summary['公司26年净执行合同额']:,.2f} 元")
    cards[1].metric("有效执行人数", f"{int(summary['有效执行人数'])} 人")
    cards[2].metric("公司人均净执行合同额", f"{summary['公司人均净执行合同额']:,.2f} 元/人")
    cards[3].metric("纳入口径项目数", f"{int(summary['项目数'])} 个")

    st.subheader("业务单元层面")
    display_columns = ["部门", "26年净执行合同额", "有效执行人数", "人均净执行合同额", "项目数"]
    display = result.departments.reindex(columns=display_columns)
    st.dataframe(
        display.style.format(
            {"26年净执行合同额": "{:,.2f}", "人均净执行合同额": "{:,.2f}"}
        ),
        use_container_width=True,
        hide_index=True,
    )

    left, right = st.columns(2)
    left.metric("合并后的项目编号", f"{len(result.merged)} 个")
    right.metric("异常检查记录", f"{len(result.exceptions)} 条")

    if not result.exceptions.empty:
        with st.expander("查看异常检查"):
            st.dataframe(result.exceptions, use_container_width=True, hide_index=True)

    base_name = Path(st.session_state.get("file_name", "结果.xlsx")).stem
    st.download_button(
        "下载结果 Excel",
        data=output_excel(result),
        file_name=f"26年人均净合同额表_{base_name}_计算结果.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
