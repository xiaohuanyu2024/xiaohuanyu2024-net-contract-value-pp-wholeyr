from __future__ import annotations

import hashlib
from datetime import datetime

import streamlit as st

from calculation import (
    RULE_VERSION,
    build_input_workbook,
    calculate_workbook,
    output_excel,
    verify_output_workbook,
)


st.set_page_config(page_title="2026年人均净执行合同额", page_icon="📊", layout="wide")
st.title("2026年人均净执行合同额")
st.caption(f"规则版本：{RULE_VERSION}｜上传三张表后生成公司、部门结果和可审计 Excel。")

with st.expander("输入要求与关键审计规则", expanded=True):
    st.markdown(
        """
        - 请分别上传实施进度表、26年新签项目表、人员关系表；每份文件可只有一张工作表，也可使用对应的 `input_` 工作表名称。
        - 同编号项目先归并去重：日期、归属、人员和上报比例优先采信新签表；合同额基数优先级为实施表中标/合同金额、新签收入合同金额、实施表预估项目金额。
        - 有新签记录时，外委按新签上报比例计算；上报比例为空或为 0 时，按 0% 采信，不回退实施表比例。仅实施表独立项目使用实施表服务采购比例。
        - `25338` 的新签多行按收入合同金额加权归并上报比例后，与实施表单项目合并。
        - 导出前会强制检查工作表、公司/部门公式、项目明细公式和审计控制公式；任一检查失败不会提供下载。
        """
    )

left, middle, right = st.columns(3)
implementation_upload = left.file_uploader("1. 实施进度表", type=["xlsx"], key="implementation")
new_signed_upload = middle.file_uploader("2. 26年新签项目表", type=["xlsx"], key="new_signed")
people_upload = right.file_uploader("3. 人员关系表", type=["xlsx"], key="people")

uploads_ready = all([implementation_upload, new_signed_upload, people_upload])
if st.button("开始计算并执行审计", type="primary", disabled=not uploads_ready):
    try:
        with st.spinner("正在归并项目、生成公式并执行审计检查……"):
            input_bytes = build_input_workbook(
                implementation_upload.getvalue(),
                new_signed_upload.getvalue(),
                people_upload.getvalue(),
            )
            result = calculate_workbook(input_bytes)
            output_bytes = output_excel(result)
            export_audit = verify_output_workbook(output_bytes, result)
            source_hash = hashlib.sha256(
                implementation_upload.getvalue() + new_signed_upload.getvalue() + people_upload.getvalue()
            ).hexdigest()
        st.session_state["result"] = result
        st.session_state["output_bytes"] = output_bytes
        st.session_state["export_audit"] = export_audit
        st.session_state["source_hash"] = source_hash
        st.session_state["generated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    except Exception as error:
        st.session_state.pop("result", None)
        st.error(f"未生成下载文件：{error}")

result = st.session_state.get("result")
if result is not None:
    summary = result.summary
    cards = st.columns(4)
    cards[0].metric("公司26年净执行合同额", f"{summary['公司26年净执行合同额']:,.2f} 元")
    cards[1].metric("有效执行人数", f"{int(summary['有效执行人数'])} 人")
    cards[2].metric("公司人均净执行合同额", f"{summary['公司人均净合同额']:,.2f} 元/人")
    cards[3].metric("纳入口径项目数", f"{int(summary['项目数'])} 个")

    st.subheader("业务单元层面")
    st.dataframe(
        result.departments.style.format({"26年净执行合同额": "{:,.2f}", "人均净执行合同额": "{:,.2f}"}),
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("上线审计")
    audit_left, audit_middle, audit_right = st.columns(3)
    audit_left.success("导出结构与公式检查：通过")
    audit_middle.metric("公式明细行数", st.session_state["export_audit"]["formula_rows"])
    audit_right.metric("输入指纹", st.session_state["source_hash"][:16])
    st.caption(f"生成时间：{st.session_state['generated_at']}；相同三张输入表将使用同一规则版本和归并逻辑。")

    if not result.exceptions.empty:
        with st.expander(f"异常检查（{len(result.exceptions)} 条）"):
            st.dataframe(result.exceptions, use_container_width=True, hide_index=True)

    st.download_button(
        "下载已审计结果 Excel",
        data=st.session_state["output_bytes"],
        file_name=f"26年人均净合同额表_{RULE_VERSION}_计算结果.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
