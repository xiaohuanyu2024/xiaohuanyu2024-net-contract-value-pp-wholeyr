from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from io import BytesIO
from typing import Any

import pandas as pd

YEAR_END = pd.Timestamp("2026-12-31")
CORE_DEPARTMENTS = ["华东事业部", "华中业务部", "华北业务部", "东北业务部", "西部业务部", "直属业务部"]
SPECIAL_SHARED_PROJECT = "25338"


def clean_headers(frame: pd.DataFrame) -> pd.DataFrame:
    result = frame.copy()
    result.columns = [str(column).replace(" ", "").strip() for column in result.columns]
    return result


def present(value: Any) -> bool:
    return value is not None and not (isinstance(value, float) and pd.isna(value)) and str(value).strip() != ""


def first_value(row: pd.Series, names: list[str], default: Any = "") -> Any:
    for name in names:
        key = name.replace(" ", "").strip()
        if key in row.index and present(row[key]):
            return row[key]
    return default


def value_or_zero(row: pd.Series, names: list[str]) -> Any:
    for name in names:
        key = name.replace(" ", "").strip()
        if key in row.index:
            return row[key]
    return 0


def number(value: Any) -> float:
    if not present(value):
        return 0.0
    if isinstance(value, str) and value.strip().endswith("%"):
        return number(value.strip()[:-1]) / 100
    try:
        return float(str(value).replace(",", "").replace("，", "").strip())
    except ValueError:
        return 0.0


def project_id(value: Any) -> str:
    if not present(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    return text[:-2] if text.endswith(".0") and text[:-2].isdigit() else text


def excel_date(value: Any) -> pd.Timestamp | None:
    if not present(value):
        return None
    if isinstance(value, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(value).normalize()
    if isinstance(value, (int, float)) and not pd.isna(value):
        return (pd.Timestamp("1899-12-30") + pd.to_timedelta(float(value), unit="D")).normalize()
    parsed = pd.to_datetime(value, errors="coerce")
    return None if pd.isna(parsed) else pd.Timestamp(parsed).normalize()


def annual_progress(start: Any, acceptance: Any) -> float:
    start_date = excel_date(start)
    acceptance_date = excel_date(acceptance)
    if start_date is None or acceptance_date is None:
        return 1.0
    if start_date > YEAR_END:
        return 0.0
    if acceptance_date <= YEAR_END or acceptance_date <= start_date:
        return 1.0
    return max(0.0, min(1.0, (YEAR_END - start_date).days / (acceptance_date - start_date).days))


def core_department(raw_area: Any) -> str:
    labels = [item.strip() for item in pd.Series([str(raw_area or "")]).str.split(r"[，,、；;\s]+", regex=True).iloc[0] if item.strip()]
    return next((label for label in labels if label in CORE_DEPARTMENTS), "")


def frame_from_records(records: list[dict[str, Any]], columns: list[str]) -> pd.DataFrame:
    return pd.DataFrame(records, columns=columns)


@dataclass
class CalculationResult:
    summary: dict[str, float]
    departments: pd.DataFrame
    projects: pd.DataFrame
    merged: pd.DataFrame
    new_audit: pd.DataFrame
    exceptions: pd.DataFrame
    people: pd.DataFrame
    inputs: dict[str, pd.DataFrame]


def calculate_workbook(file_bytes: bytes) -> CalculationResult:
    sheets = pd.read_excel(BytesIO(file_bytes), sheet_name=None, engine="openpyxl")
    required = ["input_实施进度表", "input_26年新签项目", "input_人员关系表"]
    missing = [name for name in required if name not in sheets]
    if missing:
        raise ValueError(f"缺少工作表：{', '.join(missing)}")

    inputs = {name: clean_headers(sheets[name]) for name in required}
    implementation, new_signed, relation = (inputs[name] for name in required)
    exceptions: list[dict[str, Any]] = []

    aliases = {"分组": "分组3", "人员": "人员3", "所属区域": "所属区域3"}
    relation = relation.rename(columns={source: target for source, target in aliases.items() if source in relation.columns and target not in relation.columns})
    if not {"人员3", "所属区域3"}.issubset(relation.columns):
        raise ValueError("人员关系表需包含 人员3/所属区域3，或 人员/所属区域 字段。")
    people = relation[[column for column in ["分组3", "人员3", "所属区域3"] if column in relation.columns]].copy()
    people = people[people["人员3"].map(present)].drop_duplicates(subset=["人员3"])
    people["人员3"] = people["人员3"].astype(str).str.strip()
    people["所属区域3"] = people["所属区域3"].fillna("").astype(str).str.strip()
    invalid_people = people[~people["所属区域3"].isin(CORE_DEPARTMENTS)]
    for _, row in invalid_people.iterrows():
        exceptions.append({"项目编号": "", "项目名称": row["人员3"], "异常类型": "人员关系非核心部门", "说明": f"所属区域为“{row['所属区域3'] or '空'}”，不计入有效执行人数"})
    people = people[people["所属区域3"].isin(CORE_DEPARTMENTS)].reset_index(drop=True)

    implementation_by_id: dict[str, pd.Series] = {}
    for source_index, row in implementation.iterrows():
        pid = project_id(first_value(row, ["A-项目编号", "项目编号"]))
        name = first_value(row, ["A-项目名称", "项目名称"])
        raw_start = first_value(row, ["开始执行日期", "开始执行时间"], None)
        shifted = abs(number(value_or_zero(row, ["当前进度"]))) > 1.2 and present(raw_start) and excel_date(raw_start) is None
        if not pid:
            exceptions.append({"项目编号": "", "项目名称": name, "异常类型": "项目编号缺失", "说明": f"实施进度表第{source_index + 2}行不参与计算"})
        elif shifted:
            exceptions.append({"项目编号": pid, "项目名称": name, "异常类型": "字段错位", "说明": f"实施进度表第{source_index + 2}行不参与计算"})
        elif pid in implementation_by_id:
            exceptions.append({"项目编号": pid, "项目名称": name, "异常类型": "实施项目编号重复", "说明": "保留首次结构正常记录"})
        else:
            implementation_by_id[pid] = row

    new_by_id: dict[str, list[pd.Series]] = {}
    for source_index, row in new_signed.iterrows():
        pid = project_id(first_value(row, ["项目编号", "A-项目编号"]))
        if not pid:
            if present(first_value(row, ["项目名称", "A-项目名称"])) or number(value_or_zero(row, ["收入合同金额"])) > 0:
                exceptions.append({"项目编号": "", "项目名称": first_value(row, ["项目名称", "A-项目名称"]), "异常类型": "新签项目编号缺失", "说明": f"新签项目表第{source_index + 2}行不参与计算"})
            continue
        new_by_id.setdefault(pid, []).append(row)
    for pid, rows in new_by_id.items():
        if len(rows) > 1 and pid != SPECIAL_SHARED_PROJECT:
            exceptions.append({"项目编号": pid, "项目名称": first_value(rows[0], ["项目名称"]), "异常类型": "新签项目编号重复", "说明": f"共有{len(rows)}条记录，未自动合并"})

    new_audit_records: list[dict[str, Any]] = []
    for pid, rows in new_by_id.items():
        for row in rows:
            new_audit_records.append({
                "新签原始行号": int(row.name) + 2,
                "项目编号": pid,
                "项目名称": first_value(row, ["项目名称", "A-项目名称"]),
                "项目经理区域": first_value(row, ["项目经理区域", "A-项目经理区域"]),
                "执行开始日期": excel_date(first_value(row, ["执行开始日期", "开始执行日期"])),
                "验收日期": excel_date(first_value(row, ["验收日期", "预计验收日期"])),
                "收入合同金额": number(value_or_zero(row, ["收入合同金额"])),
                "服务采购上报金额": number(value_or_zero(row, ["服务采购上报金额"])),
                "同编号行数": len(rows),
                "合并处理": "25338服务采购金额汇总至实施项目" if pid == SPECIAL_SHARED_PROJECT else "覆盖重合项目或作为新签独立项目" if len(rows) == 1 else "异常：不参与自动合并",
                "纳入优先外委金额": max(0.0, number(value_or_zero(row, ["服务采购上报金额"]))),
            })

    valid_new = {pid: rows for pid, rows in new_by_id.items() if len(rows) == 1 or pid == SPECIAL_SHARED_PROJECT}
    merged_records: list[dict[str, Any]] = []
    for pid in list(implementation_by_id) + [pid for pid in valid_new if pid not in implementation_by_id]:
        implementation_row = implementation_by_id.get(pid)
        new_rows = valid_new.get(pid)
        new_row = new_rows[0] if new_rows else None
        has_implementation, has_new = implementation_row is not None, new_row is not None
        new_start = first_value(new_row, ["执行开始日期", "开始执行日期"], None) if has_new else None
        new_acceptance = first_value(new_row, ["验收日期", "预计验收日期"], None) if has_new else None
        dates_complete = not has_new or (present(new_start) and present(new_acceptance))
        new_revenue = sum(max(0.0, number(value_or_zero(row, ["收入合同金额"]))) for row in new_rows) if new_rows else 0.0
        new_procurement = sum(max(0.0, number(value_or_zero(row, ["服务采购上报金额"]))) for row in new_rows) if new_rows else 0.0
        bid = number(value_or_zero(implementation_row, ["C-中标/合同金额", "中标/合同金额"])) if has_implementation else 0.0
        estimate = number(value_or_zero(implementation_row, ["预计项目金额", "预估项目金额"])) if has_implementation else 0.0
        contract = bid if bid > 0 else new_revenue if new_revenue > 0 else 0.0
        estimated = 0.0 if contract > 0 else estimate
        area = first_value(new_row, ["项目经理区域", "A-项目经理区域"]) if has_new else first_value(implementation_row, ["A-项目经理区域", "项目经理区域"])
        department = core_department(area)
        if has_new and not dates_complete:
            missing_dates = "、".join(name for name, value in [("执行开始日期", new_start), ("验收日期", new_acceptance)] if not present(value))
            exceptions.append({"项目编号": pid, "项目名称": first_value(new_row, ["项目名称"]), "异常类型": "新签项目日期缺失", "说明": f"{missing_dates}为空；不进入净额执行合同额项目清单"})
        if not department:
            exceptions.append({"项目编号": pid, "项目名称": first_value(new_row, ["项目名称"]) if has_new else first_value(implementation_row, ["A-项目名称"]), "异常类型": "非六大业务单元项目", "说明": str(area or "未填写项目经理区域")})
        contract_source = "实施进度表中标/合同金额" if bid > 0 else "26年新签项目收入合同金额" if new_revenue > 0 else "实施进度表预估项目金额" if estimate > 0 else "项目金额缺失"
        merged_records.append({
            "项目编号": pid,
            "项目名称": first_value(new_row, ["项目名称", "A-项目名称"]) if has_new else first_value(implementation_row, ["A-项目名称", "项目名称"]),
            "项目经理": first_value(new_row, ["项目经理", "A-项目经理"]) if has_new else first_value(implementation_row, ["A-项目经理", "项目经理"]),
            "项目经理区域_原始": area,
            "项目净额归属部门": department,
            "中标/合同金额": contract,
            "预计项目金额": estimated,
            "实施表服务采购比例": number(value_or_zero(implementation_row, ["B-服务采购比例", "服务采购比例"])) if has_implementation else 0.0,
            "开始执行日期": excel_date(new_start) if has_new else excel_date(first_value(implementation_row, ["开始执行日期"])),
            "预计验收日期": excel_date(new_acceptance) if has_new else excel_date(first_value(implementation_row, ["预计验收日期", "预计验收时间"])),
            "1/1进度": 0.0 if has_new else max(0.0, min(1.0, number(value_or_zero(implementation_row, ["1/1进度", "2026/1/1进度"])) )) if has_implementation else 0.0,
            "新签优先外委金额": new_procurement,
            "来源类型": "实施进度表+26年新签项目" if has_implementation and has_new else "26年新签项目" if has_new else "实施进度表",
            "开始日期来源": "26年新签项目" if has_new else "实施进度表",
            "验收日期来源": "26年新签项目" if has_new else "实施进度表",
            "外委金额来源": "25338的13条新签项目服务采购金额合计" if pid == SPECIAL_SHARED_PROJECT and new_procurement > 0 else "26年新签项目服务采购上报金额" if new_procurement > 0 else "实施进度表服务采购比例回退" if has_implementation else "无外委",
            "25338新签行数": len(new_rows or []),
            "是否纳入口径": "是" if department and dates_complete else "否",
            "合同额来源": contract_source,
        })

    merged = pd.DataFrame(merged_records)
    project_records: list[dict[str, Any]] = []
    for _, row in merged[merged["是否纳入口径"] == "是"].iterrows():
        base = number(row["中标/合同金额"]) if number(row["中标/合同金额"]) > 0 else number(row["预计项目金额"])
        direct_procurement = number(row["新签优先外委金额"])
        ratio = number(row["实施表服务采购比例"])
        adopted = direct_procurement if direct_procurement > 0 else base * ratio if ratio > 0 else 0.0
        project_net = base - adopted
        end_progress = annual_progress(row["开始执行日期"], row["预计验收日期"])
        difference = max(0.0, end_progress - number(row["1/1进度"]))
        annual_net = project_net * difference
        record = {key: row[key] for key in ["项目编号", "项目名称", "项目经理", "项目经理区域_原始", "项目净额归属部门", "中标/合同金额", "预计项目金额", "实施表服务采购比例", "开始执行日期", "预计验收日期", "1/1进度", "新签优先外委金额", "来源类型", "开始日期来源", "验收日期来源", "外委金额来源", "25338新签行数", "合同额来源"]}
        record.update({
            "净额取数基数": base, "最终采信服务采购金额": adopted,
            "采信依据": row["外委金额来源"] if direct_procurement > 0 else "实施进度表服务采购比例×净额取数基数" if ratio > 0 else "无外委",
            "项目净执行合同额": project_net, "26/12/31预计进度": end_progress,
            "年度进度差": difference, "26年净执行合同额": annual_net,
            "是否纳入口径": "是", "纳入口径26年净执行合同额": annual_net,
        })
        project_records.append(record)
    project_columns = ["项目编号", "项目名称", "项目经理", "项目经理区域_原始", "项目净额归属部门", "中标/合同金额", "预计项目金额", "实施表服务采购比例", "开始执行日期", "预计验收日期", "1/1进度", "净额取数基数", "新签优先外委金额", "最终采信服务采购金额", "采信依据", "项目净执行合同额", "26/12/31预计进度", "年度进度差", "26年净执行合同额", "是否纳入口径", "纳入口径26年净执行合同额", "来源类型", "开始日期来源", "验收日期来源", "外委金额来源", "25338新签行数", "合同额来源"]
    projects = frame_from_records(project_records, project_columns)
    if projects.empty:
        raise ValueError("没有项目进入计算，请检查日期、项目归属和输入字段。")

    people_by_department = people.groupby("所属区域3")["人员3"].nunique().to_dict()
    departments = projects.groupby("项目净额归属部门", as_index=False).agg(**{"26年净执行合同额": ("纳入口径26年净执行合同额", "sum"), "项目数": ("项目编号", "count")})
    departments = pd.DataFrame({"部门": CORE_DEPARTMENTS}).merge(departments.rename(columns={"项目净额归属部门": "部门"}), how="left", on="部门").fillna({"26年净执行合同额": 0.0, "项目数": 0})
    departments["有效执行人数"] = departments["部门"].map(people_by_department).fillna(0).astype(int)
    departments["人均净执行合同额"] = departments.apply(lambda row: row["26年净执行合同额"] / row["有效执行人数"] if row["有效执行人数"] else 0.0, axis=1)
    company_net = float(projects["纳入口径26年净执行合同额"].sum())
    exceptions.append({"项目编号": SPECIAL_SHARED_PROJECT, "项目名称": "国网江苏电力2026年碳减排支撑服务", "异常类型": "特殊合并（非错误）", "说明": "新签表13条记录的服务采购金额已合计，并作为该实施项目的优先采信金额"})
    exceptions_frame = pd.DataFrame(exceptions).drop_duplicates().reset_index(drop=True)
    return CalculationResult(
        summary={"公司26年净执行合同额": company_net, "有效执行人数": float(len(people)), "公司人均净合同额": company_net / len(people) if len(people) else 0.0, "项目数": float(len(projects))},
        departments=departments, projects=projects, merged=merged, new_audit=pd.DataFrame(new_audit_records), exceptions=exceptions_frame, people=people, inputs=inputs,
    )


def output_excel(result: CalculationResult) -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as writer:
        workbook = writer.book
        normal_header = workbook.add_format({"bold": True, "font_color": "white", "bg_color": "#1F4E78", "border": 1})
        formula_header = workbook.add_format({"bold": True, "font_color": "white", "bg_color": "#C65911", "border": 1})
        formula_cell = workbook.add_format({"bg_color": "#FFF2CC", "border": 1, "num_format": "#,##0.00"})
        formula_text = workbook.add_format({"bg_color": "#FFF2CC", "border": 1})
        date_format = workbook.add_format({"num_format": "yyyy-mm-dd"})
        for name, frame in result.inputs.items():
            frame.to_excel(writer, sheet_name=name, index=False)
            sheet = writer.sheets[name]
            for column, header in enumerate(frame.columns): sheet.write(0, column, header, normal_header)
            sheet.freeze_panes(1, 0)
        result.new_audit.to_excel(writer, sheet_name="calculation_新签归并", index=False)
        new_sheet = writer.sheets["calculation_新签归并"]
        for column, header in enumerate(result.new_audit.columns): new_sheet.write(0, column, header, formula_header if header == "纳入优先外委金额" else normal_header)
        for row in range(1, len(result.new_audit) + 1): new_sheet.write_formula(row, 10, f"=IF(H{row + 1}>0,H{row + 1},0)", formula_cell, float(result.new_audit.iloc[row - 1]["纳入优先外委金额"]))
        result.merged.to_excel(writer, sheet_name="calculation_项目合并清单", index=False)
        merged_sheet = writer.sheets["calculation_项目合并清单"]
        for column, header in enumerate(result.merged.columns): merged_sheet.write(0, column, header, formula_header if header == "新签优先外委金额" else normal_header)
        new_last = len(result.new_audit) + 1
        for row in range(1, len(result.merged) + 1): merged_sheet.write_formula(row, 12, f"=SUMIFS('calculation_新签归并'!$K$2:$K${new_last},'calculation_新签归并'!$B$2:$B${new_last},B{row + 1})", formula_cell, float(result.merged.iloc[row - 1]["新签优先外委金额"]))
        parameter = pd.DataFrame({"参数": ["年度截止日"], "取值": [YEAR_END], "说明": ["用于计算26/12/31预计进度和年度进度差"]})
        parameter.to_excel(writer, sheet_name="calculation_参数", index=False)
        parameter_sheet = writer.sheets["calculation_参数"]
        for column, header in enumerate(parameter.columns): parameter_sheet.write(0, column, header, normal_header)
        parameter_sheet.write_datetime(1, 1, YEAR_END.to_pydatetime(), date_format)
        result.projects.to_excel(writer, sheet_name="calculation_项目净额明细", index=False)
        detail = writer.sheets["calculation_项目净额明细"]
        formula_columns = {"净额取数基数", "新签优先外委金额", "最终采信服务采购金额", "采信依据", "项目净执行合同额", "26/12/31预计进度", "年度进度差", "26年净执行合同额", "纳入口径26年净执行合同额"}
        for column, header in enumerate(result.projects.columns): detail.write(0, column, header, formula_header if header in formula_columns else normal_header)
        for row in range(1, len(result.projects) + 1):
            excel_row = row + 1
            source_row = result.merged.index[result.merged["项目编号"] == result.projects.iloc[row - 1]["项目编号"]][0] + 2
            detail.write_formula(row, 11, f'=IF(OR(F{excel_row}="",F{excel_row}=0),G{excel_row},F{excel_row})', formula_cell, float(result.projects.iloc[row - 1]["净额取数基数"]))
            detail.write_formula(row, 12, f"='calculation_项目合并清单'!M{source_row}", formula_cell, float(result.projects.iloc[row - 1]["新签优先外委金额"]))
            detail.write_formula(row, 13, f'=IF(L{excel_row}=0,0,IF(M{excel_row}>0,M{excel_row},IF(H{excel_row}>0,H{excel_row}*L{excel_row},0)))', formula_cell, float(result.projects.iloc[row - 1]["最终采信服务采购金额"]))
            detail.write_formula(row, 14, f'=IF(L{excel_row}=0,"项目金额缺失",IF(M{excel_row}>0,Y{excel_row},IF(H{excel_row}>0,"实施进度表服务采购比例×净额取数基数","无外委")))', formula_text, result.projects.iloc[row - 1]["采信依据"])
            detail.write_formula(row, 15, f"=L{excel_row}-N{excel_row}", formula_cell, float(result.projects.iloc[row - 1]["项目净执行合同额"]))
            detail.write_formula(row, 16, f"=IF(OR(I{excel_row}=\"\",J{excel_row}=\"\"),1,IF(I{excel_row}>'calculation_参数'!$B$2,0,IF(J{excel_row}<='calculation_参数'!$B$2,1,MAX(0,MIN(1,('calculation_参数'!$B$2-I{excel_row})/(J{excel_row}-I{excel_row}))))))", formula_cell, float(result.projects.iloc[row - 1]["26/12/31预计进度"]))
            detail.write_formula(row, 17, f"=MAX(0,Q{excel_row}-K{excel_row})", formula_cell, float(result.projects.iloc[row - 1]["年度进度差"]))
            detail.write_formula(row, 18, f"=P{excel_row}*R{excel_row}", formula_cell, float(result.projects.iloc[row - 1]["26年净执行合同额"]))
            detail.write_formula(row, 20, f'=IF(T{excel_row}="是",S{excel_row},0)', formula_cell, float(result.projects.iloc[row - 1]["纳入口径26年净执行合同额"]))
        result.people.to_excel(writer, sheet_name="calculation_人员名单", index=False)
        result.exceptions.to_excel(writer, sheet_name="output_异常检查", index=False)
        company = pd.DataFrame([["公司", result.summary["公司26年净执行合同额"], int(result.summary["有效执行人数"]), result.summary["公司人均净合同额"], int(result.summary["项目数"])]], columns=["层级", "26年净执行合同额", "有效执行人数", "人均净合同额", "项目数"])
        company.to_excel(writer, sheet_name="output_公司层面", index=False)
        company_sheet = writer.sheets["output_公司层面"]
        company_sheet.write_formula(1, 1, f"=SUM('calculation_项目净额明细'!$U$2:$U${len(result.projects) + 1})", formula_cell, result.summary["公司26年净执行合同额"])
        company_sheet.write_formula(1, 2, f"=COUNTA('calculation_人员名单'!$B$2:$B${len(result.people) + 1})", formula_cell, int(result.summary["有效执行人数"]))
        company_sheet.write_formula(1, 3, "=IFERROR(B2/C2,0)", formula_cell, result.summary["公司人均净合同额"])
        company_sheet.write_formula(1, 4, f"=COUNTIF('calculation_项目净额明细'!$T$2:$T${len(result.projects) + 1},\"是\")", formula_cell, int(result.summary["项目数"]))
        result.departments.to_excel(writer, sheet_name="output_部门层面", index=False)
        department_sheet = writer.sheets["output_部门层面"]
        for row in range(1, len(result.departments) + 1):
            excel_row = row + 1
            department_sheet.write_formula(row, 1, f"=SUMIFS('calculation_项目净额明细'!$U$2:$U${len(result.projects) + 1},'calculation_项目净额明细'!$E$2:$E${len(result.projects) + 1},A{excel_row})", formula_cell, float(result.departments.iloc[row - 1]["26年净执行合同额"]))
            department_sheet.write_formula(row, 2, f"=COUNTIF('calculation_人员名单'!$C$2:$C${len(result.people) + 1},A{excel_row})", formula_cell, int(result.departments.iloc[row - 1]["有效执行人数"]))
            department_sheet.write_formula(row, 3, f"=IFERROR(B{excel_row}/C{excel_row},0)", formula_cell, float(result.departments.iloc[row - 1]["人均净执行合同额"]))
            department_sheet.write_formula(row, 4, f"=COUNTIFS('calculation_项目净额明细'!$E$2:$E${len(result.projects) + 1},A{excel_row},'calculation_项目净额明细'!$T$2:$T${len(result.projects) + 1},\"是\")", formula_cell, int(result.departments.iloc[row - 1]["项目数"]))
        summary = pd.DataFrame({"指标": ["项目数", "有效执行人数", "公司26年净执行合同额", "公司人均净合同额"], "数值": [int(result.summary["项目数"]), int(result.summary["有效执行人数"]), result.summary["公司26年净执行合同额"], result.summary["公司人均净合同额"]]})
        summary.to_excel(writer, sheet_name="output_人均净合同额表", index=False)
        summary_sheet = writer.sheets["output_人均净合同额表"]
        for row, formula in enumerate(["='output_公司层面'!E2", "='output_公司层面'!C2", "='output_公司层面'!B2", "='output_公司层面'!D2"], start=1): summary_sheet.write_formula(row, 1, formula, formula_cell, float(summary.iloc[row - 1]["数值"]))
        for name in writer.sheets:
            writer.sheets[name].freeze_panes(1, 0)
            writer.sheets[name].set_column(0, 30, 16)
    return buffer.getvalue()
