"""Slide and workbook chrome for en-US and zh-CN.

The deck language is meta.language. English strings are the ones the renderer has always
drawn. Chinese strings are chosen when the deck is zh-CN, at draw time, so a Chinese deck
does not depend on translating the file after it is built.
"""

LANG = "en-US"

_SERIF = {
    "georgia", "aptos serif", "times new roman", "liberation serif", "cambria",
    "noto serif", "noto serif cjk sc", "noto serif sc",
}

# English values are the historical chrome, character for character.
_EN = {
    "sticker": "ILLUSTRATIVE — DATA NEEDED",
    "source_tbc": "Source: to be confirmed",
    "team_analysis": "team analysis",
    "low_confidence": "Lower confidence (secondary source, not re-checked, or sources differ): ",
    "data_needed": "Data needed: ",
    "number_needed": "a number to back this up",
    "average": "Average ",
    "verdict": "Verdict",
    "pass": "Pass",
    "watch": "Watch",
    "fail": "Fail",
    "weaker": "Weaker",
    "stronger": "Stronger",
    "lower": "Lower",
    "higher": "Higher",
    "shade_note": "Shading ranks the rows within each column",
    "shade_better": "; darker = better",
    "weak": "Weak",
    "strong": "Strong",
    "quote_needed": "QUOTE NEEDED",
    "from_speaker": "From: ",
    "exhibit": "Exhibit: ",
    "takeaway_to_prove": "TAKEAWAY TO PROVE",
    "data_needed_label": "DATA NEEDED",
    "look_in": "Look in: ",
    "new_unit": "New unit or role",
    "changed": "Changed",
    "key_roles": "Key roles",
    "owner": "Owner",
    "timing": "Timing",
    "key_actions": "Key actions",
    "expected_result": "Expected result",
    "description": "Description",
    "case_example": "Case example · ",
    "impact": "Impact",
    "assessment": "Assessment",
    "prerequisites": "Prerequisites",
    "benefits": "Benefits",
    "concerns": "Concerns",
    "under": "Under {x}",
    "or_more": "{x} or more",
    "no_data": "No data",
    "column_width": "Column width: ",
    "examples_hedge": "Examples, not exhaustive",
    "key_questions": "Key questions",
    "decision_maker": "Decision maker",
    "success_criteria": "Success criteria",
    "out_of_scope": "Out of scope",
    "timing_accuracy": "Timing and accuracy",
    "accuracy_needed": "Accuracy needed: {x}",
    "none_agreed": "None agreed",
    "executive_summary": "Executive summary",
    "takeaways_and_next": "Key takeaways and next steps",
    "key_takeaways": "Key takeaways",
    "next_steps": "Next steps",
    "action": "Action",
    "section": "SECTION",
    "contents": "Contents",
    "appendix": "Appendix",
    "from": "From",
    "to": "To",
    "step": "STEP {n}",
    "mece": "MECE: ",
    "total": "Total",
    "case": "CASE  ",
    "situation": "Situation",
    "approach": "Approach",
    "how_estimated": "How we estimated it",
    "assumptions": "Assumptions",
    "change": "Change",
    "driver": "Driver",
    "value": "Value",
    "basis": "Basis",
    "range": "Range",
    "base": "Base {x}",
    "driver_low": "driver at low",
    "driver_high": "driver at high",
    "what_is_missing": "WHAT IS MISSING",
    "appendix_mark": "A",
    "list_sep": "; ",
    # workbook
    "xlsx_index": "Index",
    "xlsx_sources": "Sources",
    "xlsx_calculations": "Calculations",
    "xlsx_page": "Page",
    "xlsx_title": "Title",
    "xlsx_status": "Status",
    "xlsx_sourced": "Numbers with a source",
    "xlsx_missing": "Numbers still missing",
    "xlsx_sheet": "Sheet",
    "col_data_point": "Data point",
    "col_value": "Value",
    "col_unit": "Unit",
    "col_period": "Period",
    "col_source": "Source",
    "col_source_type": "Source type",
    "col_tier": "Tier",
    "col_grade": "Grade",
    "col_url": "URL",
    "col_excerpt": "Excerpt",
    "col_locator": "Locator",
    "col_accessed": "Accessed",
    "col_used_in": "Used in",
    "col_calc": "How it was calculated",
    "col_checks": "Checks",
    "col_id": "Id",
    "col_name": "Name",
    "col_type": "Type",
    "col_publisher": "Publisher",
    "col_published": "Published",
    "col_primary": "Primary source (T3)",
    "col_recency": "Why still current",
    "col_formula": "Formula",
    "col_assumptions": "Assumptions",
    "col_low": "Low",
    "col_high": "High",
    "col_why_range": "Why this range",
    "missing_value": "MISSING",
    "needed": "needed",
    "placeholder": "placeholder",
    "from_inputs": "  (from {ids})",
    "live_formula": "  → live formula: {cell}",
    "placeholders_on_slide": "{n} value(s) shown as “?” on the slide",
    "calc_title": "How every estimate is built: change an input (blue) and the numbers below it update",
    "calc_note": "Inputs come from the sources listed; estimates are team calculations. Assumptions are listed next to each estimate.",
    "kind_estimate": "estimate",
    "kind_calculated": "calculated",
    "kind_input": "input",
    "grade_intro": "Grade: how far each number has been checked (column Grade on every page sheet)",
    "grade_A": "Primary or research source, re-checked on the page, key numbers confirmed by a second source",
    "grade_B": "Excerpt matches its source; not yet re-checked or not confirmed by a second source",
    "grade_C": "Lower confidence: secondary source, page could not be re-checked, or sources disagree",
    "grade_E": "Team estimate: built from sourced inputs with stated assumptions",
    "recheck": "re-check {detail}",
    "second_source": "second source: {name}{val}",
}

_ZH = {
    "sticker": "示意 — 尚缺数据",
    "source_tbc": "来源：待确认",
    "team_analysis": "团队分析",
    "low_confidence": "置信度较低（二手来源、未复核，或来源不一致）：",
    "data_needed": "尚缺数据：",
    "number_needed": "需要一个数字来支撑这一点",
    "average": "平均",
    "verdict": "判断",
    "pass": "通过",
    "watch": "关注",
    "fail": "不通过",
    "weaker": "较弱",
    "stronger": "较强",
    "lower": "较低",
    "higher": "较高",
    "shade_note": "颜色深浅表示该列内的相对高低",
    "shade_better": "；越深越好",
    "weak": "弱",
    "strong": "强",
    "quote_needed": "尚缺引语",
    "from_speaker": "来自：",
    "exhibit": "图表：",
    "takeaway_to_prove": "待证明的结论",
    "data_needed_label": "尚缺数据",
    "look_in": "查找：",
    "new_unit": "新增单元或角色",
    "changed": "已变更",
    "key_roles": "关键角色",
    "owner": "负责人",
    "timing": "时间",
    "key_actions": "关键行动",
    "expected_result": "预期结果",
    "description": "描述",
    "case_example": "案例 · ",
    "impact": "影响",
    "assessment": "评估",
    "prerequisites": "前提条件",
    "benefits": "收益",
    "concerns": "顾虑",
    "under": "低于 {x}",
    "or_more": "{x} 及以上",
    "no_data": "无数据",
    "column_width": "列宽：",
    "examples_hedge": "示例，并非穷尽",
    "key_questions": "关键问题",
    "decision_maker": "决策者",
    "success_criteria": "成功标准",
    "out_of_scope": "不在范围内",
    "timing_accuracy": "时间与精度",
    "accuracy_needed": "所需精度：{x}",
    "none_agreed": "未约定",
    "executive_summary": "执行摘要",
    "takeaways_and_next": "要点与下一步",
    "key_takeaways": "要点",
    "next_steps": "下一步",
    "action": "行动",
    "section": "章节",
    "contents": "目录",
    "appendix": "附录",
    "from": "从",
    "to": "到",
    "step": "步骤 {n}",
    "mece": "MECE：",
    "total": "合计",
    "case": "案例  ",
    "situation": "现状",
    "approach": "做法",
    "how_estimated": "估算方法",
    "assumptions": "假设",
    "change": "变化",
    "driver": "驱动因素",
    "value": "数值",
    "basis": "依据",
    "range": "区间",
    "base": "基准 {x}",
    "driver_low": "驱动因素取低值",
    "driver_high": "驱动因素取高值",
    "what_is_missing": "尚缺内容",
    "appendix_mark": "附",
    "list_sep": "；",
    "xlsx_index": "索引",
    "xlsx_sources": "来源",
    "xlsx_calculations": "计算",
    "xlsx_page": "页码",
    "xlsx_title": "标题",
    "xlsx_status": "状态",
    "xlsx_sourced": "已有来源的数字",
    "xlsx_missing": "仍缺的数字",
    "xlsx_sheet": "工作表",
    "col_data_point": "数据点",
    "col_value": "数值",
    "col_unit": "单位",
    "col_period": "期间",
    "col_source": "来源",
    "col_source_type": "来源类型",
    "col_tier": "级别",
    "col_grade": "评级",
    "col_url": "链接",
    "col_excerpt": "摘录",
    "col_locator": "位置",
    "col_accessed": "访问日期",
    "col_used_in": "用于",
    "col_calc": "计算方式",
    "col_checks": "校验",
    "col_id": "编号",
    "col_name": "名称",
    "col_type": "类型",
    "col_publisher": "发布方",
    "col_published": "发布日期",
    "col_primary": "原始来源（T3）",
    "col_recency": "为何仍然有效",
    "col_formula": "公式",
    "col_assumptions": "假设",
    "col_low": "低值",
    "col_high": "高值",
    "col_why_range": "区间依据",
    "missing_value": "缺失",
    "needed": "待补充",
    "placeholder": "占位",
    "from_inputs": "  （来自 {ids}）",
    "live_formula": "  → 实时公式：{cell}",
    "placeholders_on_slide": "幻灯片上有 {n} 个以“?”显示的数值",
    "calc_title": "每个估算如何得出：修改蓝色输入，下方的数字会随之更新",
    "calc_note": "输入来自所列来源；估算是团队的计算。每条估算旁列出其假设。",
    "kind_estimate": "估算",
    "kind_calculated": "计算所得",
    "kind_input": "输入",
    "grade_intro": "评级：每个数字核对到哪一步（各页工作表的“评级”列）",
    "grade_A": "一手或研究来源，已在页面上复核，关键数字有第二来源印证",
    "grade_B": "摘录与来源一致；尚未复核，或尚未由第二来源印证",
    "grade_C": "置信度较低：二手来源、页面无法复核，或来源互相矛盾",
    "grade_E": "团队估算：由有来源的输入和写明的假设得出",
    "recheck": "复核 {detail}",
    "second_source": "第二来源：{name}{val}",
}

STRINGS = {"en-US": _EN, "zh-CN": _ZH}

# Grade reasons produced by grade.py. Matched exactly, or by prefix, at display time.
_GRADE_REASONS = {
    "unknown data point": "未知数据点",
    "estimate": "估算",
    "built on an estimate": "建立在估算之上",
    "user data": "用户数据",
    "not re-checked": "尚未复核",
    "key number with one source": "关键数字只有一个来源",
    "re-checked": "已复核",
    "re-checked, corroborated": "已复核，并有印证",
    "untiered source": "未分级来源",
    "derived": "推导",
}


def set_lang(language):
    """Select chrome. Unknown values stay on English."""
    global LANG
    LANG = language if language in STRINGS else "en-US"


def lang():
    return LANG


def L(key):
    """Chrome string for the current deck language. English is the fallback for a missing key."""
    bucket = STRINGS[LANG]
    if key in bucket:
        return bucket[key]
    return STRINGS["en-US"][key]


def ea_face(latin_name):
    """East Asian typeface that pairs with a Latin face. Serif titles, sans body."""
    name = (latin_name or "").strip().lower()
    if name in _SERIF or "serif" in name:
        return "Noto Serif CJK SC"
    return "Noto Sans CJK SC"


def source_line(names, pending):
    if pending:
        return L("source_tbc")
    if LANG == "zh-CN":
        return "来源：" + "；".join(names)
    label = "Sources" if len(names) > 1 else "Source"
    return f"{label}: " + "; ".join(names)


def page_ref(ranges):
    """ranges is already formatted, e.g. '6–8, 11' or a single page number."""
    text = str(ranges)
    if LANG == "zh-CN":
        return "第" + text.replace(", ", "、") + "页"
    return "p. " + text


def sheet_name(page_no, slide_id):
    if LANG == "zh-CN":
        return f"第{page_no}页"[:31]
    return f"p{page_no} (slide {slide_id})"[:31]


def status_line(status, archetype):
    if LANG == "zh-CN":
        return f"状态：{status_label(status)} · 版式：{archetype_label(archetype)}"
    return f"Status: {status} · archetype: {archetype}"


def look_in(sources):
    sep = L("list_sep")
    return L("look_in") + sep.join(sources)


def tr(text):
    """Author-facing checker and renderer text. English decks are unchanged."""
    from .messages_zh import tr as _tr
    return _tr(text, LANG)


def label(mapping, value):
    """Chinese display label for a stored enum. The stored value is not changed."""
    if value is None:
        return ""
    if LANG != "zh-CN":
        return str(value)
    return mapping.get(value, str(value))


_STATUS = {
    "ghost": "故事线",
    "drafted": "草稿",
    "filled": "已填写",
    "qa_passed": "已通过检查",
    "needed": "待补充",
    "found_user": "来自用户",
    "found_web": "来自网页",
    "not_found": "未找到",
}
_KIND = {
    "user_provided": "用户提供",
    "web": "网页",
    "derived": "推导",
    "pasted_research": "粘贴的研究",
    "qa_answer": "问答",
    "file": "文件",
    "lead_message": "标题句",
    "estimate": "估算",
    "calculated": "计算所得",
    "input": "输入",
}
_TIER = {
    "T1": "T1·一手",
    "T2": "T2·研究机构",
    "T3": "T3·转述",
    "T4": "T4·不宜引用",
}
_GRADE = {
    "A": "A·已复核",
    "B": "B·待补证",
    "C": "C·置信度低",
    "E": "E·团队估算",
}
_ARCHETYPE = {
    "bar-ranking": "条形排序",
    "column-time-series": "柱状时间序列",
    "line-trend": "折线趋势",
    "stacked-column": "堆积柱",
    "stacked-100": "百分比堆积柱",
    "waterfall-bridge": "瀑布桥",
    "kpi-big-numbers": "大数字",
    "multi-chart-panel": "多图拼页",
    "comparison-table": "对比表",
    "harvey-ball-table": "哈维球表",
    "framework-pillars": "框架支柱",
    "process-flow": "流程",
    "timeline-roadmap": "时间路线",
    "matrix-2x2": "二乘二矩阵",
    "issue-tree": "议题树",
    "exec-summary": "执行摘要",
    "bullet-argument": "要点论证",
    "text-columns": "文字分栏",
    "numbered-levers": "编号杠杆",
    "case-example": "案例",
    "scatter-bubble": "散点气泡",
    "heatmap": "热力图",
    "survey-bars": "调查条形",
    "cost-curve": "成本曲线",
    "data-table": "数据表",
    "bar-table": "条形表",
    "dumbbell": "哑铃图",
    "map": "地图",
    "org-chart": "组织架构",
    "initiative-one-pager": "举措单页",
    "definition-table": "定义表",
    "quote-interview": "访谈引语",
    "statement": "陈述页",
    "calculation-bridge": "计算桥",
    "estimate-model": "估算模型",
    "cover": "封面",
    "agenda-tracker": "议程追踪",
    "section-divider": "章节分隔",
    "end-page": "结束页",
    "marimekko": "马利梅科",
    "donut": "环形图",
    "landscape": "格局图",
    "from-to": "从到对照",
    "venn": "维恩图",
}
_BY = {
    "verify.py": "verify.py",
    "verifier": "审阅者",
    "user": "用户",
}


def status_label(value):
    return label(_STATUS, value)


def kind_label(value):
    return label(_KIND, value)


def tier_label(value):
    return label(_TIER, value)


def grade_label(value):
    return label(_GRADE, value)


def archetype_label(value):
    return label(_ARCHETYPE, value)


def by_label(value):
    return label(_BY, value)


def grade_reason(reason):
    """Translate a grade.py reason for the workbook. English decks keep the original text."""
    if LANG != "zh-CN" or not reason:
        return reason
    if reason in _GRADE_REASONS:
        return _GRADE_REASONS[reason]
    if reason.startswith("derived; weakest input: "):
        return "推导；最弱输入：" + grade_reason(reason[len("derived; weakest input: "):])
    if reason.startswith("re-check: "):
        return "复核：" + reason[len("re-check: "):].replace("not found", "未找到").replace("unreachable", "无法访问")
    if reason.endswith(" source") and reason[:-7] in ("T1", "T2", "T3", "T4"):
        return reason[:-7] + " 来源"
    if reason.startswith("second source ") and " says " in reason:
        left, val = reason[len("second source "):].split(" says ", 1)
        return f"第二来源 {left} 给出 {val}"
    return reason
