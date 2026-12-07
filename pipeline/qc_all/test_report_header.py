from unittest.mock import patch

from report_header import (
    CODE_VALUE_PATTERN,
    HEADER_TOP_MIN_Y,
    extract_labeled_values,
    extract_same_line_labeled_values,
    find_cma_combination,
    guess_institution,
    guess_institution_display,
    normalize_institution_display_value,
    has_mark_text,
    has_nonnegative_mark_text,
    select_header_blocks,
    extract_report_issue_date,
)


def main():
    blocks = [
        {"text": "示例纤维检验中心", "mid_y": 0.91, "x": 0.04},
        {"text": "CMA 290000000001", "mid_y": 0.87, "x": 0.36},
        {"text": "CNAS L0001", "mid_y": 0.86, "x": 0.74},
        {"text": "报告页脚", "mid_y": 0.08, "x": 0.45},
    ]
    selected = select_header_blocks(blocks)
    texts = {block["text"] for block in selected}
    assert "示例纤维检验中心" in texts
    assert "CMA 290000000001" in texts
    assert "CNAS L0001" in texts
    assert "报告页脚" not in texts
    assert {block["x"] for block in selected} == {0.04, 0.36, 0.74}
    number, degraded_mark = find_cma_combination([
        {"text": "MA", "mid_x": 0.60, "mid_y": 0.79, "confidence": 1},
        {"text": "290000000001", "mid_x": 0.604, "mid_y": 0.69, "confidence": 1},
    ])
    assert (number, degraded_mark) == ("290000000001", "MA")
    assert find_cma_combination([
        {"text": "MA", "mid_x": 0.20, "mid_y": 0.79, "confidence": 1},
        {"text": "290000000001", "mid_x": 0.80, "mid_y": 0.69, "confidence": 1},
    ]) == ("", "")

    # Stylized CMA logos are often recognized as low-confidence MA/MMA while
    # the aligned 12-digit qualification number remains clear.
    assert find_cma_combination([
        {"text": "MA", "mid_x": 0.169, "mid_y": 0.662, "confidence": 0.30, "width": 0.087},
        {"text": "290000000002", "mid_x": 0.169, "mid_y": 0.568, "confidence": 1, "width": 0.097},
    ]) == ("290000000002", "MA")
    assert find_cma_combination([
        {"text": "MMA", "mid_x": 0.724, "mid_y": 0.822, "confidence": 0.30, "width": 0.055},
        {"text": "2900 0000 0003", "mid_x": 0.725, "mid_y": 0.740, "confidence": 1, "width": 0.061},
    ]) == ("290000000003", "MMA")
    assert find_cma_combination([
        {"text": "MRA", "mid_x": 0.60, "mid_y": 0.79, "confidence": 1},
        {"text": "290000000001", "mid_x": 0.60, "mid_y": 0.69, "confidence": 1},
    ]) == ("", "")
    assert find_cma_combination([
        {"text": "MA", "mid_x": 0.60, "mid_y": 0.79, "confidence": 0.3, "width": 0.08},
        {"text": "10000000000", "mid_x": 0.60, "mid_y": 0.69, "confidence": 1, "width": 0.08},
    ]) == ("", "")
    assert find_cma_combination([
        {"text": "MA", "confidence": 0.3},
        {"text": "290000000001", "confidence": 1},
    ]) == ("", "")
    assert find_cma_combination([
        {"text": "MA", "mid_x": 0.50, "mid_y": 0.79, "confidence": 0.3, "width": 0.02},
        {"text": "290000000001", "mid_x": 0.58, "mid_y": 0.69, "confidence": 1, "width": 0.02},
    ]) == ("", "")
    assert has_mark_text("通过CMA资质认定", "CMA")
    assert not has_nonnegative_mark_text("未获得CMA 290000000001", "CMA")
    assert not has_nonnegative_mark_text("CMA不适用本检测项目", "CMA")

    assert guess_institution(
        "示例甲检验检测认证集团有限公司\t中国认可\n示例甲\tMA\t国际互认"
    ) == "示例甲检验检测认证集团有限公司"
    assert guess_institution(
        "供应商名称 示例乙针织有限公司\n"
        "Example Testing Services Ltd.\n"
        "示例丙质量技术服务有限公司\n"
        "示例丙质量技术服务有限公司"
    ) == "示例丙质量技术服务有限公司"
    assert guess_institution(
        "中国认可\t示例合成材料股份有限公司检测实验室\nCNAS L00002"
    ) == "示例合成材料股份有限公司检测实验室"
    assert guess_institution("批准签发 示例检测技术有限公司") == "示例检测技术有限公司"
    assert guess_institution("示例工业产品：\t检测中心") == "示例工业产品检测中心"
    assert guess_institution("匦\t示例工业产品检测中心") == "示例工业产品检测中心"
    assert guess_institution("DEMO示例检测\n示例品标检测技术有限公司") == "示例品标检测技术有限公司"
    assert guess_institution("MAug示例甲品检（示例区）检测服务有限公司") == "示例甲品检（示例区）检测服务有限公司"
    assert guess_institution("委托方\t浙江某某检测技术有限公司") == "机构名称待确认"
    assert guess_institution("生产单位\n上海某某质量检测有限公司") == "机构名称待确认"
    assert guess_institution("生产单位/地址\n__QC_SOURCE_BREAK__\n示例检测认证股份有限公司") == "示例检测认证股份有限公司"
    assert guess_institution("示例高质量服饰有限公司") == "机构名称待确认"
    assert guess_institution("某某设计中心") == "机构名称待确认"
    assert guess_institution("附设机构 示例运动器材质量检验检测中心（示例区）") == "机构名称待确认"
    with patch("report_header._INSTITUTION_PREFIXES", ("Demo样例",)):
        assert guess_institution("Demo样例示例纺织有限公司检测中心") == "示例纺织有限公司检测中心"
    assert guess_institution("CNAS L1234\t示例檢驗科技股份有限公司") == "示例检验科技股份有限公司"
    assert guess_institution("示例纺织有限公司\n测试中心") == "示例纺织有限公司测试中心"
    aliases = (
        (r"laboratory\.example\.test", "示例甲检验认证股份有限公司"),
        (r"EXL\s*示例乙", "示例乙检验集团有限公司"),
    )
    with patch("report_header._INSTITUTION_DISPLAY_ALIASES", aliases):
        assert guess_institution_display("防伪查询网址 https://laboratory.example.test") == "示例甲检验认证股份有限公司"
        assert guess_institution_display("检测 EXL示例乙") == "示例乙检验集团有限公司"
    assert guess_institution_display("委托方 Demo 样例") == "未识别"
    assert guess_institution_display("实验室的说明如下") == "未识别"
    assert guess_institution_display("DEMO-SAMPLE-0001 290000000003") == "未识别"
    assert guess_institution_display("只有报告编号 A123456") == "未识别"
    assert guess_institution("生产单位\n\n上海某某质量检测有限公司") == "机构名称待确认"
    assert normalize_institution_display_value("机构名称待确认") == "未识别"
    assert normalize_institution_display_value("") == "未识别"
    assert guess_institution(
        "国家某某产品质量检验检测中心\n"
        "某省纺织产品质量监督检验研究院 批准人：张三\n"
        "某省纺织产品质量监督检验研究院 地址：某市"
    ) == "某省纺织产品质量监督检验研究院"
    issue_date, status, label, original, reason, candidates = extract_report_issue_date({
        "pages": [{
            "page": 1,
            "text": "检测日期 2030.03.03；复检 检测日期 2030.03.07 检测类别 委托检测",
        }]
    })
    assert issue_date == "2030-03-07"
    assert status == "已识别"
    assert label == "检测日期"
    assert "2030-03-03; 2030-03-07" in reason
    assert {"2030-03-03", "2030-03-07"}.issubset({candidate["date"] for candidate in candidates})
    assert extract_labeled_values(
        "产品款号或货号： 款号：200000000007\n版单号：001AB- CD-001\n年/季度：2026/Q4",
        [r"版单号"],
        CODE_VALUE_PATTERN,
    ) == ["001AB-CD-001"]
    assert extract_labeled_values(
        "产品款号或货号： 款号：200000000007\n版单号：001AB-CD-001\n年/季度：2026/Q4",
        [r"版单号"],
        CODE_VALUE_PATTERN,
    ) == ["001AB-CD-001"]
    assert extract_labeled_values(
        "版单号：001AB-CD-001 年/季度：2026/Q4 颜色：绿色调00003",
        [r"版单号"],
        CODE_VALUE_PATTERN,
    ) == ["001AB-CD-001"]
    assert extract_same_line_labeled_values(
        "版单号：001AB- CD-001 特殊补充字段",
        [r"版单号"],
        stop_labels=(r"年/季度", r"颜色"),
    ) == ["001AB-CD-001"]
    assert extract_same_line_labeled_values(
        "版单号：002CD-EF-002 面料编号：000000001AB 批次号：",
        [r"版单号"],
    ) == ["002CD-EF-002"]
    assert extract_same_line_labeled_values(
        "版单号：002CD-EF-002面料编号：—",
        [r"版单号"],
        stop_labels=(r"面料编号", r"物料编号", r"料号"),
    ) == ["002CD-EF-002"]
    assert extract_same_line_labeled_values("版单号：A1 中文说明", [r"版单号"]) == ["A1"]
    assert extract_same_line_labeled_values("版单号：ABC 中文说明", [r"版单号"]) == ["ABC"]
    assert extract_same_line_labeled_values("版单号：ABC- 中文说明", [r"版单号"]) == ["ABC"]
    assert extract_same_line_labeled_values("版单号：AB.12+CD(3)中文说明", [r"版单号"]) == ["AB"]
    assert extract_same_line_labeled_values("版单号：AB 12/3下一字段", [r"版单号"]) == ["AB12/3"]
    assert extract_same_line_labeled_values(
        "版单号：001AB-CD-001 年/季度：2026/Q4 颜色：绿色调00003",
        [r"版单号"],
        stop_labels=(r"年/季度", r"颜色"),
    ) == ["001AB-CD-001"]
    invalid_date = extract_report_issue_date({
        "pages": [{"page": 1, "text": "报告签发日期：2026-02-31"}],
    })
    assert invalid_date[0] == ""
    assert invalid_date[1] == "待复核"
    assert "非法日历日期" in invalid_date[4]
    leap_date = extract_report_issue_date({
        "pages": [{"page": 1, "text": "报告签发日期：2024-02-29"}],
    })
    assert leap_date[0:3] == ("2024-02-29", "已识别", "报告签发日期")
    unrelated_invalid = extract_report_issue_date({
        "pages": [{"page": 1, "text": "报告签发日期：2026-01-10；样品日期：2026-02-31"}],
    })
    assert unrelated_invalid[0:3] == ("2026-01-10", "已识别", "报告签发日期")
    lower_priority_valid = extract_report_issue_date({
        "pages": [{"page": 1, "text": "报告签发日期：2026-02-31；出具日期：2026-02-28"}],
    })
    assert lower_priority_valid[0:3] == ("2026-02-28", "已识别", "出具日期")
    assert "已排除非法日期候选" in lower_priority_valid[4]
    table_layout = extract_report_issue_date({
        "pages": [{
            "page": 1,
            "text": "来样/检测开始日期 签发日期 委托检验 2030-01-10 2030-01-13 Test Type Date Issued",
        }],
    })
    assert table_layout[0:3] == ("2030-01-13", "已识别", "报告签发日期")
    later_page_valid = extract_report_issue_date({
        "pages": [
            {"page": 1, "text": "报告签发日期：2026-02-31"},
            {"page": 2, "text": "报告签发日期：2026-02-28"},
        ],
    })
    assert later_page_valid[0:3] == ("2026-02-28", "已识别", "报告签发日期")
    production_date = extract_report_issue_date({
        "pages": [{"page": 1, "text": "报告签发日期：2026-01-10；生产日期：2026-12-31"}],
    })
    assert production_date[0:3] == ("2026-01-10", "已识别", "报告签发日期")
    print_date = extract_report_issue_date({
        "pages": [{"page": 1, "text": "报告签发日期：2026-01-10 打印日期：2026-12-31"}],
    })
    assert print_date[0:3] == ("2026-01-10", "已识别", "报告签发日期")
    print(f"report header contract ok: min_y={HEADER_TOP_MIN_Y}, full_width_blocks={len(selected)}")


if __name__ == "__main__":
    main()
