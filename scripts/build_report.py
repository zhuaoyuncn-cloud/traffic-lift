"""将已从当周分表核对的 JSON 写入学院周通报模板。"""
import argparse
import json
import re
from collections import defaultdict
from copy import deepcopy
from datetime import date
from itertools import groupby
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph


SECTIONS = ("时政学习", "晚自习", "早操", "宿舍卫生", "教室卫生", "宿舍安全")
MAJORS = ("机械", "机工", "智造", "成型", "型职贯", "机职贯")
SHORT_MAJORS = {"型职": "型职贯", "机职": "机职贯"}
ATTENDANCE_LABELS = ("全班未上早自习", "未发考勤班级")
STUDY_ABSENCES = {"旷", "旷时政学习", "旷时政", "旷政治学习", "旷政治理论学习"}
DOUBLE_SPACE = "  "
TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "weekly.docx"


def chinese_week(n):
    digits = "零一二三四五六七八九"
    if type(n) is not int or not 1 <= n <= 99:
        raise ValueError("周次应为 1 至 99 的整数")
    tens, units = divmod(n, 10)
    return ((digits[tens] if tens > 1 else "") + "十" if tens else "") + (digits[units] if units else "")


def class_parts(value):
    match = re.fullmatch(r"(\D+)(\d+)", re.sub(r"\s", "", value).removesuffix("班"))
    if not match or SHORT_MAJORS.get(match[1], match[1]) not in MAJORS:
        raise ValueError(f"请核对班级 {value!r}")
    return match.groups()


def class_key(value):
    return tuple((MAJORS.index(SHORT_MAJORS.get(m, m)), int(n)) for m, n in map(class_parts, value.split("、")))


def class_label(value):
    return "、".join((DOUBLE_SPACE.join(m) if len(m) == 2 else m) + n
                    for m, n in map(class_parts, value.split("、")))


def day(value):
    if not value:
        return ""
    d = date.fromisoformat(value)
    return f"{d.month}月{d.day}日"


def name_token(name):
    if not isinstance(name, str) or not name.strip():
        raise ValueError("姓名不能为空")
    name = name.strip()
    if re.fullmatch(r"[\u3400-\u9fff]{2}", name):
        name = DOUBLE_SPACE.join(name)
    return name


def write_line(p, tokens, class_label_font=None, compact_roster=False):
    # 16 磅正文可用约 25.9 个全角字。留出字体替换和标点压缩的余量。
    # 姓名是完整 token，行末放不下时，在姓名前插入 Word 软换行。
    used = 0
    line = []
    def width_of(text):
        return sum(0.5 if c.isascii() and (c == " " or c.isdigit()) else 1 for c in text)

    line_width = 25 if compact_roster else 24
    if class_label_font is not None:
        (label, _), *tokens = tokens
        indent_chars = max(6, width_of(label) + 0.5)
        # 多班并列的标签过宽时独占首行，给名单留出足够宽度。
        separate = indent_chars > line_width / 2
        if separate:
            indent_chars = 1
        indent = Pt(indent_chars * class_label_font)
        fmt = p.paragraph_format
        fmt.left_indent = indent
        fmt.first_line_indent = -indent
        if separate:
            p.add_run(label).add_break()
        else:
            fmt.tab_stops.add_tab_stop(indent)
            p.add_run(label + "\t")
        line_width -= indent_chars

    # 标准图的纯名单首行放三个常规姓名，续行用足班名右侧的宽度。
    available = min(11, line_width) if compact_roster else line_width
    for i, (s, atomic) in enumerate(tokens):
        for chunk in ([s] if atomic else s):
            width = width_of(chunk)
            if width > 24:
                raise ValueError(f"单个姓名超过正文行宽，请核对：{s}")
            if used and used + width > available and chunk != "；":
                p.add_run("".join(line).rstrip()).add_break()
                line.clear()
                used = 0
                available = line_width
            if not used and chunk == " ":
                continue
            line.append(chunk)
            used += width
        if s == "；":
            next_width = 0
            for j in range(i + 1, len(tokens)):
                if tokens[j][0] == "；":
                    break
                next_width += width_of(tokens[j][0])
            if used + next_width > line_width:
                p.add_run("".join(line)).add_break()
                line.clear()
                used = 0
    p.add_run("".join(line))


def time_label(r):
    return day(r.get("date")) or r.get("period", "")


def details(rows, prefix="", include_issue=True, include_date=False, include_room=False):
    tokens = [(prefix, False)]
    for i, r in enumerate(rows):
        fields = [time_label(r) if include_date else "", r.get("room", "") if include_room else "",
                  r.get("bed", "")]
        parts = [(v, False) for v in fields if v]
        parts.extend((name_token(n), True) for n in r.get("names", []))
        if include_issue:
            parts.append((r["issue"], False))
        for j, part in enumerate(parts):
            if i or j:
                between_names = tokens[-1][1] and part[1]
                tokens.append((DOUBLE_SPACE if between_names else " ", False))
            tokens.append(part)
    return tokens


def grouped(rows, key):
    groups = defaultdict(list)
    for r in rows:
        groups[r[key]].append(r)
    return groups


def evening_groups(records, dated):
    # 先按人员归集，再合列问题完全相同的人员。地点、床位或检查批次不同要分开。
    issues = defaultdict(list)
    order = []
    for i, r in enumerate(records):
        location = (r.get("room", ""), r.get("bed", ""), r.get("check", ""))
        if not r.get("names"):
            order.append((None, r))
            continue
        for name in r["names"]:
            key = (location, name, None if dated or r.get("check") else i)
            if key not in issues:
                order.append((key, r))
            issues[key].append(r["issue"])

    groups = []
    by_problems = {}
    for key, r in order:
        if key is None:
            groups.append(r)
            continue
        location, name, batch = key
        problems = tuple(issues[key])
        group_key = (location, batch, problems)
        if group_key not in by_problems:
            group = dict(r, names=[], issue="、".join(problems))
            groups.append(group)
            by_problems[group_key] = group
        by_problems[group_key]["names"].append(name)
    return groups


def separated(clauses, prefix=""):
    tokens = [(prefix, False)]
    for i, clause in enumerate(clauses):
        if i:
            tokens.append(("；", False))
        tokens.extend(clause)
    return tokens


def section_lines(section, rows, date_in_heading=False):
    if not rows:
        raise ValueError(f"{section} 空列表含义不明，已确认无问题请填“无”")
    normalized = []
    shared_findings = set()
    for r in rows:
        if not r["issue"].strip() or not isinstance(r.get("names", []), list):
            raise ValueError(f"{section} 的问题或姓名格式有误")
        day(r.get("date"))
        classes = sorted({"".join(class_parts(c)) for c in r["class"].split("、")}, key=class_key)
        if section in ("宿舍卫生", "宿舍安全") and len(classes) > 1:
            finding = (tuple(classes), r["room"], r.get("date"), r.get("period"), r.get("check"),
                       r.get("bed"), tuple(sorted(r.get("names", []))), r["issue"])
            if finding in shared_findings:
                continue
            shared_findings.add(finding)
        normalized.append(dict(r, **{"class": "、".join(classes)}))
    rows = sorted(normalized, key=lambda r: class_key(r["class"]))
    if section in ("晚自习", "早自习"):
        batches = defaultdict(list)
        for r in rows:
            dt = r.get("date") or ""
            batches[(dt, "" if dt else r.get("period", ""))].append(r)
        for (dt, period), items in sorted(batches.items(), key=lambda pair: (not pair[0][0], pair[0])):
            heading = day(dt) or period
            if heading or len(batches) > 1:
                yield [((heading or "具体日期未注明") + "：", False)]
            if section == "早自习":
                for issue, findings in grouped(items, "issue").items():
                    if issue in ATTENDANCE_LABELS and all(not any(r.get(k) for k in ("names", "bed", "room")) for r in findings):
                        checks = defaultdict(list)
                        for r in findings:
                            checks[r.get("check")].append(r)
                        for batch in checks.values():
                            classes = sorted({cls for r in batch for cls in r["class"].split("、")}, key=class_key)
                            yield [(issue + "：", False)] + [
                                (cls + ("、" if i < len(classes) - 1 else ""), True)
                                for i, cls in enumerate(classes)
                            ]
                    else:
                        yield [(issue + "：", False)]
                        for r in findings:
                            yield details([r], class_label(r["class"]) + "：", include_issue=False, include_room=True)
                continue
            for cls, records in grouped(items, "class").items():
                clauses = (details([g], include_room=True) for g in evening_groups(records, bool(dt)))
                yield separated(clauses, class_label(cls) + "：")
        return
    if section == "时政学习":
        for cls, items in grouped(rows, "class").items():
            clauses = []
            # 逐人录入和整组录入的同一次旷课名单应使用相同的姓名间距。
            def finding_key(r):
                return (r["issue"].strip().rstrip("：:"), bool(r.get("names")), r.get("date"),
                        r.get("period"), r.get("check"), r.get("room"), r.get("bed"))

            for (issue, named, *_), batch in groupby(items, key=finding_key):
                records = list(batch)
                if named and issue in STUDY_ABSENCES:
                    roster = dict(records[0], names=[n for r in records for n in r["names"]])
                    clauses.append(details([roster], include_issue=False, include_date=not date_in_heading, include_room=True))
                    continue
                if not named:
                    count = re.fullmatch(r"(旷.*?)\s*([0-9零〇一二两三四五六七八九十百千]+)\s*人", issue)
                    if count and count[1] in STUDY_ABSENCES:
                        records = [dict(r, issue=f"旷{count[2]}人") for r in records]
                for r in records:
                    prefix = issue + "：" if named else ""
                    clauses.append(details([r], prefix, include_issue=not named,
                                           include_date=not date_in_heading, include_room=True))
            yield separated(clauses, class_label(cls) + "：")
        return
    if section in ("宿舍卫生", "宿舍安全", "教室卫生"):
        for cls, items in grouped(rows, "class").items():
            label = class_label(cls) + "："
            if section != "宿舍安全":
                yield [(label, False)]
            for room, records in grouped(items, "room").items():
                if not room.strip():
                    raise ValueError(f"{section} 缺少地点")
                if section == "宿舍卫生":
                    # 每个子句自带床位及责任人，不跨检查合并床位。
                    clauses = (details([r], include_date=True) for r in records)
                    yield separated(clauses, room + "：")
                elif section == "宿舍安全":
                    for r in records:
                        tokens = [(label + room, False)]
                        for i, name in enumerate(r.get("names", [])):
                            tokens.extend([(DOUBLE_SPACE if i else " ", False), (name_token(name), True)])
                        if r.get("bed"):
                            tokens.append((" " + r["bed"], False))
                        tokens.append((" " + r["issue"], False))
                        when = time_label(r)
                        if when:
                            tokens.append((f"（{when}）", False))
                        yield tokens
                else:
                    yield [(room + "：", False)]
                    for r in records:
                        yield details([r], include_date=True)
        return
    by_issue = grouped(rows, "issue")
    for issue in sorted(by_issue, key=lambda s: {"旷操": 0, "迟到": 1}.get(s, 2)):
        yield [(issue + "：", False)]
        for cls, records in grouped(by_issue[issue], "class").items():
            label = class_label(cls) + "："
            if all(r.get("names") and not r.get("room") and not r.get("bed") and not time_label(r) for r in records):
                yield details(records, label, include_issue=False)
            else:
                for r in records:
                    yield details([r], label, include_issue=False, include_date=True, include_room=True)


def build(data, folder):
    week = chinese_week(data["week"])
    grade = str(data["grade"])
    if not re.fullmatch(r"\d{2}|\d{4}", grade):
        raise ValueError("年级应为两位或四位阿拉伯数字")
    issued = date.fromisoformat(data["issued"])
    sections = set(data["sections"])
    if "早自习" in sections and "section_order" in data:
        if not sections.issubset((*SECTIONS, "早自习")):
            raise ValueError("早自习样表含未识别的板块")
    elif sections != set(SECTIONS):
        raise ValueError("六个板块必须齐全；缺表请先核实")
    doc = Document(TEMPLATE)
    slots = {p.text: p for p in doc.paragraphs if p.text.startswith("{{")}
    title = slots["{{周标题}}"]
    signature_date = slots["{{日期}}"]
    anchor = slots["{{板块}}"]
    title.runs[0].text = f"第{week}周通报"
    signature_date.runs[0].text = f"{issued.year}年{issued.month}月{issued.day}日"

    def insert(prototype, tokens, keep=False, hanging_class=False, compact_roster=False):
        element = deepcopy(prototype._p)
        element.attrib.pop(qn("w14:paraId"), None)
        anchor._p.addprevious(element)
        p = Paragraph(element, anchor._parent)
        p.clear()
        p.paragraph_format.keep_with_next = keep
        label_font = prototype.runs[0].font.size.pt if hanging_class else None
        write_line(p, tokens, class_label_font=label_font, compact_roster=compact_roster)
        for run in p.runs:
            run._r.insert(0, deepcopy(prototype.runs[0]._r.rPr))

    section_order = data.get("section_order", SECTIONS)
    if len(section_order) != len(sections) or set(section_order) != sections:
        raise ValueError("板块顺序须完整列出本次通报的板块，每项一次")
    for section in section_order:
        head = slots["{{宿舍板块}}"] if section in ("宿舍卫生", "宿舍安全") else anchor
        body = slots["{{明细}}"] if section in ("晚自习", "早自习") else slots["{{固定行距明细}}"]
        rows = data["sections"][section]
        if rows == "无":
            insert(head, [(section + "：无", False)])
            continue
        dates = {r.get("date") for r in rows} if section == "时政学习" else set()
        common_date = dates.pop() if len(dates) == 1 else None
        title_text = f"{section}（{day(common_date)}）" if common_date else section
        insert(head, [(title_text + "：", False)], True)
        for tokens in section_lines(section, rows, date_in_heading=bool(common_date)):
            heading = len(tokens) == 1 and tokens[0][0].endswith("：")
            pure_roster = section == "时政学习" and all(atomic or not s.strip() for s, atomic in tokens[1:])
            insert(body, tokens, heading, hanging_class=section in ("时政学习", "早自习", "晚自习") and not heading,
                   compact_roster=pure_roster)
    for p in (anchor, slots["{{明细}}"], slots["{{宿舍板块}}"], slots["{{固定行距明细}}"]):
        p._p.getparent().remove(p._p)
    output = folder / f"工程机械学院{grade}级第{week}周通报.docx"
    with output.open("xb") as f:
        doc.save(f)
    return output


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output_directory", type=Path)
    args = parser.parse_args()
    print(build(json.loads(args.input.read_text(encoding="utf-8-sig")), args.output_directory))
