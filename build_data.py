# -*- coding: utf-8 -*-
"""
build_data.py
解析初中英语非谓语动词讲义（docx）与清洗补全包（json），按真实元素顺序提取、
清洗、合并，输出离线网页可直接引入的 data.js。

输出：window.GRAMMAR_DATA = {...};
"""

from __future__ import annotations

import json
import re
import subprocess
import sys
from pathlib import Path

BASE = Path(r"C:\Users\user\Desktop\AI\英语")
DOCX_PATH = BASE / "初中英语非谓语动词完整表格汇总版.docx"
BANK_PATH = BASE / "non_finite_verbs_cleaned_bank.json"
OUTPUT_PATH = BASE / "data.js"


def ensure_python_docx():
    try:
        import docx  # noqa: F401
    except ImportError:
        print("[依赖] 未检测到 python-docx，正在自动安装...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
        import docx  # noqa: F401
    print("[依赖] python-docx 已就绪")


ensure_python_docx()

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


SECTION_DEFS = [
    {
        "id": "infinitive",
        "nav": "一、动词不定式 (to do)",
        "title": "动词不定式（to do）",
        "knowledge": "3.1",
        "exampleSubs": ["3.2", "3.3", "3.4", "3.5", "3.6", "3.7"],
        "mcSub": "3.8",
        "blankSub": "3.9",
        "translationSub": "3.10",
        "bankKey": "3.9_infinitive",
        "expectedExamples": 240,
    },
    {
        "id": "gerund",
        "nav": "二、动名词 (doing)",
        "title": "动名词（doing）",
        "knowledge": "4.1",
        "exampleSubs": ["4.2", "4.3", "4.4", "4.5"],
        "mcSub": "4.6",
        "blankSub": "4.7",
        "translationSub": "4.8",
        "bankKey": "4.7_gerund",
        "expectedExamples": 160,
    },
    {
        "id": "present_participle",
        "nav": "三、现在分词 (doing)",
        "title": "现在分词（doing）",
        "knowledge": "5.1",
        "exampleSubs": ["5.2", "5.3", "5.4", "5.5"],
        "mcSub": "5.6",
        "blankSub": "5.7",
        "translationSub": "5.8",
        "bankKey": "5.7_present_participle",
        "expectedExamples": 160,
    },
    {
        "id": "past_participle",
        "nav": "四、过去分词 (done)",
        "title": "过去分词（done）",
        "knowledge": "6.1",
        "exampleSubs": ["6.2", "6.3", "6.4", "6.5"],
        "mcSub": "6.6",
        "blankSub": "6.7",
        "translationSub": "6.8",
        "bankKey": "6.7_past_participle",
        "expectedExamples": 160,
    },
]

KNOWLEDGE_SUBS = {"3.1", "4.1", "5.1", "6.1", "7.1"}
EXAMPLE_SUBS = {
    sub for sd in SECTION_DEFS for sub in sd["exampleSubs"]
}
MC_SUBS = {sd["mcSub"] for sd in SECTION_DEFS}
BLANK_SUBS = {sd["blankSub"] for sd in SECTION_DEFS}
TRANSLATION_SUBS = {sd["translationSub"] for sd in SECTION_DEFS}
ALL_SUBS = KNOWLEDGE_SUBS | EXAMPLE_SUBS | MC_SUBS | BLANK_SUBS | TRANSLATION_SUBS | {"7.2"}

SUB_TO_SECTION = {
    sub: sd["id"]
    for sd in SECTION_DEFS
    for sub in (
        sd["knowledge"],
        *sd["exampleSubs"],
        sd["mcSub"],
        sd["blankSub"],
        sd["translationSub"],
    )
}
SUB_TO_SECTION["7.1"] = "comprehensive"
SUB_TO_SECTION["7.2"] = "comprehensive"

SECTION_ID_TO_BANK_KEY = {sd["id"]: sd["bankKey"] for sd in SECTION_DEFS}
BANK_KEY_TO_SECTION = {v: k for k, v in SECTION_ID_TO_BANK_KEY.items()}

OPTION_PATTERN = re.compile(r"(?:^|(?<=\s))([A-D])[.．、]\s*")
ANSWER_PATTERN = re.compile(r"^答案[：:]\s*([A-D])\s*解析[：:]\s*(.*)$", re.S)
SUBHEADING_PATTERN = re.compile(r"^(\d+\.\d+)\s+(.+)$")


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def require(condition: bool, message: str) -> None:
    if not condition:
        print(f"[校验失败] {message}")
        raise SystemExit(1)


def table_matrix(table: Table) -> list[list[str]]:
    return [[norm(cell.text) for cell in row.cells] for row in table.rows]


def parse_answer(cell_text: str) -> tuple[str, str]:
    text = norm(cell_text)
    match = ANSWER_PATTERN.match(text)
    require(match is not None, f"无法解析答案与解析字段：{text[:120]}")
    return match.group(1), norm(match.group(2))


def parse_options(question_text: str) -> tuple[str, dict[str, str]]:
    text = norm(question_text)
    matches = list(OPTION_PATTERN.finditer(text))
    require(bool(matches), f"题目中未识别到选项：{text[:120]}")
    letters = [m.group(1) for m in matches]
    require(letters == sorted(set(letters)), f"选项顺序异常：{letters} | {text[:120]}")

    stem = text[: matches[0].start()].strip()
    options: dict[str, str] = {}
    for idx, match in enumerate(matches):
        start = match.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        options[match.group(1)] = text[start:end].strip()
    require(bool(stem), f"题干为空：{text[:120]}")
    require(all(options.values()), f"存在空选项：{text[:120]}")
    return stem, options


def parse_mc_table(matrix: list[list[str]], sub: str, kind: str) -> list[dict]:
    require(len(matrix) >= 2 and len(matrix[0]) >= 3, f"{sub} 选择题表格结构异常")
    out: list[dict] = []
    for row in matrix[1:]:
        require(len(row) >= 3, f"{sub} 选择题列数异常：{row}")
        original_id = int(norm(row[0]))
        full_question = norm(row[1])
        answer, explanation = parse_answer(row[2])
        stem, options = parse_options(full_question)
        require(answer in options, f"{sub} 第{original_id}题答案 {answer} 不在选项中")
        out.append(
            {
                "subSection": sub,
                "sectionId": SUB_TO_SECTION.get(sub, "comprehensive"),
                "type": kind,
                "originalId": original_id,
                "id": original_id,
                "key": f"{kind}-{sub}-{original_id}",
                "question": stem,
                "options": options,
                "answer": answer,
                "explanation": explanation,
            }
        )
    return out


def parse_example_table(matrix: list[list[str]], sub: str) -> list[dict]:
    require(len(matrix) >= 2 and len(matrix[0]) >= 3, f"{sub} 例句表格结构异常")
    require(matrix[0][1] == "英文例句" and matrix[0][2] == "中文翻译", f"{sub} 例句表头异常：{matrix[0]}")
    out: list[dict] = []
    for row in matrix[1:]:
        require(len(row) >= 3, f"{sub} 例句列数异常：{row}")
        item_id = int(norm(row[0]))
        en, zh = norm(row[1]), norm(row[2])
        require(bool(en) and bool(zh), f"{sub} 第{item_id}句中英任一为空")
        out.append(
            {
                "subSection": sub,
                "sectionId": SUB_TO_SECTION.get(sub),
                "id": item_id,
                "en": en,
                "zh": zh,
            }
        )
    return out


def parse_translation_table(matrix: list[list[str]], sub: str) -> list[dict]:
    require(len(matrix) >= 2 and len(matrix[0]) >= 3, f"{sub} 中译英表格结构异常")
    out: list[dict] = []
    for row in matrix[1:]:
        require(len(row) >= 3, f"{sub} 中译英列数异常：{row}")
        item_id = int(norm(row[0]))
        prompt, reference = norm(row[1]), norm(row[2])
        require(bool(prompt) and bool(reference), f"{sub} 第{item_id}题中文或参考译文为空")
        out.append(
            {
                "subSection": sub,
                "sectionId": SUB_TO_SECTION.get(sub),
                "id": item_id,
                "key": f"translation-{sub}-{item_id}",
                "prompt": prompt,
                "reference": reference,
            }
        )
    return out


def parse_knowledge_table(matrix: list[list[str]], sub: str) -> dict:
    require(len(matrix) >= 2, f"{sub} 知识点表格为空")
    headers = matrix[0]
    rows = [row for row in matrix[1:] if any(row)]
    require(all(len(row) == len(headers) for row in rows), f"{sub} 知识点表格列数不一致")
    return {"subSection": sub, "headers": headers, "rows": rows}


def main() -> None:
    require(DOCX_PATH.exists(), f"未找到输入文件：{DOCX_PATH}")
    require(BANK_PATH.exists(), f"未找到输入文件：{BANK_PATH}")

    bank = json.loads(BANK_PATH.read_text(encoding="utf-8"))
    doc = Document(str(DOCX_PATH))

    section_titles: dict[str, str] = {}
    single_tables: dict[str, dict] = {}
    knowledge_tables: dict[str, dict] = {}
    examples: list[dict] = []
    mc_questions: list[dict] = []
    translations: list[dict] = []
    doc_fill_questions: dict[str, list[str]] = {}
    comprehensive_raw: list[dict] = []

    table_count = 0
    processed_tables = 0
    pending_single: str | None = None
    current_sub: str | None = None

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            text = norm(Paragraph(child, doc).text)
            if not text:
                continue
            if text.startswith("一、核心对比总表"):
                pending_single, current_sub = "core", None
                continue
            if text.startswith("二、通用易错点汇总"):
                pending_single, current_sub = "common", None
                continue
            if re.match(r"^[一二三四五六七]、", text):
                pending_single, current_sub = None, None
                continue
            match = SUBHEADING_PATTERN.match(text)
            if match:
                current_sub = match.group(1)
                section_titles[current_sub] = norm(match.group(2))
                pending_single = None
            continue

        if child.tag != qn("w:tbl"):
            continue

        table_count += 1
        matrix = table_matrix(Table(child, doc))
        require(bool(matrix), f"第{table_count}张表格为空")

        if pending_single:
            single_tables[pending_single] = parse_knowledge_table(matrix, pending_single)
            pending_single = None
            processed_tables += 1
        elif current_sub in KNOWLEDGE_SUBS:
            knowledge_tables[current_sub] = parse_knowledge_table(matrix, current_sub)
            processed_tables += 1
        elif current_sub in EXAMPLE_SUBS:
            examples.extend(parse_example_table(matrix, current_sub))
            processed_tables += 1
        elif current_sub in MC_SUBS:
            mc_questions.extend(parse_mc_table(matrix, current_sub, "multiple_choice"))
            processed_tables += 1
        elif current_sub in BLANK_SUBS:
            doc_fill_questions[current_sub] = [norm(row[1]) for row in matrix[1:]]
            processed_tables += 1
        elif current_sub in TRANSLATION_SUBS:
            translations.extend(parse_translation_table(matrix, current_sub))
            processed_tables += 1
        elif current_sub == "7.2":
            comprehensive_raw = parse_mc_table(matrix, "7.2", "comprehensive")
            processed_tables += 1
        else:
            raise SystemExit(f"[解析失败] 未识别表格归属：current_sub={current_sub}, header={matrix[0]}")

    expected_table_count = 2 + 5 + len(EXAMPLE_SUBS) + len(MC_SUBS) + len(BLANK_SUBS) + len(TRANSLATION_SUBS) + 1
    require(table_count == expected_table_count, f"表格总数 {table_count}，预期 {expected_table_count}")
    require(processed_tables == table_count, f"处理表格 {processed_tables} 张，实际表格 {table_count} 张")
    require(set(single_tables) == {"core", "common"}, "核心对比总表/通用易错点未完整提取")
    require(set(knowledge_tables) == KNOWLEDGE_SUBS, f"知识点表格缺失：{KNOWLEDGE_SUBS - set(knowledge_tables)}")
    require(set(doc_fill_questions) == BLANK_SUBS, "原始填空表未全部定位")
    require(set(section_titles) == ALL_SUBS, f"章节标题缺失：{ALL_SUBS - set(section_titles)}")

    require(set(bank["fill_in_blanks"]) == set(BANK_KEY_TO_SECTION), "清洗包填空板块与预期不一致")
    fill_questions: list[dict] = []
    fill_replacement_differences = 0
    for bank_key, section_id in BANK_KEY_TO_SECTION.items():
        sub = next(sd["blankSub"] for sd in SECTION_DEFS if sd["id"] == section_id)
        items = bank["fill_in_blanks"][bank_key]
        require(len(items) == 50, f"{bank_key} 应有50题，实际 {len(items)} 题")
        original_questions = doc_fill_questions[sub]
        require(len(original_questions) == len(items), f"{sub} 原始填空表与清洗包题数不一致")
        for idx, item in enumerate(items, start=1):
            require(item["id"] == idx, f"{bank_key} 第{idx}条 id 异常：{item['id']}")
            question = norm(item["question"])
            answer = norm(item["answer"])
            explanation = norm(item["explanation"])
            require(bool(question) and bool(answer) and bool(explanation), f"{bank_key} 第{idx}题字段为空")
            if norm(original_questions[idx - 1]) != question:
                fill_replacement_differences += 1
            fill_questions.append(
                {
                    "subSection": sub,
                    "sectionId": section_id,
                    "id": idx,
                    "key": f"blank-{sub}-{idx}",
                    "question": question,
                    "answer": answer,
                    "explanation": explanation,
                }
            )

    dedup_log = bank["deduplication_log_7_2"]
    require(dedup_log["original_count"] == len(comprehensive_raw), "7.2 原始题数与去重日志不一致")
    require(dedup_log["cleaned_count"] == dedup_log["original_count"] - len(dedup_log["removed_duplicates"]), "7.2 去重日志内部数量不一致")
    require(len(dedup_log["removed_duplicates"]) == 1, "7.2 去重删除项应为1条")
    removed_info = dedup_log["removed_duplicates"][0]
    require(removed_info["removed_original_id"] == 35, "去重日志删除题号应为原第35题")
    require(removed_info["duplicate_of_original_id"] == 9, "去重日志重复来源题号应为原第9题")

    removed_ids = {item["removed_original_id"] for item in dedup_log["removed_duplicates"]}
    for item in dedup_log["removed_duplicates"]:
        source = next((q for q in comprehensive_raw if q["originalId"] == item["removed_original_id"]), None)
        require(source is not None, f"7.2 未找到被删除题：原第{item['removed_original_id']}题")
        require(norm(item["question"]) in norm(source["question"]), f"7.2 被删除题题干与日志不一致：原第{source['originalId']}题")

    kept_original_ids = {q["originalId"] for q in comprehensive_raw if q["originalId"] not in removed_ids}
    for near in dedup_log["near_duplicates_kept"]:
        require(set(near["ids"]).issubset(kept_original_ids), f"近似题被误删：{near['ids']}")

    comprehensive: list[dict] = []
    for new_id, question in enumerate(
        (q for q in comprehensive_raw if q["originalId"] not in removed_ids), start=1
    ):
        item = dict(question)
        item["originalId"] = question["originalId"]
        item["id"] = new_id
        item["key"] = f"comprehensive-7.2-{new_id}"
        comprehensive.append(item)

    final_sections: list[dict] = []
    per_section_counts: dict[str, dict] = {}
    for sd in SECTION_DEFS:
        sid = sd["id"]
        knowledge = knowledge_tables[sd["knowledge"]]
        sec_examples = [e for e in examples if e["subSection"] in sd["exampleSubs"]]
        sec_mc = [q for q in mc_questions if q["subSection"] == sd["mcSub"]]
        sec_fill = [q for q in fill_questions if q["subSection"] == sd["blankSub"]]
        sec_trans = [q for q in translations if q["subSection"] == sd["translationSub"]]

        require(len(sec_examples) == sd["expectedExamples"], f"{sid} 例句数 {len(sec_examples)}，预期 {sd['expectedExamples']}")
        require(len(sec_mc) == 40, f"{sid} 选择题数 {len(sec_mc)}，预期 40")
        require(len(sec_fill) == 50, f"{sid} 填空题数 {len(sec_fill)}，预期 50")
        require(len(sec_trans) == 30, f"{sid} 中译英题数 {len(sec_trans)}，预期 30")

        per_section_counts[sid] = {
            "knowledgeRows": len(knowledge["rows"]),
            "examples": len(sec_examples),
            "multipleChoice": len(sec_mc),
            "fillBlanks": len(sec_fill),
            "translation": len(sec_trans),
        }
        final_sections.append(
            {
                "id": sid,
                "nav": sd["nav"],
                "title": sd["title"],
                "knowledge": knowledge,
                "examples": sec_examples,
                "multipleChoice": sec_mc,
                "fillBlanks": sec_fill,
                "translation": sec_trans,
            }
        )

    recitation: list[dict] = []
    for item in examples:
        sid = item["sectionId"]
        recitation.append(
            {
                "id": f"example-{item['subSection']}-{item['id']}",
                "sectionId": sid,
                "subSection": item["subSection"],
                "source": "example",
                "tag": section_titles[item["subSection"]],
                "en": item["en"],
                "zh": item["zh"],
            }
        )
    for item in fill_questions:
        sid = item["sectionId"]
        recitation.append(
            {
                "id": f"blank-{item['subSection']}-{item['id']}",
                "sectionId": sid,
                "subSection": item["subSection"],
                "source": "fill_blank",
                "tag": section_titles[item["subSection"]],
                "en": item["question"],
                "zh": f"答案：{item['answer']} 解析：{item['explanation']}",
                "answer": item["answer"],
            }
        )

    counts = {
        "sourceTables": table_count,
        "knowledgeTables": len(knowledge_tables) + len(single_tables),
        "bilingualExamples": len(examples),
        "fillBlankSentences": len(fill_questions),
        "recitationSentences": len(recitation),
        "multipleChoice": len(mc_questions),
        "fillBlanks": len(fill_questions),
        "translation": len(translations),
        "comprehensiveOriginal": len(comprehensive_raw),
        "comprehensive": len(comprehensive),
        "exerciseTotal": len(mc_questions) + len(fill_questions) + len(translations) + len(comprehensive),
        "fillBlankReplacedQuestionDifferences": fill_replacement_differences,
        "perSection": per_section_counts,
    }

    require(len(examples) == 720, f"中英对照例句数 {len(examples)}，预期 720")
    require(len(fill_questions) == 200, f"专项填空题数 {len(fill_questions)}，预期 200")
    require(len(recitation) == 920, f"可背诵句库数 {len(recitation)}，预期 920")
    require(len(mc_questions) == 160, f"单项选择题数 {len(mc_questions)}，预期 160")
    require(len(translations) == 120, f"中译英题数 {len(translations)}，预期 120")
    require(len(comprehensive_raw) == 100, f"7.2 原始题数 {len(comprehensive_raw)}，预期 100")
    require(len(comprehensive) == 99, f"7.2 去重后题数 {len(comprehensive)}，预期 99")
    require(counts["exerciseTotal"] == 579, f"练习题总数 {counts['exerciseTotal']}，预期 579")

    data = {
        "meta": {
            "title": "初中英语非谓语动词精讲与刷题系统",
            "sourceDocx": DOCX_PATH.name,
            "sourceBank": BANK_PATH.name,
            "bankVersion": bank.get("meta", {}).get("version", ""),
            "bankNotes": bank.get("meta", {}).get("notes", ""),
        },
        "counts": counts,
        "tables": {
            "coreComparison": single_tables["core"],
            "commonMistakes": single_tables["common"],
            "comparisonQuickReference": knowledge_tables["7.1"],
        },
        "sections": final_sections,
        "comprehensive": {
            "id": "comprehensive",
            "nav": "五、综合易错冲刺 (99题)",
            "title": "综合易混淆易错题",
            "knowledge": knowledge_tables["7.1"],
            "multipleChoice": comprehensive,
            "deduplication": {
                "originalCount": dedup_log["original_count"],
                "cleanedCount": dedup_log["cleaned_count"],
                "removed": dedup_log["removed_duplicates"],
                "nearDuplicatesKept": dedup_log["near_duplicates_kept"],
            },
        },
        "recitation": recitation,
    }

    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    payload = payload.replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    OUTPUT_PATH.write_text("window.GRAMMAR_DATA = " + payload + ";\n", encoding="utf-8")

    print("=== 提取与校验结果 ===")
    for sd in SECTION_DEFS:
        sid = sd["id"]
        c = per_section_counts[sid]
        print(
            f"{sd['nav']}: 知识点 {c['knowledgeRows']} 行 | 例句 {c['examples']} | "
            f"选择 {c['multipleChoice']} | 填空 {c['fillBlanks']} | 中译英 {c['translation']}"
        )
    print(f"综合易错冲刺: 原始 {len(comprehensive_raw)} -> 删除原第35题 -> 剩余 {len(comprehensive)}（已重编号 1-99）")
    print(f"中英对照例句: {len(examples)} / 720")
    print(f"专项填空英文句: {len(fill_questions)} / 200（以清洗补全包为准，题干替换差异 {fill_replacement_differences} 题）")
    print(f"可背诵句库合计: {len(recitation)} / 920 = 720 中英例句 + 200 填空英文句")
    print(f"单项选择题: {len(mc_questions)} / 160")
    print(f"专项填空题: {len(fill_questions)} / 200")
    print(f"中译英题: {len(translations)} / 120")
    print(f"综合易错题: {len(comprehensive)} / 99")
    print(f"练习题合计: {counts['exerciseTotal']} / 579")
    print(f"源文件表格: {table_count} 张，全部已处理")
    print(f"[完成] 已生成 {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
