"""
Description:
Version: 2.0
Author: lfz
Date: 2026-03-13 17:45:34
LastEditors: lfz
LastEditTime: 2026-03-13 18:21:37
"""

import os
import csv
import chardet


def doc_to_csv(input_doc, output_csv):
    # 准备CSV文件
    with open(output_csv, "w", newline="", encoding="utf-8") as csvfile:
        writer = csv.writer(csvfile)
        # 写入表头
        writer.writerow(["题目类型", "题目内容", "选项", "答案"])

        # 检测文件编码
        with open(input_doc, "rb") as f:
            raw_data = f.read()
            result = chardet.detect(raw_data)
            encoding = result["encoding"] or "utf-8"

        # 读取文件内容
        with open(input_doc, "r", encoding=encoding, errors="replace") as f:
            lines = f.readlines()

        # 遍历文件中的行
        current_question = {}
        options = []
        question_type = ""

        for line in lines:
            text = line.strip()
            if not text:
                continue

            # 检测题目类型
            if (
                text.startswith("选择题")
                or text.startswith("多选题")
                or text.startswith("判断题")
                or text.startswith("填空题")
                or text.startswith("简答题")
            ):
                # 如果有未处理的题目，先写入
                if current_question:
                    writer.writerow(
                        [
                            question_type,
                            current_question.get("content", ""),
                            "|".join(options),
                            current_question.get("answer", ""),
                        ]
                    )
                    current_question = {}
                    options = []
                question_type = text

            # 检测题目内容（通常以数字序号开头）
            elif (
                len(text) > 1
                and text[0].isdigit()
                and (text[1] == "." or text[1] == "、")
            ):
                # 如果有未处理的题目，先写入
                if current_question:
                    writer.writerow(
                        [
                            question_type,
                            current_question.get("content", ""),
                            "|".join(options),
                            current_question.get("answer", ""),
                        ]
                    )
                    options = []
                current_question["content"] = text

            # 检测选项（通常以A、B、C、D等开头）
            elif (
                len(text) > 1
                and text[0].upper() in ["A", "B", "C", "D", "E", "F"]
                and (text[1] == "." or text[1] == "、")
            ):
                options.append(text)

            # 检测答案（通常包含“答案”关键字）
            elif "答案" in text:
                current_question["answer"] = text

        # 处理最后一个题目
        if current_question:
            writer.writerow(
                [
                    question_type,
                    current_question.get("content", ""),
                    "|".join(options),
                    current_question.get("answer", ""),
                ]
            )


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="将考试题doc文件转换为csv文件")
    parser.add_argument("input_doc", help="输入的doc文件路径")
    parser.add_argument("output_csv", help="输出的csv文件路径")
    args = parser.parse_args()
    doc_to_csv(args.input_doc, args.output_csv)
    print(f"已成功将 {args.input_doc} 转换为 {args.output_csv}")
