import os
import csv
import base64
import json
import platform
import subprocess
from docx import Document
from docx.shared import Inches
from config import API_KEY, API_URL, MODEL_NAME, SYSTEM_PROMPT

# 尝试导入requests模块
try:
    import requests
except ImportError:
    print("警告: 未安装requests模块，API功能将不可用")
    requests = None


# 跨平台打开文件函数
def open_file(file_path):
    """使用默认程序打开文件，支持不同操作系统"""
    try:
        if platform.system() == "Windows":
            os.startfile(file_path)
        elif platform.system() == "Darwin":  # macOS
            subprocess.run(["open", file_path], check=True)
        else:  # Linux
            subprocess.run(["xdg-open", file_path], check=True)
        return True
    except Exception as e:
        print(f"打开文件失败: {str(e)}")
        return False


"""
调用范例:
curl https://ark.cn-beijing.volces.com/api/v3/chat/completions \
  -H "Content-Type: application/json" \
  -H "Authorization: Bearer 42269a4b-fcd8-4dd2-8a0d-1052630e40f1" \
  -d '{
    "model": "doubao-lite-32k-character-250228",
    "messages": [
      {"role": "system","content": "你是人工智能助手."},
      {"role": "user","content": "你好"}
    ]
  }'
"""


# 调用豆包火山API
def call_doubao_api(text):
    if requests is None:
        raise Exception("未安装requests模块，无法调用API")

    headers = {"Content-Type": "application/json", "Authorization": f"Bearer {API_KEY}"}

    payload = {
        "model": MODEL_NAME,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": text},
        ],
        "temperature": 0.3,
    }

    try:
        response = requests.post(API_URL, headers=headers, json=payload, timeout=30)
        if response.status_code == 401:
            raise Exception("API密钥无效或已过期，请检查API密钥配置")
        elif response.status_code == 404:
            raise Exception("API URL或模型名称不正确，请检查配置")
        response.raise_for_status()
        result = response.json()
        return result["choices"][0]["message"]["content"]
    except Exception as e:
        error_msg = f"API调用失败: {str(e)}"
        print(error_msg)
        raise Exception(error_msg)


# 提取Word文档中的图片并转换为base64，同时记录图片在文档中的位置
def extract_images_with_positions(doc):
    images = []
    # 方法1：通过段落和run提取图片
    for i, para in enumerate(doc.paragraphs):
        for run in para.runs:
            if hasattr(run._r, "drawing_lst") and run._r.drawing_lst:
                for drawing in run._r.drawing_lst:
                    # 处理inline类型的图片
                    if hasattr(drawing, "inline"):
                        inline = drawing.inline
                        if hasattr(inline, "graphic") and hasattr(
                            inline.graphic, "graphicData"
                        ):
                            graphic_data = inline.graphic.graphicData
                            if hasattr(graphic_data, "pic") and hasattr(
                                graphic_data.pic, "blipFill"
                            ):
                                blip = graphic_data.pic.blipFill.blip
                                if hasattr(blip, "embed"):
                                    rId = blip.embed
                                    if rId in doc.part.rels:
                                        rel = doc.part.rels[rId]
                                        if rel.target_part:
                                            img_bytes = rel.target_part.blob
                                            img_base64 = base64.b64encode(
                                                img_bytes
                                            ).decode("utf-8")
                                            images.append(
                                                (i, img_base64)
                                            )  # (段落索引, 图片base64)
                    # 处理anchor类型的图片
                    elif hasattr(drawing, "anchor"):
                        anchor = drawing.anchor
                        if hasattr(anchor, "graphic") and hasattr(
                            anchor.graphic, "graphicData"
                        ):
                            graphic_data = anchor.graphic.graphicData
                            if hasattr(graphic_data, "pic") and hasattr(
                                graphic_data.pic, "blipFill"
                            ):
                                blip = graphic_data.pic.blipFill.blip
                                if hasattr(blip, "embed"):
                                    rId = blip.embed
                                    if rId in doc.part.rels:
                                        rel = doc.part.rels[rId]
                                        if rel.target_part:
                                            img_bytes = rel.target_part.blob
                                            img_base64 = base64.b64encode(
                                                img_bytes
                                            ).decode("utf-8")
                                            images.append(
                                                (i, img_base64)
                                            )  # (段落索引, 图片base64)

    # 方法2：直接从文档关系中提取所有图片
    for rId, rel in doc.part.rels.items():
        if "image" in rel.target_ref:
            try:
                img_bytes = rel.target_part.blob
                img_base64 = base64.b64encode(img_bytes).decode("utf-8")
                # 尝试找到图片所在的段落索引
                # 这里简化处理，将图片添加到文档末尾
                images.append((len(doc.paragraphs) - 1, img_base64))
            except Exception as e:
                print(f"提取图片失败: {str(e)}")

    return images


# 从doc文件中提取信息并转换为csv
def doc_to_csv_with_api(input_doc, output_csv):
    print(f"开始提取 {input_doc} 中的题目...")
    # 打开Word文档
    doc = Document(input_doc)

    # 提取文本内容和段落索引
    text_content_with_index = []
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if text:
            text_content_with_index.append((i, text))

    # 分离文本内容和索引
    text_content = [text for _, text in text_content_with_index]
    text_indices = [idx for idx, _ in text_content_with_index]
    print(f"提取到 {len(text_content)} 行文本")

    # 准备CSV文件
    with open(output_csv, "w", newline="", encoding="utf-8") as csvfile:
        writer = csv.writer(csvfile)
        # 写入表头
        writer.writerow(["题目", "选项", "答案", "解题思路"])

        # 处理文本内容
        current_question = []
        question_started = False
        question_start_index = -1
        processed_count = 0
        skipped_count = 0

        for i, line in enumerate(text_content):
            # 检测题目开始（通常以数字序号开头，或者包含"典例"、"变式"）
            if (
                (
                    len(line) > 1
                    and line[0].isdigit()
                    and any(line[i] in [".", "、"] for i in range(1, min(5, len(line))))
                )
                or (len(line) >= 2 and "典例" in line[:10])
                or (len(line) >= 2 and "变式" in line[:10])
            ):
                # 如果有未处理的题目，先处理
                if current_question and question_started:
                    # 只处理至少1行且字数不少于10个的题目
                    if len(current_question) >= 1:
                        question_text = "\n".join(current_question)
                        if len(question_text) >= 10:

                            # 调用API分析题目
                            api_response = call_doubao_api(question_text)
                            if api_response:
                                try:
                                    # 解析API返回的JSON
                                    result = json.loads(api_response)
                                    question = result.get("question", "")
                                    options = result.get("options", [])
                                    # 确保options是可迭代对象
                                    if not isinstance(options, (list, tuple)):
                                        options = []
                                    # 从原始文本中提取选项
                                    if not options:
                                        # 尝试从原始文本中提取选项
                                        option_lines = []
                                        for line in current_question:
                                            if (
                                                len(line) > 1
                                                and line[0]
                                                in ["A", "B", "C", "D", "E", "F"]
                                                and line[1] in [".", "、"]
                                            ):
                                                option_lines.append(line)
                                        options = option_lines
                                    options_str = "|".join(options)
                                    answer = result.get("answer", "")
                                    explanation = result.get("explanation", "")
                                    # 从原始文本中提取解析内容
                                    if not explanation:
                                        # 尝试从原始文本中提取包含"解析"的段落，通常以"解析："或"解析."开头
                                        explanation_lines = []
                                        for line in current_question:
                                            # 检查是否以"解析"开头，后面跟着冒号或句号
                                            if line.strip().startswith("解析") and (
                                                line.strip()[2:3]
                                                in [":", "：", ".", "．"]
                                                or len(line.strip()) == 2
                                            ):
                                                explanation_lines.append(line)
                                        if explanation_lines:
                                            explanation = "\n".join(explanation_lines)
                                    writer.writerow(
                                        [
                                            question,
                                            options_str,
                                            answer,
                                            explanation,
                                        ]
                                    )
                                    processed_count += 1
                                except json.JSONDecodeError:
                                    print(f"API返回格式错误: {api_response}")
                                    skipped_count += 1
                        else:
                            print(f"丢弃短题目: {' '.join(current_question[:10])}...")
                            skipped_count += 1
                    else:
                        print(f"丢弃短题目: {' '.join(current_question[:10])}...")
                        skipped_count += 1
                    current_question = []
                question_started = True
                question_start_index = i

            # 只收集已开始的题目的内容
            if question_started:
                current_question.append(line)

        # 处理最后一个题目
        if current_question and len(current_question) >= 1:
            question_text = "\n".join(current_question)
            if len(question_text) >= 10:

                api_response = call_doubao_api(question_text)
                if api_response:
                    try:
                        result = json.loads(api_response)
                        question = result.get("question", "")
                        options = result.get("options", [])
                        # 确保options是可迭代对象
                        if not isinstance(options, (list, tuple)):
                            options = []
                        # 从原始文本中提取选项
                        if not options:
                            # 尝试从原始文本中提取选项
                            option_lines = []
                            for line in current_question:
                                if (
                                    len(line) > 1
                                    and line[0] in ["A", "B", "C", "D", "E", "F"]
                                    and line[1] in [".", "、"]
                                ):
                                    option_lines.append(line)
                            options = option_lines
                        options_str = "|".join(options)
                        answer = result.get("answer", "")
                        explanation = result.get("explanation", "")
                        # 从原始文本中提取解析内容
                        if not explanation:
                            # 尝试从原始文本中提取包含"解析"的段落，通常以"解析："或"解析."开头
                            explanation_lines = []
                            for line in current_question:
                                # 检查是否以"解析"开头，后面跟着冒号或句号
                                if line.strip().startswith("解析") and (
                                    line.strip()[2:3] in [":", "：", ".", "．"]
                                    or len(line.strip()) == 2
                                ):
                                    explanation_lines.append(line)
                            if explanation_lines:
                                explanation = "\n".join(explanation_lines)
                        writer.writerow([question, options_str, answer, explanation])
                        processed_count += 1
                    except json.JSONDecodeError:
                        print(f"API返回格式错误: {api_response}")
                        skipped_count += 1
            else:
                print(f"丢弃短题目: {' '.join(current_question[:10])}...")
                skipped_count += 1
        else:
            if current_question:
                print(f"丢弃短题目: {' '.join(current_question[:10])}...")
                skipped_count += 1
    print(f"提取完毕！处理了 {processed_count} 个题目，跳过了 {skipped_count} 个短题目")
    print(f"CSV文件已保存到: {output_csv}")


if __name__ == "__main__":
    import argparse
    from pathlib import Path

    parser = argparse.ArgumentParser(
        description="使用豆包火山API将考试题doc文件转换为csv文件"
    )
    parser.add_argument("input_doc", help="输入的doc文件路径")
    parser.add_argument(
        "output_csv", nargs="?", help="输出的csv文件路径（默认保存到csv文件夹）"
    )
    args = parser.parse_args()

    # 如果未指定输出文件路径，自动生成到csv文件夹
    if not args.output_csv:
        input_path = Path(args.input_doc)
        args.output_csv = (Path("csv") / input_path.name).with_suffix(".csv").as_posix()

    doc_to_csv_with_api(args.input_doc, args.output_csv)
    print(f"已成功将 {args.input_doc} 转换为 {args.output_csv}")
    # 打开生成的CSV文件
    open_file(args.output_csv)
