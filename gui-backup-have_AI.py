"""
Description:
Version: 2.0
Author: lfz
Date: 2026-03-14 22:08:22
LastEditors: lfz
LastEditTime: 2026-03-14 22:09:33
"""

"""
Description: 考试题doc转csv题库工具

Version: 2.0
Author: lfz
Date: 2026-03-13 18:22:56
LastEditors: lfz
LastEditTime: 2026-03-14 09:18:02

"""

import os
import sys
import csv
import base64
import configparser
from pathlib import Path
from docx import Document
from doc_to_csv import doc_to_csv
from doc_to_csv_with_api import doc_to_csv_with_api


# 获取程序的实际目录（处理pyinstaller打包的情况）
def get_app_dir():
    if hasattr(sys, "_MEIPASS"):
        # 打包后的目录
        return sys._MEIPASS
    else:
        # 开发环境目录
        return os.path.dirname(os.path.abspath(__file__))


# 应用程序目录
APP_DIR = get_app_dir()

# 尝试导入FreeSimpleGUI
try:
    import FreeSimpleGUI as sg
except ImportError:
    print("请安装FreeSimpleGUI: pip install FreeSimpleGUI")
    sys.exit(1)


def load_config():
    """加载配置文件"""
    config = configparser.ConfigParser()
    config_path = os.path.join(APP_DIR, "settings.ini")
    config.read(config_path, encoding="utf-8")
    return config


# 加载配置
config = load_config()


def extract_images_from_file(input_file):
    """从指定文件中提取图片并显示预览"""
    try:
        print(f"开始提取 {input_file} 中的图片...")
        # 打开Word文档
        doc = Document(input_file)

        # 从doc_to_csv_with_api导入图片提取函数
        from doc_to_csv_with_api import extract_images_with_positions

        # 提取图片及其位置
        images_with_positions = extract_images_with_positions(doc)
        print(f"提取到 {len(images_with_positions)} 张图片")

        # 加载配置
        font_name = config.get("UI", "font_name")
        font_size = int(config.get("UI", "font_size"))

        # 显示图片预览
        if images_with_positions:
            print("开始预览图片...")
            for i, (para_idx, img_base64) in enumerate(images_with_positions):
                # 创建图片预览窗口
                img_layout = [
                    [
                        sg.Text(
                            f"图片 {i+1}/{len(images_with_positions)}",
                            font=(font_name, font_size + 2, "bold"),
                        )
                    ],
                    [sg.Text(f"段落索引: {para_idx}", font=(font_name, font_size))],
                    [
                        sg.Image(
                            data=img_base64,
                            size=(500, 300),
                            key="-IMAGE-",
                        )
                    ],
                    [
                        sg.Button("下载", size=(10, 1)),
                        (
                            sg.Button("下一张", size=(10, 1))
                            if i < len(images_with_positions) - 1
                            else sg.Button("完成", size=(10, 1))
                        ),
                    ],
                ]

                img_window = sg.Window(
                    f"图片预览 - {i+1}/{len(images_with_positions)}",
                    img_layout,
                    size=(600, 500),
                    font=(font_name, font_size),
                )
                img_event, img_values = img_window.read()
                img_window.close()

                if img_event == "下载":
                    # 从输入文件路径提取文件名（不包含扩展名）
                    doc_name = Path(input_file).stem
                    # 构建图片保存目录路径
                    img_dir = os.path.join(APP_DIR, "down_imgs", doc_name)
                    # 确保目录存在
                    os.makedirs(img_dir, exist_ok=True)
                    # 弹出输入对话框让用户输入图片名称
                    img_name = sg.popup_get_text(
                        "请输入图片名称",
                        default_text=f"image_{i+1}",
                        title="保存图片",
                    )
                    if img_name:
                        try:
                            # 构建保存路径
                            save_path = os.path.join(img_dir, f"{img_name}.png")
                            # 解码base64并保存为图片
                            img_data = base64.b64decode(img_base64)
                            with open(save_path, "wb") as f:
                                f.write(img_data)
                            print(f"图片已保存到: {save_path}")
                            sg.popup("下载成功", f"图片已保存到: {save_path}")
                            # 重新显示当前图片预览窗口
                            continue
                        except Exception as e:
                            error_msg = f"❌ 保存图片失败: {str(e)}"
                            print(error_msg)
                            sg.popup_error(error_msg)
                            # 重新显示当前图片预览窗口
                            continue
                elif img_event == "下一张" or img_event == "完成":
                    if img_event != "下一张" and img_event != "完成":
                        break
                else:
                    break

        print(f"✅ 图片提取完成!")
        sg.popup("图片提取完成")
    except Exception as e:
        error_msg = f"❌ 图片提取失败: {str(e)}"
        print(error_msg)
        sg.popup_error(error_msg)


def validate_input_file(input_file):
    """验证输入文件是否存在"""
    if not input_file:
        sg.popup_error("请先选择要处理的文件")
        return False
    if not os.path.exists(input_file):
        sg.popup_error(f"输入文件不存在: {input_file}")
        return False
    return True


def generate_output_file_path(input_file, suffix):
    """生成输出文件路径"""
    input_path = Path(input_file)
    output_file = (
        (Path(APP_DIR) / "csv" / (input_path.stem + suffix + input_path.suffix))
        .with_suffix(".csv")
        .as_posix()
    )
    return output_file


def process_paragraphs_auto(doc, verbose=True):
    """自动处理段落，识别题目类型"""
    # 提取所有段落
    paragraphs = []
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if text:
            paragraphs.append((i, text))

    if verbose:
        print(f"提取到 {len(paragraphs)} 个段落")

    # 存储题目信息的临时字典
    questions = []
    current_question = None

    # 处理每个段落
    for i, (para_idx, text) in enumerate(paragraphs):
        if verbose:
            print(f"处理第 {i+1}/{len(paragraphs)} 个段落...")

        # 系统自动判断类型
        auto_type = classify_paragraph_type(text)

        # 处理题干
        if auto_type == "题干":
            # 如果当前有未保存的题目，先保存
            if current_question:
                questions.append(current_question)
            # 创建新的题目
            current_question = {
                "题干": text,
                "选项": [],
                "答案": "",
                "解析": "",
                "其他": "",
            }
            if verbose:
                print(f"创建新题目: {text[:50]}...")
        # 处理选项
        elif auto_type == "选项" and current_question:
            current_question["选项"].append(text)
            if verbose:
                print(f"添加选项到当前题目: {text}")
        # 处理答案
        elif auto_type == "答案" and current_question:
            current_question["答案"] = text
            if verbose:
                print(f"添加答案到当前题目: {text}")
        # 处理解析
        elif auto_type == "解析" and current_question:
            current_question["解析"] = text
            if verbose:
                print(f"添加解析到当前题目: {text[:50]}...")
        # 其他类型
        elif auto_type == "其他" and current_question:
            current_question["其他"] = text
            if verbose:
                print(f"添加其他信息到当前题目: {text[:50]}...")
        else:
            if verbose:
                print(f"忽略其他类型段落: {text[:50]}...")

    # 保存最后一个题目
    if current_question:
        questions.append(current_question)

    return questions


def generate_csv_file(output_file, questions, with_image=False):
    """生成CSV文件"""
    # 确保csv目录存在
    os.makedirs(os.path.dirname(output_file), exist_ok=True)

    # 生成CSV文件
    with open(output_file, "w", newline="", encoding="utf-8") as csvfile:
        writer = csv.writer(csvfile)
        if with_image:
            writer.writerow(["题干", "选项", "答案", "解题思路", "其他", "配图"])
        else:
            writer.writerow(["题干", "选项", "答案", "解题思路", "其他"])
        for q in questions:
            options_str = "|".join(q["选项"])
            if with_image:
                writer.writerow(
                    [
                        q["题干"],
                        options_str,
                        q["答案"],
                        q["解析"],
                        q["其他"],
                        q.get("配图", ""),
                    ]
                )
            else:
                writer.writerow(
                    [
                        q["题干"],
                        options_str,
                        q["答案"],
                        q["解析"],
                        q["其他"],
                    ]
                )


def handle_error(operation, e):
    """统一处理错误"""
    error_msg = f"❌ {operation}失败: {str(e)}"
    print(error_msg)
    sg.popup_error(error_msg)


def open_output(path):
    """打开输出文件或文件夹"""
    from doc_to_csv_with_api import open_file

    open_file(path)
    print(f"已打开: {path}")


def match_images_to_questions():
    """题图匹配功能"""
    # 加载配置
    theme = config.get("UI", "theme")
    font_name = config.get("UI", "font_name")
    font_size = int(config.get("UI", "font_size"))

    # 设置GUI主题
    sg.theme(theme)

    # 创建题图匹配窗口布局
    match_layout = [
        [sg.Text("题图匹配", font=(font_name, font_size + 2, "bold"))],
        [sg.Text("选择题库文件:", font=(font_name, font_size))],
        [
            sg.InputText(
                key="-QUESTION_FILE-", size=(40, 1), font=(font_name, font_size)
            ),
            sg.FileBrowse(
                file_types=[("CSV Files", "*.csv")],
                initial_folder=os.path.join(APP_DIR, "csv"),
                font=(font_name, font_size),
            ),
        ],
        [sg.Text("选择图片文件夹:", font=(font_name, font_size))],
        [
            sg.InputText(
                key="-IMAGE_FOLDER-", size=(40, 1), font=(font_name, font_size)
            ),
            sg.FolderBrowse(
                initial_folder=os.path.join(APP_DIR, "down_imgs"),
                font=(font_name, font_size),
            ),
        ],
        [
            sg.Button("匹配", size=(10, 1), font=(font_name, font_size)),
            sg.Button("退出", size=(10, 1), font=(font_name, font_size)),
        ],
    ]

    # 创建窗口
    match_window = sg.Window("题图匹配", match_layout, font=(font_name, font_size))

    # 事件循环
    while True:
        event, values = match_window.read()

        if event == sg.WIN_CLOSED or event == "退出":
            break
        elif event == "匹配":
            # 获取用户输入
            question_file = values["-QUESTION_FILE-"]
            image_folder = values["-IMAGE_FOLDER-"]

            # 验证输入
            if not question_file:
                sg.popup_error("请选择题库文件")
                continue
            if not image_folder:
                sg.popup_error("请选择图片文件夹")
                continue

            # 调用匹配函数
            try:
                # 这里先用pass代替，后续可以实现具体的匹配逻辑
                pass
                sg.popup("匹配完成", "题图匹配功能已执行")
            except Exception as e:
                error_msg = f"匹配失败: {str(e)}"
                print(error_msg)
                sg.popup_error(error_msg)

    # 关闭窗口
    match_window.close()


def classify_paragraph_type(text):
    """分类段落类型"""
    auto_type = "其他"

    # 加载段落判断参数
    question_min_length = int(config.get("Paragraph", "question_min_length"))
    question_separators = config.get("Paragraph", "question_separators").split(",")
    question_special_markers = config.get(
        "Paragraph", "question_special_markers"
    ).split(",")
    question_number_check_range = list(
        map(int, config.get("Paragraph", "question_number_check_range").split(","))
    )

    option_letters = config.get("Paragraph", "option_letters").split(",")
    option_separators = config.get("Paragraph", "option_separators").split(",")

    answer_start_marker = config.get("Paragraph", "answer_start_marker")
    answer_contains_markers = config.get("Paragraph", "answer_contains_markers").split(
        ","
    )

    explanation_start_marker = config.get("Paragraph", "explanation_start_marker")
    explanation_contains_markers = config.get(
        "Paragraph", "explanation_contains_markers"
    ).split(",")

    # 判断题干
    if (
        len(text) > question_min_length
        and text[0].isdigit()
        and any(
            text[j] in question_separators
            for j in range(
                question_number_check_range[0],
                min(question_number_check_range[1], len(text)),
            )
        )
    ):
        auto_type = "题干"
    elif len(text) >= question_min_length and any(
        marker in text[:10] for marker in question_special_markers
    ):
        auto_type = "题干"
    # 判断选项
    elif len(text) > 1 and text[0] in option_letters and text[1] in option_separators:
        auto_type = "选项"
    # 判断答案
    elif text.strip().startswith(answer_start_marker):
        auto_type = "答案"
    elif any(keyword in text.strip() for keyword in answer_contains_markers):
        auto_type = "答案"
    # 判断解析
    elif text.strip().startswith(explanation_start_marker):
        auto_type = "解析"
    elif any(keyword in text.strip() for keyword in explanation_contains_markers):
        auto_type = "解析"

    return auto_type


def process_paragraphs_semi_auto(doc):
    """半人工处理段落"""
    # 加载配置
    font_name = config.get("UI", "font_name")
    font_size = int(config.get("UI", "font_size"))

    # 提取所有段落和图片
    paragraphs = []

    # 提取段落
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if text:
            paragraphs.append((i, text))

    print(f"提取到 {len(paragraphs)} 个段落")

    # 存储题目信息的临时字典
    questions = []
    current_question = None

    # 处理每个段落
    for i, (para_idx, text) in enumerate(paragraphs):
        print(f"处理第 {i+1}/{len(paragraphs)} 个段落...")

        # 系统自动判断类型
        auto_type = classify_paragraph_type(text)

        # 创建段落判断窗口
        para_layout = [
            [
                sg.Text(
                    f"系统判断: {auto_type}", font=(font_name, font_size + 2, "bold")
                )
            ],
            [sg.Text(text, size=(60, 5), font=(font_name, font_size))],
            [sg.Text("请确认或选择类型:", font=(font_name, font_size))],
            [
                sg.Radio(
                    "题干",
                    "TYPE",
                    default=(auto_type == "题干"),
                    key="-TYPE_QUESTION-",
                    font=(font_name, font_size),
                ),
                sg.Radio(
                    "选项",
                    "TYPE",
                    default=(auto_type == "选项"),
                    key="-TYPE_OPTION-",
                    font=(font_name, font_size),
                ),
                sg.Radio(
                    "答案",
                    "TYPE",
                    default=(auto_type == "答案"),
                    key="-TYPE_ANSWER-",
                    font=(font_name, font_size),
                ),
                sg.Radio(
                    "解析",
                    "TYPE",
                    default=(auto_type == "解析"),
                    key="-TYPE_EXPLANATION-",
                    font=(font_name, font_size),
                ),
                sg.Radio(
                    "其他",
                    "TYPE",
                    default=(auto_type == "其他"),
                    key="-TYPE_OTHER-",
                    font=(font_name, font_size),
                ),
            ],
            [
                sg.Button("确认", font=(font_name, font_size)),
                sg.Button("丢弃", font=(font_name, font_size)),
            ],
        ]

        para_window = sg.Window(
            f"段落判断 - {i+1}/{len(paragraphs)}",
            para_layout,
            resizable=True,
            font=(font_name, font_size),
        )
        para_event, para_values = para_window.read()
        para_window.close()

        if para_event == "确认":
            # 确定类型
            if para_values["-TYPE_QUESTION-"]:
                classified_type = "题干"
            elif para_values["-TYPE_OPTION-"]:
                classified_type = "选项"
            elif para_values["-TYPE_ANSWER-"]:
                classified_type = "答案"
            elif para_values["-TYPE_EXPLANATION-"]:
                classified_type = "解析"
            else:
                classified_type = "其他"

            # 处理题干
            if classified_type == "题干":
                # 如果当前有未保存的题目，先保存
                if current_question:
                    questions.append(current_question)
                # 创建新的题目
                current_question = {
                    "题干": text,
                    "选项": [],
                    "答案": "",
                    "解析": "",
                    "其他": "",
                    "配图": "",
                }
                print(f"创建新题目: {text[:50]}...")

            # 处理选项
            elif classified_type == "选项" and current_question:
                current_question["选项"].append(text)
                print(f"添加选项到当前题目: {text}")
            # 处理答案
            elif classified_type == "答案" and current_question:
                current_question["答案"] = text
                print(f"添加答案到当前题目: {text}")
            # 处理解析
            elif classified_type == "解析" and current_question:
                current_question["解析"] = text
                print(f"添加解析到当前题目: {text[:50]}...")
            # 其他类型
            elif classified_type == "其他" and current_question:
                current_question["其他"] = text
                print(f"添加其他信息到当前题目: {text[:50]}...")
            else:
                print(f"忽略其他类型段落: {text[:50]}...")
        elif para_event == "丢弃":
            print(f"丢弃段落 {para_idx+1}")
        else:
            print(f"取消处理段落 {para_idx+1}")
            break

    # 保存最后一个题目
    if current_question:
        questions.append(current_question)

    return questions


def main():
    # 设置默认文件夹
    default_folder = config.get("Paths", "default_folder")
    # 使用APP_DIR作为基础路径
    default_folder = os.path.join(APP_DIR, default_folder)
    if not os.path.exists(default_folder):
        # 如果默认文件夹不存在，使用APP_DIR
        default_folder = APP_DIR

    # 加载UI配置
    theme = config.get("UI", "theme")
    font_name = config.get("UI", "font_name")
    font_size = int(config.get("UI", "font_size"))

    # 设置GUI主题
    sg.theme(theme)

    # 定义GUI布局
    layout = [
        # 单文件处理区
        [
            sg.Frame(
                "单文件处理区",
                [
                    [sg.Text("选择文件:", font=(font_name, font_size))],
                    [
                        sg.InputText(
                            key="-FILE-",
                            size=(40, 1),
                            enable_events=True,
                            font=(font_name, font_size),
                        ),
                        sg.InputText(key="-FILE_FULL_PATH-", visible=False),
                        sg.FileBrowse(
                            initial_folder=default_folder,
                            file_types=[
                                ("Text Files", "*.txt"),
                                ("Word Files", "*.docx"),
                            ],
                            enable_events=True,
                            key="-FILE_BROWSE-",
                            target="-FILE-",
                            font=(font_name, font_size),
                        ),
                    ],
                    [
                        sg.Checkbox(
                            "使用豆包AI",
                            key="-USE_API-",
                            default=False,
                            font=(font_name, font_size),
                        )
                    ],
                    [
                        sg.Button(
                            "AI识别转换", size=(10, 1), font=(font_name, font_size)
                        ),
                        sg.Button(
                            "半人工判断", size=(10, 1), font=(font_name, font_size)
                        ),
                        sg.Button(
                            "本地自动判断", size=(10, 1), font=(font_name, font_size)
                        ),
                        sg.Button(
                            "提取图片", size=(10, 1), font=(font_name, font_size)
                        ),
                    ],
                    [
                        sg.Button(
                            "题图匹配", size=(12, 1), font=(font_name, font_size)
                        ),
                    ],
                ],
                border_width=2,
                title_color="blue",
                font=(font_name, font_size),
                expand_x=True,
            )
        ],
        # 多文件批量处理区
        [
            sg.Frame(
                "多文件批量处理区",
                [
                    [sg.Text("选择文件夹:", font=(font_name, font_size))],
                    [
                        sg.InputText(
                            default_folder,
                            key="-FOLDER-",
                            size=(40, 1),
                            font=(font_name, font_size),
                        ),
                        sg.FolderBrowse(
                            initial_folder=default_folder, font=(font_name, font_size)
                        ),
                    ],
                    [
                        sg.Button(
                            "批量生成题库", size=(12, 1), font=(font_name, font_size)
                        )
                    ],
                ],
                border_width=2,
                title_color="blue",
                font=(font_name, font_size),
                expand_x=True,
            )
        ],
        # 公共区域
        [sg.Text("运行日志:", font=(font_name, font_size))],
        [sg.Output(size=(50, 10), key="-OUTPUT-TEXT-", font=(font_name, font_size))],
        [sg.Button("退出", size=(10, 1), font=(font_name, font_size))],
    ]

    # 创建窗口
    window_title = config.get("UI", "window_title")
    font_name = config.get("UI", "font_name")
    font_size = int(config.get("UI", "font_size"))
    window = sg.Window(
        window_title, layout, resizable=True, font=(font_name, font_size)
    )

    while True:
        event, values = window.read()

        if event == sg.WIN_CLOSED or event == "退出":
            break

        elif event == "-FILE-":
            # 处理文件路径，只显示最后两级目录
            full_path = values["-FILE-"]
            if full_path:
                # 使用Path模块处理路径
                path = Path(full_path)
                # 获取路径的所有部分
                parts = path.parts
                # 只保留最后两级
                if len(parts) >= 2:
                    short_path = os.path.join(*parts[-2:])
                else:
                    short_path = full_path
                # 更新输入框显示
                window["-FILE-"].update(short_path)
                # 存储完整路径到隐藏输入框
                window["-FILE_FULL_PATH-"].update(full_path)

        elif event == "批量生成题库":
            # 批处理模式
            folder = values["-FOLDER-"]
            if not folder:
                sg.popup_error("请选择要批处理的文件夹")
                continue

            # 检查文件夹是否存在
            if not os.path.exists(folder):
                sg.popup_error(f"文件夹不存在: {folder}")
                continue

            # 查找文件夹中的所有文档文件
            doc_files = []
            file_extensions = config.get("Processing", "file_extensions").split(",")
            for file in os.listdir(folder):
                if any(file.lower().endswith(ext) for ext in file_extensions):
                    doc_files.append(os.path.join(folder, file))

            if not doc_files:
                sg.popup_error("文件夹中没有找到文档文件")
                continue

            print(f"开始批处理，共找到 {len(doc_files)} 个文档文件")

            # 创建进度条窗口
            progress_layout = [
                [sg.Text("批量处理进度", font=(font_name, font_size + 2, "bold"))],
                [
                    sg.ProgressBar(
                        len(doc_files), orientation="h", size=(30, 20), key="-PROGRESS-"
                    )
                ],
                [
                    sg.Text("当前处理:", font=(font_name, font_size)),
                    sg.Text("", key="-STATUS-", font=(font_name, font_size)),
                ],
                [
                    sg.Text("进度:", font=(font_name, font_size)),
                    sg.Text(
                        "0/%d" % len(doc_files),
                        key="-PROGRESS_TEXT-",
                        font=(font_name, font_size),
                    ),
                ],
                [sg.Button("取消", font=(font_name, font_size))],
            ]

            progress_window = sg.Window(
                "批量处理进度",
                progress_layout,
                font=(font_name, font_size),
                finalize=True,
            )

            # 处理每个文件
            success_count = 0
            error_count = 0
            error_files = []

            for i, input_file in enumerate(doc_files):
                # 更新进度条
                progress_value = i + 1
                progress_window["-PROGRESS-"].update(current_count=progress_value)
                progress_window["-PROGRESS_TEXT-"].update(
                    "%d/%d" % (progress_value, len(doc_files))
                )
                progress_window["-STATUS-"].update(os.path.basename(input_file))

                # 刷新窗口
                event, values = progress_window.read(timeout=10)
                if event == "取消" or event == sg.WIN_CLOSED:
                    # 关闭进度条窗口
                    progress_window.close()
                    break

                try:
                    # 生成输出文件路径
                    batch_suffix = config.get("Processing", "batch_suffix")
                    output_file = generate_output_file_path(input_file, batch_suffix)

                    print(f"开始本地自动判断模式处理 {input_file}...")
                    # 打开Word文档
                    doc = Document(input_file)

                    # 自动处理段落（批量处理时不打印详细信息）
                    questions = process_paragraphs_auto(doc, verbose=False)

                    # 汇总处理结果
                    if questions:
                        print(f"共处理 {len(questions)} 个题目")

                        # 生成CSV文件
                        generate_csv_file(output_file, questions)

                        print(f"✅ 批处理完成! 文件已保存到: {output_file}")
                        success_count += 1
                    else:
                        print("没有识别到任何题目")
                        error_count += 1
                        error_files.append((input_file, "没有识别到任何题目"))

                except Exception as e:
                    handle_error("批处理", e)
                    error_count += 1
                    error_files.append((input_file, str(e)))

            # 关闭进度条窗口
            progress_window.close()

            # 显示批处理结果
            result_msg = f"批处理完成！\n成功: {success_count} 个文件\n失败: {error_count} 个文件"
            if error_files:
                error_details = "\n\n失败文件:\n"
                for file, error in error_files:
                    error_details += f"- {os.path.basename(file)}: {error}\n"
                result_msg += error_details

            print(result_msg)
            sg.popup("批处理完成", result_msg)

            # 打开csv文件夹
            csv_folder = os.path.join(APP_DIR, "csv")
            if os.path.exists(csv_folder):
                open_output(csv_folder)

        elif event == "AI识别转换":
            # 检查API密钥（如果使用API）
            if values["-USE_API-"]:
                from config import API_KEY

                if API_KEY == "your_api_key_here":
                    # 弹出API密钥输入窗口
                    api_key_layout = [
                        [
                            sg.Text(
                                "请输入豆包火山API密钥:", font=(font_name, font_size)
                            )
                        ],
                        [
                            sg.InputText(
                                key="-API_KEY-",
                                password_char="*",
                                font=(font_name, font_size),
                            )
                        ],
                        [
                            sg.Button("确定", font=(font_name, font_size)),
                            sg.Button("取消", font=(font_name, font_size)),
                        ],
                    ]
                    api_key_window = sg.Window(
                        "API密钥配置", api_key_layout, font=(font_name, font_size)
                    )
                    api_key_event, api_key_values = api_key_window.read()
                    api_key_window.close()

                    if api_key_event == "确定" and api_key_values["-API_KEY-"]:
                        # 更新API密钥
                        config_py_path = os.path.join(APP_DIR, "config.py")
                        with open(config_py_path, "r") as f:
                            config_content = f.read()
                        config_content = config_content.replace(
                            "your_api_key_here", api_key_values["-API_KEY-"]
                        )
                        with open(config_py_path, "w") as f:
                            f.write(config_content)
                        print("API密钥已更新")
                    else:
                        error_msg = "未获得api_key，无法提取题目"
                        print(error_msg)
                        sg.popup_error(error_msg)
                        continue

            # 单文件模式
            input_file = values["-FILE_FULL_PATH-"] or values["-FILE-"]

            # 验证输入文件
            if not validate_input_file(input_file):
                continue

            # 生成输出文件路径
            ai_process_suffix = config.get("Processing", "ai_process_suffix")
            output_file = generate_output_file_path(input_file, ai_process_suffix)

            # 执行转换
            try:
                print(f"正在转换 {input_file} 到 {output_file}...")
                if values["-USE_API-"]:
                    print("使用豆包火山API进行提取...")
                    doc_to_csv_with_api(input_file, output_file)
                else:
                    doc_to_csv(input_file, output_file)
                print(f"✅ 转换成功! 文件已保存到: {output_file}")
                # 打开生成的CSV文件
                open_output(output_file)
                sg.popup("转换成功", f"文件已保存到: {output_file}")
            except Exception as e:
                handle_error("转换", e)

        elif event == "半人工判断":
            # 单文件模式
            # 获取用户输入
            input_file = values["-FILE_FULL_PATH-"] or values["-FILE-"]

            # 验证输入文件
            if not validate_input_file(input_file):
                continue

            # 生成输出文件路径
            semi_auto_process_suffix = config.get(
                "Processing", "semi_auto_process_suffix"
            )
            output_file = generate_output_file_path(
                input_file, semi_auto_process_suffix
            )

            try:
                print(f"开始半人工判断模式处理 {input_file}...")
                # 打开Word文档
                doc = Document(input_file)

                # 半人工处理段落
                questions = process_paragraphs_semi_auto(doc)

                # 汇总处理结果
                if questions:
                    print(f"共处理 {len(questions)} 个题目")

                    # 生成CSV文件
                    generate_csv_file(output_file, questions, with_image=True)

                    print(f"✅ 半人工判断完成! 文件已保存到: {output_file}")
                    # 打开生成的CSV文件
                    open_output(output_file)
                    sg.popup("半人工判断完成", f"文件已保存到: {output_file}")
                else:
                    print("没有确认任何题目")
                    sg.popup("半人工判断", "没有确认任何题目")

            except Exception as e:
                handle_error("半人工判断", e)

        elif event == "本地自动判断":
            # 单文件模式
            # 获取用户输入
            input_file = values["-FILE_FULL_PATH-"] or values["-FILE-"]

            # 验证输入文件
            if not validate_input_file(input_file):
                continue

            # 生成输出文件路径
            auto_process_suffix = config.get("Processing", "auto_process_suffix")
            output_file = generate_output_file_path(input_file, auto_process_suffix)

            try:
                print(f"开始本地自动判断模式处理 {input_file}...")
                # 打开Word文档
                doc = Document(input_file)

                # 自动处理段落
                questions = process_paragraphs_auto(doc)

                # 汇总处理结果
                if questions:
                    print(f"共处理 {len(questions)} 个题目")

                    # 生成CSV文件
                    generate_csv_file(output_file, questions)

                    print(f"✅ 本地自动判断完成! 文件已保存到: {output_file}")
                    # 打开生成的CSV文件
                    open_output(output_file)
                    sg.popup("本地自动判断完成", f"文件已保存到: {output_file}")
                else:
                    print("没有识别到任何题目")
                    sg.popup("本地自动判断", "没有识别到任何题目")

            except Exception as e:
                handle_error("本地自动判断", e)

        elif event == "提取图片":
            # 单文件模式
            # 获取用户输入
            input_file = values["-FILE_FULL_PATH-"] or values["-FILE-"]

            # 验证输入文件
            if not validate_input_file(input_file):
                continue

            # 调用图片提取函数
            extract_images_from_file(input_file)

        elif event == "题图匹配":
            # 调用题图匹配函数
            match_images_to_questions()

    window.close()


if __name__ == "__main__":
    main()
