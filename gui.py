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
import pandas as pd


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


def create_progress_window(title, total, font_name, font_size):
    """创建进度条窗口"""
    progress_layout = [
        [sg.Text(title, font=(font_name, font_size + 2, "bold"))],
        [sg.ProgressBar(total, orientation="h", size=(30, 20), key="-PROGRESS-")],
        [
            sg.Text("当前处理:", font=(font_name, font_size)),
            sg.Text("", key="-STATUS-", font=(font_name, font_size)),
        ],
        [
            sg.Text("进度:", font=(font_name, font_size)),
            sg.Text(
                "0/%d" % total,
                key="-PROGRESS_TEXT-",
                font=(font_name, font_size),
            ),
        ],
        [sg.Button("取消", font=(font_name, font_size))],
    ]

    progress_window = sg.Window(
        title,
        progress_layout,
        font=(font_name, font_size),
        finalize=True,
    )
    return progress_window


def batch_process(
    folder,
    process_func,
    progress_title,
    success_message,
    output_folder,
    font_name,
    font_size,
):
    """批量处理函数"""
    if not folder:
        sg.popup_error("请选择要批处理的文件夹")
        return

    # 检查文件夹是否存在
    if not os.path.exists(folder):
        sg.popup_error(f"文件夹不存在: {folder}")
        return

    # 查找文件夹中的所有文档文件
    doc_files = []
    file_extensions = config.get("Processing", "file_extensions").split(",")
    for file in os.listdir(folder):
        if any(file.lower().endswith(ext) for ext in file_extensions):
            doc_files.append(os.path.join(folder, file))

    if not doc_files:
        sg.popup_error("文件夹中没有找到文档文件")
        return

    print(f"开始{progress_title}，共找到 {len(doc_files)} 个文档文件")

    # 创建进度条窗口
    progress_window = create_progress_window(
        progress_title, len(doc_files), font_name, font_size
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
            return

        try:
            # 调用处理函数
            success = process_func(input_file)
            if success:
                success_count += 1
            else:
                error_count += 1
                error_files.append((input_file, "处理失败"))

        except Exception as e:
            handle_error(progress_title, e)
            error_count += 1
            error_files.append((input_file, str(e)))

    # 关闭进度条窗口
    progress_window.close()

    # 显示批处理结果
    result_msg = (
        f"{success_message}！\n成功: {success_count} 个文件\n失败: {error_count} 个文件"
    )
    if error_files:
        error_details = "\n\n失败文件:\n"
        for file, error in error_files:
            error_details += f"- {os.path.basename(file)}: {error}\n"
        result_msg += error_details

    print(result_msg)
    sg.popup(success_message, result_msg)

    # 打开输出文件夹
    if os.path.exists(output_folder):
        open_output(output_folder)


def 图题匹配(question_file, image_folder):
    """图片匹配功能"""
    # 读入题库文件,为一个DataFrame
    import pandas as pd

    df = pd.read_csv(question_file)

    # 直接遍历图片文件夹获取所有图片
    from pathlib import Path

    image_path = Path(image_folder)
    all_images = []
    for img_file in image_path.glob("*.png"):
        all_images.append(str(img_file))

    # 按文件名自然排序（数字按数值排序）
    def natural_sort_key(s):
        import re

        return [
            int(c) if c.isdigit() else c.lower()
            for c in re.split("([0-9]+)", os.path.basename(s))
        ]

    all_images.sort(key=natural_sort_key)
    print(f"找到 {len(all_images)} 张图片")
    for i, img in enumerate(all_images):
        print(f"  图片 {i}: {os.path.basename(img)}")

    # 加载配置
    theme = config.get("UI", "theme")
    font_name = config.get("UI", "font_name")
    font_size = int(config.get("UI", "font_size"))

    # 设置GUI主题
    sg.theme(theme)

    # 初始化图片列
    if "图片" not in df.columns:
        df["图片"] = ""

    # 当前题目索引
    current_question = 0
    # 已使用的图片（按题目索引存储）
    used_images = {}
    # 废弃的图片
    discarded_images = set()
    # 当前图片索引
    current_image = 0
    # 图片列表
    image_list = []
    # 记录上次添加图片的位置
    last_added_image_index = 0

    # 获取当前题目的图片列表
    def get_current_image_list():
        nonlocal image_list, current_image, last_added_image_index
        # 清除当前图片列表
        image_list = []
        # 获取所有题目的已使用图片
        all_used_images = set()
        for used_set in used_images.values():
            all_used_images.update(used_set)
        # 过滤掉所有已使用和废弃的图片
        image_list = [
            img
            for img in all_images
            if img not in all_used_images and img not in discarded_images
        ]

        # 确保按文件名自然排序（数字按数值排序）
        def natural_sort_key(s):
            import re

            return [
                int(c) if c.isdigit() else c.lower()
                for c in re.split("([0-9]+)", os.path.basename(s))
            ]

        image_list.sort(key=natural_sort_key)
        print(f"当前题目: {current_question + 1}, 可用图片: {len(image_list)} 张")
        for i, img in enumerate(image_list):
            print(f"  图片 {i}: {os.path.basename(img)}")
        # 切换到新题目时，总是显示排序后图片列表的第一张
        if image_list:
            current_image = 0
        else:
            current_image = 0
        print(f"设置current_image为: {current_image}")
        # 更新按钮状态
        try:
            match_window["-BUTTON_PREV_IMG-"].update(disabled=len(image_list) <= 1)
            match_window["-BUTTON_ADD_IMG-"].update(disabled=not image_list)
            match_window["-BUTTON_NEXT_IMG-"].update(disabled=len(image_list) <= 1)
            match_window["-BUTTON_DISCARD_IMG-"].update(disabled=not image_list)
            print(
                f"更新按钮状态: 上一张={len(image_list) <= 1}, 添加={not image_list}, 下一张={len(image_list) <= 1}, 废弃={not image_list}"
            )
        except Exception as e:
            print(f"更新按钮状态失败: {str(e)}")

    # 初始化第一个题目
    get_current_image_list()

    # 创建图片预览窗口布局
    match_layout = [
        [sg.Text("题图匹配", font=(font_name, font_size + 2, "bold"))],
        [
            sg.Text(
                f"题目 {current_question + 1}/{len(df)}",
                key="-QUESTION_NUM-",
                font=(font_name, font_size),
            )
        ],
        [sg.Text("题干:", font=(font_name, font_size))],
        [
            sg.Multiline(
                df.iloc[current_question].get("题干", ""),
                size=(60, 5),
                key="-QUESTION_TEXT-",
                font=(font_name, font_size),
            )
        ],
        [
            sg.Button(
                "上一题",
                size=(10, 1),
                font=(font_name, font_size),
                disabled=current_question == 0,
                key="-BUTTON_PREV_Q-",
            ),
            sg.Button(
                "下一题",
                size=(10, 1),
                font=(font_name, font_size),
                key="-BUTTON_NEXT_Q-",
            ),
        ],
        [sg.HSeparator()],
        [
            sg.Button(
                "上一张",
                size=(10, 1),
                font=(font_name, font_size),
                disabled=len(image_list) <= 1,
                key="-BUTTON_PREV_IMG-",
            ),
            sg.Button(
                "匹配此图",
                size=(10, 1),
                font=(font_name, font_size),
                disabled=not image_list,
                key="-BUTTON_ADD_IMG-",
            ),
            sg.Button(
                "下一张",
                size=(10, 1),
                font=(font_name, font_size),
                disabled=len(image_list) <= 1,
                key="-BUTTON_NEXT_IMG-",
            ),
        ],
        [
            sg.Text("当前图片:", font=(font_name, font_size)),
            sg.Text(
                "",
                key="-IMAGE_FILENAME-",
                font=(font_name, font_size),
                justification="center",
            ),
            sg.Button(
                "废弃此图片",
                size=(10, 1),
                font=(font_name, font_size),
                disabled=not image_list,
                key="-BUTTON_DISCARD_IMG-",
            ),
        ],
        [
            sg.Button(
                "提前结束匹配" if current_question < len(df) - 1 else "全部匹配完成",
                size=(15, 1),
                font=(font_name, font_size),
                key="-BUTTON_FINISH-",
            ),
        ],
        [sg.Image(data=None, key="-IMAGE-", size=(400, 300))],
    ]

    # 创建窗口
    match_window = sg.Window(
        "题图匹配", match_layout, font=(font_name, font_size), finalize=True
    )

    # 显示第一张图片
    if image_list:
        # 读取图片为base64
        import base64

        try:
            with open(image_list[0], "rb") as f:
                img_data = base64.b64encode(f.read()).decode("utf-8")
            # 尝试获取图片尺寸并缩小到50%
            try:
                import io
                from PIL import Image

                img = Image.open(io.BytesIO(base64.b64decode(img_data)))
                width, height = img.size
                new_width = int(width * 0.5)
                new_height = int(height * 0.5)
                # 调整图片大小
                resized_img = img.resize((new_width, new_height))
                # 转换回base64
                buffer = io.BytesIO()
                resized_img.save(buffer, format="PNG")
                resized_img_data = base64.b64encode(buffer.getvalue()).decode("utf-8")
                match_window["-IMAGE-"].update(data=resized_img_data)
            except Exception as e:
                print(f"调整图片尺寸失败，使用原图: {str(e)}")
                match_window["-IMAGE-"].update(data=img_data)
            try:
                match_window["-IMAGE_FILENAME-"].update(os.path.basename(image_list[0]))
            except Exception as e:
                print(f"更新图片元素失败: {str(e)}")
        except Exception as e:
            print(f"显示图片失败: {str(e)}")

    # 事件循环
    while True:
        event, values = match_window.read()

        if event == sg.WIN_CLOSED or event == "-BUTTON_FINISH-":
            break
        elif event == "-BUTTON_PREV_Q-":
            if current_question > 0:
                print(f"上一题按钮点击 - 当前题目: {current_question}")
                current_question -= 1
                get_current_image_list()
                print(
                    f"切换到题目: {current_question}, image_list长度: {len(image_list)}"
                )
                match_window["-QUESTION_NUM-"].update(
                    f"题目 {current_question + 1}/{len(df)}"
                )
                match_window["-QUESTION_TEXT-"].update(
                    df.iloc[current_question].get("题干", "")
                )
                # 显示第一张图片
                if image_list:
                    import base64

                    try:
                        with open(image_list[0], "rb") as f:
                            img_data = base64.b64encode(f.read()).decode("utf-8")
                        try:
                            match_window["-IMAGE-"].update(data=img_data)
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[0])
                            )
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[0])
                            )
                        except Exception as e:
                            print(f"更新图片元素失败: {str(e)}")
                    except Exception as e:
                        print(f"显示图片失败: {str(e)}")
                else:
                    try:
                        match_window["-IMAGE-"].update(data=None)
                        match_window["-IMAGE_FILENAME-"].update("")
                        match_window["-IMAGE_FILENAME-"].update("")
                    except Exception as e:
                        print(f"更新图片显示失败: {str(e)}")
                # 更新按钮状态
                match_window["-BUTTON_PREV_Q-"].update(disabled=current_question == 0)
                match_window["-BUTTON_NEXT_Q-"].update(
                    disabled=current_question == len(df) - 1
                )
                match_window["-BUTTON_PREV_IMG-"].update(disabled=len(image_list) <= 1)
                match_window["-BUTTON_ADD_IMG-"].update(disabled=not image_list)
                match_window["-BUTTON_NEXT_IMG-"].update(disabled=len(image_list) <= 1)
                # 更新完成按钮名称
                finish_button_text = (
                    "提前结束匹配" if current_question < len(df) - 1 else "全部匹配完成"
                )
                match_window["-BUTTON_FINISH-"].update(finish_button_text)
        elif event == "-BUTTON_NEXT_Q-":
            if current_question < len(df) - 1:
                print(f"下一题按钮点击 - 当前题目: {current_question}")
                current_question += 1
                get_current_image_list()
                print(
                    f"切换到题目: {current_question}, image_list长度: {len(image_list)}"
                )
                match_window["-QUESTION_NUM-"].update(
                    f"题目 {current_question + 1}/{len(df)}"
                )
                match_window["-QUESTION_TEXT-"].update(
                    df.iloc[current_question].get("题干", "")
                )
                # 显示第一张图片
                if image_list:
                    import base64

                    try:
                        with open(image_list[0], "rb") as f:
                            img_data = base64.b64encode(f.read()).decode("utf-8")
                        try:
                            match_window["-IMAGE-"].update(data=img_data)
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[0])
                            )
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[0])
                            )
                        except Exception as e:
                            print(f"更新图片元素失败: {str(e)}")
                    except Exception as e:
                        print(f"显示图片失败: {str(e)}")
                else:
                    try:
                        match_window["-IMAGE-"].update(data=None)
                        match_window["-IMAGE_FILENAME-"].update("")
                        match_window["-IMAGE_FILENAME-"].update("")
                    except Exception as e:
                        print(f"更新图片显示失败: {str(e)}")
                # 更新按钮状态
                match_window["-BUTTON_PREV_Q-"].update(disabled=current_question == 0)
                match_window["-BUTTON_NEXT_Q-"].update(
                    disabled=current_question == len(df) - 1
                )
                match_window["-BUTTON_PREV_IMG-"].update(disabled=len(image_list) <= 1)
                match_window["-BUTTON_ADD_IMG-"].update(disabled=not image_list)
                match_window["-BUTTON_NEXT_IMG-"].update(disabled=len(image_list) <= 1)
                # 更新完成按钮名称
                finish_button_text = (
                    "提前结束匹配" if current_question < len(df) - 1 else "全部匹配完成"
                )
                match_window["-BUTTON_FINISH-"].update(finish_button_text)
        elif event == "-BUTTON_PREV_IMG-":
            if image_list and current_image > 0:
                current_image -= 1
                import base64

                try:
                    with open(image_list[current_image], "rb") as f:
                        img_data = base64.b64encode(f.read()).decode("utf-8")
                    # 尝试获取图片尺寸并缩小到50%
                    try:
                        import io
                        from PIL import Image

                        img = Image.open(io.BytesIO(base64.b64decode(img_data)))
                        width, height = img.size
                        new_width = int(width * 0.5)
                        new_height = int(height * 0.5)
                        # 调整图片大小
                        resized_img = img.resize((new_width, new_height))
                        # 转换回base64
                        buffer = io.BytesIO()
                        resized_img.save(buffer, format="PNG")
                        resized_img_data = base64.b64encode(buffer.getvalue()).decode(
                            "utf-8"
                        )
                        match_window["-IMAGE-"].update(data=resized_img_data)
                    except Exception as e:
                        print(f"调整图片尺寸失败，使用原图: {str(e)}")
                        match_window["-IMAGE-"].update(data=img_data)
                    try:
                        match_window["-IMAGE_FILENAME-"].update(
                            os.path.basename(image_list[current_image])
                        )
                        match_window["-IMAGE_FILENAME-"].update(
                            os.path.basename(image_list[current_image])
                        )
                    except Exception as e:
                        print(f"更新图片元素失败: {str(e)}")
                except Exception as e:
                    print(f"显示图片失败: {str(e)}")
        elif event == "-BUTTON_NEXT_IMG-":
            print(
                f"下一张按钮点击 - image_list长度: {len(image_list)}, current_image: {current_image}"
            )
            if image_list and current_image < len(image_list) - 1:
                current_image += 1
                print(f"更新后current_image: {current_image}")
                import base64

                try:
                    with open(image_list[current_image], "rb") as f:
                        img_data = base64.b64encode(f.read()).decode("utf-8")
                    # 尝试获取图片尺寸并缩小到50%
                    try:
                        import io
                        from PIL import Image

                        img = Image.open(io.BytesIO(base64.b64decode(img_data)))
                        width, height = img.size
                        new_width = int(width * 0.5)
                        new_height = int(height * 0.5)
                        # 调整图片大小
                        resized_img = img.resize((new_width, new_height))
                        # 转换回base64
                        buffer = io.BytesIO()
                        resized_img.save(buffer, format="PNG")
                        resized_img_data = base64.b64encode(buffer.getvalue()).decode(
                            "utf-8"
                        )
                        match_window["-IMAGE-"].update(data=resized_img_data)
                    except Exception as e:
                        print(f"调整图片尺寸失败，使用原图: {str(e)}")
                        match_window["-IMAGE-"].update(data=img_data)
                    try:
                        match_window["-IMAGE_FILENAME-"].update(
                            os.path.basename(image_list[current_image])
                        )
                        match_window["-IMAGE_FILENAME-"].update(
                            os.path.basename(image_list[current_image])
                        )
                        print(
                            f"图片更新成功: {os.path.basename(image_list[current_image])}"
                        )
                    except Exception as e:
                        print(f"更新图片元素失败: {str(e)}")
                except Exception as e:
                    print(f"显示图片失败: {str(e)}")
            else:
                print(
                    f"条件不满足: image_list={bool(image_list)}, current_image < len(image_list)-1={current_image < len(image_list)-1 if image_list else False}"
                )
        elif event == "-BUTTON_ADD_IMG-":
            if image_list:
                # 获取当前图片路径
                current_img = image_list[current_image]
                # 计算相对路径
                relative_path = os.path.relpath(
                    current_img, os.path.dirname(question_file)
                )
                # 获取当前题目的图片列
                current_images = df.iloc[current_question].get("图片", "")
                # 如果已有图片，用逗号分隔
                if current_images:
                    current_images += f",{relative_path}"
                else:
                    current_images = relative_path
                # 更新数据框
                df.loc[current_question, "图片"] = current_images
                # 将图片添加到已使用集合（按题目存储）
                if current_question not in used_images:
                    used_images[current_question] = set()
                used_images[current_question].add(current_img)
                # 记录当前添加的图片在all_images中的位置
                if current_img in all_images:
                    last_added_image_index = (
                        all_images.index(current_img) + 1
                    )  # 指向下一张图片
                # 从图片列表中移除
                image_list.pop(current_image)
                # 如果还有图片，显示下一张
                if image_list:
                    current_image = min(current_image, len(image_list) - 1)
                    import base64

                    try:
                        with open(image_list[current_image], "rb") as f:
                            img_data = base64.b64encode(f.read()).decode("utf-8")
                        # 尝试获取图片尺寸并缩小到50%
                        try:
                            import io
                            from PIL import Image

                            img = Image.open(io.BytesIO(base64.b64decode(img_data)))
                            width, height = img.size
                            new_width = int(width * 0.5)
                            new_height = int(height * 0.5)
                            # 调整图片大小
                            resized_img = img.resize((new_width, new_height))
                            # 转换回base64
                            buffer = io.BytesIO()
                            resized_img.save(buffer, format="PNG")
                            resized_img_data = base64.b64encode(
                                buffer.getvalue()
                            ).decode("utf-8")
                            match_window["-IMAGE-"].update(data=resized_img_data)
                        except Exception as e:
                            print(f"调整图片尺寸失败，使用原图: {str(e)}")
                            match_window["-IMAGE-"].update(data=img_data)
                        try:
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[current_image])
                            )
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[current_image])
                            )
                        except Exception as e:
                            print(f"更新图片元素失败: {str(e)}")
                    except Exception as e:
                        print(f"显示图片失败: {str(e)}")
                else:
                    try:
                        match_window["-IMAGE-"].update(data=None)
                        match_window["-IMAGE_FILENAME-"].update("")
                        match_window["-IMAGE_FILENAME-"].update("")
                    except Exception as e:
                        print(f"更新图片显示失败: {str(e)}")
                # 更新按钮状态
                try:
                    match_window["-BUTTON_PREV_IMG-"].update(
                        disabled=len(image_list) <= 1
                    )
                    match_window["-BUTTON_ADD_IMG-"].update(disabled=not image_list)
                    match_window["-BUTTON_NEXT_IMG-"].update(
                        disabled=len(image_list) <= 1
                    )
                except Exception as e:
                    print(f"更新按钮状态失败: {str(e)}")
        elif event == "-BUTTON_DISCARD_IMG-":
            if image_list:
                # 获取当前图片路径
                current_img = image_list[current_image]
                # 将图片添加到废弃集合
                discarded_images.add(current_img)
                print(f"废弃图片: {os.path.basename(current_img)}")
                # 从图片列表中移除
                image_list.pop(current_image)
                # 如果还有图片，显示下一张
                if image_list:
                    current_image = min(current_image, len(image_list) - 1)
                    import base64

                    try:
                        with open(image_list[current_image], "rb") as f:
                            img_data = base64.b64encode(f.read()).decode("utf-8")
                        # 尝试获取图片尺寸并缩小到50%
                        try:
                            import io
                            from PIL import Image

                            img = Image.open(io.BytesIO(base64.b64decode(img_data)))
                            width, height = img.size
                            new_width = int(width * 0.5)
                            new_height = int(height * 0.5)
                            # 调整图片大小
                            resized_img = img.resize((new_width, new_height))
                            # 转换回base64
                            buffer = io.BytesIO()
                            resized_img.save(buffer, format="PNG")
                            resized_img_data = base64.b64encode(
                                buffer.getvalue()
                            ).decode("utf-8")
                            match_window["-IMAGE-"].update(data=resized_img_data)
                        except Exception as e:
                            print(f"调整图片尺寸失败，使用原图: {str(e)}")
                            match_window["-IMAGE-"].update(data=img_data)
                        try:
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[current_image])
                            )
                            match_window["-IMAGE_FILENAME-"].update(
                                os.path.basename(image_list[current_image])
                            )
                        except Exception as e:
                            print(f"更新图片元素失败: {str(e)}")
                    except Exception as e:
                        print(f"显示图片失败: {str(e)}")
                else:
                    try:
                        match_window["-IMAGE-"].update(data=None)
                        match_window["-IMAGE_FILENAME-"].update("")
                        match_window["-IMAGE_FILENAME-"].update("")
                    except Exception as e:
                        print(f"更新图片显示失败: {str(e)}")
                # 更新按钮状态
                try:
                    match_window["-BUTTON_PREV_IMG-"].update(
                        disabled=len(image_list) <= 1
                    )
                    match_window["-BUTTON_ADD_IMG-"].update(disabled=not image_list)
                    match_window["-BUTTON_NEXT_IMG-"].update(
                        disabled=len(image_list) <= 1
                    )
                    match_window["-BUTTON_DISCARD_IMG-"].update(disabled=not image_list)
                except Exception as e:
                    print(f"更新按钮状态失败: {str(e)}")

    # 关闭窗口
    match_window.close()

    # 输出新的题库csv文件
    output_file = os.path.splitext(question_file)[0] + "_已配图.csv"
    df.to_csv(output_file, index=False, encoding="utf-8-sig")

    return output_file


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
                图题匹配(question_file, image_folder)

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
                        sg.Button(
                            "半人工生成题库",
                            size=(12, 1),
                            font=(font_name, font_size),
                            key="-BUTTON_SEMI_AUTO-",
                        ),
                        sg.Button(
                            "自动生成题库",
                            size=(12, 1),
                            font=(font_name, font_size),
                            key="-BUTTON_AUTO-",
                        ),
                        sg.Button(
                            "提取图片",
                            size=(10, 1),
                            font=(font_name, font_size),
                            key="-BUTTON_EXTRACT_IMAGES-",
                        ),
                        sg.Button(
                            "题图匹配",
                            size=(10, 1),
                            font=(font_name, font_size),
                            key="-BUTTON_MATCH_IMAGES-",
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
                            "批量生成题库",
                            size=(12, 1),
                            font=(font_name, font_size),
                            key="-BUTTON_BATCH_GENERATE-",
                        ),
                        sg.Button(
                            "批量提取图片",
                            size=(12, 1),
                            font=(font_name, font_size),
                            key="-BUTTON_BATCH_EXTRACT-",
                        ),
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

        elif event == "-BUTTON_BATCH_GENERATE-":
            # 批处理模式
            folder = values["-FOLDER-"]

            # 定义批处理函数
            def batch_process_func(input_file):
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
                    return True
                else:
                    print("没有识别到任何题目")
                    return False

            # 调用通用批量处理函数
            csv_folder = os.path.join(APP_DIR, "csv")
            batch_process(
                folder,
                batch_process_func,
                "批量处理",
                "批处理完成",
                csv_folder,
                font_name,
                font_size,
            )

        elif event == "-BUTTON_BATCH_EXTRACT-":
            # 批处理模式
            folder = values["-FOLDER-"]

            # 定义批量提取图片函数
            def batch_extract_images_func(input_file):
                print(f"开始提取 {input_file} 中的图片...")
                # 导入base64模块
                import base64

                # 打开Word文档
                doc = Document(input_file)

                # 从doc_to_csv_with_api导入图片提取函数
                from doc_to_csv_with_api import extract_images_with_positions

                # 提取图片及其位置
                images_with_positions = extract_images_with_positions(doc)
                print(f"提取到 {len(images_with_positions)} 张图片")

                # 从输入文件路径提取文件名（不包含扩展名）
                doc_name = Path(input_file).stem
                # 构建图片保存目录路径
                img_dir = os.path.join(APP_DIR, "down_imgs", doc_name)
                # 确保目录存在
                os.makedirs(img_dir, exist_ok=True)

                # 批量保存图片
                for j, (para_idx, img_base64) in enumerate(images_with_positions):
                    # 构建保存路径
                    save_path = os.path.join(img_dir, f"image_{j+1}.png")
                    # 解码base64并保存为图片
                    img_data = base64.b64decode(img_base64)
                    with open(save_path, "wb") as f:
                        f.write(img_data)
                    print(f"图片已保存到: {save_path}")

                print(f"✅ 图片提取完成! 共提取 {len(images_with_positions)} 张图片")
                return True

            # 调用通用批量处理函数
            down_imgs_folder = os.path.join(APP_DIR, "down_imgs")
            batch_process(
                folder,
                batch_extract_images_func,
                "批量提取图片",
                "批量提取图片完成",
                down_imgs_folder,
                font_name,
                font_size,
            )

        elif event == "-BUTTON_SEMI_AUTO-":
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

        elif event == "-BUTTON_AUTO-":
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

        elif event == "-BUTTON_EXTRACT_IMAGES-":
            # 单文件模式
            # 获取用户输入
            input_file = values["-FILE_FULL_PATH-"] or values["-FILE-"]

            # 验证输入文件
            if not validate_input_file(input_file):
                continue

            # 调用图片提取函数
            extract_images_from_file(input_file)

        elif event == "-BUTTON_MATCH_IMAGES-":
            # 调用题图匹配函数
            match_images_to_questions()

    window.close()


if __name__ == "__main__":
    main()
