import json
import requests
import time
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading

# 并发配置
MAX_WORKERS = 3  # 并发线程数，建议3-5个
API_DELAY = 3    # 每次API调用间隔秒数，避免触发限流

# 线程锁，用于进度显示
progress_lock = threading.Lock()

# 配置
API_KEY = "e086b5a947c3c2651165617b22318df5"
BASE_URL = "https://idealab.alibaba-inc.com/api/openai/v1"
MODEL_NAME = "gemini-3.1-pro-preview"

# 质检提示词
QUALITY_CHECK_PROMPT = """你是一个专业的教育质检专家，请对以下化学长文本题目进行质量检查。

请从以下三个方面进行质检：

1. 判断得分点1-5是否都准确且符合逻辑：
   - 每个得分点是否能够从原文中推导出来
   - 得分点之间是否有逻辑矛盾
   - 得分点是否完整覆盖了题目的关键步骤

2. 题目、答案、解析是否有误：
   - 题目要求是否清晰明确
   - 答案是否正确
   - 解析步骤是否正确完整

3. 题目和解析是否与依赖的原文字对应：
   - 解析中引用的数据是否能在原文字中找到
   - 题目是否基于依赖的原文字合理设计

请严格按照以下格式输出质检结果：

【质检结果】
- 得分点1: [合格/有问题] - [具体问题描述]
- 得分点2: [合格/有问题] - [具体问题描述]
- 得分点3: [合格/有问题] - [具体问题描述]
- 得分点4: [合格/有问题] - [具体问题描述]
- 得分点5: [合格/有问题] - [具体问题描述]
- 题目: [合格/有问题] - [具体问题描述]
- 答案: [合格/有问题] - [具体问题描述]
- 解析: [合格/有问题] - [具体问题描述]
- 原文对应: [合格/有问题] - [具体问题描述]

最终结论：[通过/需修改] - [总结]

题目数据：
"""


def call_api(prompt, timeout=180, max_retries=5, base_delay=10):
    """调用大模型API，带指数退避重试机制"""
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }

    payload = {
        "model": MODEL_NAME,
        "messages": [
            {"role": "user", "content": prompt}
        ],
        "temperature": 0.1,
        "max_tokens": 10000  # 增加输出长度限制
    }

    for attempt in range(max_retries):
        try:
            response = requests.post(
                f"{BASE_URL}/chat/completions",
                headers=headers,
                json=payload,
                timeout=300  # 增加超时时间到300秒
            )

            if response.status_code == 200:
                result = response.json()
                return result["choices"][0]["message"]["content"]
            elif response.status_code == 429:  # Rate limit
                # 指数退避
                delay = base_delay * (2 ** attempt)
                print(f"  第{attempt + 1}次尝试失败: API配额受限 (429)")
                if attempt < max_retries - 1:
                    print(f"  等待{delay}秒后重试...")
                    time.sleep(delay)
                else:
                    return f"API调用失败: 配额受限，已重试{max_retries}次"
            else:
                error_msg = f"API调用失败: {response.status_code}"
                print(f"  第{attempt + 1}次尝试失败: {error_msg}")
                if attempt < max_retries - 1:
                    delay = base_delay * (2 ** attempt)
                    print(f"  等待{delay}秒后重试...")
                    time.sleep(delay)
                else:
                    return error_msg
        except requests.exceptions.Timeout:
            error_msg = "API调用超时"
            print(f"  第{attempt + 1}次尝试失败: {error_msg}")
            if attempt < max_retries - 1:
                delay = base_delay * (2 ** attempt)
                print(f"  等待{delay}秒后重试...")
                time.sleep(delay)
            else:
                return error_msg
        except Exception as e:
            error_msg = f"API调用异常: {str(e)}"
            print(f"  第{attempt + 1}次尝试失败: {error_msg}")
            if attempt < max_retries - 1:
                delay = base_delay * (2 ** attempt)
                print(f"  等待{delay}秒后重试...")
                time.sleep(delay)
            else:
                return error_msg

    return "API调用失败: 达到最大重试次数"


def quality_check_single(item, index):
    """对单道题进行质检"""
    # 截取原文字避免过长
    context = item.get('依赖的原文字', '')

    prompt = QUALITY_CHECK_PROMPT + f"""
第 {index + 1} 题

题号: {item.get('题号', '')}

【问题】
{item.get('问题', '')}

【答案】
{item.get('答案', '')}

【解析】
{item.get('解析', '')}...

【依赖的原文字】
{context}

【得分点1】
{item.get('得分点1', '')}

【得分点2】
{item.get('得分点2', '')}

【得分点3】
{item.get('得分点3', '')}

【得分点4】
{item.get('得分点4', '')}

【得分点5】
{item.get('得分点5', '')}

请进行质检：
"""

    result = call_api(prompt)

    # 避免API调用过快
    time.sleep(API_DELAY)

    return result


def quality_check_task(args):
    """并发任务：质检单道题"""
    item, idx, total = args

    try:
        qc_result = quality_check_single(item, idx)

        with progress_lock:
            return {
                "题号": item.get('题号', ''),
                "索引": idx,
                "质检结果": qc_result,
                "success": True
            }
    except Exception as e:
        with progress_lock:
            return {
                "题号": item.get('题号', ''),
                "索引": idx,
                "质检结果": f"质检失败: {str(e)}",
                "success": False
            }


def parse_quality_result(result_text):
    """解析质检结果文本，提取各字段"""
    lines = result_text.split('\n')
    data = {
        "得分点1": "",
        "得分点2": "",
        "得分点3": "",
        "得分点4": "",
        "得分点5": "",
        "题目": "",
        "答案": "",
        "解析": "",
        "原文对应": "",
        "最终结论": ""
    }

    current_key = None
    for line in lines:
        line = line.strip()
        for key in ["得分点1", "得分点2", "得分点3", "得分点4", "得分点5", "题目", "答案", "解析", "原文对应", "最终结论"]:
            if key + ":" in line:
                data[key] = line.split(":", 1)[1].strip()
                current_key = key
                break

    return data


def save_to_excel(results, output_file):
    """保存结果到Excel"""
    rows = []

    for r in results:
        parsed = parse_quality_result(r.get("质检结果", ""))

        row = {
            "题号": r.get("题号", ""),
            "得分点1": parsed.get("得分点1", ""),
            "得分点2": parsed.get("得分点2", ""),
            "得分点3": parsed.get("得分点3", ""),
            "得分点4": parsed.get("得分点4", ""),
            "得分点5": parsed.get("得分点5", ""),
            "题目": parsed.get("题目", ""),
            "答案": parsed.get("答案", ""),
            "解析": parsed.get("解析", ""),
            "原文对应": parsed.get("原文对应", ""),
            "最终结论": parsed.get("最终结论", ""),
            "详细质检报告": r.get("质检结果", "")
        }
        rows.append(row)

    df = pd.DataFrame(rows)

    # 创建Excel工作簿
    wb = Workbook()
    ws = wb.active
    ws.title = "质检结果"

    # 写入表头
    headers = ["题号", "得分点1", "得分点2", "得分点3", "得分点4", "得分点5",
               "题目", "答案", "解析", "原文对应", "最终结论", "详细质检报告"]

    # 设置样式
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # 写入数据
    wrap_alignment = Alignment(wrap_text=True, vertical="top")

    for row_num, row_data in enumerate(rows, 2):
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=row_num, column=col_num, value=row_data.get(header, ""))
            cell.alignment = wrap_alignment
            cell.border = thin_border

            # 根据结论设置颜色
            if header == "最终结论":
                if "通过" in row_data.get("最终结论", ""):
                    cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                elif "需修改" in row_data.get("最终结论", "") or "有问题" in row_data.get("最终结论", ""):
                    cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    # 设置列宽
    column_widths = {
        1: 8,    # 题号
        2: 40,   # 得分点1
        3: 40,   # 得分点2
        4: 40,   # 得分点3
        5: 40,   # 得分点4
        6: 40,   # 得分点5
        7: 30,   # 题目
        8: 30,   # 答案
        9: 30,   # 解析
        10: 30,  # 原文对应
        11: 15,  # 最终结论
        12: 80,  # 详细质检报告
    }

    for col, width in column_widths.items():
        ws.column_dimensions[chr(64 + col) if col <= 26 else 'A' + chr(64 + col - 26)].width = width

    # 设置行高
    for row_num in range(2, len(rows) + 2):
        ws.row_dimensions[row_num].height = 80

    wb.save(output_file)
    print(f"Excel文件已保存: {output_file}")


def run_quality_check(input_file, output_file, start_idx=0, end_idx=None, max_workers=MAX_WORKERS):
    """批量进行质检（并发版本）"""
    # 读取数据
    with open(input_file, 'r', encoding='utf-8') as f:
        data = json.load(f)

    if end_idx is None:
        end_idx = len(data)

    # 准备任务参数
    tasks = [(data[i], i, end_idx - start_idx) for i in range(start_idx, end_idx)]

    results = []
    completed_count = 0
    total = len(tasks)
    start_time = time.time()

    print(f"开始质检，共 {total} 道题，并发数: {max_workers}")
    print(f"开始时间: {time.strftime('%Y-%m-%d %H:%M:%S')}")
    print("-" * 60)

    # 使用线程池并发执行
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        # 提交所有任务
        future_to_task = {executor.submit(quality_check_task, task): task for task in tasks}

        # 收集结果
        for future in as_completed(future_to_task):
            task_args = future_to_task[future]
            idx = task_args[1]

            try:
                result = future.result()
                results.append(result)
                completed_count += 1

                # 进度显示
                progress = completed_count / total * 100
                elapsed_time = time.time() - start_time
                avg_time = elapsed_time / completed_count if completed_count > 0 else 0
                remaining_time = avg_time * (total - completed_count)

                def format_time(seconds):
                    if seconds < 60:
                        return f"{int(seconds)}秒"
                    elif seconds < 3600:
                        return f"{int(seconds/60)}分钟"
                    else:
                        hours = int(seconds / 3600)
                        mins = int((seconds % 3600) / 60)
                        return f"{hours}小时{mins}分钟"

                print(f"[{completed_count}/{total}] ({progress:.1f}%) 题号 {result.get('题号', '')} 质检完成 | "
                      f"已用: {format_time(elapsed_time)} | 剩余: {format_time(remaining_time)}")

                # 每完成5道题保存一次中间结果
                if completed_count % 5 == 0:
                    # 按索引排序
                    sorted_results = sorted(results, key=lambda x: x.get('索引', 0))
                    save_to_excel(sorted_results, output_file)
                    print(f"  -> 已保存中间结果 (前{completed_count}题)")

            except Exception as e:
                print(f"[错误] 第{idx + 1}题处理失败: {str(e)}")

    # 最终保存
    sorted_results = sorted(results, key=lambda x: x.get('索引', 0))
    save_to_excel(sorted_results, output_file)

    # 总用时
    total_time = time.time() - start_time
    total_time_str = time.strftime('%H:%M:%S', time.gmtime(total_time))

    print(f"\n{'='*60}")
    print(f"质检完成！结果已保存到: {output_file}")
    print(f"结束时间: {time.strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"总用时: {total_time_str}")

    # 统计
    passed = 0
    need_fix = 0
    for r in results:
        if r.get("success", False) and "通过" in r.get("质检结果", "") and "需修改" not in r.get("质检结果", ""):
            passed += 1
        else:
            need_fix += 1

    print(f"\n统计结果:")
    print(f"  通过: {passed} 题")
    print(f"  需修改: {need_fix} 题")
    print(f"  总计: {len(results)} 题")

    return sorted_results


if __name__ == "__main__":
    # ==================== 配置区域 ====================
    # 可以修改下面的配置来选择要处理的文件

    # 文件配置
    FILES_CONFIG = [
  
        {
            "input": "化学长文本数据.json",
            "output": "质检结果_化学.xlsx",
            "start_idx": 0,
            "end_idx": None,
        }
    ]

    # 并发配置
    MAX_WORKERS = 3  # 并发线程数，建议3-5个（太大会触发API限流）

    # ==================================================

    for config in FILES_CONFIG:
        print(f"\n{'#'*60}")
        print(f"# 开始处理: {config['input']}")
        print(f"{'#'*60}\n")

        results = run_quality_check(
            input_file=config["input"],
            output_file=config["output"],
            start_idx=config["start_idx"],
            end_idx=config["end_idx"],
            max_workers=MAX_WORKERS
        )

        print(f"\n完成: {config['input']} -> {config['output']}")
        print("-" * 40)

    print(f"\n所有文件处理完成！")
