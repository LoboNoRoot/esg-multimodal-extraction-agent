#!/usr/bin/env python3
"""
手动评估工具：将手工核对的Excel数据整合到项目评估体系中
并自动计算F1、准确率、召回率等指标
"""

import argparse
import csv
import json
import pandas as pd
from pathlib import Path
from typing import Dict, List, Tuple
import os

def load_manual_validation_data(validation_dir: Path) -> Dict[str, Dict]:
    """
    加载手工核对的数据
    支持多种格式的Excel、CSV和JSON文件
    """
    validation_data = {}

    # 检查目录是否存在
    if not validation_dir.exists():
        print(f"警告: 验证目录 {validation_dir} 不存在")
        return validation_data

    # 处理Excel文件（.xlsx, .xls, .xlsm, .xlsb）
    excel_extensions = ['*.xlsx', '*.xls', '*.xlsm', '*.xlsb']
    for ext in excel_extensions:
        for excel_file in validation_dir.glob(ext):
            print(f"处理Excel文件: {excel_file.name}")
            try:
                # 尝试读取Excel文件
                df = pd.read_excel(excel_file, sheet_name=0)  # 默认读取第一个工作表

                # 如果有多个工作表，尝试寻找包含验证数据的工作表
                try:
                    excel_file_sheets = pd.ExcelFile(excel_file)
                    sheet_names = excel_file_sheets.sheet_names

                    # 寻找合适的工作表 - 优先选择名称含有"validation", "result", "esg", "验证", "结果"等的表格
                    target_sheet = None
                    for sheet_name in sheet_names:
                        lower_name = sheet_name.lower()
                        if any(keyword in lower_name for keyword in ['validation', 'result', 'esg', 'validate', '验证', '结果', '数据']):
                            target_sheet = sheet_name
                            break

                    # 如果没找到特定命名的工作表，则使用第一个
                    if target_sheet is None:
                        target_sheet = sheet_names[0]

                    df = pd.read_excel(excel_file, sheet_name=target_sheet)
                except:
                    # 如果无法获取工作表列表，则使用默认方式读取第一个工作表
                    df = pd.read_excel(excel_file, sheet_name=0)

                # 假设Excel包含 report_id, field_key, validation_result 列
                report_id = excel_file.stem.replace('.xlsx', '').replace('.xls', '').replace('.xlsm', '').replace('.xlsb', '')

                report_validation = {}

                # 检查DataFrame是否为空
                if df.empty:
                    print(f"  警告: Excel文件 {excel_file.name} 为空")
                    continue

                # 检查必需的列
                column_variants = {
                    'field_key': ['field_key', 'field', 'field_name', 'field_key_name', '指标', '字段', '指标名称', '数据项'],
                    'validation_result': ['validation_result', 'result', 'status', 'validation_status', '验证结果', '状态', '结果', 'correctness', 'accuracy'],
                    'value': ['value', '数值', '值', 'data_value', 'original_value', 'raw_value']
                }

                # 寻找各列的实际列名
                found_columns = {}
                for logical_col, possible_names in column_variants.items():
                    for name in possible_names:
                        if name in df.columns:
                            found_columns[logical_col] = name
                            break

                if 'field_key' not in found_columns:
                    print(f"  警告: 在 {excel_file.name} 中未找到字段标识列，可用列: {list(df.columns)}")
                    # 尝试使用第一列为字段键
                    if len(df.columns) > 0:
                        found_columns['field_key'] = df.columns[0]
                    else:
                        continue

                if 'validation_result' not in found_columns:
                    print(f"  警告: 在 {excel_file.name} 中未找到验证结果列，可用列: {list(df.columns)}")
                    # 如果没有验证结果列，则默认为正确
                    found_columns['validation_result'] = None

                # 解析每一行数据
                for _, row in df.iterrows():
                    field_key = row.get(found_columns['field_key'], '')
                    if pd.isna(field_key) or field_key == '':
                        continue  # 跳过空字段键

                    field_key = str(field_key)  # 确保转换为字符串

                    validation_result = ''
                    if 'validation_result' in found_columns and found_columns['validation_result']:
                        validation_result = str(row.get(found_columns['validation_result'], '')).lower()

                    # 解析验证结果
                    if validation_result in ['correct', 'true', '1', 'yes', '正确', '对', '是', '√', 'valid', 'accurate', 'right']:
                        report_validation[field_key] = {'status': 'correct'}
                    elif validation_result in ['incorrect', 'false', '0', 'no', '错误', '错', '否', '×', 'invalid', 'inaccurate', 'wrong', 'not correct']:
                        report_validation[field_key] = {'status': 'incorrect'}
                    elif validation_result in ['missing', 'absent', 'none', 'not_found', '缺失', '无', '未找到', '空白', 'empty', 'not present']:
                        report_validation[field_key] = {'status': 'missing'}
                    else:
                        # 如果验证结果不是预定义的几个值之一，但有其他值，也可以记录
                        report_validation[field_key] = {'status': 'unknown', 'raw_result': validation_result}

                        # 检查是否有值列，如果有则额外记录原始值
                        if 'value' in found_columns and found_columns['value'] in row:
                            original_value = row[found_columns['value']]
                            if not pd.isna(original_value):
                                report_validation[field_key]['original_value'] = str(original_value)

                validation_data[report_id] = report_validation
                print(f"  成功从Excel文件加载 {len(report_validation)} 个字段的验证数据")

            except Exception as e:
                print(f"  读取Excel文件失败: {e}")

    # 处理CSV文件
    for csv_file in validation_dir.glob("*.csv"):
        print(f"处理CSV文件: {csv_file.name}")
        try:
            df = pd.read_csv(csv_file, encoding='utf-8')

            # 假设CSV包含 report_id, field_key, validation_result 列
            report_id = csv_file.stem

            report_validation = {}
            for _, row in df.iterrows():
                field_key = row.get('field_key', '') or row.get('field', '')
                if field_key:
                    validation_result = row.get('validation_result', '').lower() or \
                                      row.get('result', '').lower() or \
                                      row.get('status', '').lower()

                    # 解析验证结果
                    if validation_result in ['correct', 'true', '1', 'yes', 'correct']:
                        report_validation[field_key] = {'status': 'correct'}
                    elif validation_result in ['incorrect', 'false', '0', 'no', 'wrong']:
                        report_validation[field_key] = {'status': 'incorrect'}
                    elif validation_result in ['missing', 'absent', 'none', 'not_found']:
                        report_validation[field_key] = {'status': 'missing'}
                    else:
                        report_validation[field_key] = {'status': 'unknown'}

            validation_data[report_id] = report_validation
            print(f"  成功加载 {len(report_validation)} 个字段的验证数据")

        except Exception as e:
            print(f"  读取CSV文件失败: {e}")

    # 处理JSON文件（如果有的话）
    for json_file in validation_dir.glob("*.json"):
        print(f"处理JSON文件: {json_file.name}")
        try:
            with open(json_file, 'r', encoding='utf-8') as f:
                data = json.load(f)

            if isinstance(data, dict):
                report_id = json_file.stem
                validation_data[report_id] = data

        except Exception as e:
            print(f"  读取JSON文件失败: {e}")

    return validation_data

def load_extracted_results(reports_dir: Path) -> Dict[str, Dict]:
    """
    从报告目录加载提取结果
    """
    extracted_results = {}

    if not reports_dir.exists():
        print(f"警告: 报告目录 {reports_dir} 不存在")
        return extracted_results

    # 遍历所有报告目录
    for report_dir in reports_dir.iterdir():
        if report_dir.is_dir():
            report_id = report_dir.name
            merged_json_path = report_dir / "merged_esg_results.json"

            if merged_json_path.exists():
                try:
                    with open(merged_json_path, 'r', encoding='utf-8') as f:
                        results = json.load(f)

                    # 转换为字典格式
                    field_dict = {}
                    for item in results:
                        field_key = item.get('field_key', '')
                        if field_key:
                            field_dict[field_key] = item

                    extracted_results[report_id] = field_dict

                except Exception as e:
                    print(f"  读取报告 {report_id} 的提取结果失败: {e}")

    return extracted_results

def calculate_confusion_matrix(manual_data: Dict[str, Dict], extracted_data: Dict[str, Dict]) -> Dict[str, int]:
    """
    计算混淆矩阵元素
    """
    tp = 0  # 真正例
    fp = 0  # 假正例
    fn = 0  # 假负例
    tn = 0  # 真负例

    # 遍历所有手工核对数据
    for report_id, manual_fields in manual_data.items():
        # 获取对应的提取结果
        report_extracted = extracted_data.get(report_id, {})

        # 对于每个字段
        for field_key, manual_info in manual_fields.items():
            manual_status = manual_info.get('status', 'unknown')

            # 获取模型预测结果
            model_result = report_extracted.get(field_key, {})
            model_status = model_result.get('status', 'missing') if model_result else 'missing'

            # 根据手工核对结果分类
            if manual_status == 'correct':
                # 手工核对为正确
                if model_status == 'extracted':
                    tp += 1
                else:
                    fn += 1
            elif manual_status == 'incorrect':
                # 手工核对为错误
                if model_status == 'extracted':
                    fp += 1
                else:
                    tn += 1
            elif manual_status == 'missing':
                # 手工核对为缺失
                if model_status == 'extracted':
                    fp += 1
                else:
                    tn += 1

    return {'tp': tp, 'fp': fp, 'fn': fn, 'tn': tn}

def calculate_metrics(confusion_matrix: Dict[str, int]) -> Dict[str, float]:
    """
    计算评估指标
    """
    tp = confusion_matrix['tp']
    fp = confusion_matrix['fp']
    fn = confusion_matrix['fn']
    tn = confusion_matrix['tn']

    # 计算各种指标
    precision = tp / (tp + fp) if (tp + fp) > 0 else 0
    recall = tp / (tp + fn) if (tp + fn) > 0 else 0
    specificity = tn / (tn + fp) if (tn + fp) > 0 else 0
    accuracy = (tp + tn) / (tp + fp + fn + tn) if (tp + fp + fn + tn) > 0 else 0

    # F1分数
    f1 = 2 * (precision * recall) / (precision + recall) if (precision + recall) > 0 else 0

    return {
        'precision': precision,
        'recall': recall,
        'specificity': specificity,
        'accuracy': accuracy,
        'f1': f1,
        'tp': tp,
        'fp': fp,
        'fn': fn,
        'tn': tn
    }

def create_evaluation_summary(manual_data: Dict[str, Dict], extracted_data: Dict[str, Dict]) -> Dict:
    """
    创建完整的评估摘要
    """
    confusion_matrix = calculate_confusion_matrix(manual_data, extracted_data)
    metrics = calculate_metrics(confusion_matrix)

    # 统计信息
    total_reports = len(manual_data)
    total_fields = sum(len(fields) for fields in manual_data.values())

    # 字段级别的详细信息
    field_details = []
    for report_id, manual_fields in manual_data.items():
        report_extracted = extracted_data.get(report_id, {})

        for field_key, manual_info in manual_fields.items():
            manual_status = manual_info.get('status', 'unknown')
            model_result = report_extracted.get(field_key, {})
            model_status = model_result.get('status', 'missing') if model_result else 'missing'

            is_correct = (manual_status == 'correct' and model_status == 'extracted') or \
                        (manual_status == 'missing' and model_status != 'extracted')

            field_details.append({
                'report_id': report_id,
                'field_key': field_key,
                'manual_status': manual_status,
                'model_status': model_status,
                'is_correct': is_correct
            })

    return {
        'summary': {
            'total_reports': total_reports,
            'total_fields': total_fields,
            'confusion_matrix': confusion_matrix,
            'metrics': metrics
        },
        'field_details': field_details
    }

def save_evaluation_results(summary: Dict, output_dir: Path):
    """
    保存评估结果
    """
    output_dir.mkdir(parents=True, exist_ok=True)

    # 保存JSON格式结果
    with open(output_dir / 'evaluation_results.json', 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)

    # 保存CSV格式的字段详情
    field_details = summary['field_details']
    if field_details:
        with open(output_dir / 'field_details.csv', 'w', encoding='utf-8-sig', newline='') as f:
            if field_details:
                fieldnames = field_details[0].keys()
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(field_details)

    # 保存评估摘要
    metrics = summary['summary']['metrics']
    with open(output_dir / 'evaluation_summary.txt', 'w', encoding='utf-8') as f:
        f.write("=== 评估结果摘要 ===\n")
        f.write(f"总报告数: {summary['summary']['total_reports']}\n")
        f.write(f"总字段数: {summary['summary']['total_fields']}\n")
        f.write(f"真正例 (TP): {metrics['tp']}\n")
        f.write(f"假正例 (FP): {metrics['fp']}\n")
        f.write(f"假负例 (FN): {metrics['fn']}\n")
        f.write(f"真负例 (TN): {metrics['tn']}\n")
        f.write("\n=== 评估指标 ===\n")
        f.write(f"精确率 (Precision): {metrics['precision']:.4f}\n")
        f.write(f"召回率 (Recall): {metrics['recall']:.4f}\n")
        f.write(f"特异性 (Specificity): {metrics['specificity']:.4f}\n")
        f.write(f"准确率 (Accuracy): {metrics['accuracy']:.4f}\n")
        f.write(f"F1分数: {metrics['f1']:.4f}\n")

def main():
    parser = argparse.ArgumentParser(description='手动评估工具：整合手工核对数据并计算评估指标')
    parser.add_argument('--validation-dir',help='手工核对数据目录（包含Excel/CSV文件）')
    parser.add_argument('--reports-dir', default='output/reports', help='报告输出目录')
    parser.add_argument('--output-dir', default='evaluation_output', help='输出目录')
    parser.add_argument('--verbose', action='store_true', help='显示详细信息')
 
    args = parser.parse_args()

    print("开始处理手工核对数据...")

    # 2. 【在这里】进行 IDE 调试时的硬编码处理
    # 检查是否没有传入路径（或者你想强制覆盖路径）
    if args.validation_dir is None:
        print("⚠️ 未检测到命令行参数，正在使用 IDE 调试用的默认路径...")
        args.validation_dir = r"D://vscode_git_clone//esg-multimodal-extraction-agent//esg-multimodal-extraction-agent//manual_validation_data"

    # 加载手工核对数据
    validation_dir = Path(args.validation_dir)
    manual_data = load_manual_validation_data(validation_dir)

    # 新增：检查路径是否存在，不存在直接报错，方便调试
    validation_path = Path(args.validation_dir)
    if not validation_path.exists():
        print(f" 错误：指定的验证目录不存在！请检查路径是否正确。")
        print(f"当前尝试访问的路径: {validation_path.absolute()}")
        return  # 直接退出程序
    if not manual_data:
        print("错误: 没有找到有效的手工核对数据")
        return

    print(f"成功加载 {len(manual_data)} 个报告的手工核对数据")

    # 加载提取结果
    reports_dir = Path(args.reports_dir)
    extracted_data = load_extracted_results(reports_dir)

    if args.verbose:
        print(f"加载了 {len(extracted_data)} 个报告的提取结果")

    # 计算评估指标
    summary = create_evaluation_summary(manual_data, extracted_data)

    # 保存结果
    output_dir = Path(args.output_dir)
    save_evaluation_results(summary, output_dir)

    # 显示结果
    metrics = summary['summary']['metrics']
    print("\n=== 评估结果 ===")
    print(f"总报告数: {summary['summary']['total_reports']}")
    print(f"总字段数: {summary['summary']['total_fields']}")
    print(f"精确率 (Precision): {metrics['precision']:.4f}")
    print(f"召回率 (Recall): {metrics['recall']:.4f}")
    print(f"特异性 (Specificity): {metrics['specificity']:.4f}")
    print(f"准确率 (Accuracy): {metrics['accuracy']:.4f}")
    print(f"F1分数: {metrics['f1']:.4f}")
    print(f"真正例 (TP): {metrics['tp']}")
    print(f"假正例 (FP): {metrics['fp']}")
    print(f"假负例 (FN): {metrics['fn']}")
    print(f"真负例 (TN): {metrics['tn']}")

    print(f"\n结果已保存到: {output_dir}")

if __name__ == '__main__':
    main()