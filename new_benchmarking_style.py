import concurrent.futures
import pandas as pd
import requests
import json
import openpyxl
import os
import time
from openpyxl.utils.dataframe import dataframe_to_rows

import pandas as pd
import seaborn as sns
import matplotlib.pyplot as plt

from typing import Dict, List, Tuple

repo_benchmarking_path = (
    "C:\Users\Abhishek Singh\Desktop\AI Engineer\Practice\Automation-Testing_Script"
)
ground_truth_data_path = f"{repo_benchmarking_path}ADDRESS_TO_GROUND_TRUTH_FILE.xlsx"
images_base_path = "ADDRESS_TO_IMAGES_FOLDER/"  # Replace with the actual path to images
api_url = "API_URL_HERE"  # Replace with the actual API URL
excel_output_file = f"{repo_benchmarking_path}Name_of_the_output_file.xlsx"

items = [
    "Helmet",
    "Hair Net",
    "Beard Net",
    "Goggles",
    "Frock/Coveralls",
    "Gloves",
    "Shoe Cover",
]
number_of_tests = 5


def confusion_matrix_calculator(
    ground_truth_flag,
    total_correct,
    type,
    tp_value=None,
    tn_value=None,
):
    if type == "TP":
        if ground_truth_flag == True:
            return total_correct
        else:
            return 0
    elif type == "FP":
        if ground_truth_flag == False:
            return number_of_tests - tn_value
        else:
            return 0
    elif type == "TN":
        if ground_truth_flag == False:
            return total_correct
        else:
            return 0
    elif type == "FN":
        if ground_truth_flag == True:
            return number_of_tests - tp_value
        else:
            return 0


def read_excel(file_path: str) -> pd.DataFrame:
    """Reads an Excel file and returns the loaded DataFrame."""
    return pd.read_excel(file_path)


def send_image(image_path: str, url: str) -> Tuple[float, requests.Response]:
    """Sends an image to the specified API endpoint and measures execution time."""
    start_time = time.perf_counter()
    with open(image_path, "rb") as img_file:
        files = {"images": img_file}
        response = requests.post(url, files=files)
    end_time = time.perf_counter()
    return end_time - start_time, response


def process_image_parallel(args: Tuple[str, str, int]) -> Dict:
    """Wraps send_image functionality for parallel execution."""
    image_path, current_api_url, iteration = args
    execution_time, response = send_image(image_path, current_api_url)
    return {
        "iteration": iteration,
        "execution_time": execution_time,
        "response": response,
    }


def extract_flags(evaluation_results: List[Dict]) -> Dict[str, Dict]:
    """Extracts relevant item flags (detected, fully_compliant, partially_compliant, warning)."""
    item_compliance = {}
    for area in evaluation_results:
        for item_result in area["item_wise_compliance"]:
            if item_result["item_name"] in items:
                item_compliance[item_result["item_name"]] = {
                    "detected": item_result["detected"],
                    "fully_compliant": item_result["fully_compliant"],
                    "partially_compliant": item_result["partially_compliant"],
                    "warning": item_result["warning"],
                }
    return item_compliance


def calculate_aggregates(
    results: List[Dict], valid_items: List[str], ground_truth_item_compliance: Dict
) -> Dict[str, Dict[str, int]]:
    """Calculates aggregated comparison results across items."""
    aggregates = {
        item: {"detected": 0, "fully_compliant": 0, "partially_compliant": 0}
        for item in valid_items
    }
    for result in results:
        response_json = result["response"].json()
        response_evaluation_results = response_json["result"]["evaluation_results"]
        item_compliance = extract_flags(response_evaluation_results)
        for item_name, compliance in item_compliance.items():
            ground_truth_compliance = ground_truth_item_compliance.get(item_name, {})
            if compliance["detected"] == ground_truth_compliance.get("detected", False):
                aggregates[item_name]["detected"] += 1
            if compliance["fully_compliant"] == ground_truth_compliance.get(
                "fully_compliant", False
            ):
                aggregates[item_name]["fully_compliant"] += 1
            if compliance["partially_compliant"] == ground_truth_compliance.get(
                "partially_compliant", False
            ):
                aggregates[item_name]["partially_compliant"] += 1
    return aggregates


def calculate_precision(tp, fp):
    if tp + fp == 0:
        return 0
    return tp / (tp + fp)


def calculate_recall(tp, fn):
    if tp + fn == 0:
        return 0
    return tp / (tp + fn)


def calculate_f1_score(precision, recall):
    if precision + recall == 0:
        return 0
    return 2 * (precision * recall) / (precision + recall)


# Read the ground truth file
ground_truth_dataframe = read_excel(ground_truth_data_path)

# Create results file if it doesn't exist
if not os.path.exists(excel_output_file):
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Results"
    sheet.append(
        [
            "file_name",
            "item_name",
            "Ground Truth (Detected)",
            "Ground Truth (Fully)",
            "Ground Truth (Partially)",
            "Total Correct (Detected)",
            "Total Correct (Fully)",
            "Total Correct (Partially)",
            "Detected Percentage",
            "Fully Compliant Percentage",
            "Partially Compliant Percentage",
            "TP (Detected)",
            "FP (Detected)",
            "TN (Detected)",
            "FN (Detected)",
            "TP (Fully)",
            "FP (Fully)",
            "TN (Fully)",
            "FN (Fully)",
            "TP (Partially)",
            "FP (Partially)",
            "TN (Partially)",
            "FN (Partially)",
        ]
    )
    wb.save(excel_output_file)

# Process each row in the ground truth dataframe
for index, row in ground_truth_dataframe.iterrows():
    ground_truth_row_data = row.to_dict()
    json_data = json.loads(ground_truth_row_data.get("ground_truth"))
    ground_truth_item_compliance = extract_flags(
        json_data["result"]["evaluation_results"]
    )

    image_name = ground_truth_row_data.get("image_name")
    image_path = f"{images_base_path}{image_name}"

    tasks = [(image_path, api_url, i) for i in range(number_of_tests)]

    # Execute tasks in parallel
    with concurrent.futures.ThreadPoolExecutor(max_workers=number_of_tests) as executor:
        results = list(executor.map(process_image_parallel, tasks))

    wb = openpyxl.load_workbook(excel_output_file)

    # Log each test iteration in a separate sheet
    for result in results:
        response_json = result["response"].json()
        response_evaluation_results = response_json["result"]["evaluation_results"]
        item_compliance = extract_flags(response_evaluation_results)
        sheet_name = f"iteration{result['iteration']}"

        if sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
        else:
            sheet = wb.create_sheet(title=sheet_name)
            sheet.append(
                [
                    "Index",
                    "Image Name",
                    "Item Name",
                    "Ground Truth (Detected)",
                    "Ground Truth (Fully)",
                    "Ground Truth (Partially)",
                    "Detected",
                    "Fully Compliant",
                    "Partial Compliant",
                    "Detected Flag Comparison",
                    "Fully Compliant Flag Comparison",
                    "Partially Compliant Flag Comparison",
                    "Warning",
                    "Execution Time",
                ]
            )

        # Compare item compliance flags and append to the sheet
        for item_name, compliance in item_compliance.items():
            ground_truth_compliance = ground_truth_item_compliance.get(item_name, {})
            ground_truth_detected_flag = ground_truth_compliance.get("detected", "")
            ground_truth_fully_flag = ground_truth_compliance.get("fully_compliant", "")
            ground_truth_partially_flag = ground_truth_compliance.get(
                "partially_compliant", ""
            )

            detected_comparison = int(
                compliance["detected"] == ground_truth_detected_flag
            )
            fully_compliant_comparison = int(
                compliance["fully_compliant"] == ground_truth_fully_flag
            )
            partially_compliant_comparison = int(
                compliance["partially_compliant"] == ground_truth_partially_flag
            )

            sheet.append(
                [
                    index + 1,
                    image_name,
                    item_name,
                    ground_truth_detected_flag,
                    ground_truth_fully_flag,
                    ground_truth_partially_flag,
                    compliance["detected"],
                    compliance["fully_compliant"],
                    compliance["partially_compliant"],
                    detected_comparison,
                    fully_compliant_comparison,
                    partially_compliant_comparison,
                    compliance["warning"],
                    f"{result['execution_time']}",
                ]
            )

    # Calculate aggregates and log them
    aggregates = calculate_aggregates(results, items, ground_truth_item_compliance)
    sheet_results = wb["Results"]
    for item_name, compliance in aggregates.items():
        detected_pct = (compliance["detected"] / number_of_tests) * 100
        fully_compliant_pct = (compliance["fully_compliant"] / number_of_tests) * 100
        partially_compliant_pct = (
            compliance["partially_compliant"] / number_of_tests
        ) * 100

        tp_value_detected = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_detected_flag,
            total_correct=compliance["detected"],
            type="TP",
        )
        tn_value_detected = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_detected_flag,
            total_correct=compliance["detected"],
            type="TN",
        )
        fp_value_detected = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_detected_flag,
            total_correct=compliance["detected"],
            type="FP",
            tn_value=tn_value_detected,
        )
        fn_value_detected = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_detected_flag,
            total_correct=compliance["detected"],
            type="FN",
            tp_value=tp_value_detected,
        )
        tp_value_fully = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_fully_flag,
            total_correct=compliance["fully_compliant"],
            type="TP",
        )
        tn_value_fully = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_fully_flag,
            total_correct=compliance["fully_compliant"],
            type="TN",
        )
        fp_value_fully = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_fully_flag,
            total_correct=compliance["fully_compliant"],
            type="FP",
            tn_value=tn_value_fully,
        )
        fn_value_fully = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_fully_flag,
            total_correct=compliance["fully_compliant"],
            type="FN",
            tp_value=tp_value_fully,
        )
        tp_value_partially = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_partially_flag,
            total_correct=compliance["partially_compliant"],
            type="TP",
        )
        tn_value_partially = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_partially_flag,
            total_correct=compliance["partially_compliant"],
            type="TN",
        )
        fp_value_partially = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_partially_flag,
            total_correct=compliance["partially_compliant"],
            type="FP",
            tn_value=tn_value_partially,
        )
        fn_value_partially = confusion_matrix_calculator(
            ground_truth_flag=ground_truth_partially_flag,
            total_correct=compliance["partially_compliant"],
            type="FN",
            tp_value=tp_value_partially
        )

        sheet_results.append(
            [
                image_name,
                item_name,
                ground_truth_item_compliance[item_name]["detected"],
                ground_truth_item_compliance[item_name]["fully_compliant"],
                ground_truth_item_compliance[item_name]["partially_compliant"],
                compliance["detected"],
                compliance["fully_compliant"],
                compliance["partially_compliant"],
                detected_pct,
                fully_compliant_pct,
                partially_compliant_pct,
                tp_value_detected,
                fp_value_detected,
                tn_value_detected,
                fn_value_detected,
                tp_value_fully,
                fp_value_fully,
                tn_value_fully,
                fn_value_fully,
                tp_value_partially,
                fp_value_partially,
                tn_value_partially,
                fn_value_detected,
            ]
        )

    wb.save(excel_output_file)
    print(f"Completed for image with index {index+1} -- {image_name}")

df = pd.read_excel(excel_output_file)
df2 = (
    df.groupby(["item_name"])
    .agg(
        {
            "Detected Percentage": "mean",
            "Fully Compliant Percentage": "mean",
            "Partially Compliant Percentage": "mean",
        }
    )
    .reset_index()
)
wb = openpyxl.load_workbook(excel_output_file)
if "Aggregated Results" in wb.sheetnames:
    sheet_aggregated = wb["Aggregated Results"]
else:
    sheet_aggregated = wb.create_sheet(title="Aggregated Results")

for r in dataframe_to_rows(df2, index=False, header=True):
    sheet_aggregated.append(r)
wb._sheets.insert(1, wb._sheets.pop(wb._sheets.index(sheet_aggregated)))
wb.save(excel_output_file)

ab_df = (
    df.groupby(["item_name"])
    .agg(
        {
            "TP (Detected)": "sum",
            "FP (Detected)": "sum",
            "TN (Detected)": "sum",
            "FN (Detected)": "sum",
            "TP (Fully)": "sum",
            "FP (Fully)": "sum",
            "TN (Fully)": "sum",
            "FN (Fully)": "sum",
            "TP (Partially)": "sum",
            "FP (Partially)": "sum",
            "TN (Partially)": "sum",
            "FN (Partially)": "sum",
        }
    )
    .reset_index()
)


def plot_confusion_matrix(cm, title):
    cm = [[int(val) for val in row] for row in cm]  # Convert all values to integers
    sns.heatmap(
        cm,
        annot=True,
        fmt="d",
        cmap="Blues",
        xticklabels=["Predicted Positive", "Predicted Negative"],
        yticklabels=["Actual Positive", "Actual Negative"],
    )
    plt.title(title)
    plt.xlabel("Predicted")
    plt.ylabel("Actual")
    # plt.show()


wb = openpyxl.load_workbook(excel_output_file)
if "Confusion Matrices" in wb.sheetnames:
    sheet_cm = wb["Confusion Matrices"]
else:
    sheet_cm = wb.create_sheet(title="Confusion Matrices")
    sheet_cm.append(["Item Name", "Type", "TP", "FP", "TN", "FN","Precision", "Recall", "F1 Score"])

for index, row in ab_df.iterrows():
    item_name = row["item_name"]

    cm_detected = [
        [row["TP (Detected)"], row["FP (Detected)"]],
        [row["FN (Detected)"], row["TN (Detected)"]],
    ]
    # plt.figure(figsize=(10, 3))
    # plot_confusion_matrix(cm_detected, f"Confusion Matrix (Detected) - {item_name}")
    sheet_cm.append(
        [
            item_name,
            "Detected",
            row["TP (Detected)"],
            row["FP (Detected)"],
            row["TN (Detected)"],
            row["FN (Detected)"],
            calculate_precision(row["TP (Detected)"], row["FP (Detected)"]),
            calculate_recall(row["TP (Detected)"], row["FN (Detected)"]),
            calculate_f1_score(
                calculate_precision(row["TP (Detected)"], row["FP (Detected)"]),
                calculate_recall(row["TP (Detected)"], row["FN (Detected)"]),
            )
        ]
    )

    cm_Fully = [
        [row["TP (Fully)"], row["FP (Fully)"]],
        [row["FN (Fully)"], row["TN (Fully)"]],
    ]
    # plt.figure(figsize=(10, 3))
    # plot_confusion_matrix(cm_Fully, f"Confusion Matrix (Fully) - {item_name}")
    sheet_cm.append(
        [
            item_name,
            "Fully",
            row["TP (Fully)"],
            row["FP (Fully)"],
            row["TN (Fully)"],
            row["FN (Fully)"],
            calculate_precision(row["TP (Fully)"], row["FP (Fully)"]),
            calculate_recall(row["TP (Fully)"], row["FN (Fully)"]),
            calculate_f1_score(
                calculate_precision(row["TP (Fully)"], row["FP (Fully)"]),
                calculate_recall(row["TP (Fully)"], row["FN (Fully)"]),
            )
        ]
    )

    cm_partially = [
        [row["TP (Partially)"], row["FP (Partially)"]],
        [row["FN (Partially)"], row["TN (Partially)"]],
    ]
    # plt.figure(figsize=(10, 3))
    # plot_confusion_matrix(cm_partially, f"Confusion Matrix (Partially) - {item_name}")
    sheet_cm.append(
        [
            item_name,
            "Partially",
            row["TP (Partially)"],
            row["FP (Partially)"],
            row["TN (Partially)"],
            row["FN (Partially)"],
            calculate_precision(row["TP (Partially)"], row["FP (Partially)"]),
            calculate_recall(row["TP (Partially)"], row["FN (Partially)"]),
            calculate_f1_score(
                calculate_precision(row["TP (Partially)"], row["FP (Partially)"]),
                calculate_recall(row["TP (Partially)"], row["FN (Partially)"]),
            )
        ]
    )

wb.save(excel_output_file)