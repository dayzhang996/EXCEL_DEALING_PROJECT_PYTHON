# -*- coding: utf-8 -*-
"""
Excel 处理脚本（按职责拆分）

拆分成几个互不干扰的独立功能：
  1. backup_excel()           —— 只负责“备份”：把原文件复制一份，
                                 文件名以 SAVE_AS 为基准 + 日期，原文件不动
  2. delete_columns_pandas()  —— 只负责“删列”：读取文件、按表头删列、
                                 结果写回指定的目标文件
  3. delete_rows_by_values()  —— 只负责“删行”：按某一列（如 Country）的取值
                                 做名单筛选，取值不在保留名单里的行整行删除、
                                 结果写回指定的目标文件

运行顺序：先备份原文件，再在原文件（YOUR_EXCEL_FILE）上依次执行删列、删行修改。
备份文件保留的是处理前的原始内容，可用于回滚。
"""

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from datetime import datetime
from typing import Optional
import os
import platform
import shutil
import subprocess
import sys

import pandas as pd


# 脚本自身所在目录：所有相对路径都以它为准，
# 这样无论从哪个目录运行脚本，目标文件与备份文件都定位到脚本同级目录。
#BASE_DIR = os.path.dirname(os.path.abspath(__file__))
#你的脚本用 BASE_DIR = os.path.dirname(os.path.abspath(__file__)) 定位同目录的 Excel。
#打包后 __file__ 会指向程序内部目录，实测成品就是去内部的 _internal/test.xlsx 找文件并报"文件不存在"。把这段替换掉即可：
if getattr(sys, "frozen", False):
    # 打包成可执行文件后：以 exe 所在目录为基准
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # 直接运行源码：以脚本所在目录为基准
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def resolve_path(path: str) -> str:
    """
    把相对路径解析为“脚本所在目录”下的绝对路径；
    传入绝对路径时原样返回其绝对形式。

    作用：避免因运行脚本时的工作目录不同，导致目标文件、备份文件
         被写到错误的位置。
    """
    if os.path.isabs(path):
        return os.path.abspath(path)
    return os.path.abspath(os.path.join(BASE_DIR, path))


# ============================================================
# 功能一：备份（只做备份这一件事）
# ============================================================
def backup_excel(file_path: str, backup_name: Optional[str] = None,
                 backup_dir: Optional[str] = None) -> Optional[str]:
    """
    把原文件复制一份作为备份，原文件不受任何影响。

    :param file_path:   要备份的源文件路径
    :param backup_name: 备份文件名（以此名称为基准，自动拼接日期），
                        通常传入 main 里的 SAVE_AS；
                        不传时退回使用源文件名作为基准
    :param backup_dir:  备份文件存放目录；不传则放在源文件同目录
    :return: 备份文件的绝对路径；失败返回 None
    """
    if not os.path.exists(file_path):
        print(f"错误：文件不存在 {os.path.abspath(file_path)}")
        return None

    if backup_dir is None:
        backup_dir = os.path.dirname(os.path.abspath(file_path))

    try:
        os.makedirs(backup_dir, exist_ok=True)

        # 备份名基准：优先用 backup_name（如 SAVE_AS），否则用源文件名
        base = backup_name if backup_name else os.path.basename(file_path)
        stem, ext = os.path.splitext(os.path.basename(base))
        if not ext:
            ext = os.path.splitext(file_path)[1]

        date_str = datetime.now().strftime("%Y%m%d")
        backup_path = os.path.join(backup_dir, f"{stem}_{date_str}{ext}")

        # copy2 会连同文件的修改时间等元数据一起复制
        shutil.copy2(file_path, backup_path)
        print(f"✅ 备份完成：{os.path.abspath(backup_path)}")
        return os.path.abspath(backup_path)

    except Exception as e:
        print(f"❌ 备份失败：{str(e)}")
        return None


# ============================================================
# 功能二：删列（只做“读文件 → 删列 → 写出”这一件事）
# ============================================================
def delete_columns_pandas(file_path: str, col_names: list, output_path: str,
                          sheet_name: str = None) -> bool:
    """
    Pandas 版本（仅保留纯数据，不保留格式/公式，适合大数据量清洗）

    单 sheet 文件无需传入 sheet_name 参数，会自动识别。

    :param file_path:   待处理的文件路径
    :param col_names:   要删除的表头名称列表
    :param output_path: 处理结果的输出文件路径
                        （传入与 file_path 相同的路径即“原地修改原文件”）
    :param sheet_name:  工作表名；单 sheet 文件可不传
    :return: 是否处理成功
    """
    if not os.path.exists(file_path):
        print(f"错误：文件不存在 {os.path.abspath(file_path)}")
        return False

    # 说明：当 output_path 与 file_path 相同即为“原地修改原文件”。
    # 调用方应确保此前已完成备份，这里不再拦截。
    if os.path.abspath(file_path) == os.path.abspath(output_path):
        print("ℹ️ 输出路径与原文件相同，将在原文件上原地修改（请确认已备份）")

    try:
        # 先读取所有 sheet 名判断数量
        excel_file = pd.ExcelFile(file_path)
        all_sheets = excel_file.sheet_names

        if sheet_name is None:
            if len(all_sheets) == 1:
                sheet_name = all_sheets[0]
                print(f"ℹ️ 自动识别到唯一工作表：{sheet_name}")
            else:
                raise ValueError(f"文件包含多个工作表，请指定 sheet_name 参数，可选值：{all_sheets}")
        elif sheet_name not in all_sheets:
            raise ValueError(f"工作表 '{sheet_name}' 不存在，可选工作表：{all_sheets}")

        # 读取数据（读取在内存中完成，随后才写回，原地修改是安全的）
        df = pd.read_excel(file_path, sheet_name=sheet_name)

        # 校验要删除的列是否存在
        missing_cols = [c for c in col_names if c not in df.columns]
        if missing_cols:
            print(f"警告：以下列名在表格中不存在，将跳过：{missing_cols}")
            col_names = [c for c in col_names if c in df.columns]

        if not col_names:
            print("错误：没有有效列可以删除")
            return False

        # 删除列并写出
        df_clean = df.drop(columns=col_names)
        df_clean.to_excel(output_path, index=False)
        print(f"✅ 删列处理完成！结果已写入：{os.path.abspath(output_path)}")
        return True

    except Exception as e:
        print(f"❌ 处理出错：{str(e)}")
        return False


# ============================================================
# 功能三：删行（按某列取值做“保留名单”筛选，取值不在名单中的行整行删除）
# ============================================================
def delete_rows_by_values(file_path: str, col_name: str, keep_values: list,
                          output_path: str, sheet_name: str = None,
                          match: str = "exact") -> bool:
    """
    按指定列的取值筛选行：只保留该列取值命中“保留名单 keep_values”的行，
    其余行整行删除。

    典型用法：根据 Country 列，只保留名单里指定的取值，其它取值的行删除。

    单 sheet 文件无需传入 sheet_name 参数，会自动识别。

    :param file_path:   待处理的文件路径
    :param col_name:    作为判断依据的列名，例如 "Country"
    :param keep_values: 要保留的取值名单；
                        该列取值“不在名单中”的行会被整行删除
    :param output_path: 处理结果的输出文件路径
                        （传入与 file_path 相同的路径即“原地修改原文件”）
    :param sheet_name:  工作表名；单 sheet 文件可不传
    :param match:       取值匹配方式：
                        "exact"    —— 取值完全等于名单中某一项才保留（默认）
                        "contains" —— 取值只要包含名单中任意一项即保留
    :return: 是否处理成功
    """
    if not os.path.exists(file_path):
        print(f"错误：文件不存在 {os.path.abspath(file_path)}")
        return False

    # 名单为空时若继续执行会把所有行删光，这里直接拦截
    if not keep_values:
        print("错误：keep_values 为空，为避免误删所有行，已终止删行")
        return False

    if os.path.abspath(file_path) == os.path.abspath(output_path):
        print("ℹ️ 输出路径与原文件相同，将在原文件上原地修改（请确认已备份）")

    try:
        # 先读取所有 sheet 名判断数量
        excel_file = pd.ExcelFile(file_path)
        all_sheets = excel_file.sheet_names

        if sheet_name is None:
            if len(all_sheets) == 1:
                sheet_name = all_sheets[0]
                print(f"ℹ️ 自动识别到唯一工作表：{sheet_name}")
            else:
                raise ValueError(f"文件包含多个工作表，请指定 sheet_name 参数，可选值：{all_sheets}")
        elif sheet_name not in all_sheets:
            raise ValueError(f"工作表 '{sheet_name}' 不存在，可选工作表：{all_sheets}")

        # 读取数据（读取在内存中完成，随后才写回，原地修改是安全的）
        df = pd.read_excel(file_path, sheet_name=sheet_name)

        # 校验判断列是否存在
        if col_name not in df.columns:
            print(f"错误：表格中不存在列 '{col_name}'，可选列：{list(df.columns)}")
            return False

        # 名单与单元格值统一转成字符串并去掉首尾空格，再进行比较
        wanted = [str(v).strip() for v in keep_values]
        series = df[col_name].astype(str).str.strip()

        if match == "contains":
            keep_mask = series.apply(lambda x: any(w in x for w in wanted))
        elif match == "exact":
            keep_mask = series.isin(wanted)
        else:
            raise ValueError("match 参数只能是 'exact' 或 'contains'")

        removed = int((~keep_mask).sum())
        df_clean = df[keep_mask]
        df_clean.to_excel(output_path, index=False)
        print(f"✅ 删行处理完成：共删除 {removed} 行，保留 {len(df_clean)} 行；"
              f"结果已写入：{os.path.abspath(output_path)}")
        return True

    except Exception as e:
        print(f"❌ 处理出错：{str(e)}")
        return False


# ============================================================
# 辅助：用系统默认程序打开文件（跨平台）
# ============================================================
def open_file(file_path: str) -> None:
    """用系统默认程序打开文件，方便查看结果。"""
    if not os.path.exists(file_path):
        print(f"文件不存在：{file_path}")
        return
    try:
        system = platform.system()
        if system == "Windows":
            os.startfile(file_path)                       # Windows 原生
        elif system == "Darwin":
            subprocess.Popen(["open", file_path])         # macOS
        else:
            subprocess.Popen(["xdg-open", file_path])     # Linux
    except Exception as e:
        print(f"无法自动打开文件：{str(e)}")


# ------------------------------
# 👇 在这里修改你的参数直接运行即可
# ------------------------------
if __name__ == "__main__":
    # ========== 配置你的参数 ==========
    # 相对路径以“脚本所在目录”为基准；也可直接写绝对路径
    YOUR_EXCEL_FILE = resolve_path("test.xlsx")   # 待处理的 Excel 文件路径（原地修改）
    SAVE_AS = "backup_file.xlsx"        # 备份文件名基准，实际保存为 名称_日期.xlsx
    BACKUP_DIR = None                    # 备份目录；None = 与目标文件同目录
    OPEN_AFTER_DONE = True               # 处理完是否自动打开文件

    print(f"📄 目标文件：{YOUR_EXCEL_FILE}")
    print(f"📁 目标目录：{os.path.dirname(YOUR_EXCEL_FILE)}")


    # ========== 第 1 步：备份原文件（文件名 = SAVE_AS 名称 + 日期）==========
    backup_path = backup_excel(YOUR_EXCEL_FILE, backup_name=SAVE_AS,
                               backup_dir=BACKUP_DIR)

    # ========== 第 2 步：删列处理（直接在原文件 YOUR_EXCEL_FILE 上修改）==========
    columns_to_delete = [
        "Report location Display label",
        "Rootcause Category First level parent",
        "Rootcause Category Second level parent",
        "Request type",
        "Zone",
        "Rootcause Service Display label",
        "Rootcause Subcategory First level parent",
        "Rootcause Subcategory Second level parent",
        "Closed time"
    ]
    if backup_path and columns_to_delete:
        delete_columns_pandas(YOUR_EXCEL_FILE, columns_to_delete,
                              output_path=YOUR_EXCEL_FILE)

    # ========== 第 3 步：删行处理（按 Country 列筛选，只保留名单内的取值）==========
    country_keep_values = ["CN", "TW", "AU", "PH", "ID", "TH", "KR", "JP", "HK", "MY", "VN", "SG"]
    # keep_values 写要“保留”的取值；Country 不在此名单中的行会被整行删除。
    #   match="exact"    —— Country 值要“完全等于”名单里的某一项才保留；
    #   match="contains" —— Country 值只要“包含”名单里任意一项即保留。
    if backup_path and country_keep_values:
        delete_rows_by_values(YOUR_EXCEL_FILE, "Country", country_keep_values,
                              output_path=YOUR_EXCEL_FILE, match="exact")

    # ========== 结果展示 ==========
    if OPEN_AFTER_DONE and os.path.exists(YOUR_EXCEL_FILE):
        open_file(YOUR_EXCEL_FILE)
