"""
SolidWorks 批量代号名称分离工具（终极稳定版）
适用版本：SolidWorks 2020
命名规则：代号_名称.sldprt / 代号_名称.sldasm
例如：ABC-001_底板.sldprt → 代号=ABC-001，名称=底板
"""

import os
import sys
import time
import traceback

# ============================================================
# 导入必要库
# ============================================================
try:
    import win32com.client
    import pythoncom
except ImportError:
    print("错误：未找到 pywin32 库，请先安装。")
    print("在命令行中执行：pip install pywin32")
    input("按回车键退出...")
    sys.exit(1)

try:
    import tkinter as tk
    from tkinter import filedialog
except ImportError:
    print("错误：未找到 tkinter 库。")
    input("按回车键退出...")
    sys.exit(1)


# ============================================================
# 连接 SolidWorks
# ============================================================
def connect_solidworks():
    try:
        sw_app = win32com.client.GetActiveObject("SldWorks.Application")
        print("已连接到正在运行的 SolidWorks。")
    except:
        try:
            sw_app = win32com.client.Dispatch("SldWorks.Application")
            sw_app.Visible = True   # 保持可见，避免隐藏引发未知问题
            print("已启动新的 SolidWorks 实例。")
        except:
            print("错误：无法启动 SolidWorks，请确认已安装。")
            input("按回车键退出...")
            sys.exit(1)
    return sw_app


# ============================================================
# 文件多选
# ============================================================
def select_files():
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    file_paths = filedialog.askopenfilenames(
        title="选择 SolidWorks 文件（可多选）",
        filetypes=[
            ("SolidWorks 零件/装配体", "*.sldprt;*.sldasm"),
            ("SolidWorks 零件", "*.sldprt"),
            ("SolidWorks 装配体", "*.sldasm"),
            ("所有文件", "*.*"),
        ],
    )
    root.destroy()
    return list(file_paths)


# ============================================================
# 解析文件名
# ============================================================
def parse_filename(filepath):
    filename_with_ext = os.path.basename(filepath)
    filename = os.path.splitext(filename_with_ext)[0]
    last_underscore_pos = filename.rfind("_")
    if last_underscore_pos <= 0 or last_underscore_pos == len(filename) - 1:
        return None, None, "文件名格式错误（需为：代号_名称.扩展名）"
    drawing_number = filename[:last_underscore_pos]
    part_name = filename[last_underscore_pos + 1:]
    if not drawing_number.strip() or not part_name.strip():
        return None, None, "代号或名称为空"
    return drawing_number, part_name, None


# ============================================================
# 处理单个文件（所有稳定性修复集中在此）
# ============================================================
def process_single_file(sw_app, filepath):
    # 基本检查
    if not os.path.exists(filepath):
        return False, f"文件不存在：{filepath}"

    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".sldprt":
        doc_type = 1
    elif ext == ".sldasm":
        doc_type = 2
    else:
        return False, f"不支持的文件类型：{ext}"

    drawing_number, part_name, error_msg = parse_filename(filepath)
    if error_msg:
        return False, f"文件名解析失败：{error_msg}"

    if not os.access(filepath, os.W_OK):
        return False, "文件为只读状态，请关闭后重试"

    # 打开文件（正确处理输出参数）
    try:
        errors = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        doc = sw_app.OpenDoc6(filepath, doc_type, 0, "", errors, warnings)
        if doc is None:
            return False, f"无法打开文件（错误码：{errors.value}）"
    except Exception as e:
        return False, f"打开文件失败：{str(e)}"

    # 等待模型完全加载（重要）
    time.sleep(0.5)

    # 可选：重建模型，确保内部状态正确
    try:
        doc.EditRebuild3()  # 静默重建
    except:
        pass

    # 写入属性
    try:
        cust_prop_mgr = doc.Extension.CustomPropertyManager("")
        if cust_prop_mgr is None:
            doc.CloseDoc()
            return False, "无法获取属性管理器"
        if cust_prop_mgr.Set("代号", drawing_number) != 0:
            doc.CloseDoc()
            return False, "写入“代号”属性失败"
        if cust_prop_mgr.Set("名称", part_name) != 0:
            doc.CloseDoc()
            return False, "写入“名称”属性失败"
    except Exception as e:
        try:
            doc.CloseDoc()
        except:
            pass
        return False, f"写入属性失败：{str(e)}"

    # 保存文件（关键修复：使用 Save3 并增加重试逻辑）
    save_success = False
    try:
        # Save3(Options, Errors, Warnings)  Options=1 表示强制保存
        # 同样需要输出参数
        save_errors = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        save_warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        result = doc.Save3(1, save_errors, save_warnings)
        if result == 0:
            save_success = True
        else:
            # 如果 Save3 也失败，尝试 SaveAs 覆盖保存到原路径
            try:
                doc.SaveAs(filepath)  # 直接覆盖
                save_success = True
            except:
                pass
    except Exception as e:
        # Save3 异常，同样尝试 SaveAs
        try:
            doc.SaveAs(filepath)
            save_success = True
        except:
            pass

    # 关闭文档
    try:
        doc.CloseDoc()
    except:
        pass

    if save_success:
        return True, f"✓ {os.path.basename(filepath)} → 代号={drawing_number}, 名称={part_name}"
    else:
        return False, f"✗ 保存文件失败，请检查磁盘空间或文件权限"


# ============================================================
# 主函数
# ============================================================
def main():
    print("=" * 60)
    print("  SolidWorks 批量代号名称分离工具 (稳定版)")
    print("  命名规则：代号_名称.sldprt / 代号_名称.sldasm")
    print("=" * 60)

    sw_app = connect_solidworks()

    print("\n请在弹出的对话框中选择要处理的文件（可按住 Ctrl 多选）...")
    file_paths = select_files()
    if not file_paths:
        print("未选择任何文件，程序退出。")
        input("按回车键退出...")
        return

    print(f"\n共选择了 {len(file_paths)} 个文件，开始处理...")
    print("-" * 60)

    success_count = 0
    fail_count = 0
    failed_files = []

    for i, filepath in enumerate(file_paths, 1):
        print(f"[{i}/{len(file_paths)}] 正在处理：{os.path.basename(filepath)} ...", end=" ")
        success, message = process_single_file(sw_app, filepath)
        print(message)

        if success:
            success_count += 1
        else:
            fail_count += 1
            failed_files.append((os.path.basename(filepath), message))

    print("-" * 60)
    print(f"\n处理完成！成功：{success_count} 个，失败：{fail_count} 个")
    if failed_files:
        print("\n以下文件处理失败：")
        for filename, reason in failed_files:
            print(f"  ✗ {filename}")
            print(f"    原因：{reason}")

    print("\n" + "=" * 60)
    input("按回车键退出...")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n程序发生未预期的错误：{e}")
        print(traceback.format_exc())
        input("按回车键退出...")