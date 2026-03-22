import os
import shutil
import pandas as pd
import PyPDF2
from datetime import datetime


class OfficeAutoAssistant:
    def __init__(self, work_dir: str = "./office_work"):
        self.work_dir = work_dir
        self.output_dir = "./office_auto_output"
        # 初始化目录
        for dir_name in [self.work_dir, self.output_dir, f"{self.output_dir}/convert", f"{self.output_dir}/rename",
                         f"{self.output_dir}/stat"]:
            if not os.path.exists(dir_name):
                os.makedirs(dir_name)

    # 1. 文件批量重命名（按前缀+序号/时间戳）
    def batch_rename(self, file_type: str = "*", prefix: str = "办公文件", rename_type: str = "num"):
        """
        rename_type: num-序号命名，time-时间戳命名
        """
        file_list = [f for f in os.listdir(self.work_dir) if f.endswith(file_type) or file_type == "*"]
        if not file_list:
            print(f"工作目录{self.work_dir}下无匹配文件")
            return
        for idx, file in enumerate(file_list, 1):
            old_path = os.path.join(self.work_dir, file)
            suffix = os.path.splitext(file)[1]
            if rename_type == "num":
                new_name = f"{prefix}_{idx:03d}{suffix}"
            else:
                time_str = datetime.now().strftime("%Y%m%d%H%M%S")
                new_name = f"{prefix}_{time_str}{suffix}"
            new_path = os.path.join(f"{self.output_dir}/rename", new_name)
            shutil.copy(old_path, new_path)
        print(f"批量重命名完成，共处理{len(file_list)}个文件，结果保存至{self.output_dir}/rename")

    # 2. 多格式文件互转（Excel/CSV/PDF/TXT）
    def format_convert(self, input_format: str, output_format: str):
        convert_map = {
            "xlsx": self._xlsx_convert,
            "csv": self._csv_convert,
            "pdf": self._pdf_convert,
            "txt": self._txt_convert
        }
        if input_format not in convert_map or output_format not in ["xlsx", "csv", "txt"]:
            print("暂支持xlsx/csv/pdf转xlsx/csv/txt，pdf暂不支持作为输出格式")
            return
        file_list = [f for f in os.listdir(self.work_dir) if f.endswith(f".{input_format}")]
        if not file_list:
            print(f"工作目录{self.work_dir}下无.{input_format}格式文件")
            return
        convert_map[input_format](file_list, output_format)
        print(f"格式转换完成，共处理{len(file_list)}个文件，结果保存至{self.output_dir}/convert")

    # 子方法：xlsx转其他格式
    def _xlsx_convert(self, file_list, output_format):
        for file in file_list:
            file_path = os.path.join(self.work_dir, file)
            df = pd.read_excel(file_path, engine="openpyxl")
            new_name = os.path.splitext(file)[0] + f".{output_format}"
            new_path = os.path.join(f"{self.output_dir}/convert", new_name)
            if output_format == "csv":
                df.to_csv(new_path, index=False, encoding="utf-8-sig")
            else:
                with open(new_path, "w", encoding="utf-8") as f:
                    f.write(df.to_string(index=False))

    # 子方法：csv转其他格式
    def _csv_convert(self, file_list, output_format):
        for file in file_list:
            file_path = os.path.join(self.work_dir, file)
            df = pd.read_csv(file_path, encoding="utf-8-sig")
            new_name = os.path.splitext(file)[0] + f".{output_format}"
            new_path = os.path.join(f"{self.output_dir}/convert", new_name)
            if output_format == "xlsx":
                df.to_excel(new_path, index=False, engine="openpyxl")
            else:
                with open(new_path, "w", encoding="utf-8") as f:
                    f.write(df.to_string(index=False))

    # 子方法：pdf转文本/表格
    def _pdf_convert(self, file_list, output_format):
        for file in file_list:
            file_path = os.path.join(self.work_dir, file)
            new_name = os.path.splitext(file)[0] + f".{output_format}"
            new_path = os.path.join(f"{self.output_dir}/convert", new_name)
            pdf_reader = PyPDF2.PdfReader(file_path)
            content = ""
            for page in pdf_reader.pages:
                content += page.extract_text() or ""
            with open(new_path, "w", encoding="utf-8") as f:
                f.write(content)

    # 子方法：txt转其他格式
    def _txt_convert(self, file_list, output_format):
        for file in file_list:
            file_path = os.path.join(self.work_dir, file)
            new_name = os.path.splitext(file)[0] + f".{output_format}"
            new_path = os.path.join(f"{self.output_dir}/convert", new_name)
            with open(file_path, "r", encoding="utf-8") as f:
                lines = f.readlines()
            df = pd.DataFrame([line.strip().split("\t") for line in lines if line.strip()])
            if output_format == "xlsx":
                df.to_excel(new_path, index=False, engine="openpyxl")
            else:
                df.to_csv(new_path, index=False, encoding="utf-8-sig")

    # 3. 文件夹文件按类型整理
    def sort_folder(self):
        file_type_map = {
            "excel": [".xlsx", ".xls", ".csv"],
            "pdf": [".pdf"],
            "text": [".txt", ".md"],
            "other": []
        }
        file_list = [f for f in os.listdir(self.work_dir) if os.path.isfile(os.path.join(self.work_dir, f))]
        if not file_list:
            print(f"工作目录{self.work_dir}下无文件可整理")
            return
        # 初始化分类目录
        for cate in file_type_map.keys():
            if not os.path.exists(f"{self.output_dir}/sort/{cate}"):
                os.makedirs(f"{self.output_dir}/sort/{cate}")
        # 分类移动文件
        for file in file_list:
            suffix = os.path.splitext(file)[1].lower()
            cate = "other"
            for key, vals in file_type_map.items():
                if suffix in vals:
                    cate = key
                    break
            shutil.copy(os.path.join(self.work_dir, file), os.path.join(f"{self.output_dir}/sort/{cate}", file))
        print(f"文件夹整理完成，共分类{len(file_list)}个文件，结果保存至{self.output_dir}/sort")

    # 4. 基础数据统计（Excel/CSV）
    def basic_stat(self):
        data_files = [f for f in os.listdir(self.work_dir) if f.endswith((".xlsx", ".xls", ".csv"))]
        if not data_files:
            print(f"工作目录{self.work_dir}下无Excel/CSV数据文件")
            return
        stat_report = f"办公数据统计报告 - {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n"
        for file in data_files:
            file_path = os.path.join(self.work_dir, file)
            if file.endswith((".xlsx", ".xls")):
                df = pd.read_excel(file_path, engine="openpyxl")
            else:
                df = pd.read_csv(file_path, encoding="utf-8-sig")
            stat_report += f"=== 【{file}】统计信息 ===\n"
            stat_report += f"数据总行数：{len(df)} | 总列数：{len(df.columns)}\n"
            stat_report += f"数值列数量：{len(df.select_dtypes(include=['int64', 'float64']).columns)}\n"
            stat_report += f"缺失值总数：{df.isnull().sum().sum()} | 无缺失值列数：{len(df.columns[df.isnull().sum() == 0])}\n\n"
        # 保存统计报告
        with open(f"{self.output_dir}/stat/数据统计报告.txt", "w", encoding="utf-8") as f:
            f.write(stat_report)
        print(f"基础数据统计完成，报告保存至{self.output_dir}/stat/数据统计报告.txt")


# 自动创建测试用Excel文件（无需WPS/Excel）
def create_test_excel():
    # 1. 准备测试数据
    data = {
        "姓名": ["张三", "李四", "王五", "赵六", "钱七"],
        "部门": ["技术部", "市场部", "人事部", "技术部", "市场部"],
        "薪资": [8000, 7500, 6800, 9200, 7200],
        "入职日期": ["2023-01-15", "2023-02-20", "2023-03-10", "2023-04-05", "2023-05-12"]
    }
    # 2. 转换为DataFrame
    df = pd.DataFrame(data)
    # 3. 确保office_work文件夹存在
    if not os.path.exists("./office_work"):
        os.makedirs("./office_work")
    # 4. 保存为xlsx文件
    save_path = "./office_work/test_data.xlsx"
    df.to_excel(save_path, index=False, engine="openpyxl")
    print(f"✅ 测试Excel文件已自动创建：{save_path}")


# 自动创建测试用CSV文件
def create_test_csv():
    data = {
        "日期": ["2024-01-01", "2024-01-02", "2024-01-03", "2024-01-04", "2024-01-05"],
        "商品": ["笔记本", "鼠标", "键盘", "显示器", "耳机"],
        "销量": [20, 35, 15, 8, 50],
        "销售额": [1000, 1750, 750, 9600, 2500]
    }
    df = pd.DataFrame(data)
    save_path = "./office_work/test_sales.csv"
    df.to_csv(save_path, index=False, encoding="utf-8-sig")
    print(f"✅ 测试CSV文件已自动创建：{save_path}")


# 自动创建测试用TXT文件
def create_test_txt():
    content = """办公自动化工具待办事项
1. 批量重命名文件
2. 多格式互转
3. 文件夹分类整理
4. 数据统计与可视化"""
    save_path = "./office_work/test_notes.txt"
    with open(save_path, "w", encoding="utf-8") as f:
        f.write(content)
    print(f"✅ 测试TXT文件已自动创建：{save_path}")


# 一键测试所有功能（主执行入口）
if __name__ == "__main__":
    # 第一步：自动创建所有测试文件（Excel/CSV/TXT）
    print("===== 第一步：自动创建测试文件 =====")
    create_test_excel()  # 创建xlsx
    create_test_csv()  # 创建csv
    create_test_txt()  # 创建txt

    # 第二步：初始化工具并测试所有功能
    print("\n===== 第二步：开始测试所有功能 =====")
    assistant = OfficeAutoAssistant(work_dir="./office_work")

    # 1. 批量重命名
    print("\n1. 测试【批量重命名】功能...")
    assistant.batch_rename(file_type="*", prefix="测试文件", rename_type="num")

    # 2. 格式转换（Excel转CSV + CSV转Excel + TXT转CSV）
    print("\n2. 测试【格式转换】功能...")
    assistant.format_convert(input_format="xlsx", output_format="csv")  # Excel转CSV
    assistant.format_convert(input_format="csv", output_format="xlsx")  # CSV转Excel
    assistant.format_convert(input_format="txt", output_format="csv")  # TXT转CSV

    # 3. 文件夹按类型整理
    print("\n3. 测试【文件夹整理】功能...")
    assistant.sort_folder()

    # 4. 基础数据统计
    print("\n4. 测试【数据统计】功能...")
    assistant.basic_stat()

    print("\n===== 所有操作完成！结果已保存至 office_auto_output 文件夹 =====")