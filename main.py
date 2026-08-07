import os
import threading
import queue
import tkinter as tk

from tkinter import ttk
from tkinter import filedialog
from tkinter import messagebox

import openpyxl
from pypinyin import lazy_pinyin


class ExcelToSogouApp:

    def __init__(self, root):

        self.root = root

        self.root.title("Excel 转搜狗词库")

        self.root.geometry("620x450")

        self.root.resizable(False, False)


        # 当前Excel文件
        self.excel_file = ""


        # 后台线程消息队列
        self.msg_queue = queue.Queue()


        # 是否正在处理
        self.running = False


        self.create_ui()


        # 定时检查后台消息
        self.root.after(
            100,
            self.process_queue
        )


    def create_ui(self):

        # ==============================
        # 标题
        # ==============================

        title = ttk.Label(
            self.root,
            text="Excel 转搜狗词库",
            font=("Microsoft YaHei", 18, "bold")
        )

        title.pack(
            pady=(20, 15)
        )


        # ==============================
        # Excel文件
        # ==============================

        file_frame = ttk.Frame(
            self.root
        )

        file_frame.pack(
            fill="x",
            padx=30,
            pady=5
        )


        ttk.Label(
            file_frame,
            text="Excel 文件：",
            width=12
        ).pack(
            side="left"
        )


        self.file_var = tk.StringVar()


        self.file_entry = ttk.Entry(
            file_frame,
            textvariable=self.file_var,
            state="readonly"
        )

        self.file_entry.pack(
            side="left",
            fill="x",
            expand=True
        )


        self.select_button = ttk.Button(
            file_frame,
            text="选择文件",
            command=self.select_file
        )

        self.select_button.pack(
            side="left",
            padx=(10, 0)
        )


        # ==============================
        # Excel列
        # ==============================

        column_frame = ttk.Frame(
            self.root
        )

        column_frame.pack(
            fill="x",
            padx=30,
            pady=10
        )


        ttk.Label(
            column_frame,
            text="数据所在列：",
            width=12
        ).pack(
            side="left"
        )


        self.column_var = tk.StringVar(
            value="A"
        )


        self.column_entry = ttk.Entry(
            column_frame,
            textvariable=self.column_var,
            width=10
        )

        self.column_entry.pack(
            side="left"
        )


        ttk.Label(
            column_frame,
            text="例如 A、B、AA",
        ).pack(
            side="left",
            padx=10
        )


        # ==============================
        # 模式
        # ==============================

        mode_frame = ttk.LabelFrame(
            self.root,
            text="转换模式"
        )

        mode_frame.pack(
            fill="x",
            padx=30,
            pady=10
        )


        self.mode_var = tk.IntVar(
            value=1
        )


        ttk.Radiobutton(
            mode_frame,
            text="纯词汇（一行一个词）",
            variable=self.mode_var,
            value=1
        ).pack(
            anchor="w",
            padx=15,
            pady=5
        )


        ttk.Radiobutton(
            mode_frame,
            text="带拼音（例如：'huan'yuan 还原）",
            variable=self.mode_var,
            value=2
        ).pack(
            anchor="w",
            padx=15,
            pady=5
        )


        # ==============================
        # 选项
        # ==============================

        option_frame = ttk.Frame(
            self.root
        )

        option_frame.pack(
            fill="x",
            padx=30,
            pady=5
        )


        self.deduplicate_var = tk.BooleanVar(
            value=True
        )


        ttk.Checkbutton(
            option_frame,
            text="自动去除重复词汇",
            variable=self.deduplicate_var
        ).pack(
            side="left"
        )

        self.simple_pinyin_var = tk.BooleanVar(
            value=True
        )

        ttk.Checkbutton(
            mode_frame,
            text="拼音版同时生成简拼",
            variable=self.simple_pinyin_var
        ).pack(
            anchor="w",
            padx=15,
            pady=5
        )


        # ==============================
        # 进度条
        # ==============================

        self.progress = ttk.Progressbar(
            self.root,
            mode="indeterminate"
        )

        self.progress.pack(
            fill="x",
            padx=30,
            pady=(15, 5)
        )


        # ==============================
        # 状态
        # ==============================

        self.status_var = tk.StringVar(
            value="请选择 Excel 文件"
        )


        ttk.Label(
            self.root,
            textvariable=self.status_var
        ).pack(
            pady=5
        )


        # ==============================
        # 转换按钮
        # ==============================

        self.convert_button = ttk.Button(
            self.root,
            text="开始转换",
            command=self.start_convert
        )

        self.convert_button.pack(
            pady=15
        )


    # ==========================================================
    # 选择Excel
    # ==========================================================

    def select_file(self):

        file = filedialog.askopenfilename(

            title="选择 Excel 文件",

            filetypes=[
                (
                    "Excel 文件",
                    "*.xlsx"
                ),
                (
                    "所有文件",
                    "*.*"
                )
            ]
        )


        if not file:
            return


        self.excel_file = file


        self.file_var.set(
            file
        )


        self.status_var.set(
            "已选择文件，等待转换"
        )


    # ==========================================================
    # Excel列字母转换
    # ==========================================================

    @staticmethod
    def column_to_number(column):

        column = column.strip().upper()


        if not column:
            raise ValueError(
                "列不能为空"
            )


        result = 0


        for char in column:

            if not (
                'A'
                <= char
                <= 'Z'
            ):

                raise ValueError(
                    "Excel列格式错误"
                )


            result = (
                result * 26
                + ord(char)
                - ord('A')
                + 1
            )


        return result


    # ==========================================================
    # 开始转换
    # ==========================================================

    def start_convert(self):

        if self.running:
            return


        if not self.excel_file:

            messagebox.showwarning(
                "提示",
                "请先选择 Excel 文件"
            )

            return


        try:

            column = self.column_to_number(
                self.column_var.get()
            )

        except ValueError as e:

            messagebox.showerror(
                "错误",
                str(e)
            )

            return


        # 先让用户选择输出文件
        output_file = filedialog.asksaveasfilename(

            title="保存搜狗词库",

            defaultextension=".txt",

            filetypes=[
                (
                    "TXT 文本文件",
                    "*.txt"
                )
            ],

            initialfile=(
                os.path.splitext(
                    os.path.basename(
                        self.excel_file
                    )
                )[0]
                + "_搜狗词库.txt"
            )
        )


        if not output_file:
            return


        self.running = True


        self.convert_button.config(
            state="disabled"
        )


        self.select_button.config(
            state="disabled"
        )


        self.progress.start(
            10
        )


        mode = self.mode_var.get()

        simple_pinyin = self.simple_pinyin_var.get()



        deduplicate = (
            self.deduplicate_var.get()
        )

        # 启动后台线程

        thread = threading.Thread(

            target=self.convert_worker,

            args=(
                column,
                mode,
                output_file,
                deduplicate,
                simple_pinyin
            ),

            daemon=True

        )


        thread.start()


    # ==========================================================
    # 后台转换
    # ==========================================================

    def convert_worker(

        self,
        column,
        mode,
        output_file,
        deduplicate,
        simple_pinyin

    ):

        wb = None


        try:

            self.msg_queue.put(
                (
                    "status",
                    "正在读取 Excel..."
                )
            )


            # 只读模式
            # 适合大量数据

            wb = openpyxl.load_workbook(

                self.excel_file,

                read_only=True,

                data_only=True

            )


            ws = wb.active


            count = 0


            # 去重集合
            # 对上万条数据完全没问题

            seen = (
                set()
                if deduplicate
                else None
            )


            # GBK = Windows中文环境ANSI

            with open(

                output_file,

                "w",

                encoding="gbk",

                errors="replace"

            ) as f:


                for row in ws.iter_rows(

                    min_col=column,

                    max_col=column

                ):


                    value = row[0].value


                    if value is None:
                        continue


                    word = str(
                        value
                    ).strip()


                    # 空数据

                    if not word:
                        continue


                    # 去重

                    if seen is not None:

                        if word in seen:
                            continue

                        seen.add(
                            word
                        )


                    # ==========================
                    # 模式1：纯词汇
                    # ==========================

                    if mode == 1:

                        f.write(

                            word

                            + "\n"

                        )


                    # ==========================
                    # 模式2：拼音
                    # ==========================

                    else:

                        pinyin = lazy_pinyin(word)

                        # 完整拼音

                        full_pinyin = (

                                "'"

                                + "'".join(pinyin)

                        )

                        f.write(

                            full_pinyin

                            + " "

                            + word

                            + "\n"

                        )

                        # 生成简拼

                        if simple_pinyin:
                            initials = [

                                x[0]

                                for x in pinyin

                                if x

                            ]

                            short_pinyin = (

                                    "'"

                                    + "'".join(initials)

                            )

                            f.write(

                                short_pinyin

                                + " "

                                + word

                                + "\n"

                            )


                    count += 1


                    # 每1000条更新一次状态

                    if count % 1000 == 0:

                        self.msg_queue.put(

                            (
                                "status",

                                f"已处理 {count:,} 条"

                            )

                        )


            wb.close()

            wb = None


            self.msg_queue.put(

                (
                    "success",

                    (
                        count,
                        output_file
                    )

                )

            )


        except Exception as e:


            if wb:

                try:
                    wb.close()
                except Exception:
                    pass


            self.msg_queue.put(

                (
                    "error",

                    str(e)

                )

            )


    # ==========================================================
    # 处理线程消息
    # ==========================================================

    def process_queue(self):

        try:

            while True:

                msg_type, data = (
                    self.msg_queue.get_nowait()
                )


                if msg_type == "status":

                    self.status_var.set(
                        data
                    )


                elif msg_type == "success":

                    count, output = data


                    self.running = False


                    self.progress.stop()


                    self.convert_button.config(
                        state="normal"
                    )


                    self.select_button.config(
                        state="normal"
                    )


                    self.status_var.set(
                        f"转换完成，共 {count:,} 条"
                    )


                    messagebox.showinfo(

                        "转换完成",

                        (
                            f"转换成功！\n\n"
                            f"词汇数量：{count:,}\n"
                            f"输出文件：\n{output}"
                        )

                    )


                elif msg_type == "error":

                    self.running = False


                    self.progress.stop()


                    self.convert_button.config(
                        state="normal"
                    )


                    self.select_button.config(
                        state="normal"
                    )


                    self.status_var.set(
                        "转换失败"
                    )


                    messagebox.showerror(

                        "转换失败",

                        data

                    )


        except queue.Empty:

            pass


        self.root.after(

            100,

            self.process_queue

        )



def main():

    root = tk.Tk()

    app = ExcelToSogouApp(
        root
    )

    root.mainloop()



if __name__ == "__main__":

    main()