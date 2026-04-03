# -*- coding: utf-8 -*-
"""
wrod 图形界面
使用 Tkinter（Python 内置，无需额外安装）
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
import subprocess
import sys
import threading


class WrodGUI:
    """wrod 图形界面"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("wrod - 学术论文智能排版工具")
        self.root.geometry("700x600")
        self.root.resizable(True, True)
        
        # 变量
        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.paper_type = tk.StringVar(value="undergraduate")
        self.export_pdf = tk.BooleanVar(value=False)
        
        # 创建界面
        self.create_widgets()
        
    def create_widgets(self):
        """创建界面组件"""
        # 标题
        title_frame = ttk.Frame(self.root, padding="10")
        title_frame.grid(row=0, column=0, sticky=(tk.W, tk.E))
        
        title_label = ttk.Label(
            title_frame,
            text="📄 wrod - 学术论文智能排版工具",
            font=("Arial", 16, "bold")
        )
        title_label.grid(row=0, column=0)
        
        subtitle_label = ttk.Label(
            title_frame,
            text="遵循 GB/T 7713.1-2025、GB/T 7714-2025 标准",
            font=("Arial", 9)
        )
        subtitle_label.grid(row=1, column=0)
        
        # 文件选择
        file_frame = ttk.LabelFrame(self.root, text="文件选择", padding="10")
        file_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=10, pady=5)
        
        # 输入文件
        ttk.Label(file_frame, text="输入文件:").grid(row=0, column=0, sticky=tk.W, pady=5)
        ttk.Entry(file_frame, textvariable=self.input_path, width=50).grid(row=0, column=1, padx=5)
        ttk.Button(file_frame, text="浏览...", command=self.select_input).grid(row=0, column=2)
        
        # 输出文件
        ttk.Label(file_frame, text="输出文件:").grid(row=1, column=0, sticky=tk.W, pady=5)
        ttk.Entry(file_frame, textvariable=self.output_path, width=50).grid(row=1, column=1, padx=5)
        ttk.Button(file_frame, text="浏览...", command=self.select_output).grid(row=1, column=2)
        
        # 论文类型
        type_frame = ttk.LabelFrame(self.root, text="论文类型", padding="10")
        type_frame.grid(row=2, column=0, sticky=(tk.W, tk.E), padx=10, pady=5)
        
        ttk.Radiobutton(type_frame, text="🎓 本科论文 (22pt 行距)", variable=self.paper_type, value="undergraduate").grid(row=0, column=0, padx=10)
        ttk.Radiobutton(type_frame, text="📚 硕士论文 (24pt 行距)", variable=self.paper_type, value="master").grid(row=0, column=1, padx=10)
        ttk.Radiobutton(type_frame, text="📰 期刊论文 (1.5 倍行距)", variable=self.paper_type, value="journal").grid(row=0, column=2, padx=10)
        
        # 选项
        option_frame = ttk.LabelFrame(self.root, text="选项", padding="10")
        option_frame.grid(row=3, column=0, sticky=(tk.W, tk.E), padx=10, pady=5)
        
        ttk.Checkbutton(option_frame, text="导出 PDF/A-1a 格式", variable=self.export_pdf).grid(row=0, column=0, padx=10)
        
        # 开始按钮
        button_frame = ttk.Frame(self.root, padding="10")
        button_frame.grid(row=4, column=0)
        
        self.start_button = ttk.Button(
            button_frame,
            text="🚀 开始排版",
            command=self.start_formatting,
            width=20
        )
        self.start_button.grid(row=0, column=0, padx=5)
        
        ttk.Button(
            button_frame,
            text="📂 打开输出目录",
            command=self.open_output_dir,
            width=20
        ).grid(row=0, column=1, padx=5)
        
        # 日志输出
        log_frame = ttk.LabelFrame(self.root, text="运行日志", padding="10")
        log_frame.grid(row=5, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=10, pady=5)
        self.root.grid_rowconfigure(5, weight=1)
        self.root.grid_columnconfigure(0, weight=1)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=15, width=80, font=("Consolas", 9))
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.grid(row=6, column=0, sticky=(tk.W, tk.E))
        
    def log(self, message):
        """添加日志"""
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update()
        
    def select_input(self):
        """选择输入文件"""
        filename = filedialog.askopenfilename(
            title="选择 Word 文档",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")]
        )
        if filename:
            self.input_path.set(filename)
            # 自动设置输出文件名
            if not self.output_path.get():
                output = str(Path(filename).stem) + "_formatted.docx"
                self.output_path.set(output)
            self.log(f"✓ 已选择：{filename}")
            
    def select_output(self):
        """选择输出文件"""
        filename = filedialog.asksaveasfilename(
            title="保存为",
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")]
        )
        if filename:
            self.output_path.set(filename)
            self.log(f"✓ 输出路径：{filename}")
            
    def open_output_dir(self):
        """打开输出目录"""
        output = self.output_path.get()
        if output:
            output_dir = str(Path(output).parent)
            try:
                if sys.platform == 'win32':
                    subprocess.run(['explorer', output_dir])
                elif sys.platform == 'darwin':
                    subprocess.run(['open', output_dir])
                else:
                    subprocess.run(['xdg-open', output_dir])
            except Exception as e:
                messagebox.showerror("错误", f"无法打开目录：{e}")
        else:
            messagebox.showinfo("提示", "请先选择输出文件")
            
    def start_formatting(self):
        """开始排版"""
        input_file = self.input_path.get()
        output_file = self.output_path.get()
        
        if not input_file:
            messagebox.showerror("错误", "请选择输入文件！")
            return
        
        if not Path(input_file).exists():
            messagebox.showerror("错误", "输入文件不存在！")
            return
        
        # 禁用按钮
        self.start_button.config(state=tk.DISABLED)
        self.status_var.set("正在排版...")
        
        # 在新线程中运行
        thread = threading.Thread(target=self.run_formatting, args=(input_file, output_file))
        thread.daemon = True
        thread.start()
        
    def run_formatting(self, input_file, output_file):
        """运行排版（在后台线程）"""
        try:
            self.log("\n" + "="*50)
            self.log(f"开始排版：{Path(input_file).name}")
            self.log(f"论文类型：{self.paper_type.get()}")
            self.log(f"输出文件：{output_file}")
            self.log("="*50 + "\n")
            
            # 构建命令
            cmd = [
                sys.executable,
                "main.py",
                "--template", self.paper_type.get(),
                input_file
            ]
            
            if output_file:
                cmd.extend(["-o", output_file])
            
            if self.export_pdf.get():
                cmd.append("--export-pdf")
            
            self.log(f"执行命令：{' '.join(cmd)}\n")
            
            # 运行命令
            process = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                bufsize=1
            )
            
            # 读取输出
            for line in process.stdout:
                self.log(line.strip())
            
            process.wait()
            
            if process.returncode == 0:
                self.log("\n✅ 排版完成！")
                self.status_var.set("排版完成")
                messagebox.showinfo("成功", f"排版完成！\n\n输出文件：{output_file}")
            else:
                self.log(f"\n❌ 排版失败，退出码：{process.returncode}")
                self.status_var.set("排版失败")
                messagebox.showerror("错误", "排版失败，请查看日志")
                
        except Exception as e:
            self.log(f"\n❌ 错误：{e}")
            self.status_var.set("发生错误")
            messagebox.showerror("错误", f"发生错误：{e}")
        finally:
            self.start_button.config(state=tk.NORMAL)


def main():
    """主函数"""
    root = tk.Tk()
    app = WrodGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
