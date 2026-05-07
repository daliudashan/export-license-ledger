"""
出口许可证台账信息提取 - 主程序

功能：从包含订舱委托书(xlsx)和合同(pdf)的子文件夹中提取信息，
      生成汇总的出口许可证台账Excel文件。
"""

import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# 添加当前目录到路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from extractor import process_subfolder
from excel_writer import create_output_excel, append_to_template


class Application(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title('出口许可证台账信息提取 v1.0')
        self.geometry('800x650')
        self.minsize(700, 550)

        # 默认路径
        self.default_source = r'C:\Users\suxiong\Desktop\出口许可证台账信息提取'
        self.default_output = os.path.join(
            os.path.expanduser('~'),
            'Desktop',
            f'出口许可证台账_{self._date_str()}.xlsx'
        )

        self.source_dir = tk.StringVar(value=self.default_source)
        self.output_path = tk.StringVar(value=self.default_output)
        self.use_template = tk.BooleanVar(value=True)
        self.template_path = tk.StringVar(
            value=r'D:\app\克劳德项目\出口许可证台账\示例.xlsx'
        )

        self._setup_ui()

    def _date_str(self):
        from datetime import datetime
        return datetime.now().strftime('%Y%m%d')

    def _setup_ui(self):
        """设置用户界面"""
        # 主框架
        main_frame = ttk.Frame(self, padding='15')
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ========== 标题 ==========
        title_label = ttk.Label(
            main_frame,
            text='出口许可证台账信息提取',
            font=('微软雅黑', 16, 'bold'),
        )
        title_label.pack(pady=(0, 15))

        # ========== 说明 ==========
        desc_frame = ttk.LabelFrame(main_frame, text='使用说明', padding='8')
        desc_frame.pack(fill=tk.X, pady=(0, 12))

        desc_text = (
            '1. 将需要处理的文件放在源文件夹中（每个子文件夹包含一个xlsx订舱委托书和一个pdf合同）\n'
            '2. 点击"选择源文件夹"按钮选择文件夹\n'
            '3. 可选择模板文件或直接生成新文件\n'
            '4. 点击"开始提取"按钮自动提取数据\n'
            '5. 提取的数据将保存到指定的输出Excel文件中'
        )
        ttk.Label(desc_frame, text=desc_text, justify=tk.LEFT).pack(anchor=tk.W)

        # ========== 设置区域 ==========
        settings_frame = ttk.LabelFrame(main_frame, text='设置', padding='10')
        settings_frame.pack(fill=tk.X, pady=(0, 12))

        # 源文件夹
        src_row = ttk.Frame(settings_frame)
        src_row.pack(fill=tk.X, pady=3)
        ttk.Label(src_row, text='源文件夹:', width=12).pack(side=tk.LEFT)
        ttk.Entry(src_row, textvariable=self.source_dir).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 5))
        ttk.Button(src_row, text='选择文件夹', command=self._browse_source).pack(side=tk.RIGHT)

        # 输出文件
        out_row = ttk.Frame(settings_frame)
        out_row.pack(fill=tk.X, pady=3)
        ttk.Label(out_row, text='输出文件:', width=12).pack(side=tk.LEFT)
        ttk.Entry(out_row, textvariable=self.output_path).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 5))
        ttk.Button(out_row, text='选择文件', command=self._browse_output).pack(side=tk.RIGHT)

        # 模板选项
        tpl_row = ttk.Frame(settings_frame)
        tpl_row.pack(fill=tk.X, pady=3)
        ttk.Checkbutton(
            tpl_row,
            text='使用模板格式（建议勾选）',
            variable=self.use_template,
            command=self._toggle_template,
        ).pack(side=tk.LEFT)
        self.tpl_entry = ttk.Entry(tpl_row, textvariable=self.template_path, state='disabled')
        self.tpl_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 5))
        self.tpl_btn = ttk.Button(
            tpl_row,
            text='选择模板',
            command=self._browse_template,
            state='disabled',
        )
        self.tpl_btn.pack(side=tk.RIGHT)

        # ========== 进度区域 ==========
        progress_frame = ttk.LabelFrame(main_frame, text='执行进度', padding='10')
        progress_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # 日志区域
        log_frame = ttk.Frame(progress_frame)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(log_frame, height=12, wrap=tk.WORD, state='disabled',
                                font=('Consolas', 9))
        log_scroll = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # 进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            progress_frame,
            variable=self.progress_var,
            maximum=100,
        )
        self.progress_bar.pack(fill=tk.X, pady=(8, 0))

        self.status_label = ttk.Label(progress_frame, text='就绪')
        self.status_label.pack(anchor=tk.W, pady=(3, 0))

        # ========== 操作按钮 ==========
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X)

        self.btn_start = ttk.Button(
            btn_frame,
            text='开始提取',
            command=self._start_extraction,
            width=15,
        )
        self.btn_start.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_clear = ttk.Button(
            btn_frame,
            text='清空日志',
            command=self._clear_log,
            width=10,
        )
        self.btn_clear.pack(side=tk.LEFT)

        # 窗口关闭处理
        self.protocol('WM_DELETE_WINDOW', self._on_close)

    def _toggle_template(self):
        """切换模板选项"""
        if self.use_template.get():
            self.tpl_entry.config(state='normal')
            self.tpl_btn.config(state='normal')
        else:
            self.tpl_entry.config(state='disabled')
            self.tpl_btn.config(state='disabled')

    def _browse_source(self):
        """选择源文件夹"""
        path = filedialog.askdirectory(title='选择源文件夹', initialdir=self.default_source)
        if path:
            self.source_dir.set(path)

    def _browse_output(self):
        """选择输出文件"""
        path = filedialog.asksaveasfilename(
            title='选择输出文件',
            defaultextension='.xlsx',
            filetypes=[('Excel文件', '*.xlsx')],
            initialfile=os.path.basename(self.output_path.get()),
        )
        if path:
            self.output_path.set(path)

    def _browse_template(self):
        """选择模板文件"""
        path = filedialog.askopenfilename(
            title='选择模板Excel文件',
            filetypes=[('Excel文件', '*.xlsx')],
        )
        if path:
            self.template_path.set(path)

    def _log(self, message):
        """添加日志"""
        from datetime import datetime
        ts = datetime.now().strftime('%H:%M:%S')
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, f'[{ts}] {message}\n')
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
        self.update_idletasks()

    def _set_status(self, status, progress=None):
        """更新状态"""
        self.status_label.config(text=status)
        if progress is not None:
            self.progress_var.set(progress)
        self.update_idletasks()

    def _clear_log(self):
        """清空日志"""
        self.log_text.config(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state='disabled')

    def _progress_callback(self, message):
        """进度回调（可在工作线程调用）"""
        self.after(0, lambda: self._log(message))

    def _start_extraction(self):
        """开始提取（在工作线程中执行）"""
        source_dir = self.source_dir.get().strip()
        output_path = self.output_path.get().strip()
        use_template = self.use_template.get()
        template_path = self.template_path.get().strip()

        # 验证输入
        if not source_dir:
            messagebox.showwarning('提示', '请选择源文件夹')
            return
        if not os.path.exists(source_dir):
            messagebox.showwarning('提示', f'源文件夹不存在:\n{source_dir}')
            return
        if use_template and not os.path.exists(template_path):
            messagebox.showwarning('提示', f'模板文件不存在:\n{template_path}')
            return
        if not output_path:
            messagebox.showwarning('提示', '请选择输出文件路径')
            return

        # 禁用在提取
        self.btn_start.config(state='disabled')

        def _task():
            try:
                self._run_extraction(source_dir, output_path, use_template, template_path)
            finally:
                self.after(0, lambda: self.btn_start.config(state='normal'))

        threading.Thread(target=_task, daemon=True).start()

    def _run_extraction(self, source_dir, output_path, use_template, template_path):
        """执行提取逻辑"""
        self.after(0, lambda: self._log(f'开始处理文件夹: {source_dir}'))
        self.after(0, lambda: self._set_status('扫描子文件夹...', 0))

        # 扫描子文件夹
        subdirs = []
        try:
            for name in sorted(os.listdir(source_dir)):
                path = os.path.join(source_dir, name)
                if os.path.isdir(path):
                    subdirs.append((name, path))
        except Exception as e:
            self.after(0, lambda: self._log(f'[-] 扫描文件夹失败: {str(e)}'))
            self.after(0, lambda: self._set_status('扫描失败', 0))
            return

        if not subdirs:
            self.after(0, lambda: self._log('[-] 源文件夹中没有子文件夹'))
            self.after(0, lambda: self._set_status('没有找到子文件夹', 0))
            return

        self.after(0, lambda: self._log(f'找到 {len(subdirs)} 个子文件夹'))
        self.after(0, lambda: self._set_status(f'开始处理...', 5))

        # 逐个处理子文件夹
        all_rows = []
        errors = []

        for idx, (name, path) in enumerate(subdirs):
            progress = 5 + int((idx / len(subdirs)) * 85)
            self.after(0, lambda n=name, p=progress: self._set_status(f'处理: {n}', p))
            self.after(0, lambda n=name: self._log(f'\n[处理] {n}'))

            try:
                rows = process_subfolder(
                    path,
                    progress_callback=lambda msg, n=name: self.after(
                        0, lambda m=f'[{n}] {msg}': self._log(m)
                    ),
                )
                all_rows.extend(rows)
                self.after(
                    0,
                    lambda n=name, c=len(rows): self._log(
                        f'[✓] {n}: 提取成功，{c} 条记录'
                    ),
                )
            except FileNotFoundError as e:
                errors.append((name, str(e)))
                self.after(0, lambda n=name: self._log(f'[!] {n}: 文件缺失 - 跳过'))
            except Exception as e:
                errors.append((name, str(e)))
                self.after(0, lambda n=name, e=str(e): self._log(f'[✗] {n}: 处理失败 - {e}'))

        # 生成Excel
        self.after(0, lambda: self._set_status('正在生成Excel文件...', 92))

        try:
            if use_template:
                append_to_template(template_path, all_rows, output_path)
                self.after(0, lambda: self._log(f'\n[✓] 已基于模板追加数据'))
            else:
                create_output_excel(all_rows, output_path)
                self.after(0, lambda: self._log(f'\n[✓] 已创建新的Excel文件'))

            self.after(0, lambda: self._log(f'[✓] 输出文件: {output_path}'))

            # 统计
            self.after(0, lambda: self._set_status('处理完成', 100))
            total_count = len(all_rows)
            success_count = len(subdirs) - len(errors)
            self.after(
                0,
                lambda: self._log(
                    f'\n===== 处理完成 =====\n'
                    f'  子文件夹总计: {len(subdirs)}\n'
                    f'  成功处理: {success_count}\n'
                    f'  失败: {len(errors)}\n'
                    f'  提取记录数: {total_count}'
                ),
            )

            if errors:
                self.after(
                    0,
                    lambda: self._log(f'\n失败明细:'),
                )
                for name, err in errors:
                    self.after(0, lambda n=name, e=err: self._log(f'  {n}: {e}'))

            # 完成提示
            self.after(
                0,
                lambda: messagebox.showinfo(
                    '提取完成',
                    f'处理完成!\n\n成功: {success_count} 个文件夹\n'
                    f'失败: {len(errors)} 个\n提取记录: {total_count} 条\n\n'
                    f'输出文件:\n{output_path}'
                ),
            )

        except Exception as e:
            self.after(0, lambda e=str(e): self._log(f'[-] 生成Excel失败: {e}'))
            self.after(0, lambda: self._set_status('生成Excel失败', 0))
            self.after(
                0,
                lambda: messagebox.showerror('错误', f'生成Excel失败:\n{str(e)}'),
            )

    def _on_close(self):
        """窗口关闭"""
        self.destroy()


def main():
    app = Application()
    app.mainloop()


if __name__ == '__main__':
    main()
