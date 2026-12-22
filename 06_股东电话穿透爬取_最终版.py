import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import time
from DrissionPage import Chromium, ChromiumOptions
from DrissionPage._pages.web_page import WebPage
from openpyxl import Workbook, load_workbook
import requests
import base64
from io import BytesIO
from PIL import Image
import re
import random
import sys
from bs4 import BeautifulSoup
from urllib.parse import quote


def get_default_base_dir():
    """获取默认工作目录；macOS 打包后的 .app 工作目录为根目录，改用用户主目录。"""
    if sys.platform == "darwin":
        return os.path.expanduser("~")
    return os.getcwd()


class ShareholderPhoneCrawlerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("天眼查股东电话穿透爬取（个人关联企业版）")
        self.root.geometry("950x780")

        # 爬虫控制变量
        self.is_running = False
        self.pause_event = threading.Event()
        self.pause_event.set()
        self.web_page = None
        
        # 记录已穿透的公司（用于穿透去重，防止循环）
        self.processed_for_penetration = set()
        # 记录已查询电话的公司（用于电话查询去重）
        self.processed_for_phone = set()
        self.processed_persons = set()  # 记录已处理的个人，避免重复查询
        
        # 记录穿透深度
        self.max_depth = -1  # 最大穿透深度，-1表示不限
        
        # 执行模式：batch（批量模式）或 subtree（子树模式）
        self.execution_mode = "subtree"
        
        # 存储所有待查询的个人股东和公司股东（穿透结束后统一查询）
        # 格式: {'name': str, 'type': '个人'/'公司', 'percent': str, 
        #         'company': str, 'company_folder': str, 'parent_company': str, 'href': str}
        self.pending_queries = []
        
        # 存储所有结果（用于子树模式，保存到单一文件）
        # 格式: {'公司层级': str, '类型': str, '名称': str, '持股比例': str, '联系方式': str}
        self.all_results = []
        
        # 记录已保存的数据条数，用于增量保存
        self.saved_count = 0
        
        # 当前根关键词（用于记录公司层级）
        self.root_keyword = ""
        
        # 记录已处理的公司数量，用于控制频率
        self.processed_count = 0
        
        # 实时保存间隔（每N条数据保存一次）
        self.save_interval = 5
        
        # 续爬相关变量
        self.resume_mode = False  # 是否为续爬模式
        self.resume_xlsx_path = ""  # 续爬的xlsx文件路径
        self.pending_partnerships = []  # 待穿透的合伙企业列表

        # 创建界面
        self.create_widgets()

    def create_widgets(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)

        # ========== 续爬设置区域 ==========
        resume_frame = ttk.LabelFrame(main_frame, text="续爬设置（可选）", padding="5")
        resume_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        resume_frame.columnconfigure(1, weight=1)

        ttk.Label(resume_frame, text="续爬xlsx文件:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.resume_file_var = tk.StringVar()
        ttk.Entry(resume_frame, textvariable=self.resume_file_var, width=50).grid(row=0, column=1,
                                                                                    sticky=(tk.W, tk.E), pady=2, padx=5)
        ttk.Button(resume_frame, text="浏览", command=self.browse_resume_file).grid(row=0, column=2, pady=2)
        ttk.Button(resume_frame, text="分析文件", command=self.analyze_resume_file).grid(row=0, column=3, pady=2, padx=5)

        # 分析结果区域
        self.analysis_text = scrolledtext.ScrolledText(resume_frame, height=4, width=50)
        self.analysis_text.grid(row=1, column=0, columnspan=4, sticky=(tk.W, tk.E), pady=2, padx=5)

        # ========== 关键词输入区域 ==========
        keyword_frame = ttk.LabelFrame(main_frame, text="关键词设置（新建任务）", padding="5")
        keyword_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        keyword_frame.columnconfigure(1, weight=1)

        ttk.Label(keyword_frame, text="关键词文件:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.keyword_file_var = tk.StringVar()
        ttk.Entry(keyword_frame, textvariable=self.keyword_file_var, width=50).grid(row=0, column=1,
                                                                                    sticky=(tk.W, tk.E), pady=2, padx=5)
        ttk.Button(keyword_frame, text="浏览", command=self.browse_keyword_file).grid(row=0, column=2, pady=2)

        ttk.Label(keyword_frame, text="或手动输入关键词:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.keyword_text = scrolledtext.ScrolledText(keyword_frame, height=3, width=50)
        self.keyword_text.grid(row=1, column=1, columnspan=2, sticky=(tk.W, tk.E), pady=2, padx=5)

        # 保存设置区域
        save_frame = ttk.LabelFrame(main_frame, text="保存设置", padding="5")
        save_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        save_frame.columnconfigure(1, weight=1)

        ttk.Label(save_frame, text="保存路径:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.save_path_var = tk.StringVar(value=get_default_base_dir())
        ttk.Entry(save_frame, textvariable=self.save_path_var, width=50).grid(row=0, column=1, sticky=(tk.W, tk.E),
                                                                              pady=2, padx=5)
        ttk.Button(save_frame, text="浏览", command=self.browse_save_path).grid(row=0, column=2, pady=2)

        # 穿透设置
        depth_frame = ttk.LabelFrame(main_frame, text="穿透设置", padding="5")
        depth_frame.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        ttk.Label(depth_frame, text="最大穿透深度:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.max_depth_var = tk.StringVar(value="不限")
        depth_options = ["不限", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10"]
        ttk.Combobox(depth_frame, textvariable=self.max_depth_var, values=depth_options, width=8, state="readonly").grid(row=0, column=1, sticky=tk.W, pady=2, padx=5)
        ttk.Label(depth_frame, text="(合伙企业递归穿透层数)").grid(row=0, column=2, sticky=tk.W, pady=2)

        # 执行模式设置
        ttk.Label(depth_frame, text="执行模式:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.execution_mode_var = tk.StringVar(value="子树模式")
        mode_options = ["批量模式", "子树模式"]
        mode_combo = ttk.Combobox(depth_frame, textvariable=self.execution_mode_var, values=mode_options, width=10, state="readonly")
        mode_combo.grid(row=1, column=1, sticky=tk.W, pady=2, padx=5)
        ttk.Label(depth_frame, text="(批量:先穿透再查电话; 子树:逐个穿透并查询)").grid(row=1, column=2, sticky=tk.W, pady=2)

        # 控制按钮区域
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=4, column=0, columnspan=2, pady=10)

        self.start_button = ttk.Button(button_frame, text="开始爬取", command=self.start_crawling)
        self.start_button.pack(side=tk.LEFT, padx=5)

        self.pause_button = ttk.Button(button_frame, text="暂停", command=self.pause_crawling, state=tk.DISABLED)
        self.pause_button.pack(side=tk.LEFT, padx=5)

        self.continue_button = ttk.Button(button_frame, text="继续", command=self.continue_crawling, state=tk.DISABLED)
        self.continue_button.pack(side=tk.LEFT, padx=5)

        self.stop_button = ttk.Button(button_frame, text="停止", command=self.stop_crawling, state=tk.DISABLED)
        self.stop_button.pack(side=tk.LEFT, padx=5)

        self.login_button = ttk.Button(button_frame, text="登录后继续", command=self.continue_after_login)
        self.login_button.pack(side=tk.LEFT, padx=5)

        # 进度条区域
        progress_frame = ttk.Frame(main_frame)
        progress_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        progress_frame.columnconfigure(0, weight=1)

        ttk.Label(progress_frame, text="进度:").grid(row=0, column=0, sticky=tk.W)
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=5)

        self.progress_label = ttk.Label(progress_frame, text="准备就绪")
        self.progress_label.grid(row=2, column=0, sticky=tk.W)

        # 日志区域
        log_frame = ttk.LabelFrame(main_frame, text="日志", padding="5")
        log_frame.grid(row=6, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        main_frame.rowconfigure(6, weight=1)

        self.log_text = scrolledtext.ScrolledText(log_frame, height=12, width=80)
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        self.redirect_print_to_log()

    def redirect_print_to_log(self):
        """重定向print输出到日志框"""
        class PrintRedirector:
            def __init__(self, text_widget):
                self.text_widget = text_widget

            def write(self, string):
                self.text_widget.insert(tk.END, string)
                self.text_widget.see(tk.END)
                self.text_widget.update_idletasks()

            def flush(self):
                pass

        sys.stdout = PrintRedirector(self.log_text)

    def browse_keyword_file(self):
        filename = filedialog.askopenfilename(
            title="选择关键词文件",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.keyword_file_var.set(filename)

    def browse_resume_file(self):
        """选择续爬的xlsx文件"""
        filename = filedialog.askopenfilename(
            title="选择续爬xlsx文件",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.resume_file_var.set(filename)

    def analyze_resume_file(self):
        """分析续爬xlsx文件"""
        xlsx_path = self.resume_file_var.get()
        if not xlsx_path or not os.path.exists(xlsx_path):
            messagebox.showwarning("警告", "请选择有效的xlsx文件")
            return

        self.resume_xlsx_path = xlsx_path
        self.analysis_text.delete(1.0, tk.END)
        
        try:
            result = self.analyze_xlsx_for_resume()
            if result:
                # 显示分析结果
                self.analysis_text.insert(tk.END, f"总记录数: {result['total_records']}\n")
                self.analysis_text.insert(tk.END, f"已穿透合伙企业: {len(result['penetrated_partnerships'])}个\n")
                self.analysis_text.insert(tk.END, f"未穿透合伙企业: {len(result['pending_partnerships'])}个\n")
                self.analysis_text.insert(tk.END, f"已处理个人: {len(result['processed_persons'])}个\n")
                
                # 存储待穿透列表
                self.pending_partnerships = result['pending_partnerships']
                self.update_progress(0, f"分析完成，发现 {len(self.pending_partnerships)} 个未穿透的合伙企业")
                
        except Exception as e:
            messagebox.showerror("错误", f"分析文件时出错: {e}")

    def analyze_xlsx_for_resume(self):
        """分析xlsx文件，提取穿透状态"""
        self.log(f"\n分析xlsx文件: {self.resume_xlsx_path}\n")
        
        wb = load_workbook(self.resume_xlsx_path)
        ws = wb.active
        
        all_hierarchies = []
        all_partnerships = []
        layer_stats = {}
        processed_companies = set()
        processed_persons = set()
        
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            
            hierarchy = row[0]
            record_type = row[1]
            name = row[2]
            
            depth = hierarchy.count('->')
            layer_stats[depth] = layer_stats.get(depth, 0) + 1
            all_hierarchies.append(hierarchy)
            
            if record_type == '合伙企业':
                all_partnerships.append({
                    'name': name,
                    'hierarchy': hierarchy,
                    'depth': depth
                })
                processed_companies.add(name)
            
            if record_type in ['公司股东', '合伙企业']:
                processed_companies.add(name)
                self.processed_for_phone.add(name)
            
            if record_type == '个人股东':
                processed_persons.add(name)
                self.processed_persons.add(name)
        
        wb.close()
        
        # 找出被穿透过的公司
        penetrated_companies = set()
        for hierarchy in all_hierarchies:
            parts = hierarchy.split('->')
            for part in parts[:-1]:
                penetrated_companies.add(part.strip())
        
        self.processed_for_penetration = penetrated_companies.copy()
        
        # 找出未穿透的合伙企业
        pending_partnerships = [p for p in all_partnerships if p['name'] not in penetrated_companies]
        
        # 获取根公司名称
        self.root_keyword = os.path.basename(self.resume_xlsx_path).replace('_股东电话穿透结果.xlsx', '')
        self.output_filepath = self.resume_xlsx_path
        
        return {
            'penetrated_partnerships': penetrated_companies,
            'pending_partnerships': pending_partnerships,
            'total_records': len(all_hierarchies),
            'layer_stats': layer_stats,
            'processed_companies': processed_companies,
            'processed_persons': processed_persons
        }

    def browse_save_path(self):
        directory = filedialog.askdirectory(title="选择保存路径")
        if directory:
            self.save_path_var.set(directory)

    def log(self, message):
        """添加日志"""
        timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def update_progress(self, value, message):
        """更新进度条"""
        self.progress_var.set(value)
        self.progress_label.config(text=message)
        self.root.update_idletasks()

    def start_crawling(self):
        """开始爬取"""
        if self.is_running:
            messagebox.showwarning("警告", "爬取正在进行中")
            return

        # 检查是否为续爬模式
        if self.pending_partnerships:
            self.resume_mode = True
            if not messagebox.askyesno("确认", f"检测到 {len(self.pending_partnerships)} 个待穿透合伙企业，是否继续续爬？"):
                self.resume_mode = False
                return
        else:
            self.resume_mode = False
            keywords = self.get_keywords()
            if not keywords:
                messagebox.showwarning("警告", "请输入关键词或选择关键词文件，或选择续爬xlsx文件")
                return

            save_path = self.save_path_var.get()
            if not save_path:
                messagebox.showwarning("警告", "请选择保存路径")
                return

        try:
            depth_value = self.max_depth_var.get()
            if depth_value == "不限":
                self.max_depth = -1
            else:
                self.max_depth = int(depth_value)
        except ValueError:
            messagebox.showwarning("警告", "穿透深度必须是数字")
            return

        # 获取执行模式
        self.execution_mode = "batch" if self.execution_mode_var.get() == "批量模式" else "subtree"

        # 更新按钮状态
        self.start_button.config(state=tk.DISABLED)
        self.pause_button.config(state=tk.NORMAL)
        self.continue_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.NORMAL)

        if not self.resume_mode:
            # 重置已处理公司集合和计数器（新建任务）
            self.processed_for_penetration = set()
            self.processed_for_phone = set()
            self.processed_count = 0
            self.processed_persons = set()

        # 启动爬取线程
        self.is_running = True
        if self.resume_mode:
            self.crawl_thread = threading.Thread(target=self.crawl_worker_resume)
        else:
            self.crawl_thread = threading.Thread(
                target=self.crawl_worker,
                args=(keywords, save_path)
            )
        self.crawl_thread.daemon = True
        self.crawl_thread.start()

    def pause_crawling(self):
        """暂停爬取"""
        self.pause_event.clear()
        self.pause_button.config(state=tk.DISABLED)
        self.continue_button.config(state=tk.NORMAL)
        self.log("爬取已暂停")

    def continue_crawling(self):
        """继续爬取"""
        self.pause_event.set()
        self.pause_button.config(state=tk.NORMAL)
        self.continue_button.config(state=tk.DISABLED)
        self.log("爬取已继续")

    def stop_crawling(self):
        """停止爬取"""
        self.is_running = False
        self.pause_event.set()

        self.start_button.config(state=tk.NORMAL)
        self.pause_button.config(state=tk.DISABLED)
        self.continue_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.DISABLED)

        self.log("爬取已停止")

        if self.web_page:
            try:
                self.web_page.quit()
                self.web_page = None
            except:
                pass

    def continue_after_login(self):
        """登录后继续"""
        if not self.is_running:
            messagebox.showwarning("警告", "请先开始爬取")
            return

        self.pause_event.set()
        self.pause_button.config(state=tk.NORMAL)
        self.continue_button.config(state=tk.DISABLED)
        self.log("登录后继续执行")

    def get_keywords(self):
        """获取关键词列表"""
        keywords = []

        keyword_file = self.keyword_file_var.get()
        if keyword_file and os.path.exists(keyword_file):
            try:
                keywords.extend(self.load_keywords_from_xlsx(keyword_file))
            except Exception as e:
                self.log(f"读取关键词文件时出错: {e}")

        manual_keywords = self.keyword_text.get("1.0", tk.END).strip()
        if manual_keywords:
            separators = [',', '，', ';', '；', ' ', '\t', '\n']
            for sep in separators:
                if sep in manual_keywords:
                    input_keywords = [k.strip() for k in manual_keywords.split(sep) if k.strip()]
                    keywords.extend(input_keywords)
                    break
            else:
                keywords.append(manual_keywords)

        keywords = list(dict.fromkeys(keywords))
        return keywords

    def load_keywords_from_xlsx(self, file_path):
        """从xlsx文件的第一列读取关键词"""
        keywords = []
        try:
            wb = load_workbook(file_path)
            ws = wb.active
            for row in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
                if row[0] is not None and str(row[0]).strip() != "":
                    keywords.append(str(row[0]).strip())
            self.log(f"成功从 {file_path} 读取 {len(keywords)} 个关键词")
            return keywords
        except Exception as e:
            self.log(f"读取关键词文件时出错: {e}")
            return []

    def crawl_worker(self, keywords, save_path):
        """爬取工作线程"""
        try:
            total_keywords = len(keywords)
            self.log(f"开始爬取 {total_keywords} 个关键词")
            depth_str = "不限" if self.max_depth == -1 else str(self.max_depth)
            self.log(f"最大穿透深度: {depth_str}")
            self.log(f"执行模式: {self.execution_mode_var.get()}")

            # 创建浏览器实例
            self.web_page = self.create_browser_instance()

            # 处理每个关键词
            for i, keyword in enumerate(keywords):
                if not self.is_running:
                    break

                self.pause_event.wait()

                progress = (i / total_keywords) * 100
                self.update_progress(progress, f"正在处理关键词: {keyword} ({i + 1}/{total_keywords})")

                # 重置已处理公司集合和结果列表（每个关键词重新开始）
                self.processed_for_penetration = set()  # 重置穿透去重集合
                self.processed_for_phone = set()  # 重置电话查询去重集合
                self.processed_persons = set()  # 重置已处理个人集合
                self.pending_queries = []
                self.all_results = []
                self.saved_count = 0  # 重置已保存计数
                
                # 记录当前根关键词
                self.root_keyword = keyword
                
                # 创建输出文件路径（使用根关键词命名）
                output_filename = f"{self.sanitize_filename(keyword)}_股东电话穿透结果.xlsx"
                self.output_filepath = os.path.join(save_path, output_filename)
                
                # 立即创建文件并写入表头（实时写入）
                if not os.path.exists(self.output_filepath):
                    from openpyxl import Workbook
                    wb = Workbook()
                    ws = wb.active
                    headers = ['公司层级', '类型', '名称', '职务', '公司名称', '持股比例', '联系方式']
                    ws.append(headers)
                    wb.save(self.output_filepath)
                    self.log(f"已创建输出文件: {self.output_filepath}")

                if self.execution_mode == "batch":
                    # 批量模式：先穿透所有，再统一查询
                    self.process_keyword_batch(keyword, depth=0, hierarchy=keyword)
                    
                    # 穿透完成后，统一查询所有待查询的股东电话
                    # 注意：只查询个人股东的关联企业电话，合伙企业和有限公司不再查询电话
                    if self.is_running and self.pending_queries:
                        self.log(f"\n========== 开始查询 {len(self.pending_queries)} 个待查询股东的电话 ==========")
                        for query in self.pending_queries:
                            if not self.is_running:
                                break
                            self.pause_event.wait()
                            
                            name = query['name']
                            query_type = query['type']
                            percent = query['percent']
                            hierarchy = query['hierarchy']
                            query_href = query.get('href', '')
                            
                            self.log(f"查询 {query_type}: {name} ({percent})")
                            
                            # 根据类型选择不同的获取方式
                            # 只查询个人股东的关联企业电话，合伙企业和有限公司不再查询电话
                            if query_type == '个人':
                                person_results = self.search_person_get_phone(name, query_href)
                                # 个人股东可能返回多个公司的电话
                                for person_result in person_results:
                                    self.all_results.append({
                                        '公司层级': hierarchy,
                                        '类型': '个人股东',
                                        '名称': name,
                                        '职务': person_result.get('职务', ''),
                                        '公司名称': person_result.get('公司名称', ''),
                                        '持股比例': percent,
                                        '联系方式': person_result.get('联系方式', '')
                                    })
                                # 定期保存
                                self.save_all_results_to_excel()
                            
                            self.wait_with_random_delay(0.3, 0.8)
                else:
                    # 子树模式：逐个穿透并查询
                    self.process_keyword_subtree(keyword, depth=0, hierarchy=keyword)

                # 保存当前关键词的剩余结果到Excel（强制保存）
                if self.all_results:
                    self.save_all_results_to_excel(force_save=True)
                    self.log(f"已完成 {keyword} 的数据保存，共 {len(self.all_results)} 条结果")

            if self.is_running:
                self.update_progress(100, "爬取完成")
                self.log("所有关键词处理完成")
                messagebox.showinfo("完成", "爬取任务已完成")
            else:
                self.update_progress(0, "爬取已停止")

        except Exception as e:
            self.log(f"爬取过程中出错: {e}")
            import traceback
            self.log(traceback.format_exc())
            messagebox.showerror("错误", f"爬取过程中出错: {e}")
        finally:
            if self.web_page:
                try:
                    self.web_page.quit()
                    self.web_page = None
                except:
                    pass

            self.root.after(0, self.reset_buttons)

    def crawl_worker_resume(self):
        """续爬工作线程"""
        try:
            depth_str = "不限" if self.max_depth == -1 else str(self.max_depth)
            self.log(f"\n开始续爬，共 {len(self.pending_partnerships)} 个未穿透的合伙企业")
            self.log(f"最大穿透深度: {depth_str}")
            self.log("注意：只查询个人股东的关联企业电话，不查询有限公司电话")

            # 创建浏览器实例
            self.web_page = self.create_browser_instance()

            # 按层级排序（先穿透浅层的）
            self.pending_partnerships.sort(key=lambda x: x['depth'])

            total_count = len(self.pending_partnerships)
            
            for i, partnership in enumerate(self.pending_partnerships):
                if not self.is_running:
                    break

                self.pause_event.wait()

                progress = (i / total_count) * 100
                self.update_progress(progress, f"正在处理: {partnership['name']} ({i + 1}/{total_count})")

                try:
                    self.process_partnership_resume(partnership, partnership['depth'])
                except Exception as e:
                    self.log(f"处理出错: {e}")
                    continue

                self.wait_with_random_delay(2, 3)

            if self.is_running:
                self.update_progress(100, "续爬完成")
                self.log("\n所有合伙企业穿透完成！")
                messagebox.showinfo("完成", "续爬任务已完成")
            else:
                self.update_progress(0, "续爬已停止")

        except Exception as e:
            self.log(f"爬取过程中出错: {e}")
            import traceback
            self.log(traceback.format_exc())
            messagebox.showerror("错误", f"爬取过程中出错: {e}")
        finally:
            if self.web_page:
                try:
                    self.web_page.quit()
                    self.web_page = None
                except:
                    pass

            self.root.after(0, self.reset_buttons)

    def process_partnership_resume(self, partnership_info, current_depth):
        """续爬时处理单个合伙企业穿透（广度优先），只查询个人股东的关联企业电话"""
        if self.max_depth > 0 and current_depth >= self.max_depth + partnership_info['depth']:
            return

        partnership_name = partnership_info['name']
        parent_hierarchy = partnership_info['hierarchy']

        if partnership_name in self.processed_for_penetration:
            self.log(f"  合伙企业 {partnership_name} 已穿透过，跳过")
            return

        self.processed_for_penetration.add(partnership_name)

        indent = "  " * (current_depth - partnership_info['depth'] + 1)
        self.log(f"\n{indent}穿透合伙企业: {partnership_name} (第{partnership_info['depth']}层)")

        company_id = self.search_and_enter_company(partnership_name)
        if not company_id:
            self.log(f"{indent}未找到公司: {partnership_name}")
            return

        # 进入公司详情页
        company_url = f'https://www.tianyancha.com/company/{company_id}'
        self.log(f"{indent}进入详情页: {company_url}")
        self.web_page.get(company_url)
        self.wait_with_random_delay(1, 2)
        
        if self.is_captcha_page():
            if not self.handle_captcha():
                self.log(f"{indent}验证码处理失败")
                return
        
        self.human_like_behavior(self.web_page)
        
        shareholders = self.get_shareholders_from_page()
        if not shareholders:
            self.log(f"{indent}未获取到股东数据")
            return

        self.log(f"{indent}获取到 {len(shareholders)} 个股东")

        person_shareholders = []
        partnership_shareholders = []

        for sh in shareholders:
            sh_type = sh.get('shareHolderType', 0)
            if sh_type == 1:
                person_shareholders.append(sh)
            elif sh_type == 3:
                partnership_shareholders.append(sh)
            # 有限公司不再处理

        self.log(f"{indent}分类: 个人 {len(person_shareholders)}个, 合伙企业 {len(partnership_shareholders)}个")

        # 1. 处理个人股东 - 获取关联企业电话（不穿透）
        for sh in person_shareholders:
            if not self.is_running:
                break
            self.pause_event.wait()

            person_name = sh.get('shareHolderName', '')
            percent = sh.get('percent', '')
            person_href = sh.get('href', '')
            new_hierarchy = f"{parent_hierarchy}->{person_name}"

            if person_name in self.processed_persons:
                self.log(f"{indent}  个人 {person_name} 已处理过，跳过")
                continue

            self.processed_persons.add(person_name)
            self.log(f"{indent}  查询个人股东: {person_name} ({percent})")

            person_results = self.search_person_get_phone(person_name, person_href, indent)
            for person_result in person_results:
                self.all_results.append({
                    '公司层级': new_hierarchy,
                    '类型': '个人股东',
                    '名称': person_name,
                    '职务': person_result.get('职务', ''),
                    '公司名称': person_result.get('公司名称', ''),
                    '持股比例': percent,
                    '联系方式': person_result.get('联系方式', '')
                })
                self.save_all_results_to_excel()

            self.wait_with_random_delay(0.3, 0.8)

        # 2. 处理合伙企业 - 只收集合伙企业信息用于穿透，不再查询电话
        partnership_list = []
        for sh in partnership_shareholders:
            if not self.is_running:
                break
            self.pause_event.wait()

            sub_p_name = sh.get('shareHolderName', '')
            percent = sh.get('percent', '')
            sub_p_href = sh.get('href', '')
            new_hierarchy = f"{parent_hierarchy}->{sub_p_name}"

            if sub_p_name in self.processed_for_penetration:
                self.log(f"{indent}  合伙企业 {sub_p_name} 已穿透处理过，跳过")
                continue

            self.log(f"{indent}  收集合伙企业股东: {sub_p_name} ({percent})")

            # 收集合伙企业信息，稍后穿透
            partnership_list.append({
                'name': sub_p_name,
                'url': sub_p_href,
                'hierarchy': new_hierarchy,
                'depth': current_depth + 1
            })
            self.wait_with_random_delay(0.3, 0.8)

        # 3. 对每个合伙企业，获取其个人股东数据（广度优先）
        all_sub_partnerships = []

        for p_info in partnership_list:
            if not self.is_running:
                break
            self.pause_event.wait()

            p_name = p_info['name']
            p_url = p_info['url']
            p_hierarchy = p_info['hierarchy']
            p_depth = p_info['depth']
            new_indent = "  " + indent

            self.log(f"{indent}获取合伙企业 [{p_name}] 的股东数据...")

            # 进入合伙企业详情页并获取股东
            p_shareholders = []
            if p_url:
                full_url = p_url if p_url.startswith('http') else f'https://www.tianyancha.com{p_url}'
                self.web_page.get(full_url)
                self.wait_with_random_delay(1, 2)
                
                if self.is_captcha_page():
                    if not self.handle_captcha():
                        self.log(f"{indent}验证码处理失败")
                        continue
                
                self.human_like_behavior(self.web_page)
                p_shareholders = self.get_shareholders_from_page()

            if not p_shareholders:
                self.log(f"{indent}合伙企业 {p_name} 没有股东数据")
                continue

            # 分类股东
            p_person = []
            p_partnership = []

            for sh in p_shareholders:
                sh_type = sh.get('shareHolderType', 0)
                if sh_type == 1:
                    p_person.append(sh)
                elif sh_type == 3:
                    p_partnership.append(sh)
                # 有限公司不再处理

            self.log(f"{indent}  分类: 个人 {len(p_person)}个, 合伙企业 {len(p_partnership)}个")

            # 处理合伙企业的个人股东
            for sh in p_person:
                if not self.is_running:
                    break
                self.pause_event.wait()

                person_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                person_href = sh.get('href', '')
                new_hierarchy = f"{p_hierarchy}->{person_name}"

                if person_name in self.processed_persons:
                    self.log(f"{new_indent}个人 {person_name} 已处理过，跳过")
                    continue

                self.processed_persons.add(person_name)
                self.log(f"{new_indent}查询个人股东: {person_name} ({percent})")
                person_results = self.search_person_get_phone(person_name, person_href, new_indent)

                for person_result in person_results:
                    self.all_results.append({
                        '公司层级': new_hierarchy,
                        '类型': '个人股东',
                        '名称': person_name,
                        '职务': person_result.get('职务', ''),
                        '公司名称': person_result.get('公司名称', ''),
                        '持股比例': percent,
                        '联系方式': person_result.get('联系方式', '')
                    })
                    self.save_all_results_to_excel()
                self.wait_with_random_delay(0.3, 0.8)

            # 处理合伙企业的合伙企业股东 - 只收集信息用于穿透，不再查询电话
            for sh in p_partnership:
                if not self.is_running:
                    break
                self.pause_event.wait()

                sub_p_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                sub_p_url = sh.get('href', '')
                new_hierarchy = f"{p_hierarchy}->{sub_p_name}"

                if sub_p_name in self.processed_for_penetration:
                    self.log(f"{new_indent}合伙企业 {sub_p_name} 已穿透处理过，跳过")
                    continue

                self.log(f"{new_indent}收集合伙企业股东: {sub_p_name} ({percent})")

                # 收集合伙企业股东信息，用于下一层穿透
                all_sub_partnerships.append({
                    'name': sub_p_name,
                    'url': sub_p_url,
                    'hierarchy': new_hierarchy,
                    'depth': p_depth + 1
                })
                self.wait_with_random_delay(0.3, 0.8)

            self.wait_with_random_delay(1, 2)

        # 4. 最后穿透所有合伙企业的合伙企业股东（递归）
        if all_sub_partnerships:
            self.log(f"{indent}准备递归穿透 {len(all_sub_partnerships)} 个子合伙企业（深度 {current_depth} -> {current_depth + 1}）")

        for sub_p_info in all_sub_partnerships:
            if not self.is_running:
                break
            self.pause_event.wait()

            self.process_partnership_resume(sub_p_info, sub_p_info['depth'])

        # 强制保存剩余结果
        self.save_all_results_to_excel(force_save=True)

    def reset_buttons(self):
        """重置按钮状态"""
        self.start_button.config(state=tk.NORMAL)
        self.pause_button.config(state=tk.DISABLED)
        self.continue_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.DISABLED)
        self.is_running = False

    def sanitize_filename(self, name):
        """清理文件名中的非法字符"""
        invalid_chars = '<>:"/\\|?*'
        for char in invalid_chars:
            name = name.replace(char, '_')
        return name.strip()

    def create_browser_instance(self):
        co = ChromiumOptions()

        chrome_path = self.get_chrome_path()
        co.headless(False)

        # 添加更多浏览器选项以提高稳定性
        co.auto_port(True)
        co.no_js(False)
        co.mute(True)
        co.set_argument('--start-maximized')

        # 设置随机用户代理
        user_agents = [
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/92.0.4515.107 Safari/537.36",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/119.0.0.0 Safari/537.36",
        ]
        co.set_user_agent(random.choice(user_agents))


        # 设置用户数据目录
        user_data_dir = os.path.join(get_default_base_dir(), "chrome_user_data")
        if not os.path.exists(user_data_dir):
            os.makedirs(user_data_dir)
        co = ChromiumOptions().set_user_data_path(user_data_dir)
        if chrome_path:
            co.set_browser_path(chrome_path)
        co.set_argument('--start-maximized')
        web_page = WebPage(chromium_options=co)
        return web_page

    def get_chrome_path(self):
        """获取Chrome浏览器路径"""
        if sys.platform == "darwin":
            possible_paths = [
                "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                "/Applications/Chromium.app/Contents/MacOS/Chromium",
                "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            ]
        else:
            possible_paths = [
                r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                r"D:\Program Files\Google\Chrome\Application\chrome.exe",
            ]

        for path in possible_paths:
            if os.path.exists(path):
                return path

        if sys.platform == "win32":
            try:
                import winreg
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                                     r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe")
                path = winreg.QueryValue(key, None)
                winreg.CloseKey(key)
                if os.path.exists(path):
                    return path
            except:
                pass

        return None

    def wait_with_random_delay(self, min_seconds=0.5, max_seconds=1.5):
        """随机延时"""
        delay = random.uniform(min_seconds, max_seconds)
        time.sleep(delay)
    
    def check_and_wait_after_processed(self):
        """检查并等待：每处理10个公司后等待15秒"""
        self.processed_count += 1
        
        # 每处理10个公司后等待15秒
        if self.processed_count % 10 == 0:
            self.log(f"已处理 {self.processed_count} 个公司，等15秒...")
            for i in range(15, 0, -5):
                if not self.is_running:
                    break
                self.log(f"  倒计时: {i} 秒")
                time.sleep(5)
            if self.is_running:
                self.log(f"等待完成，继续处理")

    def human_like_behavior(self, web_page):
        """模拟人类浏览行为"""
        try:
            # 减少滚动次数和延迟以提高速度
            scroll_actions = random.randint(1, 2)
            for _ in range(scroll_actions):
                web_page.run_js('window.scrollBy(0, %d)' % random.randint(50, 200))
                time.sleep(random.uniform(0.1, 0.3))
            
            # 添加鼠标移动模拟
            # 获取页面尺寸
            page_width = web_page.run_js('return document.body.scrollWidth')
            page_height = web_page.run_js('return document.body.scrollHeight')
            
            # 随机移动鼠标到几个位置
            mouse_moves = random.randint(1, 3)
            for _ in range(mouse_moves):
                # 随机生成坐标
                x = random.randint(0, max(page_width - 1, 0))
                y = random.randint(0, max(page_height - 1, 0))
            
                # 使用DrissionPage的actions移动鼠标
                web_page.actions.move_to((x, y))
                time.sleep(random.uniform(0.05, 0.2))
        except Exception as e:
            self.log(f"模拟人类行为时出错: {e}")

    def check_login_status(self):
        """检查登录状态，如果未登录则暂停并提示用户登录"""
        try:
            if not self.web_page:
                return False
            
            # 使用 bs4 解析页面 HTML
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(self.web_page.html, 'html.parser')
            
            # 方法1: 查找"登录/注册"按钮（未登录状态）
            login_btn = soup.find('span', class_='tyc-header-nav-login-btn')
            if login_btn and '登录/注册' in login_btn.get_text():
                self.log("检测到未登录状态，请先登录")
                return False
            
            # 方法2: 查找登录弹窗
            login_popup = soup.find('div', class_=lambda x: x and 'login-box' in str(x))
            if login_popup:
                self.log("检测到未登录状态（有登录弹窗）")
                return False
            
            # 方法3: 检查页面中是否包含登录提示
            page_text = soup.get_text().lower()
            if '请登录' in page_text or '立即登录' in page_text:
                self.log("检测到未登录状态（页面提示登录）")
                return False
            
            # 如果以上都没有，说明已登录
            self.log("检测到已登录状态")
            return True
            
        except Exception as e:
            self.log(f"检查登录状态时出错: {e}")
            return False

    def process_keyword_batch(self, keyword, depth=0, hierarchy=""):
        """批量模式：处理单个关键词（公司），先穿透所有合伙企业，再收集待查询股东

        Args:
            keyword: 公司名称
            depth: 穿透深度
            hierarchy: 当前公司层级路径
        """
        indent = "  " * depth
        self.log(f"{indent}处理关键词: {keyword} (深度: {depth})")

        # 检查是否已穿透处理过
        if keyword in self.processed_for_penetration:
            self.log(f"{indent}公司 {keyword} 已穿透处理过，跳过")
            return

        self.processed_for_penetration.add(keyword)

        # 检查并等待：每处理10个公司后等待15秒
        self.check_and_wait_after_processed()

        # 检查是否达到最大穿透深度（-1表示不限深度）
        if self.max_depth != -1 and depth > self.max_depth:
            self.log(f"{indent}已达到最大穿透深度 {self.max_depth}，停止穿透")
            return

        try:
            # 检查登录状态
            if not self.check_login_status():
                self.log(f"{indent}未登录，跳过当前关键词")
                return

            # 搜索公司并进入详情页
            company_id = self.search_and_enter_company(keyword)
            if not company_id:
                self.log(f"{indent}未找到公司: {keyword}")
                return

            # 通过bs4解析页面获取股东信息
            shareholders = self.get_shareholders_via_bs4(company_id, indent)
            if not shareholders:
                self.log(f"{indent}未获取到股东信息")
                return

            self.log(f"{indent}获取到 {len(shareholders)} 个股东")

            # 分类股东
            person_shareholders = []  # 个人股东
            company_shareholders = []  # 公司股东
            partnership_shareholders = []  # 合伙企业股东

            for sh in shareholders:
                sh_type = sh.get('shareHolderType', 0)
                sh_type_name = sh.get('shareHolderTypeOnPage', '')
                sh_name = sh.get('shareHolderName', '')
                
                # 优先使用 shareHolderType 字段进行分类
                if sh_type == 1:
                    person_shareholders.append(sh)
                elif sh_type == 3:
                    partnership_shareholders.append(sh)
                elif sh_type == 2:
                    company_shareholders.append(sh)
                else:
                    # 如果没有明确的类型，根据名称判断
                    if '自然人' in sh_type_name or '个人' in sh_type_name:
                        person_shareholders.append(sh)
                    elif '合伙企业' in sh_name or '合伙企业' in sh_type_name:
                        partnership_shareholders.append(sh)
                    else:
                        company_shareholders.append(sh)

            self.log(f"{indent}分类: 个人股东 {len(person_shareholders)}个, 公司股东 {len(company_shareholders)}个, 合伙企业 {len(partnership_shareholders)}个")

            # 注意：不再查询有限公司的电话，只查询个人股东的关联企业电话
            
            # 1. 先处理合伙企业 - 保存到待查询列表并递归穿透
            for sh in partnership_shareholders:
                if not self.is_running:
                    break
                self.pause_event.wait()
                
                partnership_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                new_hierarchy = f"{hierarchy}->{partnership_name}"
                self.log(f"{indent}保存待查询合伙企业股东: {partnership_name} ({percent})")
                
                # 保存合伙企业到待查询列表（标记为合伙企业）
                self.pending_queries.append({
                    'name': partnership_name,
                    'type': '合伙企业',
                    'percent': percent,
                    'hierarchy': new_hierarchy,
                    'href': sh.get('href', '')
                })
                
                # 递归处理合伙企业
                self.process_keyword_batch(partnership_name, depth + 1, new_hierarchy)
                self.wait_with_random_delay(2, 3)

            # 2. 将个人股东保存到待查询列表（只查个人，不查有限公司）
            for sh in person_shareholders:
                person_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                person_href = sh.get('href', '')
                new_hierarchy = f"{hierarchy}->{person_name}"
                self.pending_queries.append({
                    'name': person_name,
                    'type': '个人',
                    'percent': percent,
                    'hierarchy': new_hierarchy,
                    'href': person_href
                })
                self.log(f"{indent}保存待查询个人股东: {person_name} ({percent})")
            
            # 有限公司股东不再保存到待查询列表（不查询有限公司电话）

        except Exception as e:
            self.log(f"{indent}处理关键词 {keyword} 时出错: {e}")

    def process_keyword_subtree(self, keyword, depth=0, hierarchy=""):
        """子树模式：处理单个关键词（公司），逐个穿透并立即查询电话

        Args:
            keyword: 公司名称
            depth: 穿透深度
            hierarchy: 当前公司层级路径
        """
        indent = "  " * depth
        self.log(f"{indent}处理关键词: {keyword} (深度: {depth})")

        # 检查是否已穿透处理过
        if keyword in self.processed_for_penetration:
            self.log(f"{indent}公司 {keyword} 已穿透处理过，跳过")
            return

        self.processed_for_penetration.add(keyword)

        # 检查并等待：每处理10个公司后等待15秒
        self.check_and_wait_after_processed()

        # 检查是否达到最大穿透深度（-1表示不限深度）
        if self.max_depth != -1 and depth > self.max_depth:
            self.log(f"{indent}已达到最大穿透深度 {self.max_depth}，停止穿透")
            return

        try:
            # 检查登录状态
            if not self.check_login_status():
                self.log(f"{indent}未登录，跳过当前关键词")
                return

            # 搜索公司并进入详情页
            company_id = self.search_and_enter_company(keyword)
            if not company_id:
                self.log(f"{indent}未找到公司: {keyword}")
                return

            # 通过bs4解析页面获取股东信息
            shareholders = self.get_shareholders_via_bs4(company_id, indent)
            if not shareholders:
                self.log(f"{indent}未获取到股东信息")
                return

            self.log(f"{indent}获取到 {len(shareholders)} 个股东")

            # 分类股东
            person_shareholders = []  # 个人股东
            company_shareholders = []  # 公司股东
            partnership_shareholders = []  # 合伙企业股东

            for sh in shareholders:
                sh_type = sh.get('shareHolderType', 0)
                sh_type_name = sh.get('shareHolderTypeOnPage', '')
                sh_name = sh.get('shareHolderName', '')
                
                # 优先使用 shareHolderType 字段进行分类
                if sh_type == 1:
                    person_shareholders.append(sh)
                elif sh_type == 3:
                    partnership_shareholders.append(sh)
                elif sh_type == 2:
                    company_shareholders.append(sh)
                else:
                    # 如果没有明确的类型，根据名称判断
                    if '自然人' in sh_type_name or '个人' in sh_type_name:
                        person_shareholders.append(sh)
                    elif '合伙企业' in sh_name or '合伙企业' in sh_type_name:
                        partnership_shareholders.append(sh)
                    else:
                        company_shareholders.append(sh)

            self.log(f"{indent}分类: 个人股东 {len(person_shareholders)}个, 公司股东 {len(company_shareholders)}个, 合伙企业 {len(partnership_shareholders)}个")

            # ========== 子树模式处理顺序（广度优先）==========
            # 注意：只查询个人股东的关联企业电话，合伙企业和有限公司不再查询电话
            # 第一步：获取个人股东的相关公司电话（不穿透）
            # 第二步：收集合伙企业信息用于穿透（不查询电话）
            # 第三步：对每个合伙企业，获取其个人股东数据
            # 第四步：最后穿透所有合伙企业的合伙企业股东
            
            # 1. 处理个人股东 - 获取所有相关公司电话（不穿透）
            for sh in person_shareholders:
                if not self.is_running:
                    break
                self.pause_event.wait()
                
                person_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                person_href = sh.get('href', '')
                new_hierarchy = f"{hierarchy}->{person_name}"
                
                # 检查是否已处理过该个人
                if person_name in self.processed_persons:
                    self.log(f"{indent}个人 {person_name} 已处理过，跳过")
                    continue
                
                self.processed_persons.add(person_name)
                self.log(f"{indent}查询个人股东: {person_name} ({percent})")
                person_results = self.search_person_get_phone(person_name, person_href, indent)
                
                for person_result in person_results:
                    self.all_results.append({
                        '公司层级': new_hierarchy,
                        '类型': '个人股东',
                        '名称': person_name,
                        '职务': person_result.get('职务', ''),
                        '公司名称': person_result.get('公司名称', ''),
                        '持股比例': percent,
                        '联系方式': person_result.get('联系方式', '')
                    })
                    # 每条数据立即保存
                    self.save_all_results_to_excel(force_save=True)
                self.wait_with_random_delay(0.3, 0.8)
            
            # 3. 处理合伙企业 - 只收集合伙企业信息用于穿透，不再查询电话
            partnership_list = []  # 存储需要穿透的合伙企业
            for sh in partnership_shareholders:
                if not self.is_running:
                    break
                self.pause_event.wait()
                
                partnership_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                partnership_url = sh.get('href', '')
                new_hierarchy = f"{hierarchy}->{partnership_name}"
                
                # 检查是否已穿透过该合伙企业
                if partnership_name in self.processed_for_penetration:
                    self.log(f"{indent}合伙企业 {partnership_name} 已穿透处理过，跳过")
                    continue
                
                self.log(f"{indent}收集合伙企业股东: {partnership_name} ({percent})")
                
                # 收集合伙企业信息，稍后穿透（递归穿透时会添加到 processed_for_penetration）
                partnership_list.append({
                    'name': partnership_name,
                    'url': partnership_url,
                    'hierarchy': new_hierarchy
                })
                self.wait_with_random_delay(0.3, 0.8)
            
            # 2. 对每个合伙企业，获取其个人股东数据（广度优先）
            # 同时收集合伙企业的合伙企业股东，用于下一层穿透
            # 注意：不再查询有限公司的电话
            all_sub_partnerships = []  # 收集所有合伙企业的合伙企业股东
            
            for partnership_info in partnership_list:
                if not self.is_running:
                    break
                self.pause_event.wait()
                
                p_name = partnership_info['name']
                p_url = partnership_info['url']
                p_hierarchy = partnership_info['hierarchy']
                new_indent = "  " + indent
                
                self.log(f"{indent}获取合伙企业 [{p_name}] 的股东数据...")
                
                # 进入合伙企业详情页并获取股东
                p_shareholders = []
                if p_url:
                    # 从URL提取company_id
                    import re
                    match = re.search(r'/company/(\d+)', p_url)
                    if match:
                        company_id = match.group(1)
                        p_shareholders = self.get_shareholders_via_bs4(company_id, new_indent)
                    else:
                        # 如果无法提取ID，直接访问URL并解析
                        self.web_page.get(p_url)
                        self.wait_with_random_delay(1, 2)
                        p_shareholders = self.get_shareholders_from_page()
                
                if not p_shareholders:
                    self.log(f"{indent}合伙企业 {p_name} 没有股东数据")
                    continue
                
                # 分类股东
                p_person = []
                p_company = []
                p_partnership = []
                
                for sh in p_shareholders:
                    sh_type = sh.get('shareHolderType', 0)
                    sh_type_name = sh.get('shareHolderTypeOnPage', '')
                    sh_name = sh.get('shareHolderName', '')
                    
                    if sh_type == 1:
                        p_person.append(sh)
                    elif sh_type == 3:
                        p_partnership.append(sh)
                    elif sh_type == 2:
                        p_company.append(sh)
                    else:
                        if '自然人' in sh_type_name or '个人' in sh_type_name:
                            p_person.append(sh)
                        elif '合伙企业' in sh_name or '合伙企业' in sh_type_name:
                            p_partnership.append(sh)
                        else:
                            p_company.append(sh)
                
                self.log(f"{indent}  分类: 个人 {len(p_person)}个, 公司 {len(p_company)}个, 合伙企业 {len(p_partnership)}个")
                
                # 不再处理合伙企业的有限公司股东（不查询有限公司电话）
                
                # 处理合伙企业的个人股东
                for sh in p_person:
                    if not self.is_running:
                        break
                    self.pause_event.wait()
                    
                    person_name = sh.get('shareHolderName', '')
                    percent = sh.get('percent', '')
                    person_href = sh.get('href', '')
                    new_hierarchy = f"{p_hierarchy}->{person_name}"
                    
                    # 检查是否已处理过该个人
                    if person_name in self.processed_persons:
                        self.log(f"{new_indent}个人 {person_name} 已处理过，跳过")
                        continue
                    
                    self.processed_persons.add(person_name)
                    self.log(f"{new_indent}查询个人股东: {person_name} ({percent})")
                    person_results = self.search_person_get_phone(person_name, person_href, new_indent)
                    
                    for person_result in person_results:
                        self.all_results.append({
                            '公司层级': new_hierarchy,
                            '类型': '个人股东',
                            '名称': person_name,
                            '职务': person_result.get('职务', ''),
                            '公司名称': person_result.get('公司名称', ''),
                            '持股比例': percent,
                            '联系方式': person_result.get('联系方式', '')
                        })
                        # 每条数据立即保存
                        self.save_all_results_to_excel(force_save=True)
                    self.wait_with_random_delay(0.3, 0.8)
                
                # 处理合伙企业的合伙企业股东 - 只收集信息用于穿透，不再查询电话
                for sh in p_partnership:
                    if not self.is_running:
                        break
                    self.pause_event.wait()
                    
                    sub_p_name = sh.get('shareHolderName', '')
                    percent = sh.get('percent', '')
                    sub_p_url = sh.get('href', '')
                    new_hierarchy = f"{p_hierarchy}->{sub_p_name}"
                    
                    # 检查是否已穿透过该合伙企业
                    if sub_p_name in self.processed_for_penetration:
                        self.log(f"{new_indent}合伙企业 {sub_p_name} 已穿透处理过，跳过")
                        continue
                    
                    self.log(f"{new_indent}收集合伙企业股东: {sub_p_name} ({percent})")
                    
                    # 收集合伙企业股东信息，用于下一层穿透
                    all_sub_partnerships.append({
                        'name': sub_p_name,
                        'url': sub_p_url,
                        'hierarchy': new_hierarchy
                    })
                    self.wait_with_random_delay(0.3, 0.8)
                
                self.wait_with_random_delay(1, 2)
            
            # 3. 最后穿透所有合伙企业的合伙企业股东（递归）
            if all_sub_partnerships:
                self.log(f"{indent}准备递归穿透 {len(all_sub_partnerships)} 个子合伙企业（深度 {depth} -> {depth + 1}）")
            for sub_p_info in all_sub_partnerships:
                if not self.is_running:
                    break
                self.pause_event.wait()
                
                sub_p_name = sub_p_info['name']
                sub_p_hierarchy = sub_p_info['hierarchy']
                
                self.log(f"{indent}开始递归穿透: {sub_p_name}")
                # 递归穿透（进入下一层）
                self.process_keyword_subtree(sub_p_name, depth + 1, sub_p_hierarchy)
                self.log(f"{indent}完成递归穿透: {sub_p_name}")
                self.wait_with_random_delay(2, 3)

        except Exception as e:
            self.log(f"{indent}处理关键词 {keyword} 时出错: {e}")

    def search_and_enter_company(self, keyword):
        """搜索公司并进入详情页，返回公司ID"""
        try:
            url = f'https://www.tianyancha.com/nsearch?key={quote(keyword)}'
            self.web_page.get(url)
            # 提高搜索后的等待时长
            self.wait_with_random_delay(1, 2)
            
            # 模拟人类浏览行为
            self.human_like_behavior(self.web_page)
            self.wait_with_random_delay(0.5, 1)

            # 检查验证码
            if self.is_captcha_page():
                if not self.handle_captcha():
                    self.log(f"验证码处理失败，跳过: {keyword}")
                    return None

            # 获取第一个公司的链接
            company_links = self.web_page.eles('css:div.index_search-box__7YVh6 a.index_alink__zcia5')
            if not company_links:
                company_links = self.web_page.eles('css:a[href*="/company/"]')

            if company_links:
                first_link = company_links[0]
                company_url = first_link.attr('href')
                if company_url and company_url.startswith('/'):
                    company_url = 'https://www.tianyancha.com' + company_url
                
                # 提取公司ID
                match = re.search(r'/company/(\d+)', company_url)
                if match:
                    company_id = match.group(1)
                    return company_id

            return None
        except Exception as e:
            self.log(f"搜索公司时出错: {e}")
            return None

    def enter_company_page_and_parse(self, company_id):
        """进入公司详情页并解析股东信息"""
        try:
            company_url = f'https://www.tianyancha.com/company/{company_id}'
            
            # 进入详情页
            self.web_page.get(company_url)
            # 提高进入详情页后的等待时长
            self.wait_with_random_delay(1, 2)
            
            # 模拟人类浏览行为
            self.human_like_behavior(self.web_page)
            self.wait_with_random_delay(0.5, 1)
            
            # 检查登录状态
            if not self.check_login_status():
                self.log("未登录，无法继续")
                return []
            
            # 检查验证码
            if self.is_captcha_page():
                if not self.handle_captcha():
                    self.log("验证码处理失败")
                    return []
            
            # 从页面解析股东信息
            return self.get_shareholders_from_page()
            
        except Exception as e:
            self.log(f"进入公司页面解析时出错: {e}")
            return []

    def get_shareholders_from_page(self):
        """使用bs4从页面解析股东信息，支持分页"""
        try:
            all_shareholders = []
            current_page = 1
            max_pages = 10  # 防止无限循环，最多处理10页

            while current_page <= max_pages and self.is_running:
                self.log(f"正在获取第 {current_page} 页股东信息...")
                page_shareholders = self._parse_single_page_shareholders()

                if not page_shareholders:
                    self.log(f"第 {current_page} 页没有股东数据")
                    if current_page == 1:
                        self.log("第一页就没有数据，可能表格未加载")
                    break

                all_shareholders.extend(page_shareholders)
                self.log(f"第 {current_page} 页获取到 {len(page_shareholders)} 个股东")

                # 检查是否有下一页
                if not self._has_shareholder_next_page():
                    self.log("没有更多页面了")
                    break

                # 点击下一页
                self.log("点击下一页...")
                if not self._click_shareholder_next_page():
                    self.log("点击下一页失败")
                    break


                # 模拟人类浏览行为
                # self.human_like_behavior(self.web_page)
                # 提高翻页后的等待时长
                self.wait_with_random_delay(2, 3)
                current_page += 1

            self.log(f"从所有页面共解析到股东数据: {len(all_shareholders)} 条")
            return all_shareholders

        except Exception as e:
            self.log(f"从页面解析股东信息时出错: {e}")
            import traceback
            self.log(traceback.format_exc())
            return []

    def _parse_single_page_shareholders(self):
        """解析当前页面的股东信息"""
        try:
            shareholders = []
            soup = BeautifulSoup(self.web_page.html, 'html.parser')

            # 首先尝试查找股东信息表格
            shareholder_table = None
            is_partner_table = False

            # 方法1: 通过表格class定位股东信息表格
            tables = soup.find_all('table', class_='table-wrap expand-table-wrap')

            for table in tables:
                thead = table.find('thead', class_='table-thead')
                if thead:
                    thead_text = thead.get_text()
                    if '股东名称' in thead_text:
                        shareholder_table = table
                        is_partner_table = False
                        break
                    elif '合伙人名称' in thead_text:
                        shareholder_table = table
                        is_partner_table = True
                        break

            # 方法2: 如果方法1找不到，通过thead中的"股东名称"或"合伙人名称"定位
            if not shareholder_table:
                theads = soup.find_all('thead', class_='table-thead')
                for thead in theads:
                    thead_text = thead.get_text()
                    if '股东名称' in thead_text:
                        shareholder_table = thead.find_parent('table')
                        is_partner_table = False
                        break
                    elif '合伙人名称' in thead_text:
                        shareholder_table = thead.find_parent('table')
                        is_partner_table = True
                        break

            # 方法3: 直接搜索包含"股东名称"或"合伙人名称"的表格
            if not shareholder_table:
                tables = soup.find_all('table')
                for table in tables:
                    table_text = table.get_text()
                    if '股东名称' in table_text:
                        shareholder_table = table
                        is_partner_table = False
                        break
                    elif '合伙人名称' in table_text:
                        shareholder_table = table
                        is_partner_table = True
                        break

            if not shareholder_table:
                return []

            # 从表格中获取tbody
            tbody = shareholder_table.find('tbody')
            if not tbody:
                return []

            # 遍历所有行
            rows = tbody.find_all('tr')

            for row in rows:
                try:
                    # 获取股东/合伙人链接
                    link = row.find('a', class_='link-click')
                    if not link:
                        continue

                    shareholder_name = link.get_text(strip=True)
                    href = link.get('href', '')

                    # 判断股东类型
                    if '/human/' in href:
                        # 个人股东
                        shareholder_type = 1  # 自然人
                        shareholder_id = href.split('/human/')[-1].split('-')[0] if '/human/' in href else None
                    elif '/company/' in href:
                        # 公司或合伙企业
                        if '合伙企业' in shareholder_name:
                            shareholder_type = 3  # 合伙企业
                        else:
                            shareholder_type = 2  # 公司
                        shareholder_id = href.split('/company/')[-1] if '/company/' in href else None
                    else:
                        # 根据名称判断
                        if '合伙企业' in shareholder_name:
                            shareholder_type = 3
                        else:
                            shareholder_type = 2  # 默认公司
                        shareholder_id = None

                    # 获取持股比例/出资比例
                    percent = ''
                    percent_value = 0.0

                    # 查找所有单元格
                    tds = row.find_all('td')
                    for td in tds:
                        # 查找包含百分比的span
                        percent_span = td.find('span', class_='index_nowrap__J_Stc')
                        if percent_span:
                            text = percent_span.get_text(strip=True)
                            if '%' in text:
                                percent = text
                                try:
                                    percent_value = float(text.replace('%', '').strip())
                                except:
                                    percent_value = 0.0
                                break

                    # 根据股东类型处理
                    if shareholder_type == 1:
                        # 个人股东：只有比例>=0%才添加
                        if percent_value >= 0:
                            shareholder = {
                                'shareHolderName': shareholder_name,
                                'percent': percent,
                                'shareHolderType': shareholder_type,
                                'shareHolderId': shareholder_id,
                                'href': href
                            }
                            shareholders.append(shareholder)
                    elif shareholder_type == 2:
                        # 公司股东：添加用于获取电话
                        shareholder = {
                            'shareHolderName': shareholder_name,
                            'percent': percent,
                            'shareHolderType': shareholder_type,
                            'shareHolderId': shareholder_id,
                            'href': href
                        }
                        shareholders.append(shareholder)
                    elif shareholder_type == 3:
                        # 合伙企业：添加并递归穿透
                        shareholder = {
                            'shareHolderName': shareholder_name,
                            'percent': percent,
                            'shareHolderType': shareholder_type,
                            'shareHolderId': shareholder_id,
                            'href': href
                        }
                        shareholders.append(shareholder)

                except Exception as e:
                    continue

            return shareholders

        except Exception as e:
            self.log(f"解析单页股东信息时出错: {e}")
            return []

    def _has_shareholder_next_page(self):
        """检查股东信息表格是否有下一页"""
        try:
            soup = BeautifulSoup(self.web_page.html, 'html.parser')

            # 查找股东信息表格所在的区域
            # 注意：table-footer和table是兄弟关系，不是父子关系！
            # 需要直接在整个soup中查找table-footer，而不是从table去找parent

            # 方法：直接在整个soup中查找table-footer
            shareholder_section = soup.find('div', class_='table-footer')

            if not shareholder_section:
                return False

            # 检查是否有下一页按钮（tic-laydate-next-m 图标）
            next_icons = shareholder_section.find_all('i', class_=lambda x: x and 'tic-laydate-next-m' in x)

            if not next_icons:
                return False

            # 检查下一页按钮是否可点击（没有disabled类）
            for icon in next_icons:
                parent_div = icon.find_parent('div')
                if parent_div:
                    # 如果没有disabled类，说明可以点击
                    if 'disabled' not in str(parent_div.get('class', '')):
                        return True

            return False

        except Exception as e:
            self.log(f"检查下一页时出错: {e}")
            return False

    def _click_shareholder_next_page(self):
        """点击股东信息表格的下一页"""
        try:
            # 方法1: 通过 DrissionPage 定位下一页按钮
            next_button = self.web_page.ele('xpath://i[contains(@class, "tic-laydate-next-m")]', timeout=2)
            if next_button:
                # 检查父级div是否可点击
                parent_div = next_button.parent()
                if parent_div and 'disabled' not in str(parent_div.attr('class') or ''):
                    next_button.click()
                    return True

            # 方法2: 如果上述方法失败，尝试通过页码点击
            soup = BeautifulSoup(self.web_page.html, 'html.parser')
            page_divs = soup.find_all('div', class_='num')

            # 查找当前页
            current_page = None
            for div in page_divs:
                if 'active' in str(div.get('class', '')):
                    current_page = div.get_text(strip=True)
                    break

            if current_page:
                # 查找下一页
                for div in page_divs:
                    text = div.get_text(strip=True)
                    if text.isdigit() and int(text) == int(current_page) + 1:
                        # 点击下一页
                        next_page_xpath = f'//div[contains(@class, "num") and text()="{text}"]'
                        next_page_btn = self.web_page.ele(next_page_xpath, timeout=2)
                        if next_page_btn:
                            next_page_btn.click()
                            return True

            return False

        except Exception as e:
            self.log(f"点击下一页时出错: {e}")
            return False

    def get_shareholders_via_bs4(self, company_id, indent=""):
        """通过bs4解析页面获取股东信息"""
        try:
            shareholders = self.enter_company_page_and_parse(company_id)
            return shareholders
        except Exception as e:
            self.log(f"{indent}解析获取股东信息时出错: {e}")
            return []

    def search_person_get_phone(self, person_name, person_href=None, indent=""):
        """获取个人电话，进入个人页面获取所有担任法人的公司和担任股东且比例>30%的公司电话
        
        Returns:
            list: 返回列表，每个元素是 {'职务': str, '公司名称': str, '联系方式': str}
        """
        result_list = []
        try:
            # 如果有个人页面链接，先进入个人页面获取相关公司
            if person_href:
                self.log(f"{indent}  进入个人页面获取相关公司: {person_name}")
                self.web_page.get(person_href)
                self.wait_with_random_delay(1, 2)
                
                if self.is_captcha_page():
                    if not self.handle_captcha():
                        return result_list
                
                # 获取所有相关公司（担任法人的所有公司 + 担任股东且比例>30%的公司）
                all_companies = self.get_all_companies_from_person_page(person_name, indent)
                
                if not all_companies:
                    self.log(f"{indent}  未找到个人 {person_name} 的相关公司信息")
                    return result_list
                
                self.log(f"{indent}  个人 {person_name} 共有 {len(all_companies)} 个相关公司")
                
                # 收集所有电话
                for company_info in all_companies:
                    company_name = company_info['name']
                    company_type = company_info['type']  # 担任法人 / 担任股东
                    percent = company_info.get('percent', '')
                    
                    self.log(f"{indent}  查询{company_type}: {company_name} ({percent})")
                    phone = self.get_company_phone(company_name, indent)
                    
                    if phone:
                        result_list.append({
                            '职务': company_type,
                            '公司名称': company_name,
                            '联系方式': phone
                        })
                    self.wait_with_random_delay(0.3, 0.8)
            else:
                # 如果没有href，按原逻辑直接搜索个人
                self.log(f"{indent}  搜索个人姓名: {person_name}")
                url = f'https://www.tianyancha.com/nsearch?key={quote(person_name)}'
                self.web_page.get(url)
                self.wait_with_random_delay(0.5, 1)
                
                if self.is_captcha_page():
                    if not self.handle_captcha():
                        return result_list
                
                phone = self.extract_phone_from_search_page()
                if phone:
                    self.log(f"{indent}  从搜索页获取到电话: {phone}")
                    result_list.append({
                        '职务': '未知',
                        '公司名称': '',
                        '联系方式': phone
                    })
                else:
                    self.log(f"{indent}  未从搜索页获取到电话")
            
        except Exception as e:
            self.log(f"{indent}  搜索个人时出错: {e}")
            import traceback
            self.log(traceback.format_exc())
        
        return result_list

    def get_all_companies_from_person_page(self, person_name, indent=""):
        """从个人页面获取所有相关公司（担任法人的所有公司 + 担任股东且比例>30%的公司）
        
        Returns:
            list: 公司列表，每个元素是 {'name': str, 'type': str, 'percent': str, 'href': str}
        """
        all_companies = []
        
        try:
            # 1. 获取所有担任法定代表人的公司（需翻页）
            legal_rep_companies = self._get_legal_rep_companies_with_pagination(person_name, indent)
            all_companies.extend(legal_rep_companies)
            self.log(f"{indent}  担任法定代表人的公司共 {len(legal_rep_companies)} 个")
            
            # 2. 获取担任股东且投资比例>30%的公司（需翻页）
            shareholder_companies = self._get_shareholder_companies_with_pagination(person_name, indent)
            all_companies.extend(shareholder_companies)
            self.log(f"{indent}  担任股东且比例>30%的公司共 {len(shareholder_companies)} 个")
            
        except Exception as e:
            self.log(f"{indent}  获取个人相关公司时出错: {e}")
            import traceback
            self.log(traceback.format_exc())
        
        return all_companies

    def _get_legal_rep_companies_with_pagination(self, person_name, indent=""):
        """获取所有担任法定代表人的公司（支持翻页）"""
        all_companies = []
        current_page = 1
        max_pages = 20  # 防止无限循环
        
        try:
            while current_page <= max_pages:
                self.log(f"{indent}  正在获取担任法定代表人第 {current_page} 页...")
                self.wait_with_random_delay(0.5, 1)
                
                soup = BeautifulSoup(self.web_page.html, 'html.parser')
                
                # 查找"担任法定代表人"表格
                legal_rep_table = self._find_table_by_header(soup, '担任法定代表人')
                
                if not legal_rep_table:
                    self.log(f"{indent}  未找到担任法定代表人表格")
                    break
                
                # 解析当前页的公司
                companies = self._parse_legal_rep_table(legal_rep_table, indent)
                all_companies.extend(companies)
                self.log(f"{indent}  第 {current_page} 页获取到 {len(companies)} 个担任法定代表人的公司")
                
                # 检查是否有下一页
                if not self._has_person_page_next_page(soup, '担任法定代表人'):
                    self.log(f"{indent}  担任法定代表人没有更多页面了")
                    break
                
                # 点击下一页
                self.log(f"{indent}  点击担任法定代表人下一页...")
                if not self._click_person_page_next_page():
                    self.log(f"{indent}  点击下一页失败")
                    break
                
                self.wait_with_random_delay(1, 2)
                current_page += 1
                
        except Exception as e:
            self.log(f"{indent}  获取担任法定代表人公司时出错: {e}")
        
        return all_companies

    def _get_shareholder_companies_with_pagination(self, person_name, indent=""):
        """获取担任股东且投资比例>30%的公司（支持翻页）"""
        all_companies = []
        current_page = 1
        max_pages = 20  # 防止无限循环
        
        try:
            while current_page <= max_pages:
                self.log(f"{indent}  正在获取担任股东第 {current_page} 页...")
                self.wait_with_random_delay(0.5, 1)
                
                soup = BeautifulSoup(self.web_page.html, 'html.parser')
                
                # 查找"担任股东"表格
                shareholder_table = self._find_table_by_header(soup, '担任股东')
                
                if not shareholder_table:
                    self.log(f"{indent}  未找到担任股东表格")
                    break
                
                # 解析当前页的公司（只取比例>30%的）
                companies = self._parse_shareholder_table(shareholder_table, indent)
                all_companies.extend(companies)
                self.log(f"{indent}  第 {current_page} 页获取到 {len(companies)} 个担任股东且比例>30%的公司")
                
                # 检查是否有下一页
                if not self._has_person_page_next_page(soup, '担任股东'):
                    self.log(f"{indent}  担任股东没有更多页面了")
                    break
                
                # 点击下一页
                self.log(f"{indent}  点击担任股东下一页...")
                if not self._click_person_page_next_page():
                    self.log(f"{indent}  点击下一页失败")
                    break
                
                self.wait_with_random_delay(1, 2)
                current_page += 1
                
        except Exception as e:
            self.log(f"{indent}  获取担任股东公司时出错: {e}")
        
        return all_companies

    def _find_table_by_header(self, soup, header_text):
        """通过表头文本查找对应的表格"""
        try:
            # 通过查找包含指定文本的h3标签来定位表格
            headers = soup.find_all('h3', class_='dimHeader_main-title-txt__GPoaZ')
            for header in headers:
                if header.get_text(strip=True) == header_text:
                    # 向上找到父级容器
                    dim_section = header.find_parent('div', class_='dim-section')
                    if dim_section:
                        # 查找其中的table
                        table = dim_section.find('table', class_='table-wrap')
                        if table:
                            return table
                    break
            return None
        except Exception as e:
            self.log(f"查找表格时出错: {e}")
            return None

    def _parse_legal_rep_table(self, table, indent=""):
        """解析担任法定代表人表格，返回公司列表"""
        companies = []
        try:
            tbody = table.find('tbody')
            if not tbody:
                return companies
            
            rows = tbody.find_all('tr')
            for row in rows:
                try:
                    # 获取公司链接
                    company_link = row.find('a', class_='link-click')
                    if not company_link:
                        continue
                    
                    company_name = company_link.get_text(strip=True)
                    company_href = company_link.get('href', '')
                    
                    # 获取持股比例
                    percent = self._extract_percent_from_row(row)
                    
                    companies.append({
                        'name': company_name,
                        'type': '担任法人',
                        'percent': percent,
                        'href': company_href
                    })
                except Exception as e:
                    continue
                    
        except Exception as e:
            self.log(f"{indent}  解析担任法定代表人表格时出错: {e}")
        
        return companies

    def _parse_shareholder_table(self, table, indent=""):
        """解析担任股东表格，返回投资比例>30%的公司列表"""
        companies = []
        try:
            tbody = table.find('tbody')
            if not tbody:
                return companies
            
            rows = tbody.find_all('tr')
            for row in rows:
                try:
                    # 获取公司链接
                    company_link = row.find('a', class_='link-click')
                    if not company_link:
                        continue
                    
                    company_name = company_link.get_text(strip=True)
                    company_href = company_link.get('href', '')
                    
                    # 获取投资比例
                    percent_str = self._extract_percent_from_row(row)
                    percent_value = 0.0
                    
                    if percent_str:
                        try:
                            percent_value = float(percent_str.replace('%', '').strip())
                        except:
                            percent_value = 0.0
                    
                    # 只保留比例>30%的公司
                    if percent_value > 30:
                        companies.append({
                            'name': company_name,
                            'type': '担任股东',
                            'percent': percent_str,
                            'href': company_href
                        })
                        
                except Exception as e:
                    continue
                    
        except Exception as e:
            self.log(f"{indent}  解析担任股东表格时出错: {e}")
        
        return companies

    def _extract_percent_from_row(self, row):
        """从表格行中提取比例"""
        try:
            tds = row.find_all('td')
            for td in tds:
                text = td.get_text(strip=True)
                if '%' in text:
                    # 提取百分比数字
                    import re
                    match = re.search(r'([\d.]+)%', text)
                    if match:
                        return match.group(1) + '%'
            return ''
        except:
            return ''

    def _has_person_page_next_page(self, soup, section_name=""):
        """检查个人页面是否有下一页"""
        try:
            # 查找分页区域
            pagination = soup.find('div', class_='table-footer')
            if not pagination:
                return False
            
            # 查找下一页按钮
            next_icon = pagination.find('i', class_=lambda x: x and 'tic-laydate-next-m' in str(x))
            if not next_icon:
                return False
            
            # 检查是否可点击（没有disabled）
            parent_div = next_icon.find_parent('div', class_='num')
            if parent_div and 'disabled' in str(parent_div.get('class', '')):
                return False
            
            return True
            
        except Exception as e:
            return False

    def _click_person_page_next_page(self):
        """点击个人页面的下一页按钮"""
        try:
            # 查找下一页按钮
            next_button = self.web_page.ele('xpath://i[contains(@class, "tic-laydate-next-m")]', timeout=2)
            if next_button:
                # 检查是否可点击
                parent_div = next_button.parent()
                if parent_div and 'disabled' not in str(parent_div.attr('class') or ''):
                    next_button.click()
                    return True
            return False
        except Exception as e:
            self.log(f"点击下一页时出错: {e}")
            return False

    def get_company_phone(self, company_name, indent="", company_url=None):
        """获取公司电话（直接打开详情页或搜索）"""
        try:
            # 如果提供了公司URL，直接打开详情页（不搜索）
            if company_url:
                # 确保URL是完整的
                if not company_url.startswith('http'):
                    company_url = f'https://www.tianyancha.com{company_url}'
                self.log(f"{indent}  打开详情页: {company_name}")
                self.web_page.get(company_url)
            else:
                # 没有提供URL，需要搜索
                self.log(f"{indent}  搜索公司: {company_name}")
                url = f'https://www.tianyancha.com/nsearch?key={quote(company_name)}'
                self.web_page.get(url)
            
            self.wait_with_random_delay(0.5, 1)
            self.human_like_behavior(self.web_page)

            if self.is_captcha_page():
                if not self.handle_captcha():
                    return ""

            # 提取电话
            if company_url:
                phone = self.extract_phone_from_company_detail_page()
            else:
                phone = self.extract_phone_from_search_page()
            
            if phone:
                self.log(f"{indent}  获取到电话: {phone}")
            else:
                self.log(f"{indent}  未获取到电话")
            
            return phone if phone else ""

        except Exception as e:
            self.log(f"{indent}  获取公司电话时出错: {e}")
            return ""

    def extract_phone_from_company_detail_page(self):
        """从公司详情页提取电话号码"""
        try:
            soup = BeautifulSoup(self.web_page.html, 'html.parser')
            
            # 方法1: 查找包含电话的特定class元素
            # 天眼查详情页通常在特定位置显示电话
            phone_elements = soup.find_all(['span', 'div', 'td'], 
            class_=lambda x: x and any(keyword in str(x).lower() for keyword in ['phone', 'tel', 'contact', 'link']))
            
            for elem in phone_elements:
                phone_text = elem.get_text(strip=True)
                if self.is_valid_phone(phone_text):
                    return phone_text
            
            # 方法2: 查找电话图标附近的文本
            # 天眼查常用电话图标
            phone_icons = soup.find_all(['svg', 'i'], 
                                       class_=lambda x: x and any(
                                           keyword in str(x).lower() 
                                           for keyword in ['phone', 'tel', 'mobile']
                                       ))
            
            for icon in phone_icons:
                # 查找父元素或兄弟元素中的电话号码
                parent = icon.find_parent(['div', 'span', 'td'])
                if parent:
                    # 在父元素中查找电话号码
                    text = parent.get_text()
                    phone_numbers = re.findall(r'1[3-9]\d{9}', text)
                    if phone_numbers:
                        return phone_numbers[0]
            
            # 方法3: 查找"电话"或"联系方式"标签后的内容
            labels = soup.find_all(string=re.compile(r'(电话|联系方式|联系电话|手机)'))
            for label in labels:
                # 查找标签的下一个兄弟元素或父元素的下一个元素
                next_elem = label.find_next(['span', 'div', 'td'])
                if next_elem:
                    phone_text = next_elem.get_text(strip=True)
                    if self.is_valid_phone(phone_text):
                        return phone_text
            
            # 方法4: 在整个页面中查找电话号码
            all_text = self.web_page.html
            phone_numbers = re.findall(r'1[3-9]\d{9}', all_text)
            if phone_numbers:
                # 过滤掉明显不是电话号码的数字
                valid_phones = [p for p in phone_numbers if self.is_valid_phone(p)]
                if valid_phones:
                    return valid_phones[0]
            
            return None
            
        except Exception as e:
            self.log(f"从详情页提取电话时出错: {e}")
            return None

    def extract_phone_from_search_page(self):
        """从搜索页面提取第一个公司的电话"""
        try:
            soup = BeautifulSoup(self.web_page.html, 'html.parser')
            
            # 查找搜索结果中的电话
            # 方法1: 查找包含电话的元素
            phone_elements = soup.find_all('span', class_=lambda x: x and 'tel' in x.lower())
            for elem in phone_elements:
                phone_text = elem.get_text(strip=True)
                if self.is_valid_phone(phone_text):
                    return phone_text
            
            # 方法2: 使用正则表达式查找电话号码
            text = soup.get_text()
            phone_pattern = r'(?:电话|联系方式)[：:]\s*([\d\-]+)'
            match = re.search(phone_pattern, text)
            if match:
                return match.group(1)
            
            # 方法3: 查找电话图标旁边的数字
            phone_icons = soup.find_all('svg', class_=lambda x: x and 'phone' in x.lower())
            for icon in phone_icons:
                parent = icon.parent
                if parent:
                    phone_text = parent.get_text(strip=True)
                    if self.is_valid_phone(phone_text):
                        return phone_text
            
            # 方法4: 直接在页面中查找电话号码格式
            all_text = self.web_page.html
            phone_numbers = re.findall(r'1[3-9]\d{9}', all_text)
            if phone_numbers:
                return phone_numbers[0]
            
            return None
            
        except Exception as e:
            self.log(f"提取电话时出错: {e}")
            return None

    def is_valid_phone(self, phone_text):
        """验证是否为有效电话号码"""
        # 清理文本
        phone_text = re.sub(r'[^\d\-]', '', phone_text)
        # 检查是否为手机号或座机号
        if re.match(r'1[3-9]\d{9}$', phone_text):
            return True
        if re.match(r'\d{3,4}[-]?\d{7,8}$', phone_text):
            return True
        return False

    def is_captcha_page(self):
        """检查当前页面是否为验证码页面"""
        try:
            captcha_indicators = [
                'xpath://button[contains(text(), "点击按钮开始验证")]',
                'xpath://div[contains(@class, "geetest_btn")]',
                'xpath://div[contains(@class, "geetest_radar")]'
            ]

            for indicator in captcha_indicators:
                if self.web_page.ele(indicator, timeout=1):
                    return True

            page_text = self.web_page.html.lower() if self.web_page.html else ""
            captcha_keywords = ["点击按钮开始验证", "geetest_btn"]

            for keyword in captcha_keywords:
                if keyword in page_text:
                    return True

            return False
        except Exception as e:
            self.log(f"检查验证码页面出错: {e}")
            return False

    def handle_captcha(self):
        """处理验证码"""
        max_retries = 2
        for attempt in range(max_retries):
            self.log(f"尝试自动处理验证码 (第{attempt + 1}次)")

            if self.solve_captcha_auto():
                self.wait_with_random_delay(1, 2)
                if not self.is_captcha_page():
                    self.log("验证码处理成功")
                    return True

            self.wait_with_random_delay(0.5, 1)

        self.log("自动处理验证码失败，切换到手动模式")
        return self.solve_captcha_manual()

    def solve_captcha_manual(self):
        """手动处理验证码"""
        self.log("检测到验证码，请手动处理...")
        self.pause_crawling()
        return True

    def solve_captcha_auto(self):
        """自动处理验证码"""
        try:
            self.log("开始自动处理验证码...")

            if not self.click_captcha_button():
                self.log("未找到验证码触发按钮")

            self.wait_with_random_delay(1, 1.5)

            captcha_element = self.get_captcha_image_element()
            if not captcha_element:
                self.log("未找到验证码区域")
                return False

            try:
                captcha_screenshot = captcha_element.get_screenshot(as_bytes=True)
            except Exception as e:
                self.log(f"截图失败: {e}")
                try:
                    captcha_screenshot = self.web_page.screenshot(as_bytes=True)
                except:
                    return False

            captcha_result = self.call_captcha_api(captcha_screenshot)

            if captcha_result and 'points' in captcha_result:
                self.log(f"验证码识别成功，识别点: {captcha_result['points']}")
                return self.execute_captcha_clicks(captcha_element, captcha_result['points'])
            else:
                self.log("验证码识别失败")
                return False

        except Exception as e:
            self.log(f"自动处理验证码时出错: {e}")
            return False

    def click_captcha_button(self):
        """点击验证码触发按钮"""
        try:
            captcha_buttons = [
                'xpath://button[contains(text(), "点击按钮开始验证")]',
                'xpath://div[contains(@class, "geetest_btn")]',
            ]

            for button_selector in captcha_buttons:
                try:
                    button = self.web_page.ele(button_selector, timeout=2)
                    if button:
                        button.click(1)
                        self.wait_with_random_delay(0.5, 1)
                        return True
                except:
                    continue
            return False
        except:
            return False

    def get_captcha_image_element(self):
        """获取验证码图片元素"""
        captcha_selectors = [
            'xpath://div[contains(@class, "geetest_box") and contains(@class, "geetest_flat")]',
        ]

        for selector in captcha_selectors:
            try:
                element = self.web_page.ele(selector, timeout=2)
                if element:
                    return element
            except:
                continue
        return None

    def call_captcha_api(self, image_data):
        """调用第三方打码平台API"""
        try:
            api_url = "http://api.ttshitu.com/predict"

            img = Image.open(BytesIO(image_data))
            if img.size[0] > 800 or img.size[1] > 600:
                img = img.resize((400, 300), Image.Resampling.LANCZOS)
                buffer = BytesIO()
                img.save(buffer, format='PNG')
                image_data = buffer.getvalue()

            data = {
                'username': 'eva08222',
                'password': '123456Tc',
                'typeid': '20',
                'image': base64.b64encode(image_data).decode()
            }

            self.log("正在调用打码平台API...")
            response = requests.post(api_url, json=data, timeout=30)

            if response.status_code == 200:
                result = response.json()
                self.log(f"打码平台返回: {result}")

                if result.get('success'):
                    data = result.get('data')
                    if data and 'result' in data:
                        points = []
                        for point_str in data['result'].split('|'):
                            coords = point_str.split(',')
                            if len(coords) == 2:
                                points.append({
                                    'x': int(coords[0]),
                                    'y': int(coords[1])
                                })
                        return {'points': points}
                else:
                    self.log(f"打码平台识别失败: {result.get('message', '未知错误')}")
            else:
                self.log(f"API请求失败，状态码: {response.status_code}")

        except Exception as e:
            self.log(f"调用打码平台API时出错: {e}")

        return None

    def execute_captcha_clicks(self, captcha_element, points):
        """执行验证码点击操作"""
        try:
            js_script = """
            var element = arguments[0];
            var rect = element.getBoundingClientRect();
            return {
                x: Math.round(rect.left + window.scrollX),
                y: Math.round(rect.top + window.scrollY),
                width: Math.round(rect.width),
                height: Math.round(rect.height)
            };
            """
            rect_data = self.web_page.run_js(js_script, captcha_element)
            element_x = rect_data['x']
            element_y = rect_data['y']
            element_width = rect_data['width']
            element_height = rect_data['height']

            for i, point in enumerate(points):
                x = point['x']
                y = point['y']

                click_x = element_x + (x * (element_width / 425))
                click_y = element_y + (y * (element_height / 481))

                try:
                    self.web_page.actions.move_to((int(click_x), int(click_y))).click()
                    self.wait_with_random_delay(0.5, 0.8)
                except:
                    pass

            self.wait_with_random_delay(0.8, 1)
            return self.submit_captcha()

        except Exception as e:
            return False

    def submit_captcha(self):
        """提交验证码"""
        try:
            submit_selectors = [
                'xpath://div[contains(@class, "geetest_submit")]',
            ]

            for selector in submit_selectors:
                try:
                    submit_btn = self.web_page.ele(selector, timeout=2)
                    if submit_btn:
                        submit_btn.click()
                        self.wait_with_random_delay(0.5, 1)
                        return True
                except:
                    continue

            self.web_page.run_js('document.dispatchEvent(new KeyboardEvent("keydown", {key: "Enter"}))')
            self.wait_with_random_delay(0.5, 1)
            return True

        except:
            return False

    def save_results_to_excel(self, results, keyword, save_folder):
        """保存结果到Excel文件（已废弃，保留兼容性）"""
        pass

    def save_all_results_to_excel(self, force_save=False):
        """保存结果到Excel文件（增量保存）"""
        try:
            # 计算需要保存的新数据数量
            new_data_count = len(self.all_results) - self.saved_count
            
            # 如果没有新数据且不是强制保存，则跳过
            if new_data_count == 0 and not force_save:
                return
            
            # 检查是否达到保存间隔，或者是否强制保存
            if new_data_count < self.save_interval and not force_save:
                return
            
            # 检查文件是否存在
            file_exists = os.path.exists(self.output_filepath)

            if file_exists:
                wb = load_workbook(self.output_filepath)
                ws = wb.active
            else:
                wb = Workbook()
                ws = wb.active
                # 写入新格式表头
                headers = ['公司层级', '类型', '名称', '职务', '公司名称', '持股比例', '联系方式']
                ws.append(headers)

            # 只写入新增的数据（增量保存）
            for i in range(self.saved_count, len(self.all_results)):
                result = self.all_results[i]
                ws.append([
                    result.get('公司层级', ''),
                    result.get('类型', ''),
                    result.get('名称', ''),
                    result.get('职务', ''),
                    result.get('公司名称', ''),
                    result.get('持股比例', ''),
                    result.get('联系方式', '')
                ])

            wb.save(self.output_filepath)
            
            # 更新已保存计数
            saved_now = len(self.all_results) - self.saved_count
            self.saved_count = len(self.all_results)
            
            self.log(f"已保存 {saved_now} 条新数据（累计 {self.saved_count} 条）到: {self.output_filepath}")

        except Exception as e:
            self.log(f"保存结果时出错: {e}")


# 程序入口
if __name__ == "__main__":
    root = tk.Tk()
    app = ShareholderPhoneCrawlerGUI(root)
    root.mainloop()
    sys.stdout = sys.__stdout__
