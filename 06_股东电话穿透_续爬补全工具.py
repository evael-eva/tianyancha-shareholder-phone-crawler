"""
天眼查股东电话穿透爬取 - 读取文件续爬工具

功能：
1. 读取已存在的xlsx文件，分析穿透状态
2. 继续穿透未穿透的合伙企业
3. 支持验证码自动/手动处理
4. 支持暂停、继续、停止控制
5. 去重处理：避免重复爬取已处理的公司和人
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import time
import random
import sys
import re
import requests
import base64
from io import BytesIO
from PIL import Image
from openpyxl import Workbook, load_workbook
from DrissionPage import Chromium, ChromiumOptions
from DrissionPage._pages.web_page import WebPage
from bs4 import BeautifulSoup
from urllib.parse import quote


class ResumeCrawlerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("天眼查股东电话穿透 - 读取文件续爬工具")
        self.root.geometry("900x750")

        # 爬虫控制变量
        self.is_running = False
        self.pause_event = threading.Event()
        self.pause_event.set()
        self.web_page = None
        
        # 去重集合
        self.processed_for_penetration = set()  # 已穿透的公司
        self.processed_for_phone = set()  # 已查询电话的公司
        self.processed_persons = set()  # 已处理的个人
        
        # 穿透设置
        self.max_depth = -1
        
        # 结果存储
        self.all_results = []
        self.saved_count = 0
        
        # 当前xlsx文件信息
        self.xlsx_path = ""
        self.root_company = ""
        self.output_filepath = ""
        
        # 待穿透的合伙企业列表
        self.pending_partnerships = []
        
        # 处理计数
        self.processed_count = 0
        self.total_count = 0
        
        # 实时保存间隔
        self.save_interval = 5
        
        # 创建界面
        self.create_widgets()
        self.redirect_print_to_log()

    def create_widgets(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)

        # ========== 文件选择区域 ==========
        file_frame = ttk.LabelFrame(main_frame, text="选择已有xlsx文件", padding="5")
        file_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        file_frame.columnconfigure(1, weight=1)

        ttk.Label(file_frame, text="xlsx文件:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.xlsx_file_var = tk.StringVar()
        ttk.Entry(file_frame, textvariable=self.xlsx_file_var, width=50).grid(
            row=0, column=1, sticky=(tk.W, tk.E), pady=2, padx=5)
        ttk.Button(file_frame, text="浏览", command=self.browse_xlsx_file).grid(row=0, column=2, pady=2)

        # 分析按钮
        ttk.Button(file_frame, text="分析文件", command=self.analyze_file).grid(row=0, column=3, pady=2, padx=5)

        # ========== 分析结果区域 ==========
        analysis_frame = ttk.LabelFrame(main_frame, text="分析结果", padding="5")
        analysis_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        analysis_frame.columnconfigure(0, weight=1)

        self.analysis_text = scrolledtext.ScrolledText(analysis_frame, height=6, width=80)
        self.analysis_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # ========== 穿透设置区域 ==========
        settings_frame = ttk.LabelFrame(main_frame, text="穿透设置", padding="5")
        settings_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        ttk.Label(settings_frame, text="最大穿透深度:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.max_depth_var = tk.StringVar(value="不限")
        depth_options = ["不限", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10"]
        ttk.Combobox(settings_frame, textvariable=self.max_depth_var, values=depth_options, 
                     width=8, state="readonly").grid(row=0, column=1, sticky=tk.W, pady=2, padx=5)
        ttk.Label(settings_frame, text="(从当前深度继续穿透的层数)").grid(row=0, column=2, sticky=tk.W, pady=2)

        # ========== 控制按钮区域 ==========
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=10)

        self.start_button = ttk.Button(button_frame, text="开始续爬", command=self.start_crawling)
        self.start_button.pack(side=tk.LEFT, padx=5)

        self.pause_button = ttk.Button(button_frame, text="暂停", command=self.pause_crawling, state=tk.DISABLED)
        self.pause_button.pack(side=tk.LEFT, padx=5)

        self.continue_button = ttk.Button(button_frame, text="继续", command=self.continue_crawling, state=tk.DISABLED)
        self.continue_button.pack(side=tk.LEFT, padx=5)

        self.stop_button = ttk.Button(button_frame, text="停止", command=self.stop_crawling, state=tk.DISABLED)
        self.stop_button.pack(side=tk.LEFT, padx=5)

        self.login_button = ttk.Button(button_frame, text="登录后继续", command=self.continue_after_login)
        self.login_button.pack(side=tk.LEFT, padx=5)

        # ========== 进度条区域 ==========
        progress_frame = ttk.Frame(main_frame)
        progress_frame.grid(row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        progress_frame.columnconfigure(0, weight=1)

        ttk.Label(progress_frame, text="进度:").grid(row=0, column=0, sticky=tk.W)
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=5)

        self.progress_label = ttk.Label(progress_frame, text="请先选择xlsx文件并分析")
        self.progress_label.grid(row=2, column=0, sticky=tk.W)

        # ========== 日志区域 ==========
        log_frame = ttk.LabelFrame(main_frame, text="日志", padding="5")
        log_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        main_frame.rowconfigure(5, weight=1)

        self.log_text = scrolledtext.ScrolledText(log_frame, height=15, width=80)
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

    def redirect_print_to_log(self):
        """重定向print输出到日志框"""
        class PrintRedirector:
            def __init__(self, text_widget, log_method):
                self.text_widget = text_widget
                self.log_method = log_method

            def write(self, string):
                self.log_method(string)

            def flush(self):
                pass

        sys.stdout = PrintRedirector(self.log_text, self.log)

    def log(self, message):
        """添加日志"""
        timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def update_progress(self, value, message):
        """更新进度条"""
        self.progress_var.set(value)
        self.progress_label.config(text=message)
        self.root.update_idletasks()

    def browse_xlsx_file(self):
        """选择xlsx文件"""
        filename = filedialog.askopenfilename(
            title="选择xlsx文件",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.xlsx_file_var.set(filename)

    def analyze_file(self):
        """分析xlsx文件"""
        xlsx_path = self.xlsx_file_var.get()
        if not xlsx_path or not os.path.exists(xlsx_path):
            messagebox.showwarning("警告", "请选择有效的xlsx文件")
            return

        self.xlsx_path = xlsx_path
        self.analysis_text.delete(1.0, tk.END)
        
        try:
            result = self.analyze_xlsx()
            if result:
                # 显示分析结果
                self.analysis_text.insert(tk.END, f"总记录数: {result['total_records']}\n")
                self.analysis_text.insert(tk.END, f"已穿透合伙企业: {len(result['penetrated_partnerships'])}个\n")
                self.analysis_text.insert(tk.END, f"未穿透合伙企业: {len(result['pending_partnerships'])}个\n")
                self.analysis_text.insert(tk.END, f"已查询电话公司: {len(result['processed_companies'])}个\n")
                self.analysis_text.insert(tk.END, f"已处理个人: {len(result['processed_persons'])}个\n\n")
                
                # 显示层级统计
                self.analysis_text.insert(tk.END, "层级统计:\n")
                for depth in sorted(result['layer_stats'].keys()):
                    self.analysis_text.insert(tk.END, f"  第{depth}层: {result['layer_stats'][depth]}条\n")
                
                # 存储待穿透列表
                self.pending_partnerships = result['pending_partnerships']
                self.update_progress(0, f"分析完成，发现 {len(self.pending_partnerships)} 个未穿透的合伙企业")
                
        except Exception as e:
            messagebox.showerror("错误", f"分析文件时出错: {e}")

    def analyze_xlsx(self):
        """分析xlsx文件，提取穿透状态"""
        self.log(f"\n分析xlsx文件: {self.xlsx_path}\n")
        
        wb = load_workbook(self.xlsx_path)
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
        self.root_company = os.path.basename(self.xlsx_path).replace('_股东电话穿透结果.xlsx', '')
        self.output_filepath = self.xlsx_path
        
        return {
            'penetrated_partnerships': penetrated_companies,
            'pending_partnerships': pending_partnerships,
            'total_records': len(all_hierarchies),
            'layer_stats': layer_stats,
            'processed_companies': processed_companies,
            'processed_persons': processed_persons
        }

    def start_crawling(self):
        """开始续爬"""
        if self.is_running:
            messagebox.showwarning("警告", "爬取正在进行中")
            return

        if not self.pending_partnerships:
            messagebox.showwarning("警告", "没有待穿透的合伙企业，请先分析xlsx文件")
            return

        # 获取穿透深度
        try:
            depth_value = self.max_depth_var.get()
            self.max_depth = -1 if depth_value == "不限" else int(depth_value)
        except ValueError:
            messagebox.showwarning("警告", "穿透深度必须是数字")
            return

        # 更新按钮状态
        self.start_button.config(state=tk.DISABLED)
        self.pause_button.config(state=tk.NORMAL)
        self.continue_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.NORMAL)

        self.is_running = True
        self.total_count = len(self.pending_partnerships)
        self.processed_count = 0

        # 启动爬取线程
        self.crawl_thread = threading.Thread(target=self.crawl_worker)
        self.crawl_thread.daemon = True
        self.crawl_thread.start()

    def pause_crawling(self):
        """暂停爬取"""
        self.pause_event.clear()
        self.pause_button.config(state=tk.DISABLED)
        self.continue_button.config(state=tk.NORMAL)
        self.log("爬取已暂停\n")

    def continue_crawling(self):
        """继续爬取"""
        self.pause_event.set()
        self.pause_button.config(state=tk.NORMAL)
        self.continue_button.config(state=tk.DISABLED)
        self.log("爬取已继续\n")

    def stop_crawling(self):
        """停止爬取"""
        self.is_running = False
        self.pause_event.set()
        self.log("爬取已停止\n")
        self.reset_buttons()

    def continue_after_login(self):
        """登录后继续"""
        if not self.is_running:
            messagebox.showwarning("警告", "请先开始爬取")
            return
        self.pause_event.set()
        self.pause_button.config(state=tk.NORMAL)
        self.continue_button.config(state=tk.DISABLED)
        self.log("登录后继续执行\n")

    def reset_buttons(self):
        """重置按钮状态"""
        self.start_button.config(state=tk.NORMAL)
        self.pause_button.config(state=tk.DISABLED)
        self.continue_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.DISABLED)
        self.is_running = False

    # ==================== 浏览器和爬虫方法 ====================

    def create_browser_instance(self):
        """创建浏览器实例"""
        co = ChromiumOptions()
        co.headless(False)
        co.auto_port(True)
        co.no_js(False)
        co.mute(True)
        co.set_argument('--start-maximized')

        user_agents = [
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/119.0.0.0 Safari/537.36",
        ]
        co.set_user_agent(random.choice(user_agents))

        user_data_dir = os.path.join(os.path.dirname(self.xlsx_path), "chrome_user_data")
        if not os.path.exists(user_data_dir):
            os.makedirs(user_data_dir)
        co = ChromiumOptions().set_user_data_path(user_data_dir)
        
        return WebPage(chromium_options=co)

    def wait_with_random_delay(self, min_sec, max_sec):
        """随机等待"""
        delay = random.uniform(min_sec, max_sec)
        time.sleep(delay)

    def human_like_behavior(self, page):
        """模拟人类浏览行为"""
        try:
            scroll_actions = random.randint(1, 2)
            for _ in range(scroll_actions):
                page.run_js('window.scrollBy(0, %d)' % random.randint(50, 200))
                time.sleep(random.uniform(0.1, 0.3))
        except:
            pass

    def is_captcha_page(self):
        """检查是否为验证码页面"""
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
            if "点击按钮开始验证" in page_text or "geetest_btn" in page_text:
                return True
            return False
        except:
            return False

    def handle_captcha(self):
        """处理验证码"""
        max_retries = 2
        for attempt in range(max_retries):
            self.log(f"尝试自动处理验证码 (第{attempt + 1}次)\n")

            if self.solve_captcha_auto():
                self.wait_with_random_delay(1, 2)
                if not self.is_captcha_page():
                    self.log("验证码处理成功\n")
                    return True

            self.wait_with_random_delay(0.5, 1)

        self.log("自动处理验证码失败，切换到手动模式\n")
        return self.solve_captcha_manual()

    def solve_captcha_manual(self):
        """手动处理验证码"""
        self.log("检测到验证码，请手动处理...\n")
        self.pause_crawling()
        return True

    def solve_captcha_auto(self):
        """自动处理验证码"""
        try:
            self.log("开始自动处理验证码...\n")

            if not self.click_captcha_button():
                self.log("未找到验证码触发按钮\n")

            self.wait_with_random_delay(1, 1.5)

            captcha_element = self.get_captcha_image_element()
            if not captcha_element:
                self.log("未找到验证码区域\n")
                return False

            try:
                captcha_screenshot = captcha_element.get_screenshot(as_bytes=True)
            except Exception as e:
                self.log(f"截图失败: {e}\n")
                try:
                    captcha_screenshot = self.web_page.screenshot(as_bytes=True)
                except:
                    return False

            captcha_result = self.call_captcha_api(captcha_screenshot)

            if captcha_result and 'points' in captcha_result:
                self.log(f"验证码识别成功，识别点: {captcha_result['points']}\n")
                return self.execute_captcha_clicks(captcha_element, captcha_result['points'])
            else:
                self.log("验证码识别失败\n")
                return False

        except Exception as e:
            self.log(f"自动处理验证码时出错: {e}\n")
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

            self.log("正在调用打码平台API...\n")
            response = requests.post(api_url, json=data, timeout=30)

            if response.status_code == 200:
                result = response.json()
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
                    self.log(f"打码平台识别失败: {result.get('message', '未知错误')}\n")
            else:
                self.log(f"API请求失败，状态码: {response.status_code}\n")

        except Exception as e:
            self.log(f"调用打码平台API时出错: {e}\n")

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

    def check_login_status(self):
        """检查登录状态"""
        try:
            if not self.web_page:
                return False

            soup = BeautifulSoup(self.web_page.html, 'html.parser')

            login_btn = soup.find('span', class_='tyc-header-nav-login-btn')
            if login_btn and '登录/注册' in login_btn.get_text():
                self.log("检测到未登录状态\n")
                return False

            login_popup = soup.find('div', class_=lambda x: x and 'login-box' in str(x))
            if login_popup:
                self.log("检测到未登录状态（有登录弹窗）\n")
                return False

            page_text = soup.get_text().lower()
            if '请登录' in page_text or '立即登录' in page_text:
                self.log("检测到未登录状态（页面提示登录）\n")
                return False

            return True

        except Exception as e:
            self.log(f"检查登录状态时出错: {e}\n")
            return False

    def search_and_enter_company(self, keyword):
        """搜索公司并进入详情页"""
        try:
            url = f'https://www.tianyancha.com/nsearch?key={quote(keyword)}'
            self.web_page.get(url)
            self.wait_with_random_delay(1, 2)

            self.human_like_behavior(self.web_page)
            self.wait_with_random_delay(0.5, 1)

            if self.is_captcha_page():
                if not self.handle_captcha():
                    return None

            company_links = self.web_page.eles('css:div.index_search-box__7YVh6 a.index_alink__zcia5')
            if not company_links:
                company_links = self.web_page.eles('css:a[href*="/company/"]')

            if company_links:
                first_link = company_links[0]
                company_url = first_link.attr('href')
                if company_url and company_url.startswith('/'):
                    company_url = 'https://www.tianyancha.com' + company_url

                match = re.search(r'/company/(\d+)', company_url)
                if match:
                    return match.group(1)

            return None
        except Exception as e:
            self.log(f"搜索公司时出错: {e}\n")
            return None

    # ==================== 成品.py的数据获取逻辑 ====================

    def get_shareholders_from_page(self):
        """从页面解析股东信息（支持分页）"""
        try:
            all_shareholders = []
            current_page = 1
            max_pages = 10

            while current_page <= max_pages and self.is_running:
                self.pause_event.wait()

                soup = BeautifulSoup(self.web_page.html, 'html.parser')

                shareholder_table = None
                tables = soup.find_all('table', class_='table-wrap expand-table-wrap')

                for table in tables:
                    thead = table.find('thead', class_='table-thead')
                    if thead:
                        thead_text = thead.get_text()
                        if '股东名称' in thead_text or '合伙人名称' in thead_text:
                            shareholder_table = table
                            break

                if not shareholder_table:
                    break

                tbody = shareholder_table.find('tbody')
                if not tbody:
                    break

                rows = tbody.find_all('tr')

                for row in rows:
                    try:
                        link = row.find('a', class_='link-click')
                        if not link:
                            continue

                        shareholder_name = link.get_text(strip=True)
                        href = link.get('href', '')

                        if '/human/' in href:
                            shareholder_type = 1
                        elif '/company/' in href:
                            if '合伙企业' in shareholder_name:
                                shareholder_type = 3
                            else:
                                shareholder_type = 2
                        else:
                            if '合伙企业' in shareholder_name:
                                shareholder_type = 3
                            else:
                                shareholder_type = 2

                        percent = ''
                        tds = row.find_all('td')
                        for td in tds:
                            percent_span = td.find('span', class_='index_nowrap__J_Stc')
                            if percent_span:
                                text = percent_span.get_text(strip=True)
                                if '%' in text:
                                    percent = text
                                    break

                        shareholder = {
                            'shareHolderName': shareholder_name,
                            'percent': percent,
                            'shareHolderType': shareholder_type,
                            'href': href
                        }
                        all_shareholders.append(shareholder)

                    except:
                        continue

                # 检查是否有下一页
                if not self._has_shareholder_next_page(soup):
                    break

                if not self._click_shareholder_next_page():
                    break

                self.wait_with_random_delay(2, 3)
                current_page += 1

            return all_shareholders

        except Exception as e:
            self.log(f"解析股东信息时出错: {e}\n")
            return []

    def _has_shareholder_next_page(self, soup):
        """检查是否有下一页"""
        try:
            shareholder_section = soup.find('div', class_='table-footer')
            if not shareholder_section:
                return False

            next_icons = shareholder_section.find_all('i', class_=lambda x: x and 'tic-laydate-next-m' in x)
            if not next_icons:
                return False

            for icon in next_icons:
                parent_div = icon.find_parent('div')
                if parent_div:
                    if 'disabled' not in str(parent_div.get('class', '')):
                        return True
            return False
        except:
            return False

    def _click_shareholder_next_page(self):
        """点击下一页"""
        try:
            next_button = self.web_page.ele('xpath://i[contains(@class, "tic-laydate-next-m")]', timeout=2)
            if next_button:
                parent_div = next_button.parent()
                if parent_div and 'disabled' not in str(parent_div.attr('class') or ''):
                    next_button.click()
                    return True
            return False
        except:
            return False

    def get_company_phone(self, company_name, company_url=None, indent=""):
        """获取公司电话（搜索页或详情页）"""
        try:
            if company_url:
                if not company_url.startswith('http'):
                    company_url = f'https://www.tianyancha.com{company_url}'
                self.log(f"{indent}  打开详情页: {company_name}\n")
                self.web_page.get(company_url)
            else:
                self.log(f"{indent}  搜索公司: {company_name}\n")
                url = f'https://www.tianyancha.com/nsearch?key={quote(company_name)}'
                self.web_page.get(url)

            self.wait_with_random_delay(0.5, 1)
            self.human_like_behavior(self.web_page)

            if self.is_captcha_page():
                if not self.handle_captcha():
                    return ""

            if company_url:
                phone = self.extract_phone_from_detail_page()
            else:
                phone = self.extract_phone_from_search_page()

            if phone:
                self.log(f"{indent}  获取到电话: {phone}\n")
            else:
                self.log(f"{indent}  未获取到电话\n")

            return phone if phone else ""

        except Exception as e:
            self.log(f"获取公司电话时出错: {e}\n")
            return ""

    def extract_phone_from_search_page(self):
        """从搜索页面提取第一个公司的电话"""
        try:
            soup = BeautifulSoup(self.web_page.html, 'html.parser')

            phone_elements = soup.find_all('span', class_=lambda x: x and 'tel' in str(x).lower())
            for elem in phone_elements:
                phone_text = elem.get_text(strip=True)
                if self.is_valid_phone(phone_text):
                    return phone_text

            text = soup.get_text()
            phone_pattern = r'(?:电话|联系方式)[：:]\s*([\d\-]+)'
            match = re.search(phone_pattern, text)
            if match:
                return match.group(1)

            phone_icons = soup.find_all('svg', class_=lambda x: x and 'phone' in str(x).lower())
            for icon in phone_icons:
                parent = icon.parent
                if parent:
                    phone_text = parent.get_text(strip=True)
                    if self.is_valid_phone(phone_text):
                        return phone_text

            all_text = self.web_page.html
            phone_numbers = re.findall(r'1[3-9]\d{9}', all_text)
            if phone_numbers:
                return phone_numbers[0]

            return None

        except Exception as e:
            self.log(f"从搜索页提取电话时出错: {e}\n")
            return None

    def extract_phone_from_detail_page(self):
        """从公司详情页提取电话号码"""
        try:
            soup = BeautifulSoup(self.web_page.html, 'html.parser')

            phone_elements = soup.find_all(['span', 'div', 'td'],
                                           class_=lambda x: x and any(
                                               keyword in str(x).lower()
                                               for keyword in ['phone', 'tel', 'contact', 'link']
                                           ))

            for elem in phone_elements:
                phone_text = elem.get_text(strip=True)
                if self.is_valid_phone(phone_text):
                    return phone_text

            phone_icons = soup.find_all(['svg', 'i'],
                                        class_=lambda x: x and any(
                                            keyword in str(x).lower()
                                            for keyword in ['phone', 'tel', 'mobile']
                                        ))

            for icon in phone_icons:
                parent = icon.find_parent(['div', 'span', 'td'])
                if parent:
                    text = parent.get_text()
                    phone_numbers = re.findall(r'1[3-9]\d{9}', text)
                    if phone_numbers:
                        return phone_numbers[0]

            labels = soup.find_all(string=re.compile(r'(电话|联系方式|联系电话|手机)'))
            for label in labels:
                next_elem = label.find_next(['span', 'div', 'td'])
                if next_elem:
                    phone_text = next_elem.get_text(strip=True)
                    if self.is_valid_phone(phone_text):
                        return phone_text

            all_text = self.web_page.html
            phone_numbers = re.findall(r'1[3-9]\d{9}', all_text)
            if phone_numbers:
                valid_phones = [p for p in phone_numbers if self.is_valid_phone(p)]
                if valid_phones:
                    return valid_phones[0]

            return None

        except Exception as e:
            self.log(f"从详情页提取电话时出错: {e}\n")
            return None

    def is_valid_phone(self, phone_text):
        """验证是否为有效电话号码"""
        phone_text = re.sub(r'[^\d\-]', '', phone_text)
        if re.match(r'1[3-9]\d{9}$', phone_text):
            return True
        if re.match(r'\d{3,4}[-]?\d{7,8}$', phone_text):
            return True
        return False

    def search_person_get_phone(self, person_name, person_href=None, indent=""):
        """获取个人电话（使用成品.py的完整逻辑）"""
        result_list = []
        try:
            if person_href:
                self.log(f"{indent}  进入个人页面获取相关公司: {person_name}\n")
                self.web_page.get(person_href)
                self.wait_with_random_delay(1, 2)

                if self.is_captcha_page():
                    if not self.handle_captcha():
                        return result_list

                # 获取所有相关公司
                all_companies = self.get_all_companies_from_person_page(person_name, indent)

                if not all_companies:
                    self.log(f"{indent}  未找到个人 {person_name} 的相关公司信息\n")
                    return result_list

                self.log(f"{indent}  个人 {person_name} 共有 {len(all_companies)} 个相关公司\n")

                for company_info in all_companies:
                    company_name = company_info['name']
                    company_type = company_info['type']
                    percent = company_info.get('percent', '')

                    # 去重：检查公司是否已处理过
                    if company_name in self.processed_for_phone:
                        self.log(f"{indent}  公司 {company_name} 已查询过电话，跳过\n")
                        continue

                    self.log(f"{indent}  查询{company_type}: {company_name} ({percent})\n")
                    phone = self.get_company_phone(company_name, indent=indent)

                    if phone:
                        result_list.append({
                            '职务': company_type,
                            '公司名称': company_name,
                            '联系方式': phone
                        })
                    self.wait_with_random_delay(0.3, 0.8)
            else:
                self.log(f"{indent}  搜索个人姓名: {person_name}\n")
                url = f'https://www.tianyancha.com/nsearch?key={quote(person_name)}'
                self.web_page.get(url)
                self.wait_with_random_delay(0.5, 1)

                if self.is_captcha_page():
                    if not self.handle_captcha():
                        return result_list

                phone = self.extract_phone_from_search_page()
                if phone:
                    self.log(f"{indent}  从搜索页获取到电话: {phone}\n")
                    result_list.append({
                        '职务': '未知',
                        '公司名称': '',
                        '联系方式': phone
                    })

        except Exception as e:
            self.log(f"{indent}  搜索个人时出错: {e}\n")
        
        return result_list

    def get_all_companies_from_person_page(self, person_name, indent=""):
        """从个人页面获取所有相关公司（担任法人 + 担任股东且比例>30%）"""
        all_companies = []
        
        try:
            # 1. 获取所有担任法定代表人的公司
            legal_rep_companies = self._get_legal_rep_companies_with_pagination(person_name, indent)
            all_companies.extend(legal_rep_companies)
            self.log(f"{indent}  担任法定代表人的公司共 {len(legal_rep_companies)} 个\n")
            
            # 2. 获取担任股东且投资比例>30%的公司
            shareholder_companies = self._get_shareholder_companies_with_pagination(person_name, indent)
            all_companies.extend(shareholder_companies)
            self.log(f"{indent}  担任股东且比例>30%的公司共 {len(shareholder_companies)} 个\n")
            
        except Exception as e:
            self.log(f"{indent}  获取个人相关公司时出错: {e}\n")
        
        return all_companies

    def _get_legal_rep_companies_with_pagination(self, person_name, indent=""):
        """获取所有担任法定代表人的公司（支持翻页）"""
        all_companies = []
        current_page = 1
        max_pages = 20
        
        try:
            while current_page <= max_pages:
                self.wait_with_random_delay(0.5, 1)
                
                soup = BeautifulSoup(self.web_page.html, 'html.parser')
                
                legal_rep_table = self._find_table_by_header(soup, '担任法定代表人')
                
                if not legal_rep_table:
                    break
                
                companies = self._parse_legal_rep_table(legal_rep_table, indent)
                all_companies.extend(companies)
                
                if not self._has_person_page_next_page(soup, '担任法定代表人'):
                    break
                
                if not self._click_person_page_next_page():
                    break
                
                self.wait_with_random_delay(1, 2)
                current_page += 1
                
        except Exception as e:
            self.log(f"{indent}  获取担任法定代表人公司时出错: {e}\n")
        
        return all_companies

    def _get_shareholder_companies_with_pagination(self, person_name, indent=""):
        """获取担任股东且投资比例>30%的公司（支持翻页）"""
        all_companies = []
        current_page = 1
        max_pages = 20
        
        try:
            while current_page <= max_pages:
                self.wait_with_random_delay(0.5, 1)
                
                soup = BeautifulSoup(self.web_page.html, 'html.parser')
                
                shareholder_table = self._find_table_by_header(soup, '担任股东')
                
                if not shareholder_table:
                    break
                
                companies = self._parse_shareholder_table(shareholder_table, indent)
                all_companies.extend(companies)
                
                if not self._has_person_page_next_page(soup, '担任股东'):
                    break
                
                if not self._click_person_page_next_page():
                    break
                
                self.wait_with_random_delay(1, 2)
                current_page += 1
                
        except Exception as e:
            self.log(f"{indent}  获取担任股东公司时出错: {e}\n")
        
        return all_companies

    def _find_table_by_header(self, soup, header_text):
        """通过表头文本查找对应的表格"""
        try:
            headers = soup.find_all('h3', class_='dimHeader_main-title-txt__GPoaZ')
            for header in headers:
                if header.get_text(strip=True) == header_text:
                    dim_section = header.find_parent('div', class_='dim-section')
                    if dim_section:
                        table = dim_section.find('table', class_='table-wrap')
                        if table:
                            return table
                    break
            return None
        except Exception as e:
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
                    company_link = row.find('a', class_='link-click')
                    if not company_link:
                        continue
                    
                    company_name = company_link.get_text(strip=True)
                    company_href = company_link.get('href', '')
                    
                    percent = self._extract_percent_from_row(row)
                    
                    companies.append({
                        'name': company_name,
                        'type': '担任法人',
                        'percent': percent,
                        'href': company_href
                    })
                except:
                    continue
                    
        except Exception as e:
            self.log(f"{indent}  解析担任法定代表人表格时出错: {e}\n")
        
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
                    company_link = row.find('a', class_='link-click')
                    if not company_link:
                        continue
                    
                    company_name = company_link.get_text(strip=True)
                    company_href = company_link.get('href', '')
                    
                    percent_str = self._extract_percent_from_row(row)
                    percent_value = 0.0
                    
                    if percent_str:
                        try:
                            percent_value = float(percent_str.replace('%', '').strip())
                        except:
                            percent_value = 0.0
                    
                    if percent_value > 30:
                        companies.append({
                            'name': company_name,
                            'type': '担任股东',
                            'percent': percent_str,
                            'href': company_href
                        })
                        
                except:
                    continue
                    
        except Exception as e:
            self.log(f"{indent}  解析担任股东表格时出错: {e}\n")
        
        return companies

    def _extract_percent_from_row(self, row):
        """从表格行中提取比例"""
        try:
            tds = row.find_all('td')
            for td in tds:
                text = td.get_text(strip=True)
                if '%' in text:
                    match = re.search(r'([\d.]+)%', text)
                    if match:
                        return match.group(1) + '%'
            return ''
        except:
            return ''

    def _has_person_page_next_page(self, soup, section_name=""):
        """检查个人页面是否有下一页"""
        try:
            pagination = soup.find('div', class_='table-footer')
            if not pagination:
                return False
            
            next_icon = pagination.find('i', class_=lambda x: x and 'tic-laydate-next-m' in str(x))
            if not next_icon:
                return False
            
            parent_div = next_icon.find_parent('div', class_='num')
            if parent_div and 'disabled' in str(parent_div.get('class', '')):
                return False
            
            return True
            
        except:
            return False

    def _click_person_page_next_page(self):
        """点击个人页面的下一页按钮"""
        try:
            next_button = self.web_page.ele('xpath://i[contains(@class, "tic-laydate-next-m")]', timeout=2)
            if next_button:
                parent_div = next_button.parent()
                if parent_div and 'disabled' not in str(parent_div.attr('class') or ''):
                    next_button.click()
                    return True
            return False
        except:
            return False

    def save_result(self, result):
        """保存单条结果到xlsx"""
        try:
            wb = load_workbook(self.output_filepath)
            ws = wb.active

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

        except Exception as e:
            self.log(f"保存结果时出错: {e}\n")

    def save_all_results_to_excel(self, force_save=False):
        """保存结果到Excel文件（增量保存）"""
        try:
            new_data_count = len(self.all_results) - self.saved_count
            
            if new_data_count == 0 and not force_save:
                return
            
            if new_data_count < self.save_interval and not force_save:
                return
            
            file_exists = os.path.exists(self.output_filepath)

            if file_exists:
                wb = load_workbook(self.output_filepath)
                ws = wb.active
            else:
                wb = Workbook()
                ws = wb.active
                headers = ['公司层级', '类型', '名称', '职务', '公司名称', '持股比例', '联系方式']
                ws.append(headers)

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
            
            saved_now = len(self.all_results) - self.saved_count
            self.saved_count = len(self.all_results)
            
            self.log(f"已保存 {saved_now} 条新数据（累计 {self.saved_count} 条）\n")

        except Exception as e:
            self.log(f"保存结果时出错: {e}\n")

    # ==================== 核心穿透逻辑 ====================

    def crawl_worker(self):
        """爬取工作线程"""
        try:
            depth_str = "不限" if self.max_depth == -1 else str(self.max_depth)
            self.log(f"\n开始续爬，共 {self.total_count} 个未穿透的合伙企业\n")
            self.log(f"最大穿透深度: {depth_str}\n")

            self.web_page = self.create_browser_instance()

            # 按层级排序（先穿透浅层的）
            self.pending_partnerships.sort(key=lambda x: x['depth'])

            for i, partnership in enumerate(self.pending_partnerships):
                if not self.is_running:
                    break

                self.pause_event.wait()

                progress = (i / self.total_count) * 100
                self.update_progress(progress, f"正在处理: {partnership['name']} ({i + 1}/{self.total_count})")

                try:
                    self.process_partnership(partnership, partnership['depth'])
                except Exception as e:
                    self.log(f"处理出错: {e}\n")
                    continue

                self.processed_count += 1
                self.wait_with_random_delay(2, 3)

            if self.is_running:
                self.update_progress(100, "续爬完成")
                self.log("\n所有合伙企业穿透完成！\n")
                messagebox.showinfo("完成", "续爬任务已完成")
            else:
                self.update_progress(0, "续爬已停止")

        except Exception as e:
            self.log(f"爬取过程中出错: {e}\n")
            messagebox.showerror("错误", f"爬取过程中出错: {e}")
        finally:
            if self.web_page:
                try:
                    self.web_page.quit()
                    self.web_page = None
                except:
                    pass

            self.root.after(0, self.reset_buttons)

    def process_partnership(self, partnership_info, current_depth):
        """处理单个合伙企业穿透（广度优先）"""
        if self.max_depth > 0 and current_depth >= self.max_depth + partnership_info['depth']:
            return

        partnership_name = partnership_info['name']
        parent_hierarchy = partnership_info['hierarchy']

        if partnership_name in self.processed_for_penetration:
            self.log(f"  合伙企业 {partnership_name} 已穿透过，跳过\n")
            return

        self.processed_for_penetration.add(partnership_name)

        indent = "  " * (current_depth - partnership_info['depth'] + 1)
        self.log(f"\n{indent}穿透合伙企业: {partnership_name} (第{partnership_info['depth']}层)\n")

        company_id = self.search_and_enter_company(partnership_name)
        if not company_id:
            self.log(f"{indent}未找到公司: {partnership_name}\n")
            return

        # 进入公司详情页
        company_url = f'https://www.tianyancha.com/company/{company_id}'
        self.log(f"{indent}进入详情页: {company_url}\n")
        self.web_page.get(company_url)
        self.wait_with_random_delay(1, 2)
        
        if self.is_captcha_page():
            if not self.handle_captcha():
                self.log(f"{indent}验证码处理失败\n")
                return
        
        self.human_like_behavior(self.web_page)
        
        shareholders = self.get_shareholders_from_page()
        if not shareholders:
            self.log(f"{indent}未获取到股东数据\n")
            return

        self.log(f"{indent}获取到 {len(shareholders)} 个股东\n")

        person_shareholders = []
        company_shareholders = []
        partnership_shareholders = []

        for sh in shareholders:
            sh_type = sh.get('shareHolderType', 0)
            if sh_type == 1:
                person_shareholders.append(sh)
            elif sh_type == 3:
                partnership_shareholders.append(sh)
            else:
                company_shareholders.append(sh)

        self.log(f"{indent}分类: 个人 {len(person_shareholders)}个, 公司 {len(company_shareholders)}个, 合伙企业 {len(partnership_shareholders)}个\n")

        # ========== 广度优先处理顺序 ==========
        # 第一步：获取有限公司股东的电话（不穿透）
        # 第二步：获取个人股东的相关公司电话（不穿透）
        # 第三步：获取合伙企业的电话（不穿透），收集合伙企业信息
        # 第四步：对每个合伙企业，获取其有限公司和个人股东数据
        # 第五步：最后穿透所有合伙企业的合伙企业股东

        # 1. 处理公司股东 - 获取电话（不穿透）
        for sh in company_shareholders:
            if not self.is_running:
                break
            self.pause_event.wait()

            company_name = sh.get('shareHolderName', '')
            percent = sh.get('percent', '')
            new_hierarchy = f"{parent_hierarchy}->{company_name}"

            if company_name in self.processed_for_phone:
                self.log(f"{indent}  公司 {company_name} 已查询过电话，跳过\n")
                continue

            self.processed_for_phone.add(company_name)
            self.log(f"{indent}  查询公司股东: {company_name} ({percent})\n")

            phone = self.get_company_phone(company_name, indent=indent)
            if phone:
                self.all_results.append({
                    '公司层级': new_hierarchy,
                    '类型': '公司股东',
                    '名称': company_name,
                    '职务': '',
                    '公司名称': '',
                    '持股比例': percent,
                    '联系方式': phone
                })
                self.save_all_results_to_excel()

            self.wait_with_random_delay(0.3, 0.8)

        # 2. 处理个人股东 - 获取相关公司电话（不穿透）
        for sh in person_shareholders:
            if not self.is_running:
                break
            self.pause_event.wait()

            person_name = sh.get('shareHolderName', '')
            percent = sh.get('percent', '')
            person_href = sh.get('href', '')
            new_hierarchy = f"{parent_hierarchy}->{person_name}"

            if person_name in self.processed_persons:
                self.log(f"{indent}  个人 {person_name} 已处理过，跳过\n")
                continue

            self.processed_persons.add(person_name)
            self.log(f"{indent}  查询个人股东: {person_name} ({percent})\n")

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

        # 3. 处理合伙企业 - 获取电话（暂不穿透），收集合伙企业信息
        partnership_list = []  # 存储需要穿透的合伙企业
        for sh in partnership_shareholders:
            if not self.is_running:
                break
            self.pause_event.wait()

            sub_p_name = sh.get('shareHolderName', '')
            percent = sh.get('percent', '')
            sub_p_href = sh.get('href', '')
            new_hierarchy = f"{parent_hierarchy}->{sub_p_name}"

            if sub_p_name in self.processed_for_penetration:
                self.log(f"{indent}  合伙企业 {sub_p_name} 已穿透处理过，跳过\n")
                continue

            self.log(f"{indent}  处理合伙企业股东: {sub_p_name} ({percent})\n")

            phone = self.get_company_phone(sub_p_name, sub_p_href, indent)
            if phone:
                self.all_results.append({
                    '公司层级': new_hierarchy,
                    '类型': '合伙企业',
                    '名称': sub_p_name,
                    '职务': '',
                    '公司名称': '',
                    '持股比例': percent,
                    '联系方式': phone
                })
                self.save_all_results_to_excel()

            # 收集合伙企业信息，稍后穿透
            partnership_list.append({
                'name': sub_p_name,
                'url': sub_p_href,
                'hierarchy': new_hierarchy,
                'depth': current_depth + 1
            })
            self.wait_with_random_delay(0.3, 0.8)

        # 4. 对每个合伙企业，获取其有限公司和个人股东数据（广度优先）
        all_sub_partnerships = []  # 收集所有合伙企业的合伙企业股东

        for p_info in partnership_list:
            if not self.is_running:
                break
            self.pause_event.wait()

            p_name = p_info['name']
            p_url = p_info['url']
            p_hierarchy = p_info['hierarchy']
            p_depth = p_info['depth']
            new_indent = "  " + indent

            self.log(f"{indent}获取合伙企业 [{p_name}] 的股东数据...\n")

            # 进入合伙企业详情页并获取股东
            p_shareholders = []
            if p_url:
                # 构建完整URL并进入详情页
                full_url = p_url if p_url.startswith('http') else f'https://www.tianyancha.com{p_url}'
                self.web_page.get(full_url)
                self.wait_with_random_delay(1, 2)
                
                if self.is_captcha_page():
                    if not self.handle_captcha():
                        self.log(f"{indent}验证码处理失败\n")
                        continue
                
                self.human_like_behavior(self.web_page)
                p_shareholders = self.get_shareholders_from_page()

            if not p_shareholders:
                self.log(f"{indent}合伙企业 {p_name} 没有股东数据\n")
                continue

            # 分类股东
            p_person = []
            p_company = []
            p_partnership = []

            for sh in p_shareholders:
                sh_type = sh.get('shareHolderType', 0)
                if sh_type == 1:
                    p_person.append(sh)
                elif sh_type == 3:
                    p_partnership.append(sh)
                else:
                    p_company.append(sh)

            self.log(f"{indent}  分类: 个人 {len(p_person)}个, 公司 {len(p_company)}个, 合伙企业 {len(p_partnership)}个\n")

            # 处理合伙企业的有限公司股东
            for sh in p_company:
                if not self.is_running:
                    break
                self.pause_event.wait()

                company_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                new_hierarchy = f"{p_hierarchy}->{company_name}"

                if company_name in self.processed_for_phone:
                    self.log(f"{new_indent}公司 {company_name} 已查询过电话，跳过\n")
                    continue

                self.processed_for_phone.add(company_name)
                self.log(f"{new_indent}查询公司股东: {company_name} ({percent})\n")
                phone = self.get_company_phone(company_name, indent=new_indent)

                if phone:
                    self.all_results.append({
                        '公司层级': new_hierarchy,
                        '类型': '公司股东',
                        '名称': company_name,
                        '职务': '',
                        '公司名称': '',
                        '持股比例': percent,
                        '联系方式': phone
                    })
                    self.save_all_results_to_excel()
                self.wait_with_random_delay(0.3, 0.8)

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
                    self.log(f"{new_indent}个人 {person_name} 已处理过，跳过\n")
                    continue

                self.processed_persons.add(person_name)
                self.log(f"{new_indent}查询个人股东: {person_name} ({percent})\n")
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

            # 处理合伙企业的合伙企业股东（获取电话，收集信息用于下一层穿透）
            for sh in p_partnership:
                if not self.is_running:
                    break
                self.pause_event.wait()

                sub_p_name = sh.get('shareHolderName', '')
                percent = sh.get('percent', '')
                sub_p_url = sh.get('href', '')
                new_hierarchy = f"{p_hierarchy}->{sub_p_name}"

                if sub_p_name in self.processed_for_penetration:
                    self.log(f"{new_indent}合伙企业 {sub_p_name} 已穿透处理过，跳过\n")
                    continue

                self.log(f"{new_indent}处理合伙企业股东: {sub_p_name} ({percent})\n")

                phone = self.get_company_phone(sub_p_name, sub_p_url, new_indent)

                if phone:
                    self.all_results.append({
                        '公司层级': new_hierarchy,
                        '类型': '合伙企业',
                        '名称': sub_p_name,
                        '职务': '',
                        '公司名称': '',
                        '持股比例': percent,
                        '联系方式': phone
                    })
                    self.save_all_results_to_excel()

                # 收集合伙企业股东信息，用于下一层穿透
                all_sub_partnerships.append({
                    'name': sub_p_name,
                    'url': sub_p_url,
                    'hierarchy': new_hierarchy,
                    'depth': p_depth + 1
                })
                self.wait_with_random_delay(0.3, 0.8)

            self.wait_with_random_delay(1, 2)

        # 5. 最后穿透所有合伙企业的合伙企业股东（递归）
        if all_sub_partnerships:
            self.log(f"{indent}准备递归穿透 {len(all_sub_partnerships)} 个子合伙企业（深度 {current_depth} -> {current_depth + 1}）\n")

        for sub_p_info in all_sub_partnerships:
            if not self.is_running:
                break
            self.pause_event.wait()

            self.process_partnership(sub_p_info, sub_p_info['depth'])

        # 强制保存剩余结果
        self.save_all_results_to_excel(force_save=True)


# 程序入口
if __name__ == "__main__":
    root = tk.Tk()
    app = ResumeCrawlerGUI(root)
    root.mainloop()
    sys.stdout = sys.__stdout__
