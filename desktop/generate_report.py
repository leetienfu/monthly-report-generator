import os
import sys
import calendar
import tempfile
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.ttk import Progressbar
from datetime import datetime
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor

def resource_path(relative_path):
    """获取资源路径，支持打包后的exe"""
    try:
        # PyInstaller创建临时文件夹并将路径存储在_MEIPASS中
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)

class Tee:
    """同时输出到控制台和文件的类"""
    def __init__(self, *files):
        self.files = files
    
    def write(self, obj):
        for f in self.files:
            if f is not None:
                f.write(obj)
                f.flush()
    
    def flush(self):
        for f in self.files:
            if f is not None:
                f.flush()

class MonthlyReportGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("月度质量问题报告生成器")
        self.root.geometry("600x400")
        self.root.resizable(False, False)
        
        # 设置窗口图标
        # self.root.iconbitmap('icon.ico')
        
        # 默认模板路径
        default_factory_template = resource_path('templates/亚太事业部广州制造厂2026年xx月质量问题报告.pptx')
        
        # 变量
        self.template_path = tk.StringVar(value=default_factory_template if os.path.exists(default_factory_template) else "")
        self.images_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.month = tk.StringVar(value=datetime.now().strftime('%m'))
        self.year = tk.StringVar(value=datetime.now().strftime('%Y'))
        self.template_type = tk.StringVar(value="广州制造厂模板")
        self.temp_files = []  # 用于清理临时文件
        
        # 创建界面
        self.create_widgets()
    
    def compress_image(self, image_path, max_size_kb=500):
        """
        压缩图片，全部转为JPEG，统一压缩
        
        Args:
            image_path: 原图路径
            max_size_kb: 最大文件大小（KB）
            
        Returns:
            压缩后图片的路径（如果不需要压缩，返回原图路径）
        """
        try:
            # 打开图片
            img = Image.open(image_path)
            
            # 如果是PNG等，先转成RGB
            if img.mode in ('RGBA', 'P'):
                img = img.convert('RGB')
            
            # 获取原图尺寸
            original_width, original_height = img.size
            
            # 创建临时文件
            temp_dir = tempfile.gettempdir()
            temp_filename = f"compressed_{os.path.splitext(os.path.basename(image_path))[0]}.jpg"
            temp_path = os.path.join(temp_dir, temp_filename)
            
            # 统一压缩逻辑：尺寸最大800px，质量85%
            max_dim = 800
            if original_width > max_dim or original_height > max_dim:
                ratio = min(max_dim / original_width, max_dim / original_height)
                new_width = int(original_width * ratio)
                new_height = int(original_height * ratio)
                try:
                    resized_img = img.resize((new_width, new_height), getattr(Image, 'Resampling', Image).LANCZOS)
                except:
                    resized_img = img.resize((new_width, new_height), Image.LANCZOS)
            else:
                resized_img = img.copy()
            
            # 保存为JPEG
            resized_img.save(temp_path, format='JPEG', quality=85, optimize=True)
            
            # 计算压缩效果
            original_size = os.path.getsize(image_path) / 1024
            new_size = os.path.getsize(temp_path) / 1024
            print(f"  {os.path.basename(image_path)}: {original_size:.1f}KB → {new_size:.1f}KB")
            
            self.temp_files.append(temp_path)
            return temp_path
            
        except Exception as e:
            print(f"  ❌ 压缩图片失败 {os.path.basename(image_path)}: {str(e)}")
            import traceback
            traceback.print_exc()
            return image_path  # 失败的话返回原图
    
    def create_widgets(self):
        # 标题
        title_frame = tk.Frame(self.root)
        title_frame.pack(pady=20)
        title_label = tk.Label(title_frame, text="月度质量问题报告生成器", font=("微软雅黑", 16, "bold"))
        title_label.pack()
        
        # 输入区域
        input_frame = tk.Frame(self.root)
        input_frame.pack(pady=10, fill=tk.X, padx=20)
        
        # 月份和年份
        date_frame = tk.Frame(input_frame)
        date_frame.pack(pady=5)
        
        year_label = tk.Label(date_frame, text="年份:", width=10, anchor='e')
        year_label.grid(row=0, column=0, padx=5)
        year_entry = tk.Entry(date_frame, textvariable=self.year, width=10)
        year_entry.grid(row=0, column=1, padx=5)
        
        month_label = tk.Label(date_frame, text="月份:", width=10, anchor='e')
        month_label.grid(row=0, column=2, padx=5)
        month_entry = tk.Entry(date_frame, textvariable=self.month, width=10)
        month_entry.grid(row=0, column=3, padx=5)
        
        # 模板路径
        template_frame = tk.Frame(input_frame)
        template_frame.pack(pady=5, fill=tk.X)
        
        template_label = tk.Label(template_frame, text="模板文件:", width=10, anchor='e')
        template_label.grid(row=0, column=0, padx=5)
        template_entry = tk.Entry(template_frame, textvariable=self.template_path, width=40)
        template_entry.grid(row=0, column=1, padx=5)
        template_button = tk.Button(template_frame, text="浏览", command=self.browse_template)
        template_button.grid(row=0, column=2, padx=5)
        
        # 模板类型选择
        template_type_frame = tk.Frame(input_frame)
        template_type_frame.pack(pady=5, fill=tk.X)
        
        template_type_label = tk.Label(template_type_frame, text="模板类型:", width=10, anchor='e')
        template_type_label.grid(row=0, column=0, padx=5)
        self.template_type_combo = tk.OptionMenu(template_type_frame, self.template_type, "广州制造厂模板", "集团模板")
        self.template_type_combo.grid(row=0, column=1, padx=5, sticky='w')
        
        # 图片路径
        images_frame = tk.Frame(input_frame)
        images_frame.pack(pady=5, fill=tk.X)
        
        images_label = tk.Label(images_frame, text="图片文件夹:", width=10, anchor='e')
        images_label.grid(row=0, column=0, padx=5)
        images_entry = tk.Entry(images_frame, textvariable=self.images_path, width=40)
        images_entry.grid(row=0, column=1, padx=5)
        images_button = tk.Button(images_frame, text="浏览", command=self.browse_images)
        images_button.grid(row=0, column=2, padx=5)
        
        # 输出路径
        output_frame = tk.Frame(input_frame)
        output_frame.pack(pady=5, fill=tk.X)
        
        output_label = tk.Label(output_frame, text="输出路径:", width=10, anchor='e')
        output_label.grid(row=0, column=0, padx=5)
        output_entry = tk.Entry(output_frame, textvariable=self.output_path, width=40)
        output_entry.grid(row=0, column=1, padx=5)
        output_button = tk.Button(output_frame, text="浏览", command=self.browse_output)
        output_button.grid(row=0, column=2, padx=5)
        
        # 进度条
        self.progress_frame = tk.Frame(self.root)
        self.progress_frame.pack(pady=10, fill=tk.X, padx=20)
        self.progress_bar = Progressbar(self.progress_frame, orient=tk.HORIZONTAL, length=100, mode='determinate')
        self.progress_bar.pack(fill=tk.X)
        
        # 生成按钮
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=20)
        generate_button = tk.Button(button_frame, text="生成报告", command=self.generate_report, width=20, height=2, font=("微软雅黑", 10))
        generate_button.pack()
    
    def browse_template(self):
        file_path = filedialog.askopenfilename(
            title="选择模板文件",
            filetypes=[("PowerPoint文件", "*.pptx"), ("所有文件", "*.*")]
        )
        if file_path:
            self.template_path.set(file_path)
            # 自动识别模板类型
            filename = os.path.basename(file_path)
            if "工厂" in filename:
                self.template_type.set("广州制造厂模板")
                print(f"检测到模板文件包含'工厂'，自动设置为：广州制造厂模板")
            else:
                self.template_type.set("集团模板")
                print(f"自动设置模板类型为：集团模板")
            # 强制刷新界面更新
            self.root.update_idletasks()
    
    def browse_images(self):
        folder_path = filedialog.askdirectory(title="选择图片文件夹")
        if folder_path:
            self.images_path.set(folder_path)
    
    def browse_output(self):
        folder_path = filedialog.askdirectory(title="选择输出路径")
        if folder_path:
            self.output_path.set(folder_path)
    
    def generate_report(self):
        # 验证输入
        if not self.template_path.get():
            messagebox.showerror("错误", "请选择模板文件")
            return
        if not self.images_path.get():
            messagebox.showerror("错误", "请选择图片文件夹")
            return
        if not self.output_path.get():
            messagebox.showerror("错误", "请选择输出路径")
            return
        
        # 设置日志文件
        log_path = os.path.join(self.output_path.get(), f"月报生成日志_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
        log_file = None
        try:
            log_file = open(log_path, 'w', encoding='utf-8')
            tee = Tee(sys.stdout, log_file)
            sys.stdout = tee
            
            print("=" * 50)
            print("开始生成月报")
            print(f"模板文件: {self.template_path.get()}")
            print(f"图片文件夹: {self.images_path.get()}")
            print(f"输出路径: {self.output_path.get()}")
            print(f"日志文件: {log_path}")
            print(f"年份: {self.year.get()}, 月份: {self.month.get()}")
            print("=" * 50)
            
            # 更新进度条
            self.progress_bar['value'] = 0
            self.root.update_idletasks()
            
            # 读取模板
            print("正在读取模板文件...")
            prs = Presentation(self.template_path.get())
            self.progress_bar['value'] = 10
            self.root.update_idletasks()
            print(f"模板读取成功，共 {len(prs.slides)} 张幻灯片")
            
            # 分类图片
            print("开始分类图片...")
            image_categories, total_found_images = self.categorize_images()
            self.progress_bar['value'] = 30
            self.root.update_idletasks()
            
            # 处理幻灯片
            print("开始处理幻灯片...")
            selected_template_type = self.template_type.get()
            total_generated_images, original_pictures_count, total_cleared_pictures = self.process_slides(prs, image_categories, selected_template_type)
            self.progress_bar['value'] = 80
            self.root.update_idletasks()
            
            # 更新标题
            print("更新标题...")
            self.update_title(prs)
            self.progress_bar['value'] = 90
            self.root.update_idletasks()
            
            # 保存文件
            selected_template_type = self.template_type.get()
            if selected_template_type == "集团模板":
                output_file = os.path.join(
                    self.output_path.get(), 
                    f"亚太事业部工作质量问题{self.year.get()}年{self.month.get()}月报告.pptx"
                )
            else:
                output_file = os.path.join(
                    self.output_path.get(), 
                    f"亚太事业部广州制造厂{self.year.get()}年{self.month.get()}月质量问题报告.pptx"
                )
            print(f"保存文件到: {output_file}")
            prs.save(output_file)
            self.progress_bar['value'] = 100
            self.root.update_idletasks()
            
            print("=" * 50)
            print("月报生成完成!")
            print(f"模板原有照片: {original_pictures_count} 张")
            print(f"清除模板照片: {total_cleared_pictures} 张")
            print(f"文件夹中找到: {total_found_images} 张问题照片")
            print(f"最终生成: {total_generated_images} 张问题照片")
            if total_found_images == total_generated_images:
                print("✓ 所有照片都已成功生成!")
            else:
                print(f"⚠ 警告: 有 {total_found_images - total_generated_images} 张照片未生成!")
            print("=" * 50)
            
            messagebox.showinfo("成功", f"报告已生成:\n{output_file}\n日志已保存到:\n{log_path}")
        except Exception as e:
            import traceback
            print("=" * 50)
            print(f"生成报告时出错: {str(e)}")
            print("详细错误信息:")
            traceback.print_exc()
            print("=" * 50)
            
            messagebox.showerror("错误", f"生成报告时出错:\n{str(e)}\n\n日志已保存到:\n{log_path}")
        finally:
            # 确保总是关闭日志文件并恢复 stdout
            if sys.stdout != sys.__stdout__:
                sys.stdout = sys.__stdout__
            if log_file is not None:
                log_file.close()
    
    def categorize_images(self):
        categories = {
            "制程问题": {
                "机加问题": [],
                "错漏装": [],
                "组装不良": [],
                "外观不良": [],
                "包装不良": [],
                "其他": []
            },
            "成品问题": {
                "机加问题": [],
                "错漏装": [],
                "组装不良": [],
                "外观不良": [],
                "包装不良": [],
                "其他": []
            }
        }
        
        # 遍历图片文件夹
        base_path = self.images_path.get()
        
        print(f"正在扫描图片文件夹: {base_path}")
        
        # 处理制程问题
        process_path = os.path.join(base_path, "01.制程问题")
        print(f"制程问题路径: {process_path}, 存在: {os.path.exists(process_path)}")
        
        if os.path.exists(process_path):
            self.collect_images_for_categories(process_path, categories["制程问题"], "制程问题", is_top_level=True)
        
        # 处理成品问题
        product_path = os.path.join(base_path, "02.成品问题")
        print(f"成品问题路径: {product_path}, 存在: {os.path.exists(product_path)}")
        
        if os.path.exists(product_path):
            self.collect_images_for_categories(product_path, categories["成品问题"], "成品问题", is_top_level=True)
        
        # 对图片进行排序
        def sort_images(images):
            """对图片列表进行排序，相同名称的图片中，没有后缀的排在前面，然后是有-1、-2等后缀的按数字顺序排列"""
            def get_sort_key(image_info):
                _, image_name = image_info
                # 提取基础名称（去除扩展名）
                base_name = image_name.split('.')[0]
                
                # 检查是否有数字后缀
                parts = base_name.split('_')
                last_part = parts[-1]
                
                # 尝试提取数字后缀
                if '-' in last_part:
                    suffix_parts = last_part.split('-')
                    if len(suffix_parts) > 1 and suffix_parts[-1].isdigit():
                        # 有数字后缀
                        base_without_suffix = '_'.join(parts[:-1]) + '_' + '-'.join(suffix_parts[:-1])
                        suffix = int(suffix_parts[-1])
                        return (base_without_suffix, 1, suffix)
                
                # 没有数字后缀
                return (base_name, 0, 0)
            
            return sorted(images, key=get_sort_key)
        
        # 对每个类别的图片进行排序
        for main_cat, subcats in categories.items():
            for sub_cat, images in subcats.items():
                categories[main_cat][sub_cat] = sort_images(images)
        
        # 打印统计信息
        total_images = 0
        for main_cat, subcats in categories.items():
            for sub_cat, images in subcats.items():
                count = len(images)
                total_images += count
                if count > 0:
                    print(f"{main_cat} - {sub_cat}: {count} 张图片")
        
        print(f"总共找到 {total_images} 张图片")
        
        return categories, total_images
    
    def collect_images_recursive(self, folder_path, image_list, main_category, sub_category):
        """递归收集文件夹中的所有图片"""
        if not os.path.exists(folder_path):
            print(f"文件夹不存在: {folder_path}")
            return
        
        print(f"正在扫描文件夹: {folder_path}")
        
        try:
            items = os.listdir(folder_path)
            print(f"文件夹 {folder_path} 包含 {len(items)} 个项目")
            
            for item in items:
                item_path = os.path.join(folder_path, item)
                
                if os.path.isfile(item_path):
                    # 检查是否是图片文件
                    if item.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.gif')):
                        image_list.append((item_path, item))
                        print(f"找到图片: {main_category} - {sub_category} - {item}")
                elif os.path.isdir(item_path):
                    print(f"发现子文件夹: {item}")
                    # 递归处理子文件夹
                    self.collect_images_recursive(item_path, image_list, main_category, sub_category)
        except Exception as e:
            print(f"扫描文件夹时出错 {folder_path}: {str(e)}")
    
    def collect_images_for_categories(self, folder_path, categories_dict, main_category, is_top_level=True, current_category=None):
        """递归遍历文件夹，收集分类目录下的所有图片"""
        if not os.path.exists(folder_path):
            print(f"文件夹不存在: {folder_path}")
            return
        
        try:
            items = os.listdir(folder_path)
        except Exception as e:
            print(f"无法读取文件夹 {folder_path}: {str(e)}")
            return
        
        for item in items:
            item_path = os.path.join(folder_path, item)
            
            if os.path.isfile(item_path):
                # 如果是图片文件，添加到当前分类
                if item.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.gif')):
                    target_category = current_category if current_category else "其他"
                    categories_dict[target_category].append((item_path, item))
                    print(f"找到图片: {main_category} - {target_category} - {item}")
            
            elif os.path.isdir(item_path):
                # 解析子目录名称（只在顶层执行）
                if is_top_level:
                    # 检查是否是分类目录
                    if item == "01.机加问题":
                        category = "机加问题"
                    elif item == "02.错漏装":
                        category = "错漏装"
                    elif item == "03.组装不良":
                        category = "组装不良"
                    elif item == "04.外观不良":
                        category = "外观不良"
                    elif item == "05.包装不良":
                        category = "包装不良"
                    elif item == "06.其他":
                        category = "其他"
                    else:
                        # 不是分类目录，可能是直接的项目文件夹
                        print(f"发现项目/子文件夹: {item}，作为其他分类处理")
                        # 直接收集图片到其他分类
                        self.collect_images_recursive(item_path, categories_dict["其他"], main_category, item)
                        continue
                    
                    # 收集分类目录下的所有图片（包括子文件夹）
                    print(f"收集分类目录: {item}")
                    self.collect_images_recursive(item_path, categories_dict[category], main_category, category)
                else:
                    # 非顶层目录，直接收集图片
                    print(f"发现项目/子文件夹: {item}，保持当前分类 {current_category}")
                    # 直接调用collect_images_recursive收集图片，而不是继续递归调用collect_images_for_categories
                    self.collect_images_recursive(item_path, categories_dict[current_category], main_category, item)
    
    def process_slides(self, prs, image_categories, template_type="原模板"):
        print(f"模板共有 {len(prs.slides)} 张幻灯片")
        print(f"使用模板类型: {template_type}")
        
        # 统计模板中原有照片数量
        original_pictures_count = 0
        for slide in prs.slides:
            for shape in slide.shapes:
                if shape.shape_type == 13:  # 13 is picture
                    original_pictures_count += 1
        print(f"模板中原有照片数量: {original_pictures_count}")
        
        # 统计实际生成的图片数量
        total_generated_images = 0
        # 统计清除的照片数量
        total_cleared_pictures = 0
        
        # 根据模板类型选择不同的幻灯片映射
        if template_type == "集团模板":
            # 新模板：亚太事业部工作质量问题2026年xx月报告模板
            # 制程问题：第12-16张幻灯片对应6个分类
            process_slides_map = {
                "机加问题": 11,  # 第12张幻灯片（索引11）- 2.品控检查加工质量重点问题：（制程问题：机加问题）
                "错漏装": 12,    # 第13张幻灯片（索引12）- 2.品控检查加工质量重点问题：（制程问题：错漏装）
                "组装不良": 13,  # 第14张幻灯片（索引13）- 2.品控检查加工质量重点问题：（制程问题：组装不良）
                "外观不良": 14,  # 第15张幻灯片（索引14）- 2.品控检查加工质量重点问题：（制程问题：外观不良）
                "包装不良": 15,  # 第16张幻灯片（索引15）- 2.品控检查加工质量重点问题：（制程问题：包装不良）
                "其他": 16       # 第17张幻灯片（索引16）- 2.品控检查加工质量重点问题：（制程问题：其他）
            }
            
            # 成品问题：第17-22张幻灯片对应6个分类
            product_slides_map = {
                "机加问题": 16,  # 第17张幻灯片（索引16）- 2.品控检查加工质量重点问题：（成品问题：机加问题）
                "错漏装": 17,    # 第18张幻灯片（索引17）- 2.品控检查加工质量重点问题：（成品问题：错漏装）
                "组装不良": 18,  # 第19张幻灯片（索引18）- 2.品控检查加工质量重点问题：（成品问题：组装不良）
                "外观不良": 19,  # 第20张幻灯片（索引19）- 2.品控检查加工质量重点问题：（成品问题：外观不良）
                "包装不良": 20,  # 第21张幻灯片（索引20）- 2.品控检查加工质量重点问题：（成品问题：包装不良）
                "包装过程": 26,  # 第27张幻灯片（索引26）- 包装问题照片（包装过程）
                "包装完成": 27,  # 第28张幻灯片（索引27）- 包装问题照片（包装完成）
                "其他": 21       # 第22张幻灯片（索引21）- 2.品控检查加工质量重点问题：（成品问题：其他）
            }
        else:
            # 原模板：亚太事业部广州制造厂2026年xx月质量问题报告
            # 制程问题：第6-11张幻灯片对应6个分类
            process_slides_map = {
                "机加问题": 5,   # 第6张幻灯片（索引5）- 标题：第1部分：01.机加问题
                "错漏装": 6,     # 第7张幻灯片（索引6）- 标题：第1部分：02.错漏装
                "组装不良": 7,   # 第8张幻灯片（索引7）- 标题：第1部分：03.组装不良
                "外观不良": 8,   # 第9张幻灯片（索引8）- 标题：第1部分：04.外观不良
                "包装不良": 9,   # 第10张幻灯片（索引9）- 标题：第1部分：05.包装不良
                "其他": 10       # 第11张幻灯片（索引10）- 标题：第1部分：06.其他
            }
            
            # 成品问题：第13-18张幻灯片对应6个分类
            product_slides_map = {
                "机加问题": 12,  # 第13张幻灯片（索引12）- 标题：第2部分：01.机加问题
                "错漏装": 13,    # 第14张幻灯片（索引13）- 标题：第2部分：02.错漏装
                "组装不良": 14,  # 第15张幻灯片（索引14）- 标题：第2部分：03.组装不良
                "外观不良": 15,  # 第16张幻灯片（索引15）- 标题：第2部分：04.外观不良
                "包装不良": 16,  # 第17张幻灯片（索引16）- 标题：第2部分：05.包装不良
                "其他": 17       # 第18张幻灯片（索引17）- 标题：第2部分：06.其他
            }
        
        # 处理成品问题
        print("\n开始处理成品问题...")
        # 从后往前处理成品问题，避免索引偏移
        product_categories = list(image_categories["成品问题"].items())
        product_categories.reverse()  # 反转列表，从后往前处理
        
        for category, images in product_categories:
            if images:
                print(f"处理成品问题 - {category}: {len(images)} 张图片")
                
                # 获取对应的幻灯片索引
                base_slide_index = product_slides_map.get(category)
                if base_slide_index is None:
                    print(f"警告: 未找到 {category} 对应的幻灯片")
                    continue
                
                # 检查幻灯片是否存在
                if base_slide_index >= len(prs.slides):
                    print(f"警告: 模板幻灯片不足，跳过 {category}")
                    continue
                
                # 获取基础幻灯片
                base_slide = prs.slides[base_slide_index]
                print(f"基础幻灯片: 第 {base_slide_index + 1} 张幻灯片（标题: {base_slide.shapes.title.text if base_slide.shapes.title else '无'}")
                
                # 先对图片进行分组
                print(f"开始分组 {len(images)} 张图片")
                image_groups = self.group_images_by_issue(images)
                print(f"图片分组完成，共 {len(image_groups)} 组")
                
                # 计算需要的幻灯片数量（考虑每个分组内超过3张图片需要的额外幻灯片）
                total_pages = 0
                for group in image_groups:
                    group_size = len(group)
                    # 每个分组需要的幻灯片数 = (图片数 + 2) // 3
                    pages_needed = (group_size + 2) // 3
                    total_pages += pages_needed
                print(f"需要 {total_pages} 页幻灯片")
                
                # 准备幻灯片列表
                slides = []
                
                # 处理第一页（使用原幻灯片）
                slides.append(base_slide)
                # 清除原幻灯片的图片和改进措施文本框
                cleared = self.clear_slide_content(base_slide)
                total_cleared_pictures += cleared
                
                # 为额外的页面创建新幻灯片
                if total_pages > 1:
                    # 计算插入位置（在基础幻灯片后面）
                    insert_index = base_slide_index + 1
                    
                    for i in range(1, total_pages):
                        # 在正确的位置插入新幻灯片
                        new_slide = self.insert_duplicate_slide(prs, base_slide, insert_index, template_type)
                        # 清除新幻灯片中的图片
                        cleared = self.clear_slide_content(new_slide)
                        total_cleared_pictures += cleared
                        slides.append(new_slide)
                        insert_index += 1
                        print(f"创建第 {i+1} 页幻灯片: 第 {insert_index} 张幻灯片，清除了 {cleared} 张图片")
                
                # 分配图片到各个幻灯片
                generated = self.distribute_images_to_slides(slides, image_groups, template_type)
                total_generated_images += generated
            else:
                print(f"成品问题 - {category}: 无图片，跳过")
        
        # 处理制程问题
        print("\n开始处理制程问题...")
        # 从后往前处理制程问题，避免索引偏移
        process_categories = list(image_categories["制程问题"].items())
        process_categories.reverse()  # 反转列表，从后往前处理
        
        for category, images in process_categories:
            if images:
                print(f"处理制程问题 - {category}: {len(images)} 张图片")
                
                # 获取对应的幻灯片索引
                base_slide_index = process_slides_map.get(category)
                if base_slide_index is None:
                    print(f"警告: 未找到 {category} 对应的幻灯片")
                    continue
                
                # 检查幻灯片是否存在
                if base_slide_index >= len(prs.slides):
                    print(f"警告: 模板幻灯片不足，跳过 {category}")
                    continue
                
                # 获取基础幻灯片
                base_slide = prs.slides[base_slide_index]
                print(f"基础幻灯片: 第 {base_slide_index + 1} 张幻灯片（标题: {base_slide.shapes.title.text if base_slide.shapes.title else '无'}")
                
                # 先对图片进行分组
                print(f"开始分组 {len(images)} 张图片")
                image_groups = self.group_images_by_issue(images)
                print(f"图片分组完成，共 {len(image_groups)} 组")
                
                # 计算需要的幻灯片数量（考虑每个分组内超过3张图片需要的额外幻灯片）
                total_pages = 0
                for group in image_groups:
                    group_size = len(group)
                    # 每个分组需要的幻灯片数 = (图片数 + 2) // 3
                    pages_needed = (group_size + 2) // 3
                    total_pages += pages_needed
                print(f"需要 {total_pages} 页幻灯片")
                
                # 准备幻灯片列表
                slides = []
                
                # 处理第一页（使用原幻灯片）
                slides.append(base_slide)
                # 清除原幻灯片的图片和改进措施文本框
                cleared = self.clear_slide_content(base_slide)
                total_cleared_pictures += cleared
                
                # 为额外的页面创建新幻灯片
                if total_pages > 1:
                    # 计算插入位置（在基础幻灯片后面）
                    insert_index = base_slide_index + 1
                    
                    for i in range(1, total_pages):
                        # 在正确的位置插入新幻灯片
                        new_slide = self.insert_duplicate_slide(prs, base_slide, insert_index, template_type)
                        # 清除新幻灯片中的图片
                        cleared = self.clear_slide_content(new_slide)
                        total_cleared_pictures += cleared
                        slides.append(new_slide)
                        insert_index += 1
                        print(f"创建第 {i+1} 页幻灯片: 第 {insert_index} 张幻灯片，清除了 {cleared} 张图片")
                
                # 分配图片到各个幻灯片
                generated = self.distribute_images_to_slides(slides, image_groups, template_type)
                total_generated_images += generated
            else:
                print(f"制程问题 - {category}: 无图片，跳过")
        
        print(f"\n处理完成，模板现在共有 {len(prs.slides)} 张幻灯片")
        return total_generated_images, original_pictures_count, total_cleared_pictures
    
    def clear_slide_content(self, slide):
        # 清除幻灯片中的图片，但保留改进措施文本框
        # 保留标题和地址信息
        shapes_to_remove = []
        
        for shape in slide.shapes:
            # 清除图片
            if shape.shape_type == 13:  # 13 is picture
                shapes_to_remove.append(shape)
        
        # 删除标记的形状
        for shape in shapes_to_remove:
            slide.shapes._spTree.remove(shape._element)
        
        print(f"已清除 {len(shapes_to_remove)} 个形状（仅图片）")
        return len(shapes_to_remove)
    
    def insert_duplicate_slide(self, prs, slide, insert_index=None, template_type="广州制造厂模板"):
        """复制幻灯片，根据模板类型使用不同策略"""
        try:
            # 新建同布局幻灯片
            new_slide = prs.slides.add_slide(slide.slide_layout)
            
            if template_type == "集团模板":
                # 集团模板：完美方案！不复制XML，只读取信息，用API重新创建！
                # 这样100%避免ID冲突！
                success_count = 0
                for shp in slide.shapes:
                    # 跳过图片
                    if hasattr(shp, 'shape_type') and shp.shape_type == 13:
                        continue
                    
                    # 占位符：如果有文本也复制
                    if hasattr(shp, 'is_placeholder') and shp.is_placeholder:
                        # 检查是否有文本，没有的话跳过
                        if not (hasattr(shp, 'text') and shp.text.strip()):
                            continue
                    
                    try:
                        # 用API重新创建文本框
                        self._recreate_shape(new_slide, shp)
                        success_count += 1
                    except Exception as e:
                        print(f"警告: 重新创建形状失败（集团模板）: {str(e)}")
                        import traceback
                        traceback.print_exc()
                        # 失败也继续，不要影响其他形状
                
                print(f"集团模板：成功重新创建 {success_count} 个形状")
            else:
                # 工厂模板：使用直接复制XML元素的方法，确保文本框等形状完整
                # 清空默认占位符
                for shp in list(new_slide.shapes):
                    new_slide.shapes._spTree.remove(shp._element)
                
                for shp in slide.shapes:
                    # 跳过图片
                    if hasattr(shp, 'shape_type') and shp.shape_type == 13:
                        continue
                    
                    try:
                        # 直接复制形状元素
                        new_element = shp._element
                        # 克隆元素
                        from copy import deepcopy
                        cloned_element = deepcopy(new_element)
                        # 添加到新幻灯片
                        new_slide.shapes._spTree.append(cloned_element)
                    except Exception as e:
                        print(f"警告: 复制形状失败: {str(e)}")
                        import traceback
                        traceback.print_exc()
            
            # 调整顺序
            if insert_index is not None:
                sldIdLst = list(prs.slides._sldIdLst)
                last_id = sldIdLst.pop()
                sldIdLst.insert(insert_index, last_id)
                prs.slides._sldIdLst[:] = sldIdLst
            
            return new_slide
        except Exception as e:
            print(f"创建新幻灯片失败: {str(e)}")
            import traceback
            traceback.print_exc()
            # 备用方法：直接添加幻灯片
            return prs.slides.add_slide(slide.slide_layout)
    
    def _recreate_shape(self, new_slide, source_shape):
        """用API重新创建形状（不复制XML），100%避免ID冲突！"""
        try:
            # 获取基本几何信息
            left = source_shape.left
            top = source_shape.top
            width = source_shape.width
            height = source_shape.height
            
            # 根据形状类型处理
            shape_type = source_shape.shape_type
            if hasattr(source_shape, 'has_text_frame') and source_shape.has_text_frame:
                # 创建文本框
                text_box = new_slide.shapes.add_textbox(left, top, width, height)
                text_frame = text_box.text_frame
                
                # 强制文本框透明（去掉边框和填充）
                try:
                    text_box.fill.background()  # 透明填充
                    text_box.line.fill.background()  # 透明边框
                except:
                    pass
                
                # 复制文本（简单版，不复杂处理段落）
                if hasattr(source_shape, 'text'):
                    text_frame.text = source_shape.text
                
                # 尝试简单设置第一个段落的格式
                try:
                    if hasattr(source_shape, 'text_frame') and len(source_shape.text_frame.paragraphs) > 0 and len(text_frame.paragraphs) > 0:
                        source_para = source_shape.text_frame.paragraphs[0]
                        target_para = text_frame.paragraphs[0]
                        
                        # 复制对齐方式
                        if hasattr(source_para, 'alignment'):
                            target_para.alignment = source_para.alignment
                        
                        # 复制字体
                        if hasattr(source_para, 'font'):
                            source_font = source_para.font
                            target_font = target_para.font
                            if hasattr(source_font, 'name'):
                                target_font.name = source_font.name
                            if hasattr(source_font, 'size'):
                                target_font.size = source_font.size
                            if hasattr(source_font, 'bold'):
                                target_font.bold = source_font.bold
                            if hasattr(source_font, 'italic'):
                                target_font.italic = source_font.italic
                            if hasattr(source_font, 'underline'):
                                target_font.underline = source_font.underline
                            
                            # 复制字体颜色（加强版）
                            if hasattr(source_font, 'color'):
                                try:
                                    if hasattr(source_font.color, 'rgb'):
                                        rgb_val = source_font.color.rgb
                                        if rgb_val:
                                            target_font.color.rgb = rgb_val
                                except Exception as color_error:
                                    print(f"警告: 复制颜色失败: {color_error}")
                                    pass
                except Exception as format_error:
                    print(f"警告: 复制格式时出错：{format_error}")
                    pass
            
            else:
                # 如果不是文本框，尝试用 add_shape 创建
                try:
                    # 获取自动形状类型
                    auto_shape_type = 1  # 默认矩形
                    if hasattr(source_shape, 'auto_shape_type'):
                        auto_shape_type = source_shape.auto_shape_type
                    
                    # 创建形状
                    auto_shape = new_slide.shapes.add_shape(
                        auto_shape_type, left, top, width, height
                    )
                    
                    # 如果形状有文本，也加上
                    if hasattr(source_shape, 'text') and source_shape.text:
                        auto_shape.text = source_shape.text
                except Exception as auto_shape_error:
                    print(f"警告: 创建自动形状失败，退回到文本框：{auto_shape_error}")
                    # 退回到创建文本框
                    text_box = new_slide.shapes.add_textbox(left, top, width, height)
                    if hasattr(source_shape, 'text'):
                        text_box.text_frame.text = source_shape.text
        
        except Exception as e:
            print(f"警告: 重新创建形状时出错：{e}")
            import traceback
            traceback.print_exc()
            # 尝试创建最基本的文本框
            try:
                left = source_shape.left
                top = source_shape.top
                width = source_shape.width
                height = source_shape.height
                text_box = new_slide.shapes.add_textbox(left, top, width, height)
                if hasattr(source_shape, 'text'):
                    text_box.text_frame.text = source_shape.text
            except:
                pass
    
    def group_images_by_issue(self, images):
        """将图片按问题分组，相同问题的图片（只有-1、-2等后缀不同）归为一组"""
        groups = []
        current_group = []
        
        print(f"开始分组 {len(images)} 张图片")
        
        for i, (image_path, image_name) in enumerate(images):
            print(f"  处理图片: {image_name}")
            # 处理图片名称，移除-1、-2等后缀
            base_name = image_name.split('.')[0]
            print(f"  基础名称: {base_name}")
            if '-' in base_name:
                parts = base_name.split('-')
                print(f"  分割后: {parts}")
                # 检查最后一部分是否是数字
                if parts[-1].isdigit():
                    # 移除数字后缀
                    base_name = '-'.join(parts[:-1])
                    print(f"  移除数字后缀后: {base_name}")
            
            if not current_group:
                # 开始新组
                print(f"  开始新组: {base_name}")
                current_group.append((image_path, image_name, base_name))
            else:
                # 检查当前图片是否与组内图片属于同一问题
                _, _, group_base_name = current_group[0]
                print(f"  当前组基础名称: {group_base_name}")
                if base_name == group_base_name:
                    # 同一问题，添加到当前组
                    print(f"  同一问题，添加到组")
                    current_group.append((image_path, image_name, base_name))
                else:
                    # 不同问题，保存当前组并开始新组
                    print(f"  不同问题，保存当前组并开始新组")
                    groups.append(current_group)
                    current_group = [(image_path, image_name, base_name)]
        
        # 保存最后一组
        if current_group:
            print(f"  保存最后一组")
            groups.append(current_group)
        
        print(f"图片分组完成，共 {len(groups)} 组")
        for i, group in enumerate(groups):
            print(f"  第 {i+1} 组: {len(group)} 张图片")
            for j, (path, name, base) in enumerate(group):
                print(f"    [{j}] {name} (base: {base})")
        
        return groups
    
    def distribute_images_to_slides(self, slides, image_groups, template_type="原模板"):
        """将分组后的图片分配到各个幻灯片"""
        # 计算总图片数
        total_images = sum(len(group) for group in image_groups)
        print(f"开始分配 {total_images} 张图片到 {len(slides)} 张幻灯片")
        
        # 根据模板类型设置图片位置和大小
        if template_type == "集团模板":
            # 集团模板：更宽的幻灯片 (13.33 x 7.50 英寸)
            left = Inches(1.0)  # 左边距
            top = Inches(1.5)   # 上边距
            width = Inches(4.5)  # 图片宽度
            height = Inches(3.0)  # 图片高度
            spacing = Inches(0.3)  # 图片间距
        else:
            # 原模板 (10.00 x 7.50 英寸)
            left = Inches(0.75)  # 左边距
            top = Inches(1.5)   # 上边距
            width = Inches(4.0)  # 图片宽度
            height = Inches(3.0)  # 图片高度
            spacing = Inches(0.5)  # 图片间距
        
        current_slide_idx = 0
        processed_images = 0
        
        for group_idx, group in enumerate(image_groups):
            print(f"处理第 {group_idx + 1} 组图片，共 {len(group)} 张")
            
            # 每组最多3张图片，放在同一张幻灯片
            if current_slide_idx >= len(slides):
                print("警告: 幻灯片数量不足，跳过剩余图片")
                break
            
            slide = slides[current_slide_idx]
            print(f"  使用第 {current_slide_idx + 1} 页幻灯片")
            
            # 根据图片数量调整布局
            if len(group) == 1:
                # 1张图片：放左边，和两张照片时左边那一张位置一样
                current_left = left
                current_top = top
                
                image_path, image_name, _ = group[0]
                print(f"  放置图片: {image_name}")
                print(f"  图片路径: {image_path}")
                
                # 第一步：先添加图片（单独try块，失败不影响其他）
                pic = None
                try:
                    print(f"  尝试添加图片...")
                    # 先压缩图片
                    compressed_image_path = self.compress_image(image_path, max_size_kb=500)
                    pic = slide.shapes.add_picture(
                        compressed_image_path, current_left, current_top, width=width, height=height
                    )
                    processed_images += 1
                    print(f"成功添加图片 {processed_images}/{total_images}: {image_name}")
                except Exception as e:
                    print(f"❌ 添加图片失败 {image_name}: {str(e)}")
                    import traceback
                    traceback.print_exc()
                    continue
                
                # 第二步：添加文本框（单独try块，失败不影响图片
                if pic is not None:
                    try:
                        # 处理图片名称，添加描述
                        description = self.process_image_name(image_name)
                        
                        # 在图片下方添加描述文本框
                        text_left = current_left
                        text_top = current_top + height + Inches(0.1)
                        text_width = width
                        text_height = Inches(0.8)
                        
                        text_box = slide.shapes.add_textbox(
                            text_left, text_top, text_width, text_height
                        )
                        text_frame = text_box.text_frame
                        text_frame.word_wrap = True
                        text_frame.auto_size = None
                        text_frame.text = description
                        
                        # 设置文本格式
                        for paragraph in text_frame.paragraphs:
                            paragraph.alignment = 1  # 居中对齐
                            for run in paragraph.runs:
                                run.font.size = Pt(12)
                                run.font.name = "微软雅黑"
                    except Exception as e:
                        print(f"⚠️ 添加文本框失败（不影响图片）{image_name}: {str(e)}")
            elif len(group) == 2:
                # 2张图片：左右排版
                for col in range(2):
                    if col < len(group):
                        image_path, image_name, _ = group[col]
                        print(f"  放置图片: {image_name}")
                        
                        # 第一步：先添加图片
                        pic = None
                        try:
                            # 计算图片位置
                            # 集团模板：图片之间间距更小
                            current_left = left + col * (width + spacing)
                            current_top = top
                            
                            # 添加图片（先压缩）
                            compressed_image_path = self.compress_image(image_path, max_size_kb=500)
                            pic = slide.shapes.add_picture(
                                compressed_image_path, current_left, current_top, width=width, height=height
                            )
                            processed_images += 1
                            print(f"成功添加图片 {processed_images}/{total_images}: {image_name}")
                        except Exception as e:
                            print(f"❌ 添加图片失败 {image_name}: {str(e)}")
                            import traceback
                            traceback.print_exc()
                            continue
                        
                        # 第二步：只为第一张图片添加描述
                        if col == 0 and pic is not None:
                            try:
                                # 处理图片名称，添加描述
                                description = self.process_image_name(image_name)
                                
                                # 在图片下方添加描述文本框（覆盖整个宽度）
                                text_left = left
                                text_top = current_top + height + Inches(0.1)
                                text_width = width * 2 + spacing
                                text_height = Inches(0.8)
                                
                                text_box = slide.shapes.add_textbox(
                                    text_left, text_top, text_width, text_height
                                )
                                text_frame = text_box.text_frame
                                text_frame.word_wrap = True
                                text_frame.auto_size = None
                                text_frame.text = description
                                
                                # 设置文本格式
                                for paragraph in text_frame.paragraphs:
                                    paragraph.alignment = 1  # 居中对齐
                                    for run in paragraph.runs:
                                        run.font.size = Pt(12)
                                        run.font.name = "微软雅黑"
                            except Exception as e:
                                print(f"⚠️ 添加文本框失败（不影响图片）{image_name}: {str(e)}")
            elif len(group) >= 3:
                # 3张或更多图片：调整大小，3张并排
                # 集团模板：减小图片宽度，进一步减小间距
                if template_type == "集团模板":
                    small_width = Inches(3.0)  # 减小图片宽度
                    small_spacing = Inches(0.15)  # 减小间距（缩小一倍）
                    
                    # 调整第一张照片位置，往左移动更多，使整体效果居中
                    adjusted_left = left - Inches(0.4)  # 往左调整更多
                else:
                    small_width = Inches(3.0)  # 减小图片宽度
                    small_spacing = Inches(0.15)  # 减小间距（缩小一倍）
                    
                    # 调整第一张照片位置，往左移动更多，使整体效果居中
                    adjusted_left = left - Inches(0.4)  # 往左调整更多
                
                for i, (image_path, image_name, _) in enumerate(group[:3]):
                    print(f"  放置图片: {image_name}")
                    
                    # 第一步：先添加图片
                    pic = None
                    try:
                        # 计算图片位置（3张并排）
                        current_left = adjusted_left + i * (small_width + small_spacing)
                        current_top = top
                        
                        # 添加图片（使用减小的宽度，固定高度，先压缩）
                        compressed_image_path = self.compress_image(image_path, max_size_kb=500)
                        pic = slide.shapes.add_picture(
                            compressed_image_path, current_left, current_top, width=small_width, height=height
                        )
                        processed_images += 1
                        print(f"成功添加图片 {processed_images}/{total_images}: {image_name}")
                    except Exception as e:
                        print(f"❌ 添加图片失败 {image_name}: {str(e)}")
                        import traceback
                        traceback.print_exc()
                        continue
                    
                    # 第二步：只为第一张图片添加描述
                    if i == 0 and pic is not None:
                        try:
                            # 处理图片名称，添加描述
                            description = self.process_image_name(image_name)
                            
                            # 在图片下方添加描述文本框（居中显示一个描述）
                            text_left = adjusted_left
                            text_top = current_top + height + Inches(0.1)
                            text_width = small_width * 3 + small_spacing * 2
                            text_height = Inches(0.8)
                            
                            text_box = slide.shapes.add_textbox(
                                text_left, text_top, text_width, text_height
                            )
                            text_frame = text_box.text_frame
                            text_frame.word_wrap = True
                            text_frame.auto_size = None
                            text_frame.text = description
                            
                            # 设置文本格式
                            for paragraph in text_frame.paragraphs:
                                paragraph.alignment = 1  # 居中对齐
                                for run in paragraph.runs:
                                    run.font.size = Pt(12)
                                    run.font.name = "微软雅黑"
                        except Exception as e:
                            print(f"⚠️ 添加文本框失败（不影响图片）{image_name}: {str(e)}")
            
            # 新问题，使用新幻灯片
            current_slide_idx += 1
            
            # 如果组内图片超过3张，需要额外的幻灯片
            if len(group) > 3:
                remaining_images = group[3:]
                print(f"  组内图片超过3张，剩余 {len(remaining_images)} 张需要额外幻灯片")
                
                # 每3张图片一组，使用新幻灯片
                for i in range(0, len(remaining_images), 3):
                    if current_slide_idx >= len(slides):
                        print("警告: 幻灯片数量不足，跳过剩余图片")
                        break
                    
                    slide = slides[current_slide_idx]
                    print(f"  使用第 {current_slide_idx + 1} 页幻灯片放置剩余图片")
                    
                    sub_group = remaining_images[i:i+3]
                    # 3张图片：调整大小，3张并排
                    # 逻辑和第一页处理3张图片时完全一样
                    if template_type == "集团模板":
                        small_width = Inches(3.0)  # 减小图片宽度
                        small_spacing = Inches(0.15)  # 减小间距（缩小一倍）
                        
                        # 调整第一张照片位置，往左移动更多，使整体效果居中
                        adjusted_left = left - Inches(0.4)  # 往左调整更多
                    else:
                        small_width = Inches(3.0)  # 减小图片宽度
                        small_spacing = Inches(0.15)  # 减小间距（缩小一倍）
                        
                        # 调整第一张照片位置，往左移动更多，使整体效果居中
                        adjusted_left = left - Inches(0.4)  # 往左调整更多
                    
                    for j, (image_path, image_name, _) in enumerate(sub_group):
                        print(f"  放置图片: {image_name}")
                        
                        # 第一步：先添加图片
                        pic = None
                        try:
                            # 计算图片位置（3张并排）
                            current_left = adjusted_left + j * (small_width + small_spacing)
                            current_top = top
                            
                            # 添加图片（使用减小的宽度，固定高度，先压缩）
                            compressed_image_path = self.compress_image(image_path, max_size_kb=500)
                            pic = slide.shapes.add_picture(
                                compressed_image_path, current_left, current_top, width=small_width, height=height
                            )
                            processed_images += 1
                            print(f"成功添加图片 {processed_images}/{total_images}: {image_name}")
                        except Exception as e:
                            print(f"❌ 添加图片失败 {image_name}: {str(e)}")
                            import traceback
                            traceback.print_exc()
                            continue
                        
                        # 第二步：只为第一张图片添加描述
                        if j == 0 and pic is not None:
                            try:
                                # 处理图片名称，添加描述
                                description = self.process_image_name(image_name)
                                
                                # 在图片下方添加描述文本框（居中显示一个描述）
                                text_left = adjusted_left
                                text_top = current_top + height + Inches(0.1)
                                text_width = small_width * 3 + small_spacing * 2
                                text_height = Inches(0.8)
                                
                                text_box = slide.shapes.add_textbox(
                                    text_left, text_top, text_width, text_height
                                )
                                text_frame = text_box.text_frame
                                text_frame.word_wrap = True
                                text_frame.auto_size = None
                                text_frame.text = description
                                
                                # 设置文本格式
                                for paragraph in text_frame.paragraphs:
                                    paragraph.alignment = 1  # 居中对齐
                                    for run in paragraph.runs:
                                        run.font.size = Pt(12)
                                        run.font.name = "微软雅黑"
                            except Exception as e:
                                print(f"⚠️ 添加文本框失败（不影响图片）{image_name}: {str(e)}")
                    
                    current_slide_idx += 1
        
        # 统计所有幻灯片上的实际图片数量
        total_pictures_in_slides = 0
        for idx, slide in enumerate(slides):
            pic_count = 0
            for shape in slide.shapes:
                if shape.shape_type == 13:  # 13 is picture
                    pic_count += 1
            print(f"第 {idx + 1} 页幻灯片上有 {pic_count} 张图片")
            total_pictures_in_slides += pic_count
        
        print(f"完成分配图片，共处理 {processed_images} 张图片，幻灯片上实际有 {total_pictures_in_slides} 张图片")
        return processed_images
    
    def process_image_name(self, image_name):
        # 处理图片名称
        # 示例1: FUB_2025-08-18_成品问题_组装不良_胶损坏 -> FUB-胶损坏
        # 示例2: ZXJ-12-DYT-YB10-挂码螺钉长度用短-1.png -> ZXJ-12-DYT-YB10-挂码螺钉长度用短
        # 1. 移除文件扩展名
        name_without_ext = image_name.split('.')[0]
        
        # 2. 检查是否是新格式（使用连字符分隔）
        if '-' in name_without_ext and '_' not in name_without_ext:
            # 新格式：ZXJ-12-DYT-YB10-挂码螺钉长度用短-1
            parts = name_without_ext.split('-')
            
            # 检查最后一部分是否是数字（照片序号）
            if parts[-1].isdigit():
                # 移除最后的数字后缀
                return '-'.join(parts[:-1])
            else:
                # 没有数字后缀，直接返回
                return name_without_ext
        
        # 旧格式处理（使用下划线分隔）
        parts = name_without_ext.split('_')
        
        if not parts:
            return name_without_ext
        
        # 提取项目名称（第一部分）
        project_name = parts[0]
        
        # 提取问题描述（对应原名称的第5部分，即数组的第4个元素）
        if len(parts) >= 5:
            issue_description = parts[4]
        else:
            # 如果数组长度不足5，使用最后一部分
            issue_description = parts[-1]
        
        # 组合结果
        return f"{project_name}-{issue_description}"
    
    def update_title(self, prs):
        # 更新标题幻灯片中的月份
        title_slide = prs.slides[0]
        
        for shape in title_slide.shapes:
            if shape.has_text_frame:
                text_frame = shape.text_frame
                for paragraph in text_frame.paragraphs:
                    for run in paragraph.runs:
                        # 更新年份
                        if "2026" in run.text and "广州制造厂" in paragraph.text:
                            run.text = run.text.replace("2026", self.year.get())
                        # 更新月份（中文格式）
                        if "01" in run.text and "月份" in paragraph.text and len(run.text) <= 2:
                            run.text = run.text.replace("01", self.month.get())
                        # 更新英文月份
                        elif "Jan" in run.text:
                            month_map = {
                                "01": "Jan", "02": "Feb", "03": "Mar", "04": "Apr",
                                "05": "May", "06": "Jun", "07": "Jul", "08": "Aug",
                                "09": "Sep", "10": "Oct", "11": "Nov", "12": "Dec"
                            }
                            eng_month = month_map.get(self.month.get(), self.month.get())
                            run.text = run.text.replace("Jan", eng_month)
                        # 更新日期范围
                        elif "/" in run.text and "2026" in run.text:
                            # 格式: 01/01/2026- 31/01/2026
                            year = self.year.get()
                            month = self.month.get()
                            # 获取该月的天数
                            import calendar
                            days_in_month = calendar.monthrange(int(year), int(month))[1]
                            start_date = f"{month}/01/{year}"
                            end_date = f"{month}/{days_in_month}/{year}"
                            run.text = f"{start_date}- {end_date}"
        
        print("标题幻灯片已更新")

if __name__ == "__main__":
    root = tk.Tk()
    app = MonthlyReportGenerator(root)
    root.mainloop()