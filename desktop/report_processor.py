#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
报告处理核心模块
从 generate_report.py 提取的核心逻辑，用于 Flask 应用
"""

import os
import re
import tempfile
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt, Cm
from pptx.oxml.ns import qn
try:
    from pypinyin import lazy_pinyin
except ImportError:  # 未安装依赖时仍可生成，工厂拼音退化为内置映射
    lazy_pinyin = None


class ReportProcessor:
    def __init__(self):
        self.temp_files = []  # 用于清理临时文件
        pass
    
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
    
    def get_safe_image_path(self, image_path, skip_compression=False):
        """
        获取可以安全插入PPT的图片路径
        如果是webp格式，即使skip_compression=True，也需要转换为JPEG
        """
        # 检查是否是webp格式
        if image_path.lower().endswith('.webp'):
            print(f"检测到webp格式，需要转换为JPEG: {os.path.basename(image_path)}")
            return self.compress_image(image_path, max_size_kb=500)
        
        # 如果不是webp格式，按正常逻辑处理
        if skip_compression:
            return image_path
        else:
            return self.compress_image(image_path, max_size_kb=500)
    
    def categorize_images(self, base_path):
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
            },
            "原材料问题": {
                "机加问题": [],
                "错漏装": [],
                "组装不良": [],
                "外观不良": [],
                "包装不良": [],
                "其他": []
            }
        }
        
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

        # 处理原材料问题（只进工厂成品06.其他 / 集团附照片页 / 海外第4页）
        raw_path = os.path.join(base_path, "03.原材料问题")
        print(f"原材料问题路径: {raw_path}, 存在: {os.path.exists(raw_path)}")
        if os.path.exists(raw_path):
            self.collect_images_for_categories(raw_path, categories["原材料问题"], "原材料问题", is_top_level=True)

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
                    if item.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.webp')):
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
                if item.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.webp')):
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
    
    def process_slides(self, prs, image_categories, template_type="原模板", skip_compression=False):
        print(f"模板共有 {len(prs.slides)} 张幻灯片")
        print(f"使用模板类型: {template_type}")
        if skip_compression:
            print(f"跳过压缩: 前端已压缩图片")
        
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
            # 新模板（20页）：亚太事业部{工厂名}制造厂{年份}年{月份}月质量问题报告
            # 制程问题：第5-10张幻灯片对应6个分类（索引4-9）
            process_slides_map = {
                "机加问题": 4,   # 第5张幻灯片（索引4）- 标题：第1部分：01.机加问题
                "错漏装": 5,     # 第6张幻灯片（索引5）- 标题：第1部分：02.错漏装
                "组装不良": 6,   # 第7张幻灯片（索引6）- 标题：第1部分：03.组装不良
                "外观不良": 7,   # 第8张幻灯片（索引7）- 标题：第1部分：04.外观不良
                "包装不良": 8,   # 第9张幻灯片（索引8）- 标题：第1部分：05.包装不良
                "其他": 9        # 第10张幻灯片（索引9）- 标题：第1部分：06.其他
            }

            # 成品问题：第12-17张幻灯片对应6个分类（索引11-16）
            product_slides_map = {
                "机加问题": 11,  # 第12张幻灯片（索引11）- 标题：第2部分：01.机加问题
                "错漏装": 12,    # 第13张幻灯片（索引12）- 标题：第2部分：02.错漏装
                "组装不良": 13,  # 第14张幻灯片（索引13）- 标题：第2部分：03.组装不良
                "外观不良": 14,  # 第15张幻灯片（索引14）- 标题：第2部分：04.外观不良
                "包装不良": 15,  # 第16张幻灯片（索引15）- 标题：第2部分：05.包装不良
                "其他": 16       # 第17张幻灯片（索引16）- 标题：第2部分：06.其他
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
                print(f"基础幻灯片: 第 {base_slide_index + 1} 张幻灯片（标题: {base_slide.shapes.title.text if base_slide.shapes.title else '无'}）")
                
                # 先对图片进行分组
                print(f"开始分组 {len(images)} 张图片")
                image_groups = self.group_images_by_issue(images)
                print(f"图片分组完成，共 {len(image_groups)} 组")
                
                # 计算需要的幻灯片数量（制造厂模板按实际图片宽度规划，3张放不下会拆页）
                total_pages = 0
                for group in image_groups:
                    if template_type == "集团模板":
                        pages_needed = (len(group) + 2) // 3
                    else:
                        pages_needed = len(self._plan_factory_pages(group))
                    total_pages += pages_needed
                print(f"需要 {total_pages} 页幻灯片")
                
                # 准备幻灯片列表
                slides = []
                
                # 处理第一页（使用原幻灯片）
                slides.append(base_slide)
                # 清除原幻灯片的图片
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
                        print(f"创建第 {i + 1} 页幻灯片: 第 {insert_index} 张幻灯片，清除了 {cleared} 张图片")
                
                # 分配图片到各个幻灯片
                generated = self.distribute_images_to_slides(slides, image_groups, template_type, skip_compression)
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
                print(f"基础幻灯片: 第 {base_slide_index + 1} 张幻灯片（标题: {base_slide.shapes.title.text if base_slide.shapes.title else '无'}）")
                
                # 先对图片进行分组
                print(f"开始分组 {len(images)} 张图片")
                image_groups = self.group_images_by_issue(images)
                print(f"图片分组完成，共 {len(image_groups)} 组")
                
                # 计算需要的幻灯片数量（制造厂模板按实际图片宽度规划，3张放不下会拆页）
                total_pages = 0
                for group in image_groups:
                    if template_type == "集团模板":
                        pages_needed = (len(group) + 2) // 3
                    else:
                        pages_needed = len(self._plan_factory_pages(group))
                    total_pages += pages_needed
                print(f"需要 {total_pages} 页幻灯片")
                
                # 准备幻灯片列表
                slides = []
                
                # 处理第一页（使用原幻灯片）
                slides.append(base_slide)
                # 清除原幻灯片的图片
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
                        print(f"创建第 {i + 1} 页幻灯片: 第 {insert_index} 张幻灯片，清除了 {cleared} 张图片")
                
                # 分配图片到各个幻灯片
                generated = self.distribute_images_to_slides(slides, image_groups, template_type, skip_compression)
                total_generated_images += generated
            else:
                print(f"制程问题 - {category}: 无图片，跳过")

        # 集团模板：原材料问题填第8页表格，照片放第9页附照片页（可续页）
        if template_type == "集团模板" and image_categories.get("原材料问题"):
            raw_images = []
            for imgs in image_categories["原材料问题"].values():
                raw_images.extend(imgs)
            total_generated_images += self._process_group_raw(prs, raw_images, skip_compression)

        print(f"\n处理完成，模板现在共有 {len(prs.slides)} 张幻灯片")
        return total_generated_images, original_pictures_count, total_cleared_pictures

    def _fill_group_raw_table(self, slide, groups):
        """集团第8页原材料表格：只填工程名称(项目)与问题描述，其他列留空，最多填满数据行。"""
        for shape in slide.shapes:
            if not shape.has_table:
                continue
            table = shape.table
            if len(table.columns) < 5 or len(table.rows) < 2:
                continue
            filled = 0
            for row_idx in range(1, len(table.rows)):
                if filled >= len(groups):
                    break
                image_name = groups[filled][0][1]
                project, location, unit, line, desc = self.parse_issue_fields(image_name)
                for col, value in ((0, project), (3, desc)):
                    cell = table.cell(row_idx, col)
                    paras = cell.text_frame.paragraphs
                    if paras and paras[0].runs:
                        paras[0].runs[0].text = value
                        for r in paras[0].runs[1:]:
                            r.text = ''
                    elif paras:
                        paras[0].text = value
                    else:
                        cell.text = value
                    self._set_cell_font(cell, self.TABLE_FONT_NAME, self.TABLE_FONT_SIZE)
                filled += 1
            print(f"集团原材料表格已填写 {filled} 行（项目+问题描述）")
            return filled
        return 0

    def _process_group_raw(self, prs, raw_images, skip_compression=False):
        """集团模板原材料：第8页表格填项目/描述，第9页附照片页放照片，可续页。"""
        if not raw_images:
            return 0
        groups = self.group_images_by_issue(raw_images)
        if len(prs.slides) > 7:
            self._fill_group_raw_table(prs.slides[7], groups)
        if len(prs.slides) <= 8:
            print("警告: 集团模板缺少原材料附照片页（索引8）")
            return 0
        base_slide = prs.slides[8]
        pages = self._plan_factory_pages(raw_images)
        slides = [base_slide]
        insert_index = 9
        for i in range(1, len(pages)):
            new_slide = self.insert_duplicate_slide(prs, base_slide, insert_index, "集团模板")
            slides.append(new_slide)
            insert_index += 1
        for s in slides:
            self.clear_slide_content(s)
        processed = 0
        for slide, page_items in zip(slides, pages):
            for item, left, width in page_items:
                image_path, image_name = item[0], item[1]
                try:
                    self._add_factory_picture(slide, image_path, left, self._F_TOP, width, self._F_HEIGHT, skip_compression)
                    processed += 1
                except Exception as e:
                    print(f"❌ 集团原材料附照片失败 {image_name}: {e}")
        print(f"集团原材料附照片处理完成: {processed} 张 / {len(pages)} 页")
        return processed

    def process_overseas(self, prs, image_categories, skip_compression=False):
        """海外模板：制程+成品所有问题合并到第5页（索引4），每个问题一页，
        复用制造厂 16:9 照片布局 + 顶部7列表格。返回 (处理图片数, 页数, 0)。"""
        base_slide_index = 4
        if len(prs.slides) <= base_slide_index:
            print("警告: 海外模板页数不足5页，跳过")
            return 0, 0, 0
        base_slide = prs.slides[base_slide_index]
        print(f"海外模板基础页: 第 {base_slide_index + 1} 页")

        tagged = []
        for main_cat, proc_label in (("制程问题", "过程"), ("成品问题", "成品")):
            for subcat, images in image_categories.get(main_cat, {}).items():
                if not images:
                    continue
                for (path, name) in images:
                    tagged.append((path, name, proc_label, subcat))
        print(f"海外模板共收集 {len(tagged)} 张图片")

        groups = self._group_images_tagged(tagged)
        plans = []  # [(proc, subcat, continued, page_items), ...]
        for group in groups:
            proc, subcat, items = group
            pages = self._plan_factory_pages(items)
            for page_no, page_items in enumerate(pages):
                plans.append((proc, subcat, page_no > 0, page_items))

        total_pages = len(plans)
        slides = [base_slide]
        insert_index = base_slide_index + 1
        for i in range(1, total_pages):
            new_slide = self.insert_duplicate_slide(prs, base_slide, insert_index, "海外模板")
            slides.append(new_slide)
            insert_index += 1
            print(f"海外模板创建第 {i + 1} 页")

        for s in slides:
            self.clear_slide_content(s)

        processed = 0
        for slide, (proc, subcat, continued, page_items) in zip(slides, plans):
            for (image_path, image_name, _), left, width in page_items:
                try:
                    self._add_factory_picture(
                        slide, image_path, left, self._F_TOP,
                        width, self._F_HEIGHT, skip_compression
                    )
                    processed += 1
                except Exception as e:
                    print(f"❌ 添加海外模板图片失败 {image_name}: {e}")
            if page_items:
                try:
                    self._fill_overseas_table(
                        slide, proc, subcat, page_items[0][0][1], continued
                    )
                except Exception as e:
                    print(f"⚠️ 填写海外表格失败: {e}")
        print(f"海外模板处理完成: {processed} 张图片 / {total_pages} 页")
        return processed, 0, 0

    def _apply_overseas_titles(self, slides, factory_name):
        """把海外汇总第5页标题改成「（二）制造厂质量问题（工厂名）」，保留原字体格式。"""
        title = f'（二）制造厂质量问题（{factory_name}）'
        changed = 0
        for slide in slides:
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for para in shape.text_frame.paragraphs:
                    if '制造厂质量问题' in para.text:
                        self._replace_para_text(para, title)
                        changed += 1
        return changed

    def _fill_overseas_raw_table(self, slide, image_name):
        """海外第4页原材料5列表格：只填项目名称与质量问题描述，其他列留空。"""
        for shape in slide.shapes:
            if not shape.has_table:
                continue
            table = shape.table
            if len(table.rows) < 2 or len(table.columns) < 5:
                continue
            project, location, unit, line, desc = self.parse_issue_fields(image_name)
            for col, value in ((0, project), (3, desc)):
                cell = table.cell(1, col)
                paras = cell.text_frame.paragraphs
                if paras and paras[0].runs:
                    paras[0].runs[0].text = value
                    for r in paras[0].runs[1:]:
                        r.text = ''
                elif paras:
                    paras[0].text = value
                else:
                    cell.text = value
                self._set_cell_font(cell, self.TABLE_FONT_NAME, self.TABLE_FONT_SIZE)
            print(f"  海外原材料表格已填写: 项目={project}, 描述={desc}")
            return True
        print("  ⚠️ 未找到原材料5列表格")
        return False

    def _apply_overseas_raw_titles(self, slides, factory_name):
        """把海外原材料页标题改成「（一）原材料质量问题（工厂名）」。"""
        title = f'（一）原材料质量问题（{factory_name}）'
        changed = 0
        for slide in slides:
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for para in shape.text_frame.paragraphs:
                    if '原材料质量问题' in para.text:
                        self._replace_para_text(para, title)
                        changed += 1
        return changed

    def process_overseas_multi(self, prs, factory_groups, skip_compression=False):
        """海外汇总：第4页放原材料问题（每问题一页），第5页起放制程/成品问题。
        factory_groups: [(工厂名, 该工厂图片目录), ...]
        """
        if len(prs.slides) <= 4:
            print("警告: 海外模板页数不足5页，跳过")
            return 0, 0, 0
        raw_base = prs.slides[3]
        factory_base = prs.slides[4]

        # 先按工厂顺序收集原材料与制程/成品的页面计划
        raw_plans = []      # [(factory_name, continued, page_items), ...]
        factory_plans = []  # [(factory_name, proc, subcat, continued, page_items), ...]
        for factory_name, images_dir in factory_groups:
            print(f"\n海外汇总：处理工厂 [{factory_name}] {images_dir}")
            categories, found = self.categorize_images(images_dir)
            if not found:
                print(f"工厂 [{factory_name}] 没有图片，跳过")
                continue

            raw_images = []
            for imgs in categories.get("原材料问题", {}).values():
                raw_images.extend(imgs)
            if raw_images:
                for group in self.group_images_by_issue(raw_images):
                    for page_no, page_items in enumerate(self._plan_factory_pages(group)):
                        raw_plans.append((factory_name, page_no > 0, page_items))

            tagged = []
            for main_cat, proc_label in (("制程问题", "过程"), ("成品问题", "成品")):
                for subcat, images in categories.get(main_cat, {}).items():
                    for (path, name) in images:
                        tagged.append((path, name, proc_label, subcat))
            for proc, subcat, items in self._group_images_tagged(tagged):
                for page_no, page_items in enumerate(self._plan_factory_pages(items)):
                    factory_plans.append((factory_name, proc, subcat, page_no > 0, page_items))
        print(f"海外汇总页数计划: 原材料 {len(raw_plans)} 页 / 制造厂问题 {len(factory_plans)} 页")

        # 原材料页插在原第4页之后；制造厂页插在原第5页之后（注意原材料插入造成的偏移）
        raw_slides = [raw_base]
        insert_index = 4
        for i in range(1, len(raw_plans)):
            raw_slides.append(self.insert_duplicate_slide(prs, raw_base, insert_index, "海外模板"))
            insert_index += 1
        factory_insert_index = 5 + max(0, len(raw_plans) - 1)
        factory_slides = [factory_base]
        for i in range(1, len(factory_plans)):
            factory_slides.append(self.insert_duplicate_slide(prs, factory_base, factory_insert_index, "海外模板"))
            factory_insert_index += 1

        if raw_plans:
            for s in raw_slides:
                self.clear_slide_content(s)
        for s in factory_slides:
            self.clear_slide_content(s)

        processed = 0
        raw_factory_slide_map = {}
        for slide, (factory_name, continued, page_items) in zip(raw_slides, raw_plans):
            raw_factory_slide_map.setdefault(factory_name, []).append(slide)
            for item, left, width in page_items:
                image_path, image_name = item[0], item[1]
                try:
                    self._add_factory_picture(slide, image_path, left, self._F_TOP, width, self._F_HEIGHT, skip_compression)
                    processed += 1
                except Exception as e:
                    print(f"❌ 添加海外原材料图片失败 {image_name}: {e}")
            if page_items:
                try:
                    self._fill_overseas_raw_table(slide, page_items[0][0][1])
                except Exception as e:
                    print(f"⚠️ 填写海外原材料表格失败: {e}")

        factory_slide_map = {}
        for slide, (factory_name, proc, subcat, continued, page_items) in zip(factory_slides, factory_plans):
            factory_slide_map.setdefault(factory_name, []).append(slide)
            for (image_path, image_name, _), left, width in page_items:
                try:
                    self._add_factory_picture(slide, image_path, left, self._F_TOP, width, self._F_HEIGHT, skip_compression)
                    processed += 1
                except Exception as e:
                    print(f"❌ 添加海外汇总图片失败 {image_name}: {e}")
            if page_items:
                try:
                    self._fill_overseas_table(slide, proc, subcat, page_items[0][0][1], continued)
                except Exception as e:
                    print(f"⚠️ 填写海外汇总表格失败: {e}")

        for factory_name, slides_for_factory in raw_factory_slide_map.items():
            n = self._apply_overseas_raw_titles(slides_for_factory, factory_name)
            print(f"海外原材料标题已更新：{factory_name} × {n}")
        for factory_name, slides_for_factory in factory_slide_map.items():
            n = self._apply_overseas_titles(slides_for_factory, factory_name)
            print(f"海外汇总标题已更新：{factory_name} × {n}")

        print(f"海外汇总处理完成: {processed} 张图片 / 原材料 {len(raw_plans)} 页 + 制造厂 {len(factory_plans)} 页")
        return processed, 0, 0

    def apply_overseas_placeholders(self, prs, year, month):
        """替换海外模板封面硬编码的 2026年11月度 与 2026.XX.XX。"""
        y = str(year)
        m = str(int(month))
        m2 = f"{int(month):02d}"
        import calendar
        try:
            days = calendar.monthrange(int(y), int(month))[1]
        except Exception:
            days = 'xx'
        date_range = f'{y}.{m2}.01-{y}.{m2}.{days}'

        if not prs.slides:
            return
        slide = prs.slides[0]
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                text = para.text
                if '月度' in text:
                    seen_year = False
                    for run in para.runs:
                        t = run.text
                        if '2026' in t:
                            run.text = t.replace('2026', y)
                        if t.strip() == '年':
                            seen_year = True
                        elif seen_year and t.strip().isdigit():
                            run.text = t.replace(t.strip(), m)
                            seen_year = False
                elif 'XX' in text and '2026' in text:
                    self._replace_para_text(para, date_range)
        print(f"海外封面替换完成: {y}年{m}月度, 日期 {date_range}")

    def clear_slide_content(self, slide):
        # 清除幻灯片中的图片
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
            print(f"  第 {i + 1} 组: {len(group)} 张图片")
            for j, (path, name, base) in enumerate(group):
                print(f"    [{j}] {name} (base: {base})")
        
        return groups
    
    # ========== 制造厂 16:9 布局参数（EMU，按厘米定位）==========
    _F_LEFT = Cm(1.53)          # 首张照片左边距
    _F_RIGHT = Cm(0.53)         # 最右端照片右侧留白
    _F_GAP = Cm(1)              # 相邻照片固定间隔
    _F_TOP = Cm(6.5)            # 照片顶边
    _F_HEIGHT = Cm(10)          # 照片锁定高度
    _F_SLIDE_W = 12192000       # 16:9 画布宽度（13.333 英寸）

    def _factory_image_width(self, image_path):
        """按锁定高度 10cm 计算图片宽度（EMU），保持原始纵横比。"""
        try:
            with Image.open(image_path) as img:
                iw, ih = img.size
            if iw <= 0 or ih <= 0:
                raise ValueError("图片尺寸无效")
            return int(round(self._F_HEIGHT * iw / ih))
        except Exception as e:
            print(f"读取图片尺寸失败 {image_path}: {e}")
            return None

    # 抽检线特征：中文 1-4 字 + 1-3 位数字（如 组装7 / 机加2 / 门窗3）
    _LINE_RE = re.compile(r'^[\u4e00-\u9fa5]{1,4}\d{1,3}$')

    def parse_issue_fields(self, image_name):
        """
        解析文件名 -> (项目名称, 位置号, 单元体编号, 抽检线, 质量问题描述)
        标准格式：FUB-151-DYT-9L81-机加2-问题描述-1.webp
        容错：位置号为空( HEL--XC6CB04-... )、编号无 DYT、描述含连字符等。
        """
        name = os.path.splitext(image_name)[0]
        parts = [p.strip() for p in name.split('-')]

        # 去掉末尾照片序号（纯数字段）
        if parts and parts[-1].isdigit():
            parts = parts[:-1]

        # 以"抽检线"段为锚点：第一个匹配 中文+数字 的段
        line_idx = None
        for idx, seg in enumerate(parts):
            if self._LINE_RE.fullmatch(seg):
                line_idx = idx
                break

        if line_idx is None:
            # 无抽检线：以 DYT 段为界，前面是项目/位置/编号，后面是描述
            if 'DYT' in parts:
                d = parts.index('DYT')
                project = parts[0] if d > 0 else ''
                location = parts[1] if d > 1 else ''
                unit = '-'.join(parts[2:d]) if d > 2 else 'DYT-' + (parts[d + 1] if d + 1 < len(parts) else '')
                desc = '-'.join(parts[d + 2:])
                return (project, location, unit, '', desc)
            return (parts[0] if parts else name, '', '', '', '-'.join(parts[1:]))
        if line_idx < 2:
            return (parts[0] if parts else name, '', '', '', '-'.join(parts[1:]))

        head = parts[:line_idx]
        line = parts[line_idx]
        desc = '-'.join(parts[line_idx + 1:])

        # 头部格式：项目名称, 位置号, [DYT, 编号...]
        project = head[0] if head else ''
        location = head[1] if len(head) > 1 else ''
        unit = '-'.join(x for x in head[2:] if x)

        return (project, location, unit, line, desc)

    # ===== 表格字体统一设置：仿宋 14 号 =====
    TABLE_FONT_NAME = '仿宋'
    TABLE_FONT_SIZE = Pt(14)

    def _set_run_font(self, run, name=None, size=None):
        """给单个 run 设置字体（中文必须同时设置 a:ea 东亚字体）。"""
        rPr = run._r.get_or_add_rPr()
        if name:
            run.font.name = name                      # a:latin
            ea = rPr.find(qn('a:ea'))
            if ea is None:
                ea = rPr.makeelement(qn('a:ea'), {})
                rPr.append(ea)
            ea.set('typeface', name)                  # a:ea 东亚字体
            # 同时设置 cs（复杂脚本）避免部分阅读器回落
            cs = rPr.find(qn('a:cs'))
            if cs is None:
                cs = rPr.makeelement(qn('a:cs'), {})
                rPr.append(cs)
            cs.set('typeface', name)
        if size is not None:
            run.font.size = size

    def _set_cell_font(self, cell, name=None, size=None):
        """给单元格内所有段落的所有 run 设置字体字号。"""
        for para in cell.text_frame.paragraphs:
            for run in para.runs:
                self._set_run_font(run, name, size)

    def fill_issue_table(self, slide, image_name, continued=False):
        """把解析出的问题表述填入图片页表格的数据行（第 2 行）。
        continued=True 时在质量问题描述后追加（同上），用于同问题分多页的续页。"""
        for shape in slide.shapes:
            if not shape.has_table:
                continue
            table = shape.table
            if len(table.rows) < 2 or len(table.columns) < 5:
                continue
            fields = list(self.parse_issue_fields(image_name)[:5])
            if continued:
                fields[4] = (fields[4] + '（同上）') if fields[4] else '（同上）'
            for col, value in enumerate(fields):
                cell = table.cell(1, col)
                # 保留首个 run 的字体格式，只改文本
                paragraphs = cell.text_frame.paragraphs
                if paragraphs and paragraphs[0].runs:
                    runs = paragraphs[0].runs
                    runs[0].text = value
                    for r in runs[1:]:
                        r.text = ''
                elif paragraphs:
                    paragraphs[0].text = value
                else:
                    cell.text = value
            for col in range(min(5, len(table.columns))):
                self._set_cell_font(table.cell(1, col), self.TABLE_FONT_NAME, self.TABLE_FONT_SIZE)
            print(f"  表格已填写: {fields}")
            return True
        print("  ⚠️ 未找到表格，无法填写问题表述")
        return False

    def _group_images_tagged(self, tagged):
        """按问题分组并保留分类标签。
        tagged: [(path, name, 过程/成品, 问题分类), ...]
        返回: [(proc, subcat, [(path, name, base), ...]), ...]"""
        groups = []
        current = None
        for path, name, proc, subcat in tagged:
            base = os.path.splitext(name)[0]
            if '-' in base:
                parts = base.split('-')
                if parts[-1].isdigit():
                    base = '-'.join(parts[:-1])
            if (current and current[0] == proc and current[1] == subcat
                    and current[2][0][2] == base):
                current[2].append((path, name, base))
            else:
                if current:
                    groups.append(current)
                current = (proc, subcat, [(path, name, base)])
        if current:
            groups.append(current)
        print(f"海外模板图片分组完成，共 {len(groups)} 组")
        return groups

    def _fill_overseas_table(self, slide, proc, subcat, image_name, continued=False):
        """填海外模板第5页7列表格：过程/成品|问题分类|项目名称|位置号|编号|抽检线|质量问题描述"""
        for shape in slide.shapes:
            if not shape.has_table:
                continue
            table = shape.table
            if len(table.rows) < 2 or len(table.columns) < 7:
                continue
            project, location, unit, line, desc = self.parse_issue_fields(image_name)
            fields = [proc, subcat, project, location, unit, line, desc]
            if continued:
                fields[6] = (fields[6] + '（同上）') if fields[6] else '（同上）'
            for col, value in enumerate(fields[:7]):
                cell = table.cell(1, col)
                paragraphs = cell.text_frame.paragraphs
                if paragraphs and paragraphs[0].runs:
                    runs = paragraphs[0].runs
                    runs[0].text = value
                    for r in runs[1:]:
                        r.text = ''
                elif paragraphs:
                    paragraphs[0].text = value
                else:
                    cell.text = value
            for col in range(min(7, len(table.columns))):
                self._set_cell_font(table.cell(1, col), self.TABLE_FONT_NAME, self.TABLE_FONT_SIZE)
            print(f"  海外表格已填写: {fields}")
            return True
        print("  ⚠️ 未找到7列表格，无法填写")
        return False

    def _plan_factory_pages(self, image_group):
        """制造厂贪心分页：按每张实际宽度顺序排列，相邻固定间隔 1.53cm，
        右侧同样留 1.53cm；放不下即换页（窄图竖版一页可放 4~5 张）。
        返回 [[(item, left, width), ...], ...]，item 为 (路径, 文件名, 标签)。"""
        right_limit = self._F_SLIDE_W - self._F_RIGHT
        pages = []
        current = []
        cursor = self._F_LEFT
        for item in image_group:
            w = self._factory_image_width(item[0])
            if w is None:
                w = self._F_HEIGHT
            left = cursor
            right = left + w
            if current and right > right_limit:
                pages.append(current)
                current = []
                left = self._F_LEFT
                right = left + w
            current.append((item, left, w))
            cursor = right + self._F_GAP
        if current:
            pages.append(current)
        return pages

    def _add_factory_picture(self, slide, image_path, left, top, width, height, skip_compression):
        """按指定位置和尺寸插入图片（webp 转 JPEG），宽高已按比例算好不再拉伸。"""
        if image_path.lower().endswith('.webp'):
            path = self.compress_image(image_path, max_size_kb=500)
        else:
            path = image_path if skip_compression else self.compress_image(image_path, max_size_kb=500)
        return slide.shapes.add_picture(path, left, top, width=width, height=height)

    def _distribute_factory_wide(self, slides, image_groups, skip_compression=False):
        """制造厂 16:9：高度锁定 10cm、等比缩放、贪心分页、3 张平分间距。"""
        total_images = sum(len(group) for group in image_groups)
        print(f"开始分配 {total_images} 张图片（制造厂 16:9 布局）")

        page_idx = 0
        processed = 0

        for group in image_groups:
            group_pages = self._plan_factory_pages(group)
            for page_no, page_items in enumerate(group_pages):
                if page_idx >= len(slides):
                    print("警告: 幻灯片数量不足，跳过剩余图片")
                    return processed

                slide = slides[page_idx]
                count = len(page_items)
                print(f"  使用第 {page_idx + 1} 页，放置 {count} 张图片")

                placed = []
                for j, ((image_path, image_name, _), left, width) in enumerate(page_items):
                    try:
                        pic = self._add_factory_picture(
                            slide, image_path, left, self._F_TOP,
                            width, self._F_HEIGHT, skip_compression
                        )
                        processed += 1
                        placed.append(pic)
                        print(f"成功添加图片 {processed}/{total_images}: {image_name}")
                    except Exception as e:
                        print(f"❌ 添加图片失败 {image_name}: {str(e)}")
                        import traceback
                        traceback.print_exc()

                if placed:
                    try:
                        self.fill_issue_table(slide, page_items[0][0][1], continued=(page_no > 0))
                    except Exception as e:
                        print(f"⚠️ 填写表格失败（不影响图片）: {str(e)}")

                page_idx += 1

        return processed

    def distribute_images_to_slides(self, slides, image_groups, template_type="原模板", skip_compression=False):
        """将分组后的图片分配到各个幻灯片"""
        # 制造厂模板已改为 16:9：每页最多 3 张、图片等比缩放不拉伸
        if template_type != "集团模板":
            return self._distribute_factory_wide(slides, image_groups, skip_compression)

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
                    # 获取可以安全插入的图片路径（处理webp格式）
                    safe_image_path = self.get_safe_image_path(image_path, skip_compression)
                    pic = slide.shapes.add_picture(
                        safe_image_path, current_left, current_top, width=width, height=height
                    )
                    processed_images += 1
                    print(f"成功添加图片 {processed_images}/{total_images}: {image_name}")
                except Exception as e:
                    print(f"❌ 添加图片失败 {image_name}: {str(e)}")
                    import traceback
                    traceback.print_exc()
                    continue
                
                # 第二步：添加文本框（单独try块，失败不影响图片）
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
                            current_left = left + col * (width + spacing)
                            current_top = top
                            
                            # 添加图片（处理webp格式）
                            safe_image_path = self.get_safe_image_path(image_path, skip_compression)
                            pic = slide.shapes.add_picture(
                                safe_image_path, current_left, current_top, width=width, height=height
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
                # 减小图片宽度，进一步减小间距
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
                        
                        # 添加图片（处理webp格式）
                        safe_image_path = self.get_safe_image_path(image_path, skip_compression)
                        pic = slide.shapes.add_picture(
                            safe_image_path, current_left, current_top, width=small_width, height=height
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
                            
                            # 添加图片（处理webp格式）
                            safe_image_path = self.get_safe_image_path(image_path, skip_compression)
                            pic = slide.shapes.add_picture(
                                safe_image_path, current_left, current_top, width=small_width, height=height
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
        
        # 尝试提取有意义的部分
        result = []
        
        # 查找并包含 "FUB", "ZXJ" 等关键词
        keywords = ['FUB', 'ZXJ', 'DY', 'YB']
        found_keyword = None
        for part in parts:
            for kw in keywords:
                if kw in part:
                    found_keyword = part
                    break
            if found_keyword:
                result.append(found_keyword)
                break
        
        # 查找最后的描述部分（通常是问题描述）
        # 跳过日期、类别等部分，找最后一个有意义的描述
        last_part = None
        for part in reversed(parts):
            # 跳过日期格式（如 2025-08-18）
            if len(part) > 5 and '-' in part and part[0].isdigit():
                continue
            # 跳过类别
            if part in ['制程问题', '成品问题', '机加问题', '错漏装', '组装不良', '外观不良', '包装不良', '其他']:
                continue
            # 跳过空的部分
            if not part:
                continue
            # 找到第一个非跳过的部分
            last_part = part
            break
        
        if last_part:
            # 如果有关键词，用连字符连接
            if result:
                result.append(last_part)
                return '-'.join(result)
            else:
                return last_part
        
        # 如果找不到任何有意义的部分，返回原始名称（不含扩展名）
        return name_without_ext
    
    # 工厂选项：key -> (中文简称, 英文简称)
    FACTORY_MAP = {
        'xintang': ('新塘', 'Xintang'),
        'shitan1': ('石滩一', 'Shitan1'),
        'shitan2': ('石滩二', 'Shitan2'),
        'dongguan': ('东莞', 'Dongguan'),
    }
    _ENG_MONTH = {
        '01': 'Jan', '02': 'Feb', '03': 'Mar', '04': 'Apr', '05': 'May', '06': 'Jun',
        '07': 'Jul', '08': 'Aug', '09': 'Sep', '10': 'Oct', '11': 'Nov', '12': 'Dec',
    }

    def _factory_english_name(self, factory_name):
        """把工厂文件夹名转成封面英文行用的拼音名。

        新塘工厂 -> Xintang，外协厂(纵横) -> Waixie(zongheng)。
        去掉“工厂/制造厂/厂”这类通用后缀，只保留可识别的厂名部分。
        """
        name = str(factory_name).strip()
        short = re.sub(r'(制造厂|工厂|厂)(?=[（(]|$)', '', name).strip() or name
        if not any('\u4e00' <= ch <= '\u9fff' for ch in short):
            return short

        if lazy_pinyin is None:
            fallback = {
                '新塘': 'Xintang',
                '石滩': 'Shitan',
                '东莞': 'Dongguan',
                '外协(纵横)': 'Waixie(zongheng)',
                '外协(美而特)': 'Waixie(meierte)',
            }
            return fallback.get(short, short)

        py = ''.join(lazy_pinyin(short))
        py = re.sub(r'[^0-9A-Za-z()]', '', py)
        if not py:
            return short
        return py[:1].upper() + py[1:]

    def _replace_para_text(self, paragraph, new_text):
        """把整段文本替换为 new_text，保留首个 run 的字体格式。"""
        runs = paragraph.runs
        if not runs:
            paragraph.text = new_text
            return
        runs[0].text = new_text
        for r in runs[1:]:
            r.text = ''

    def apply_factory_placeholders(self, prs, factory_key, year, month):
        """替换模板中的 {} 占位符（含跨 run 的），并更新封面日期范围。"""
        # 旧工厂代号走固定中英文映射；多工厂模式下直接把文件夹名当作工厂名
        factory_name = str(factory_key)
        entry = self.FACTORY_MAP.get(factory_name)
        if entry:
            cn, en = entry
        else:
            cn = factory_name
            en = self._factory_english_name(cn)
        y = str(year)
        m = str(int(month))
        m2 = f"{int(month):02d}"
        eng_month = self._ENG_MONTH.get(m2, m)
        mapping = {
            '{工厂}': cn,
            '{Factory}': en,
            '{年份}': y,
            '{月份}': m,
            '{Month/Year}': f'{eng_month}/{y}',
        }
        import calendar
        try:
            days = calendar.monthrange(int(y), int(month))[1]
        except Exception:
            days = 'xx'
        date_range = f'{m2}/01/{y}- {m2}/{days}/{y}'

        replaced = 0
        for slide in prs.slides:
            for shape in slide.shapes:
                targets = []
                if shape.has_text_frame:
                    targets.append(shape.text_frame)
                if shape.has_table:
                    for row in shape.table.rows:
                        for cell in row.cells:
                            targets.append(cell.text_frame)
                for tf in targets:
                    for para in tf.paragraphs:
                        text = para.text
                        new = text
                        for k, v in mapping.items():
                            new = new.replace(k, v)
                        # 日期范围 xx/xx/2026- xx/xx/2026（跨 run，整段替换）
                        if 'xx/xx/' in new and '/' in new and ('-' in new):
                            new = date_range
                        if new != text:
                            self._replace_para_text(para, new)
                            replaced += 1
        print(f"占位符替换完成：工厂={cn}/{en} 年份={y} 月份={m} 共替换 {replaced} 处")
        return replaced

    def update_title(self, prs, year, month, skip=False):
        """更新报告标题中的年月（新制造厂模板占位符已含年月，skip=True 跳过）"""
        if skip:
            return
        # 查找第一个幻灯片（通常是封面）
        if len(prs.slides) < 1:
            print("警告: 演示文稿没有幻灯片")
            return
        
        slide = prs.slides[0]
        
        # 查找标题占位符或文本框
        for shape in slide.shapes:
            if hasattr(shape, "text_frame") and shape.text_frame:
                text = shape.text
                # 检查文本中是否包含年份和月份的格式
                if "年" in text and "月" in text:
                    # 更新年份和月份
                    # 更新2026为选择的年份
                    if "2026" in text:
                        for paragraph in shape.text_frame.paragraphs:
                            for run in paragraph.runs:
                                if "2026" in run.text:
                                    run.text = run.text.replace("2026", year)
                    # 更新月份：01->05
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            if "01" in run.text and "月份" in paragraph.text and len(run.text) <= 2:
                                run.text = run.text.replace("01", f"{int(month):02d}")
                    # 更新英文月份
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            if "Jan" in run.text:
                                month_map = {
                                    "01": "Jan", "02": "Feb", "03": "Mar", "04": "Apr",
                                    "05": "May", "06": "Jun", "07": "Jul", "08": "Aug",
                                    "09": "Sep", "10": "Oct", "11": "Nov", "12": "Dec"
                                }
                                eng_month = month_map.get(f"{int(month):02d}", month)
                                run.text = run.text.replace("Jan", eng_month)
                    # 更新日期范围
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            if "/" in run.text and "2026" in run.text:
                                # 格式: 01/01/2026- 31/01/2026
                                month_num = int(month)
                                month_str = f"{month_num:02d}"
                                import calendar
                                days_in_month = calendar.monthrange(int(year), int(month))[1]
                                start_date = f"{month_str}/01/{year}"
                                end_date = f"{month_str}/{days_in_month}/{year}"
                                run.text = f"{start_date}- {end_date}"
                    
                    print("标题幻灯片已更新")


def generate_report(template_path, images_dir, year, month, template_type="广州制造厂模板", skip_compression=False, factory="xintang", image_dirs=None, factory_groups=None):
    """
    生成月度报告的核心函数

    Args:
        template_path: 模板文件路径
        images_dir: 图片文件夹路径（单工厂模式）
        year: 年份（字符串）
        month: 月份（字符串）
        template_type: 模板类型（广州制造厂模板 / 集团模板 / 海外模板）
        skip_compression: 是否跳过压缩（Web版前端已压缩，设为True）
        factory: 工厂代号或工厂名（制造厂封面占位符用）
        image_dirs: 多个工厂图片目录，按顺序汇总（集团报告用）
        factory_groups: [(工厂名, 图片目录), ...]，海外汇总按工厂分段标标题用

    Returns:
        (prs, total_generated, total_found, original_pictures_count, total_cleared_pictures)
    """
    processor = ReportProcessor()
    
    # 读取模板
    print("正在读取模板文件...")
    prs = Presentation(template_path)
    print(f"模板读取成功，共 {len(prs.slides)} 张幻灯片")
    
    # 分类图片：image_dirs 用于集团报告按工厂顺序汇总多个目录
    print("开始分类图片...")
    if image_dirs:
        subcat_keys = ["机加问题", "错漏装", "组装不良", "外观不良", "包装不良", "其他"]
        image_categories = {m: {k: [] for k in subcat_keys} for m in ("制程问题", "成品问题", "原材料问题")}
        total_found_images = 0
        for d in image_dirs:
            cats, found = processor.categorize_images(d)
            total_found_images += found
            for main in ("制程问题", "成品问题", "原材料问题"):
                for sub, imgs in cats.get(main, {}).items():
                    image_categories[main].setdefault(sub, []).extend(imgs)
    else:
        image_categories, total_found_images = processor.categorize_images(images_dir)

    # 制造厂模板：原材料问题并入成品部分 06.其他（只放这一处）
    if template_type not in ("集团模板", "海外模板") and image_categories.get("原材料问题"):
        raw_images = []
        for imgs in image_categories["原材料问题"].values():
            raw_images.extend(imgs)
        if raw_images:
            image_categories["成品问题"]["其他"].extend(raw_images)
            print(f"原材料问题 {len(raw_images)} 张已并入成品部分 06.其他")

    # 处理幻灯片
    print("开始处理幻灯片...")
    if template_type == "海外模板" and factory_groups:
        total_generated_images, original_pictures_count, total_cleared_pictures = processor.process_overseas_multi(prs, factory_groups, skip_compression)
    elif template_type == "海外模板":
        total_generated_images, original_pictures_count, total_cleared_pictures = processor.process_overseas(prs, image_categories, skip_compression)
    else:
        total_generated_images, original_pictures_count, total_cleared_pictures = processor.process_slides(prs, image_categories, template_type, skip_compression)
    
    # 更新标题：海外模板封面硬编码年月需单独替换；制造厂模板占位符替换；集团模板旧逻辑
    print("更新标题...")
    if template_type == "海外模板":
        processor.apply_overseas_placeholders(prs, year, month)
    elif template_type != "集团模板":
        processor.apply_factory_placeholders(prs, factory, year, month)
        processor.update_title(prs, year, month, skip=True)
    else:
        processor.update_title(prs, year, month)
    
    return prs, total_generated_images, total_found_images, original_pictures_count, total_cleared_pictures
