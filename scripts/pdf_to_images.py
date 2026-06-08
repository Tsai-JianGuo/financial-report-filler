"""
扫描件PDF转图片 + RapidOCR 提取工具

功能：
1. 将扫描件PDF的每页渲染为高清PNG图片（pymupdf/fitz）
2. 使用 RapidOCR（基于ONNX的高精度中文OCR）识别图片中的文字和数字
3. 支持置信度过滤、双栏布局分栏处理

依赖：pymupdf, rapidocr-onnxruntime
安装：pip install pymupdf rapidocr-onnxruntime
"""

import fitz  # pymupdf
import sys
import os
import json
from collections import defaultdict


def pdf_to_images(pdf_path, output_dir=None, dpi=300):
    """
    将PDF每页渲染为PNG图片
    
    参数:
        pdf_path: PDF文件路径
        output_dir: 输出目录（默认为PDF同目录下的 pdf_images 子目录）
        dpi: 渲染DPI（默认300，扫描件推荐300以上）
    
    返回:
        生成的图片路径列表
    """
    if output_dir is None:
        base = os.path.splitext(pdf_path)[0]
        output_dir = os.path.join(os.path.dirname(pdf_path), "pdf_images")
    
    os.makedirs(output_dir, exist_ok=True)
    
    doc = fitz.open(pdf_path)
    image_paths = []
    
    for page_num in range(len(doc)):
        page = doc[page_num]
        pix = page.get_pixmap(dpi=dpi)
        img_path = os.path.join(output_dir, f"page_{page_num + 1}.png")
        pix.save(img_path)
        image_paths.append(img_path)
        print(f"  第{page_num + 1}页 -> {img_path}")
    
    doc.close()
    print(f"\n共转换 {len(image_paths)} 页")
    return image_paths


def ocr_images(image_paths, conf_threshold=0.9):
    """
    使用 RapidOCR 识别图片中的文字和数字
    
    参数:
        image_paths: 图片路径列表
        conf_threshold: 置信度阈值（默认0.9，仅返回置信度>此值的识别结果）
    
    返回:
        results: list of dict, 每个dict包含:
            - page: 页码（从1开始）
            - items: list of (bbox, text, conf, y_center, x_center)
    """
    try:
        from rapidocr_onnxruntime import RapidOCR
    except ImportError:
        print("ERROR: rapidocr-onnxruntime 未安装")
        print("安装命令: pip install rapidocr-onnxruntime")
        return []
    
    ocr = RapidOCR()
    results = []
    
    for img_path in image_paths:
        page_num = int(os.path.splitext(os.path.basename(img_path))[0].split('_')[1])
        print(f"\n=== 第{page_num}页 OCR识别 ===")
        
        result, elapse = ocr(img_path)
        
        if not result:
            print("  未识别到内容")
            results.append({"page": page_num, "items": []})
            continue
        
        items = []
        for item in result:
            bbox = item[0]  # [[x1,y1], [x2,y2], [x3,y3], [x4,y4]]
            text = item[1]
            conf = item[2]
            y_center = sum(p[1] for p in bbox) / 4
            x_center = sum(p[0] for p in bbox) / 4
            
            if conf >= conf_threshold:
                items.append({
                    "bbox": bbox,
                    "text": text,
                    "conf": conf,
                    "y": y_center,
                    "x": x_center
                })
                print(f"  y={y_center:.0f} x={x_center:.0f} [{conf:.2f}] {text}")
        
        results.append({"page": page_num, "items": items})
        print(f"  共识别到 {len(items)} 个高置信度项目（置信度>={conf_threshold}）")
    
    return results


def split_double_column(ocr_items, page_width=None, left_ratio=0.5):
    """
    将双栏布局的OCR结果按x坐标分为左栏（资产）和右栏（负债+权益）
    
    参数:
        ocr_items: OCR识别结果列表 [{"bbox", "text", "conf", "y", "x"}, ...]
        page_width: 页面宽度（像素），若None则自动计算
        left_ratio: 左栏的最大x坐标比例（默认0.5）
    
    返回:
        (left_items, right_items): 左栏和右栏的OCR项目列表
    """
    if page_width is None:
        # 自动计算：取所有项目中最大的x坐标
        all_x = [item["x"] for item in ocr_items]
        page_width = max(all_x) * 1.1 if all_x else 2400
    
    left_items = []
    right_items = []
    
    for item in ocr_items:
        if item["x"] < page_width * left_ratio:
            left_items.append(item)
        else:
            right_items.append(item)
    
    # 按y坐标排序
    left_items.sort(key=lambda x: x["y"])
    right_items.sort(key=lambda x: x["y"])
    
    return left_items, right_items


def extract_financial_numbers(ocr_results):
    """
    从OCR结果中提取财务数字
    
    参数:
        ocr_results: ocr_images() 的返回结果
    
    返回:
        all_numbers: list of dict, 每个dict包含 text, value, y, x, page
    """
    import re
    
    all_numbers = []
    for page_result in ocr_results:
        page = page_result["page"]
        for item in page_result["items"]:
            text = item["text"]
            # 匹配数字（支持负数、小数、千分位逗号）
            num_match = re.search(r'[-]?[\d,]+\.?\d*', text.replace(' ', ''))
            if num_match:
                num_str = num_match.group().replace(',', '')
                try:
                    value = float(num_str) if '.' in num_str else int(num_str)
                    all_numbers.append({
                        "text": text,
                        "value": value,
                        "y": item["y"],
                        "x": item["x"],
                        "page": page,
                        "conf": item["conf"]
                    })
                except ValueError:
                    pass
    
    # 按页码和y坐标排序
    all_numbers.sort(key=lambda x: (x["page"], x["y"]))
    return all_numbers


def check_pdf_is_scanned(pdf_path):
    """
    检查PDF是否为扫描件（图片型）
    
    方法：尝试提取文字，若所有页面文字均为空则判定为扫描件
    
    参数:
        pdf_path: PDF文件路径
    
    返回:
        True=扫描件, False=文字型PDF
    """
    doc = fitz.open(pdf_path)
    total_text = ""
    for page in doc:
        total_text += page.get_text()
    doc.close()
    
    cleaned = total_text.strip()
    is_scanned = len(cleaned) < 50  # 少于50字符认为是扫描件
    print(f"PDF文字提取: {'空/极少' if is_scanned else '有内容'} (提取到{len(cleaned)}字符)")
    return is_scanned


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python pdf_to_images.py <pdf_path> [conf_threshold]")
        print("  conf_threshold: 置信度阈值（默认0.9）")
        sys.exit(1)
    
    pdf_path = sys.argv[1]
    conf_threshold = float(sys.argv[2]) if len(sys.argv) > 2 else 0.9
    
    # 先检查是否为扫描件
    is_scanned = check_pdf_is_scanned(pdf_path)
    
    if is_scanned:
        print("检测到扫描件PDF，将使用 RapidOCR 进行识别...")
    else:
        print("检测到文字型PDF，建议使用 pdfplumber 提取；也可转图片后用OCR辅助...")
    
    # 转图片
    image_paths = pdf_to_images(pdf_path, dpi=300)
    
    # OCR识别
    ocr_results = ocr_images(image_paths, conf_threshold=conf_threshold)
    
    # 提取数字
    numbers = extract_financial_numbers(ocr_results)
    print(f"\n=== 提取到的财务数字（共{len(numbers)}个）===")
    for n in numbers[:50]:  # 显示前50个
        print(f"  Page {n['page']} y={n['y']:.0f} x={n['x']:.0f} [{n['conf']:.2f}] {n['value']}")
