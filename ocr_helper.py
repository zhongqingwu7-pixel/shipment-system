"""
OCR图片文字识别模块
支持: pytesseract (Tesseract OCR)
如果系统未安装Tesseract，会给出明确提示并返回空结果
"""

import os
import re
from PIL import Image, ImageEnhance, ImageFilter


def preprocess_image(image_path):
    """图片预处理：增强对比度、转灰度、二值化，提高OCR识别率"""
    img = Image.open(image_path)
    img = img.convert('L')
    enhancer = ImageEnhance.Contrast(img)
    img = enhancer.enhance(2.0)
    img = img.filter(ImageFilter.SHARPEN)
    threshold = 140
    img = img.point(lambda x: 0 if x < threshold else 255)
    return img


def ocr_recognize(image_path):
    """
    对图片执行OCR识别，返回结构化企业信息字典
    支持：名片、营业执照
    返回格式：
    {
        "success": True/False,
        "message": "提示信息",
        "data": {
            "name": "企业全称",
            "address": "地址",
            "contact": "联系人",
            "phone": "电话",
            "tax_id": "税号",
            "bank_account": "开户行"
        }
    }
    """
    result = {
        "success": False,
        "message": "",
        "data": {
            "name": "",
            "address": "",
            "contact": "",
            "phone": "",
            "tax_id": "",
            "bank_account": ""
        }
    }

    try:
        import pytesseract
    except ImportError:
        result["message"] = "未安装pytesseract库，请执行: pip install pytesseract"
        return result

    try:
        img = preprocess_image(image_path)
        custom_config = r'--oem 3 --psm 6 -l chi_sim+eng'
        text = pytesseract.image_to_string(img, config=custom_config)
    except Exception as e:
        result["message"] = f"OCR识别失败: {str(e)}"
        return result

    if not text.strip():
        result["message"] = "未识别到文字，请确认图片清晰且包含中文文字"
        return result

    lines = [line.strip() for line in text.split('\n') if line.strip()]

    for line in lines:
        lower_line = line.lower()

        if any(kw in line for kw in ['统一社会信用代码', '信用代码', '税号', '纳税人']):
            match = re.search(r'[\dA-Za-z]{15,20}', line)
            if match:
                result["data"]["tax_id"] = match.group()

        elif any(kw in line for kw in ['开户行', '开户银行', '银行']):
            result["data"]["bank_account"] = line

        elif any(kw in line for kw in ['电话', '手机', '联系方式', 'tel', 'phone']):
            match = re.search(r'1[3-9]\d{9}', line)
            if match:
                result["data"]["phone"] = match.group()
            else:
                match = re.search(r'\d{3,4}[-.]?\d{7,8}', line)
                if match:
                    result["data"]["phone"] = match.group()

        elif any(kw in line for kw in ['地址', '住址', '位置', 'add']):
            addr = re.sub(r'^(地址|住址|位置)[:：\s]*', '', line, flags=re.IGNORECASE)
            if len(addr) > 4:
                result["data"]["address"] = addr

        elif any(kw in line for kw in ['联系人', '经办人', '对接', '联系']):
            contact = re.sub(r'^(联系人|经办人|对接人|联系)[:：\s]*', '', line, flags=re.IGNORECASE)
            if contact and len(contact) < 10:
                result["data"]["contact"] = contact

        elif any(kw in lower_line for kw in ['有限公司', '有限责任公司', '集团', '公司', '企业', '厂', '店', '社']):
            if not result["data"]["name"]:
                result["data"]["name"] = line

    if not result["data"]["name"] and lines:
        result["data"]["name"] = lines[0]

    filled = sum(1 for v in result["data"].values() if v)
    result["message"] = f"OCR识别完成，已识别 {filled} 个字段"
    result["success"] = True
    return result
