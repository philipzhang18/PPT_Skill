"""
Image handling utilities
"""
from PIL import Image
from io import BytesIO
import requests

def download_image(url, save_path, width=1200, height=800, timeout=15):
    """
    从网络下载并优化图片

    Args:
        url: 图片 URL
        save_path: 保存路径
        width: 目标宽度（像素）
        height: 目标高度（像素）
        timeout: 超时时间（秒）

    Returns:
        bool: 成功返回 True
    """
    try:
        response = requests.get(url, timeout=timeout, allow_redirects=True)
        response.raise_for_status()

        img = Image.open(BytesIO(response.content))
        img.thumbnail((width, height), Image.LANCZOS)
        img.save(save_path, 'JPEG', quality=85, optimize=True)
        return True
    except Exception as e:
        print(f'Warning: Image download failed - {e}')
        return False

def optimize_image(image_path, output_path=None, max_size=(1200, 800), quality=85):
    """
    优化本地图片

    Args:
        image_path: 输入图片路径
        output_path: 输出路径（默认覆盖原文件）
        max_size: 最大尺寸 (width, height)
        quality: JPEG 质量 (1-100)

    Returns:
        bool: 成功返回 True
    """
    try:
        img = Image.open(image_path)
        img.thumbnail(max_size, Image.LANCZOS)

        output = output_path or image_path
        img.save(output, 'JPEG', quality=quality, optimize=True)
        return True
    except Exception as e:
        print(f'Warning: Image optimization failed - {e}')
        return False
