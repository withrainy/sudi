# -*- coding: utf-8 -*-
from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import OCR_HOST

#from packages.webdriver import webClient   #浏览器
#driver = webClient.driver   # selenium 原始 driver 对象
#from inbuilt.uiautomation import uiautomation as auto  #窗体
#from packages.image_event import image_control
# 上面这行备注 不要删除

import base64
import json
from io import BytesIO
from PIL import Image
import requests
from typing import Any
import os
from typing import List
import cv2
import numpy as np

"""
聚类去除水印
        num_colors = 10
        # 转换为HSV色彩空间
        hsv = cv2.cvtColor(one_cv2, cv2.COLOR_BGR2HSV)
        # 重塑图像为像素列表
        pixels = hsv.reshape((-1, 3))

        # 使用K-means聚类找到主要颜色
        criteria = (cv2.TERM_CRITERIA_EPS + cv2.TERM_CRITERIA_MAX_ITER, 200, .1)
        flags = cv2.KMEANS_RANDOM_CENTERS

        # 应用K-means
        _, labels, centroids = cv2.kmeans(pixels.astype(np.float32), num_colors, None, criteria, 10, flags)

        # 统计每种颜色的像素数量
        _, counts = np.unique(labels, return_counts=True)

        # 按像素数量排序
        dominant_colors = []
        for i in np.argsort(counts)[::-1]:
            hsv_color = [int(x) for x in centroids[i]]
            # 将HSV转换为RGB
            hsv_image = np.zeros((1, 1, 3), dtype=np.uint8)
            hsv_image[0, 0] = hsv_color
            rgb_color = cv2.cvtColor(hsv_image, cv2.COLOR_HSV2BGR)[0, 0].tolist()
            rgb_color = [int(x) for x in rgb_color]
            dominant_colors.append({
                'hsv': hsv_color,
                'rgb':  rgb_color,
                'count': int(counts[i]),
                'percentage': float(counts[i] / len(pixels) * 100)
            })
            print(dominant_colors[-1])
            # 将原图的hsv中 0,0，v>=225的转换为255
            h, s, v = cv2.split(hsv)
            v[v >= 200] = 255
            hsv = cv2.merge([h, s, v])
"""


def base64_to_cv2(img_base64):
    """
    将base64图片转换为cv2格式
    :param img_base64: base64编码的图片字符串
    :return: cv2格式图片
    """
    # 解码base64
    img_data = base64.b64decode(img_base64)
    # 转换为numpy数组
    img_array = np.frombuffer(img_data, np.uint8)
    # 解码为cv2图片
    img = cv2.imdecode(img_array, cv2.IMREAD_COLOR)
    return img

def pil2base64(img, format="png") -> str:
    """ 图片转base64位"""
    image = Image.open(img)
    buf = BytesIO()
    pil_image = image.convert('RGB')
    pil_image.save(buf, format=format)
    return base64.b64encode(buf.getvalue()).decode('utf-8')

def file2base64(file_path: str):
    """
    将任意文件转换为 base64 编码字符串
    
    Args:
        file_path: 文件路径
        
    Returns:
        str: base64 编码的文件内容字符串
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件不存在：{file_path}")
    
    with open(file_path, 'rb') as f:
        file_content = f.read()
        base64_str = base64.b64encode(file_content).decode('utf-8')
        return base64_str


def save_cv2_image_to_base64(cv2_image, file_path: str, format: str = ".png") -> str:
    """
    将OpenCV图片保存到文件并返回base64编码

    Args:
        cv2_image: OpenCV格式的图片 (numpy数组)
        file_path: 保存的文件路径
        format: 图片格式，默认为.png

    Returns:
        str: base64编码的图片字符串
    """

    # 保存OpenCV图片到文件
    success = cv2.imwrite(file_path, cv2_image)
    if not success:
        raise Exception(f"保存图片失败: {file_path}")

    base64_str = pil2base64(file_path)
    return base64_str

def file_to_base64_list(file_path: str, format="png") -> List[str]:
    """
    将文件转换为base64字符串列表

    Args:
        file_path: 文件路径
        format: 图片格式，默认为png

    Returns:
        List[str]: base64字符串列表
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件不存在: {file_path}")

    # 判断文件扩展名
    _, ext = os.path.splitext(file_path)
    ext = ext.lower()

    # 如果是PDF文件
    if ext == '.pdf':
        try:
            import fitz  # PyMuPDF
        except ImportError:
            raise ImportError("处理PDF文件需要安装PyMuPDF库: pip install PyMuPDF")

        base64_list = []
        pdf_document = fitz.open(file_path)

        for page_num in range(pdf_document.page_count):
            page = pdf_document[page_num]
            # 设置分辨率为300 DPI
            mat = fitz.Matrix(300 / 72, 300 / 72)  # 默认是72 DPI
            pix = page.get_pixmap(matrix=mat)

            # 转换为PIL Image
            img_data = pix.tobytes("ppm")
            image = Image.open(BytesIO(img_data))

            # 转换为base64
            buf = BytesIO()
            image.convert('RGB').save(buf, format=format)
            base64_str = base64.b64encode(buf.getvalue()).decode('utf-8')
            base64_list.append(base64_str)

        pdf_document.close()
        return base64_list

    # 如果是图片文件
    else:
        try:
            # 支持的图片格式
            supported_formats = ['.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.gif']
            if ext not in supported_formats:
                raise ValueError(f"不支持的文件格式: {ext}")

            base64_str = pil2base64(file_path, format)
            return [base64_str]
        except Exception as e:
            raise Exception(f"处理图片文件时出错: {str(e)}")

class CallbackRequest:
    uid: str
    is_correct: bool

    def __init__(self, uid, is_correct=True):
        self.uid = uid
        self.is_correct = is_correct

    def to_dict(self):
        return {
            "uid": self.uid,
            "is_correct": self.is_correct
        }


class ResultJson:
    code: int = 0
    data: Any = ""
    message: str = ""
    uid: str = "0"

    def __init__(self, result):
        self.code = result.get("code", 0)
        self.data = result.get("data", "")
        self.message = result.get("message", "")
        self.uid = result.get("uid", "0")

    def init_from_result(self, result):
        result = result.json()
        self.code = result.get("code", 0)
        self.data = result.get("data", "")
        self.message = result.get("message", "")
        self.uid = result.get("uid", "0")

    def is_success(self):
        return self.code == 200

    @property
    def msg(self):
        if self.is_success():
            return self.message
        else:
            return "请求异常,请检查网络是否正常或OCR平台是否异常"

class NormalFileItem:
    file_base64: str = ""
    file_type: str = ""

    def __init__(self, file_base64, file_type):
        self.file_base64 = file_base64
        self.file_type = file_type

    def to_dict(self):
        return {
            "file_base64": self.file_base64,
            "file_type": self.file_type
        }

class PayBillItem:
    image: str = ""  # 图片内容【必选】，base64编码
    bill_num: str = ""  # 收款账号【必选】

    def __init__(self, image, bill_num):
        self.image = image
        self.bill_num = bill_num

    def to_dict(self):
        return {
            "image": self.image,
            "bill_num": self.bill_num
        }


class UniversalItem:
    image: str = ""  # 图片内容【必选】，base64编码
    image_type: str = "png"  # 图片格式【可选】，默认png   gif时必填
    pri_id: str = ""  # 验证码类型【可选】   默认为英文数字组合
    number: int = 0  # 验证码位数【可选】    0时无校验

    def __init__(self, image, image_type="png", pri_id="", number=0):
        self.image = image
        self.image_type = image_type
        self.pri_id = pri_id
        self.number = number

    def to_dict(self):
        return {
            "image": self.image,
            "image_type": self.image_type,
            "pri_id": self.pri_id or "",
            "number": self.number or 0
        }


Lang = ['ch', 'en', 'korean', 'japan', 'chinese_cht', 'ta', 'te', 'ka', 'latin', 'arabic', 'cyrillic', 'devanagari']
from enum import Enum


class ResponseType(Enum):
    string = 'base64'
    excel = 'excel'


class TableItem:
    image: str = ""
    lang: str = 'ch'
    borderless: bool = False
    response_type: ResponseType = 'base64'

    def __init__(self, image="", lang="", borderless=False, response_type='base64'):
        self.image = image
        self.lang = lang
        self.borderless = borderless
        self.response_type = response_type

    def to_dict(self):
        return {
            "image": self.image,
            "lang": self.lang,
            "borderless": self.borderless or False,
            "response_type": self.response_type or 'base64'
        }


class TwoImageItem:
    # 适用于两张图片进行识别，一张提示info，一张检测det
    info_image: str = ""
    det_image: str = ""

    def __init__(self, info_image="", det_image=""):
        self.info_image = info_image
        self.det_image = det_image

    def to_dict(self):
        return {
            "info_image": self.info_image,
            "det_image": self.det_image
        }


PRI_MAPPING = {
    "数字": "0",
    "小写英文": "1",
    "大写英文": "2",
    "混合英文": "3",
    "小写英文+数字": "4",
    "大写英文+数字": "5",
    "混合大小写+数字": "6",
    "除去英文+数字": "7",
    "混合大小写+数字(严格区分大小写)": "8"
}

VERIFY_TYPE_MAPPING = {
    "通用单图滑块(截图)": "20110",
    "通用单图滑块原图": "20225",    # 单图
    "单图滑块优化": "22222",
    "通用双图滑块": "20111",
    "通用图标点选": "30332",
    "通用文字点选": "30100",
    "通用任意点选1~4位坐标": "88888",
    "通用任意点选1~4个坐标增强": "30009",
    "通用轨迹验证": "100016",
    "通用旋转类型": "900011"
}


class SlideItem:
    image: str = ""  # 图片base64码
    background_image: str = ""  # 背景图片base64
    verify_type: str = "20110"  # 渠道  参考VERIFY_TYPE_MAPPING
    threshold1: int = 50
    threshold2: int = 200
    color: str = "green"

    def __init__(self, image, background_image, verify_type="20110", threshold1=50, threshold2=200, color='green'):
        self.image = image
        self.background_image = background_image
        self.verify_type = verify_type
        self.threshold1 = threshold1
        self.threshold2 = threshold2
        self.color = color

    def to_dict(self):
        return {
            "slide_image": self.image,
            "background_image": self.background_image,
            "verify_type": self.verify_type,
            "threshold1": self.threshold1,
            "threshold2": self.threshold2,
            "color": self.color
        }


class YuxuItem:
    image: str = ""

    def __init__(self, image):
        self.image = image

    def to_dict(self):
        return {
            "image": self.image,
        }


class ClickItem:
    image: str = ""  # 图片base64码
    verify_type: str = ""  # 渠道
    direction: str = ""  # 渠道
    click_num: str = ""  # 渠道
    extra: str = ""  # 渠道

    def __init__(self, image, verify_type, direction='', click_num='', extra=''):
        self.image = image
        self.verify_type = verify_type
        self.direction = direction
        self.click_num = click_num
        self.extra = extra

    def to_dict(self):
        return {
            "image": self.image,
            "verify_type": self.verify_type,
            "direction": self.direction,
            "click_num": self.click_num,
            "extra": self.extra
        }


class CommonItem:
    image: str = ""  # 图片base64码
    verify_type: str = ""         #

    def __init__(self, image, verify_type):
        self.image = image
        self.verify_type = verify_type

    def to_dict(self):
        return {
            "image": self.image,
            "verify_type": self.verify_type
        }


import socket


class FingardOcr(object):

    def __init__(self, token, host=OCR_HOST):
        self.host = host  # 带http 末端无/
        self.token = token

    def do_request(self, path, data, stream=False) -> ResultJson:
        '''
        发送识别请求
        :param path:
        :param data:
        :return:
        '''
        verify_type = data.pop('verify_type', "")
        pri_id = data.pop('pri_id', "")
        if verify_type:
            data['verify_type'] = VERIFY_TYPE_MAPPING.get(verify_type, verify_type)
        if pri_id:
            data['pri_id'] = PRI_MAPPING.get(pri_id, pri_id)
        # 当前应用，header 中key 不允许有下划线
        headers = {
            'token': self.token,
            'action': path
        }
        try:
            if not stream:
                result = requests.post(self.host + path, json=data, headers=headers)
                if result.json().get('code') != 200:
                    raise Exception(f"接口请求异常，报错内容：{result.json().get('message')}")
                return ResultJson(result.json())
            else:
                result = requests.post(self.host + path, json=data, headers=headers, stream=True)
                return result
        except Exception as e:
            raise Exception(f"HOST:{self.host}配置有误或网络异常，请检查配置项，报错内容：{str(e)}")

    def universal_validate(self, item: UniversalItem):
        '''
        通用识别
        :return:
        '''
        action = "/api/v1/ocr/universal"
        return self.do_request(action, data=item.to_dict())

    def arithmetic_validate(self, item: UniversalItem):
        '''
        逻辑计算识别
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/arithmetic"
        return self.do_request(action, data=item.to_dict())

    def slide_validate(self, item: SlideItem):
        '''
        滑块
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/slide"
        return self.do_request(action, data=item.to_dict())

    def slide_validate_v2(self, item: SlideItem):
        '''
        滑块非接口，优先
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/slide_v2"
        return self.do_request(action, data=item.to_dict())

    def slide_validate_v2_color(self, item: SlideItem):
        '''
        滑块非接口，优先
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/slide_v2_color"
        return self.do_request(action, data=item.to_dict())

    def click_validate(self, item: ClickItem):
        '''
        文字点选、图标点选、等识别
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/click"
        return self.do_request(action, data=item.to_dict())

    def rotate_validate(self, item: CommonItem):
        '''
        单双滑块、文字点选、图标点选、等识别
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/rotate"
        return self.do_request(action, data=item.to_dict())

    def trajectory_validate(self, item: CommonItem):
        '''
        单双滑块、文字点选、图标点选、等识别
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/trajectory"
        return self.do_request(action, data=item.to_dict())

    def bank_key_ocr(self, item: UniversalItem):
        '''
        Ukey 屏幕数字
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/bankkey"
        return self.do_request(action, data=item.to_dict())

    def bank_key_yuandong(self, item: UniversalItem):
        '''
        Ukey 屏幕数字
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/bankkey_yuandong"
        return self.do_request(action, data=item.to_dict())

    def zfb_ocr(self, item: UniversalItem):
        '''
        支付宝验证码
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/zfbocr"
        return self.do_request(action, data=item.to_dict())

    def zdw_ocr(self, item: CommonItem):
        '''
        中登网验证码
        :param item:
        :return:
        '''
        action = "/api/v1/ocr/zdwocr"
        return self.do_request(action, data=item.to_dict())

    def universal_ocr(self, item: UniversalItem):
        '''
        通用识别 非验证码
        :return:
        '''
        action = "/api/v1/ocr/universalocr"
        return self.do_request(action, data=item.to_dict())

    def universal_ocr2(self, item: UniversalItem):
        '''
        通用识别 非验证码
        :return:
        '''
        action = "/api/v1/ocr/universalocr2"
        return self.do_request(action, data=item.to_dict())

    def icbc_pay_bill(self, item: PayBillItem):
        '''
        ICBC 颜色验证码
        :return:
        '''
        action = "/api/v1/ocr/icbc_pay_bill"
        return self.do_request(action, data=item.to_dict())

    def zsrcb_pay_bill(self, item: PayBillItem):
        '''
        zsrcb 颜色验证码
        :return:
        '''
        action = "/api/v1/ocr/zsrcb_pay_bill"
        return self.do_request(action, data=item.to_dict())

    def color_num(self, item: PayBillItem):
        '''
        颜色数字识别
        :return:
        '''
        action = "/api/v1/ocr/color_num"
        return self.do_request(action, data=item.to_dict())

    def table_ocr(self, item: TableItem):
        '''
        表格识别
        :return:
        '''
        action = "/api/v1/ocr/table"
        return self.do_request(action, data=item.to_dict(), stream=True)

    def simple_table(self, item: UniversalItem):
        '''
        简单表格识别
        :return:
        '''

        action = "/api/v1/ocr/simple_table"
        return self.do_request(action, data=item.to_dict())

    def aiocr(self, item: UniversalItem):
        '''
        大模型通用验证码
        :return:
        '''
        action = "/api/v1/ocr/aiocr"
        return self.do_request(action, data=item.to_dict())

    def paddle_ocr_rec(self, item: UniversalItem):
        '''
        paddle ocr模型仅rec
        :return:
        '''
        action = "/api/v1/ocr/paddle_ocr_rec"
        return self.do_request(action, data=item.to_dict())

    def wph_ocr(self, item: TwoImageItem):
        '''
        唯品会验证码OCR
        '''
        action = "/api/v1/ocr/wph"
        return self.do_request(action, data=item.to_dict())

    def click_symbols(self, item: ClickItem):
        action = "/api/v1/ocr/click_symbols"
        return self.do_request(action, data=item.to_dict())

    def callback_ocr(self, item: CallbackRequest):
        action = "/api/v1/ocr/callback"
        return self.do_request(action, data=item.to_dict())

    def yuxu_ocr(self, item: YuxuItem):
        action = "/api/v1/ocr/yuxu"
        return self.do_request(action, data=item.to_dict())

    def invoice_rec(self,item:NormalFileItem):
        action = "/api/v1/ocr/invoice"
        return self.do_request(action, data=item.to_dict())


class FingardOcrAts(FingardOcr):

    def __init__(self, token, host="http://ats.fingard.net:9561/robot/proxy/ocr/"):
        super().__init__(token, host)
        self.host = host  # 带http 末端无/
        self.token = token

    def do_request(self, path, data) -> ResultJson:
        '''
        发送识别请求
        :param path:
        :param data:
        :return:
        仅请求方式不同 其他方法全继承
        '''
        verify_type = data.pop('verify_type', "")
        pri_id = data.pop('pri_id', "")
        if verify_type:
            data['verify_type'] = VERIFY_TYPE_MAPPING.get(verify_type, verify_type)
        if pri_id:
            data['pri_id'] = PRI_MAPPING.get(pri_id, pri_id)
        # 当前应用，header 中key 不允许有下划线
        headers = {
            'token': self.token,
            'action': path,
        }
        try:
            result = requests.post(self.host, json=data, headers=headers)
            if result.json().get('code') != 0 and result.json().get('code') != 1:
                raise Exception(f"接口请求异常，报错内容：{result.json().get('message')}")
            return ResultJson(result.json())
        except Exception as e:
            raise Exception(f"HOST:{self.host}配置有误或网络异常，请检查配置项，报错内容：{str(e)}")


def universal_validate(img_path):
    fingard = FingardOcr(token="", host=OCR_HOST)
    res = fingard.universal_validate(UniversalItem(file2base64(img_path)))
    return res.data



if __name__ == '__main__':

    # 类配置
    #cef3adf1b42e422695ceaacc5f4e24af
    # fingard = FingardOcr(token="cef3adf1b42e422695ceaacc5f4e24af")
    # fingard = FingardOcr(token="7231774ab09940a294aa2574f8b738fb")  # token为客户api_token 钉钉小窗林文杰提供
    fingard = FingardOcr(token="", host="http://127.0.0.1:8600")  # token为客户api_token 钉钉小窗林文杰提供
    res = fingard.invoice_rec(NormalFileItem(file_base64=file2base64(r"C:\Users\FG\Desktop\运维\京东方\005.销项_增值税纸质普票.jpg"),file_type="jpg"))
    print(res.data)
    # fingard = FingardOcr(token="", host="http://10.60.43.71:8000")
    # # # fingard = FingardOcrAts(token="3cf645c11b664f6aaec0698156b33180")   对应host  http://ats.fingard.net:9561/robot/proxy/ocr/  公版组件ip 若客户有开通这个网络且不许开通更多网络用这个
    # img_path = r"C:\Users\FG\Desktop\zhipiao\1\huifeng1.png"
    # res = requests.post("http://127.0.0.1:5005/cheque_ocr", json={"image": pil2base64(img_path),"cheque_type":"hsbc"})
    # print(res.json())

    # 函数1
    # path = r"C:\Users\FG\Desktop\运维\汇总\汇总\8月（资金预算权限处理）\8月\果蔬权限申请8.25.pdf"
    # root_save_path = r"E:\rpaocr\temp_image"
    # base64_list = file_to_base64_list(path)
    # num = 0
    # for one_base64 in base64_list:
    #     num = num + 1
    #     try:
    #         one_cv2 = card_rotate(one_base64)
    #         one_base64 = save_cv2_image_to_base64(one_cv2, os.path.join(root_save_path, f"{num}.png"))
    #     except:
    #         pass
    #     res = fingard.universal_ocr2(UniversalItem(image=one_base64))  # 替换后若成功率不高钉钉小窗林文杰
    #     data = res.data
    #     for one_data in data:
    #         print(one_data)
    """
    浦发银行去除水印
            # 转换为HSV色彩空间
            hsv = cv2.cvtColor(one_cv2, cv2.COLOR_BGR2HSV)
            h, s, v = cv2.split(hsv)
            v[v >= 150] = 255
            hsv = cv2.merge([h, s, v])
            # 转换回BGR色彩空间
            one_cv2 = cv2.cvtColor(hsv, cv2.COLOR_HSV2BGR)
            one_base64 = save_cv2_image_to_base64(one_cv2, os.path.join(root_save_path, f"{num}.png"))
    """


    # 函数2
    # path = r"C:\Users\FG\Desktop\运维\火炬邮件示例\中国民生银行.pdf"
    # root_save_path = r"C:\Users\FG\Desktop\test"
    # base64_list = file_to_base64_list(path)
    # num = 0
    # for one_base64 in base64_list:
    #     num = num + 1
    #     one_cv2 = base64_to_cv2(one_base64)
    #     one_cv2 = cv2.rotate(one_cv2, cv2.ROTATE_90_CLOCKWISE)
    #     one_base64 = save_cv2_image_to_base64(one_cv2, os.path.join(root_save_path, f"{num}.png"))
    #     res = fingard.universal_ocr2(UniversalItem(image=one_base64))
    #     data = res.data
    #     print(f"---------{num}--------------")
    #     for one_data in data:
    #         print(one_data)
    # path = r"C:\Users\FG\Desktop\运维\京东方\002.销项-纸质专用发票.jpg"
    # b64 = file_to_base64_list(path)
    # print(b64)
    # # 将b64写入txt文件
    # with open(r"C:\Users\FG\Desktop\b64_output.txt", "w") as f:
    #     for item in b64:
    #         f.write(item + "\n")
    #path = r"C:\Users\FG\Desktop\运维\洪盛\02e9351f751a460b2c08d3ee377226b.jpg"
    #res = fingard.zfb_ocr(UniversalItem(image=pil2base64(path),image_type="png", pri_id="",number=0))


    # base64_list = file_to_base64_list(path)
    # num = 0
    # for one_base64 in base64_list:
    #     num = num + 1
    #     res = fingard.bank_key_yuandong(UniversalItem(image=one_base64,number=6))
    #     data = res.data
    #     print(data)


    # res = fingard.simple_table(UniversalItem(image=pil2base64(img_path)))
    # img_path = r"C:\Users\FG\Desktop\测试\6.png"
    # 网银Ukey数字验证码
    # # res = fingard.zdw_ocr(CommonItem(image=pil2base64(img_path),verify_type='red'))
    # path_slide = r'C:\Users\FG\Desktop\jdf\c\picture4.png'
    # import cv2
    # img = cv2.imread(path_slide)
    # kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3))
    # # 对彩色图像进行膨胀操作
    # dilated_img = cv2.erode(img, kernel, iterations=1)
    # cv2.imwrite(r'C:\Users\FG\Desktop\jdf\c\dilated_color_image.png', dilated_img)
    # res = fingard.paddle_ocr_rec(UniversalItem(image=pil2base64(r'C:\Users\FG\Desktop\jdf\c\dilated_color_image.png')))
    # print(res.data)
    # data = res.data  # 对应的验证码数据
    # # TODO 业务逻辑
    # # 回传结果
    # fingard.callback_ocr(CallbackRequest(uid=res.uid, is_correct=True))  # True可以不传  默认True

    '''
    # 通用验证码
    res = fingard.universal_validate(UniversalItem(image=pil2base64(img_path),image_type="png", pri_id="",number=0))

    # 逻辑运算验证码
    res = fingard.arithmetic_validate(UniversalItem(image=pil2base64(img_path),image_type="png", pri_id="",number=0))

    # 滑块验证码
    path_slide = r'slide.png'
    path_background = r'background.png'
    res = fingard.slide_validate_v2(SlideItem(image=pil2base64(path_slide), background_image=pil2base64(path_background),verify_type="20110"))  # 替换后若成功率不高钉钉小窗林文杰

    # 颜色边界的滑块验证码
    res = fingard.slide_validate_v2_color(SlideItem(image=pil2base64(path_slide), background_image=pil2base64(path_background), verify_type="20110", threshold1=50, threshold2=60))


    # 点选验证码
    res = fingard.click_validate(ClickItem(image=pil2base64(path_slide), verify_type="通用图标点选",direction='',click_num='',extra=''))

    # 旋转验证码
    res = fingard.rotate_validate(CommonItem(image=pil2base64(img_path), verify_type="通用旋转类型"))

    # 轨迹验证码
    res = fingard.trajectory_validate(CommonItem(image=pil2base64(img_path), verify_type="通用轨迹验证"))

    # 网银Ukey数字验证码
    res = fingard.bank_key(UniversalItem(image=pil2base64(img_path),image_type="png", pri_id="",number=0))

    # 网银Ukey数字验证码 远东版本
    res = fingard.bank_key_yuandong(UniversalItem(image=pil2base64(img_path), image_type="png", pri_id="", number=8))

    # 网银Ukey 远东版本
    res = fingard.bank_key_yuandong(UniversalItem(image=pil2base64(img_path),image_type="png", pri_id="",number=8))

    # 支付宝文字点选验证码
    res = fingard.zfb_ocr(UniversalItem(image=pil2base64(img_path),image_type="png", pri_id="",number=0))

    # 中登网文字点选验证码
    res = fingard.zdw_ocr(CommonItem(image=pil2base64(img_path),verify_type='blue'))

    # 银行支付彩色数字验证码
    res = fingard.icbc_pay_bill(PayBillItem(image=pil2base64(img_path), bill_num="021104000120010016435"))
    res = fingard.zsrcb_pay_bill(PayBillItem(image=pil2base64(img_path), bill_num="44368801040027820"))

    # 通用ocr
    res = fingard.universal_ocr(UniversalItem(image=pil2base64(img_path),image_type="png", pri_id="",number=0))

    # 有线表格ocr
    res = fingard.table_ocr(UniversalItem(image=pil2base64(img_path)))

    # 优化的一类点选图标验证码
    res = fingard.click_symbols(ClickItem(image=pil2base64(img_path), verify_type="图标点选1", direction='', click_num='', extra=''))
    '''
