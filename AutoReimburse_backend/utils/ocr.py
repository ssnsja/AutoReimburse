import os
# 彻底禁用系统层面的代理环境变量
os.environ['http_proxy'] = ''
os.environ['https_proxy'] = ''
os.environ['all_proxy'] = ''
os.environ['HTTP_PROXY'] = ''
os.environ['HTTPS_PROXY'] = ''
os.environ['ALL_PROXY'] = ''

# 显式指定所有请求都不走代理
os.environ['no_proxy'] = '*'
import fitz
import requests
import json
import base64
import urllib3

# 如果中转站证书没问题，建议注释掉下面这两行
#urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

def extract_invoice_info_via_gpt(file_path: str) -> dict:
    # 1. 修正后的中转站完整地址
    api_url = "https://hoviwcode.cc/v1/chat/completions"
    api_key = "sk-dUP9aobNjjMzOiwKfxiIKd7DGovyVxcy"

    # 2. 预处理逻辑（PDF 转图片）
    temp_img_path = None
    abs_path = os.path.abspath(file_path)
    
    try:
        if abs_path.lower().endswith(".pdf"):
            process_path = pdf_to_image(abs_path)
            temp_img_path = process_path
        else:
            process_path = abs_path

        # 读取图片转 Base64
        with open(process_path, "rb") as f:
            base64_image = base64.b64encode(f.read()).decode('utf-8')

        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}"
        }

        payload = {
                    "model": "gpt-5.4-mini", # ⚠️注意：请确认你的中转站和该模型确实支持 json_schema 模式
                    "messages": [
                        {
                            "role": "user",
                            "content": [
                                # 提示词可以变得非常精简，因为具体要什么字段已经在下面的 schema 里定义死了
                                {"type": "text", "text": "请提取这张发票上的关键信息。"},
                                {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{base64_image}"}}
                            ]
                        }
                    ],
                    # ================= 核心改造区域 =================
                    "response_format": {
                        "type": "json_schema",
                        "json_schema": {
                            # 给这个数据结构起个英文名字（仅用于后台标识，不能有空格或中文）
                            "name": "invoice_extraction", 
                            "schema": {
                                "type": "object",
                                "properties": {
                                    "项目": {
                                        "type": "string",
                                        "description": "发票上的服务名称、货物名称或项目明细"
                                    },
                                    "摘要": {
                                        "type": "string",
                                        "description": "发票的摘要说明"
                                    },
                                    "日期": {
                                        "type": "string",
                                        "description": "开票日期，尽量整理为 YYYY-MM-DD 的格式"
                                    },
                                    "金额": {
                                        "type": "number",
                                        "description": "发票的最终总金额。必须是纯数字（整数或浮点数），绝对不要包含'元'或'¥'等符号"
                                    }
                                },
                                # 强制要求大模型必须返回这4个字段，一个都不能少
                                "required": ["项目", "摘要", "日期", "金额"],
                                
                                # 核心锁死机制：严禁大模型擅自添加任何其他字段！
                                "additionalProperties": False 
                            },
                            # 开启严格模式，确保 100% 遵守上面的规则
                            "strict": True
                        }
                    }
                    # ===============================================
                }

        # 3. 直连请求（移除 proxies 参数）
        response = requests.post(
            api_url,
            headers=headers,
            json=payload,
            timeout=60,      # 中转站有时较慢，建议设为 60s
            verify=True      # 直连通常开启验证更安全
        )
        
        print(f"API 状态码: {response.status_code}")
        print(f"API 返回内容: {response.text}")
        # 如果报错，打印具体的返回内容协助排查
        if response.status_code != 200:
            print(f"中转站返回错误 ({response.status_code}): {response.text}")

        response.raise_for_status()
        content = response.json()['choices'][0]['message']['content']
        return json.loads(content)

    except Exception as e:
        print(f"GPT识别报错详情: {e}")
        return {"项目": "错误", "摘要": str(e), "日期": "N/A", "金额": 0.0}
    finally:
        # 清理临时图片
        if temp_img_path and os.path.exists(temp_img_path):
            os.remove(temp_img_path)

def encode_image_to_base64(image_path):

    """将图片文件转换为 Base64 编码"""

    with open(image_path, "rb") as image_file:

        return base64.b64encode(image_file.read()).decode('utf-8')

def pdf_to_image(pdf_path: str) -> str:
    doc = fitz.open(pdf_path)
    page = doc.load_page(0)
    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
    img_path = pdf_path.replace(".pdf", "_temp_for_gpt.png")
    pix.save(img_path)
    doc.close()
    return img_path