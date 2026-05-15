import os
import shutil
import uuid
import logging
from typing import List
from fastapi import FastAPI, UploadFile, File, Form, BackgroundTasks, HTTPException
from fastapi.responses import FileResponse
from fastapi.middleware.cors import CORSMiddleware

# 假设你的工具函数放在 utils 文件夹中
from utils.ocr import extract_invoice_info_via_gpt
from utils.utils import get_pinyin_initials, generate_reimburse_excel
# 修改前：
# from utils.utils import get_pinyin_initials, generate_reimburse_excel
# 修改后：
from utils.utils import (
    get_pinyin_initials, 
    generate_reimburse_excel, 
    generate_a5_reimburse_excel, 
    convert_excel_to_pdf
)
# 初始化日志
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = FastAPI(title="AutoReimburse API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition"]
)

TEMP_BASE = "./temp_workspace"

def clean_up_workspace(path: str):
    """后台任务：清理临时工作目录"""
    if os.path.exists(path):
        shutil.rmtree(path)
        logger.info(f"成功清理临时目录: {path}")

@app.post("/api/upload_and_generate")
async def upload_and_generate(
    background_tasks: BackgroundTasks,
    name: str = Form(...),
    date: str = Form(...),
    files: List[UploadFile] = File(...)
):
    name_initials = get_pinyin_initials(name)
    folder_name = f"xccw{date}{name_initials}"
    task_id = str(uuid.uuid4())
    
    task_root = os.path.abspath(os.path.join(TEMP_BASE, task_id))
    work_dir = os.path.join(task_root, folder_name)
    os.makedirs(work_dir, exist_ok=True)

    reimburse_items = []

    try:
        # --- 核心逻辑：循环处理每一个文件 ---
        for idx, file in enumerate(files):
            file_path = os.path.join(work_dir, file.filename)
            
            # 1. 保存文件
            with open(file_path, "wb") as buffer:
                shutil.copyfileobj(file.file, buffer)

            logger.info(f"正在识别第 {idx+1} 个文件: {file.filename}")
            
            # 2. 调用 GPT 识别 (必须在循环内，确保每个文件都被识别)
            info = extract_invoice_info_via_gpt(file_path)
            
            # 3. 安全转换金额 (必须在循环内)
            # 找到 main.py 中金额转换的那几行，替换为：
            try:
                raw_amount = info.get("金额", 0)
                # 彻底过滤：掉 ¥, ￥, 逗号, 空格, 以及可能出现的 "元" 字
                clean_amount = str(raw_amount).replace('￥', '').replace('¥', '').replace(',', '').replace('元', '').strip()
                amount = float(clean_amount) if clean_amount else 0.0
            except Exception:
                amount = 0.0
                logger.warning(f"金额转换失败，原始数据为: {raw_amount}")

            # 4. 添加入列表 (必须在循环内)
            reimburse_items.append([
                idx + 1,
                name,
                info.get("项目", "日常报销"),
                info.get("摘要", "自动识别"),
                info.get("日期", date),
                amount
            ])
            logger.info(f"文件 {file.filename} 识别完成: {amount}元")

        # --- 循环结束后执行 ---
        
        # 5. 生成 Excel
        excel_name = f"{folder_name}_清单.xlsx"
        excel_path = os.path.join(work_dir, excel_name)
        generate_reimburse_excel(reimburse_items, excel_path)
        # ------------------ 全新追加部分 ------------------
       # ------------------ 强化版 A5 生成 ------------------
        a5_excel_name = f"{folder_name}_A5标准报销单.xlsx"
        a5_excel_path = os.path.join(work_dir, a5_excel_name)
        
        a5_pdf_name = f"{folder_name}_A5标准报销单.pdf"
        a5_pdf_path = os.path.join(work_dir, a5_pdf_name)
        
        try:
            # 生成新版 Excel
            generate_a5_reimburse_excel(reimburse_items, a5_excel_path)
            
            # 关键：检查 Excel 是否真的落盘了
            if os.path.exists(a5_excel_path):
                logger.info(f"成功生成 A5 Excel，大小: {os.path.getsize(a5_excel_path)} 字节")
                # 尝试转 PDF
                convert_excel_to_pdf(a5_excel_path, a5_pdf_path)
            else:
                logger.error("A5 Excel 文件并未在磁盘生成！")
                
        except Exception as e:
            logger.error(f"生成 A5 报销单或 PDF 时发生错误: {str(e)}")
        
        # --- 打包前最后的真相检查 ---
        import time
        time.sleep(1) # 给磁盘 1 秒钟的缓冲
        logger.info(f"打包前文件夹内容清单: {os.listdir(work_dir)}")
        # --------------------------------------------------
 
        
        # 6. 打包 ZIP
        zip_base_path = os.path.join(task_root, folder_name)
        shutil.make_archive(zip_base_path, 'zip', task_root, folder_name)
        full_zip_path = f"{zip_base_path}.zip"

        if not os.path.exists(full_zip_path):
            raise Exception("ZIP 文件生成失败")

        # 7. 清理任务（建议延迟执行，防止 Windows 下占用导致下载失败）
        #background_tasks.add_task(clean_up_workspace, task_root)
        logger.info(f"后端任务 {task_id} 已完成，结果已保存至: {full_zip_path}")
        return FileResponse(
            path=full_zip_path,
            filename=f"{folder_name}.zip",
            media_type="application/zip",
            headers={"Access-Control-Expose-Headers": "Content-Disposition"}
        )

    except Exception as e:
        logger.error(f"严重错误: {str(e)}")
        # 即使报错也尝试清理
        #background_tasks.add_task(clean_up_workspace, task_root)
        raise HTTPException(status_code=500, detail=str(e))

if __name__ == "__main__":
    if not os.path.exists(TEMP_BASE):
        os.makedirs(TEMP_BASE)
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8010)