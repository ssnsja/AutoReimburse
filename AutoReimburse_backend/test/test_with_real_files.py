import os
import sys
import io
import zipfile
import pytest
from fastapi.testclient import TestClient

# --- 关键修改：将后端根目录添加到 sys.path ---
# 获取当前脚本所在目录的上一级目录（即 AutoReimburse_backend）
current_dir = os.path.dirname(os.path.abspath(__file__))
parent_dir = os.path.dirname(current_dir)
sys.path.append(parent_dir)

# 现在可以正常导入了
from main import app

# 初始化测试客户端
client = TestClient(app)

def test_process_real_files():
    """
    测试读取本地真实 PDF 和图片并验证后端合并逻辑
    """
    user_name = "张三"
    report_date = "2026-04-29"
    expected_prefix = "xccw20260429zs"
    
    # 修改路径指向：real_invoices 位于 test 目录的同级
    invoice_dir = os.path.join(parent_dir, "real_invoices")
    
    if not os.path.exists(invoice_dir) or not os.listdir(invoice_dir):
        pytest.skip(f"跳过测试：请确保 '{invoice_dir}' 文件夹内有真实的 PDF 或图片。")

    files_to_upload = []
    opened_files = []
    supported_extensions = ('.pdf', '.jpg', '.jpeg', '.png')
    
    for filename in os.listdir(invoice_dir):
        if filename.lower().endswith(supported_extensions):
            file_path = os.path.join(invoice_dir, filename)
            f = open(file_path, "rb")
            opened_files.append(f)
            
            mime_type = "application/pdf" if filename.lower().endswith('.pdf') else "image/jpeg"
            files_to_upload.append(("files", (filename, f, mime_type)))

    print(f"\n[测试开始] 正在上传来自 {invoice_dir} 的 {len(files_to_upload)} 个文件...")

    try:
        response = client.post(
            "/api/upload_and_generate",
            data={"name": user_name, "date": report_date},
            files=files_to_upload
        )

        assert response.status_code == 200
        with zipfile.ZipFile(io.BytesIO(response.content)) as z:
            file_list = z.namelist()
            assert any(expected_prefix in f for f in file_list)
            assert any(f.endswith("_凭证.pdf") for f in file_list)
            assert any(f.endswith("_清单.xlsx") for f in file_list)
            print(f"[验证成功] 生成了符合规则的压缩包: {expected_prefix}")

    finally:
        for f in opened_files:
            f.close()

if __name__ == "__main__":
    pytest.main([__file__, "-s"])