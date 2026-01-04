#!/usr/bin/env python3
"""
Excel图片提取 MCP服务

从Excel文件中提取名称/标识与图片的映射关系。
通用设计，适用于商品、人员、资产、设备等任何场景。
支持懒加载模式：仅提取匹配指定名称的行。

启动: python mcp_excel_image_parser.py
"""

import sys
import json
import uuid
import shutil
from pathlib import Path
from fastapi import FastAPI, Response, UploadFile, File, Form
from fastapi.responses import FileResponse
import uvicorn
import threading

sys.path.insert(0, str(Path(__file__).parent))

from mcp.server.fastmcp import FastMCP
from mcp.server.transport_security import TransportSecuritySettings
from excel_image_extractor import ExcelImageExtractor

# 创建FastAPI应用用于图片预览和文件上传
preview_app = FastAPI()
images_dir = Path.cwd() / "images"
images_dir.mkdir(exist_ok=True)
uploads_dir = Path.cwd() / "uploads"
uploads_dir.mkdir(exist_ok=True)

# 全局extractor引用，用于查找图片路径
_global_extractor = None

@preview_app.get("/preview/{filename}")
async def preview_image(filename: str):
    """图片预览接口"""
    # 首先从extractor缓存中查找完整路径
    if _global_extractor:
        for name, info in _global_extractor.data.items():
            img_path = Path(info.get('image', ''))
            if img_path.name == filename and img_path.exists():
                return FileResponse(
                    str(img_path),
                    media_type="image/png",
                    headers={"Cache-Control": "public, max-age=3600"}
                )
    
    # 如果缓存中没有，尝试从默认目录查找
    filepath = images_dir / filename
    if filepath.exists():
        return FileResponse(
            str(filepath),
            media_type="image/png",
            headers={"Cache-Control": "public, max-age=3600"}
        )
    
    return Response(status_code=404, content="图片不存在", media_type="text/plain")

@preview_app.post("/upload")
async def upload_excel(
    file: UploadFile = File(...),
    sheet_name: str = Form(None),
    name_column: str = Form(None),
    image_column: str = Form(None),
    name_value: str = Form(None),
    max_rows: str = Form(None),
    include_base64: str = Form("false")
):
    """上传Excel文件并提取图片"""
    if not file.filename.endswith(('.xlsx', '.xlsm')):
        return Response(
            status_code=400,
            content=json.dumps({"error": "仅支持 .xlsx 或 .xlsm 文件"}, ensure_ascii=False),
            media_type="application/json"
        )
    
    file_id = str(uuid.uuid4())
    file_path = uploads_dir / f"{file_id}_{file.filename}"
    
    try:
        with open(file_path, "wb") as f:
            shutil.copyfileobj(file.file, f)
        
        max_rows_int = int(max_rows) if max_rows and max_rows.strip() else None
        include_base64_bool = include_base64.lower() in ("true", "1", "yes")
        
        result = await extractor.extract(
            excel_path=str(file_path),
            sheet_name=sheet_name if sheet_name else None,
            name_column=name_column if name_column else None,
            image_column=image_column if image_column else None,
            output_dir=None,
            name_value=name_value if name_value else None,
            max_rows=max_rows_int,
            include_base64=include_base64_bool
        )
        
        return Response(
            content=json.dumps(result, ensure_ascii=False, indent=2),
            media_type="application/json"
        )
    except Exception as e:
        return Response(
            status_code=500,
            content=json.dumps({"error": str(e)}, ensure_ascii=False),
            media_type="application/json"
        )
    finally:
        if file_path.exists():
            file_path.unlink()

# 配置 transport_security 以允许 Docker 容器访问
transport_security = TransportSecuritySettings(
    enable_dns_rebinding_protection=True,
    allowed_hosts=[
        "127.0.0.1:*",
        "localhost:*",
        "[::1]:*",
        "0.0.0.0:*",
        "host.docker.internal:*",  # Windows/Mac Docker Desktop
    ],
    allowed_origins=[
        "http://127.0.0.1:*",
        "http://localhost:*",
        "http://[::1]:*",
        "http://0.0.0.0:*",
        "http://host.docker.internal:*",  # Windows/Mac Docker Desktop
    ],
)

mcp = FastMCP("excel-image-extractor", transport_security=transport_security)

# 获取预览服务地址（默认8000端口）
def get_preview_url(port: int = 8000) -> str:
    return f"http://127.0.0.1:{port}"

extractor = ExcelImageExtractor(preview_base_url=get_preview_url())
_global_extractor = extractor


@mcp.tool()
async def extract_images(
    excel_path: str,
    sheet_name: str | None = None,
    name_column: str | None = None,
    image_column: str | None = None,
    output_dir: str | None = None,
    name_value: str | None = None,
    max_rows: int | None = None,
    include_base64: bool = False
) -> str:
    """
    从Excel文件中提取名称与图片的映射关系，并将图片保存到本地文件系统。
    
    核心功能：
    1. 从Excel工作表中提取嵌入的图片
    2. 根据指定列的名称/标识建立图片映射关系
    3. 将图片保存为PNG文件到指定目录
    4. 返回图片路径、预览URL等元数据信息
    
    适用场景：商品图片管理、人员照片提取、资产图片归档、设备图片导出等任何需要从Excel中批量提取图片的场景。
    
    【必填参数】
    - excel_path: Excel文件的完整路径或URL（支持本地路径和HTTP/HTTPS URL）
      
      **Dify平台使用（推荐）：**
      当用户在Dify中上传文件时，使用 `{{sys.files[0].url}}` 获取文件URL：
      - 示例: `{{sys.files[0].url}}`
      - 这会自动获取用户上传的第一个文件的URL，格式类似: "https://storage.dify.ai/files/abc123.xlsx"
      - 工具会自动从URL下载文件并处理，处理完成后自动清理临时文件
      
      **本地路径示例：**
      - Windows: "C:/data/products.xlsx"、"D:\\资料\\人员信息.xlsx"
      - Linux/Mac: "/home/user/data/products.xlsx"
      
      **URL示例：**
      - "https://storage.dify.ai/files/abc123.xlsx"
      - "http://example.com/file.xlsx"
      
      注意：URL文件会自动下载到临时目录，处理完成后自动清理
    
    【可选参数】
    - sheet_name: 工作表名称
      不指定则使用第一个工作表（active sheet）
      示例: "Sheet1"、"商品列表"、"员工信息"
    
    - name_column: 名称/标识所在列，用于建立名称与图片的映射关系
      可以是列字母（A/B/C）或列标题名称（第一行作为标题匹配）
      不指定则默认使用第一列（A列）
      示例: "A"、"B"、"商品名称"、"员工姓名"、"设备编号"
    
    - image_column: 图片所在列（用于定位图片位置）
      可以是列字母或列标题名称
      不指定则自动提取该行的任意图片（推荐，更灵活）
      示例: "C"、"图片"、"照片"
    
    - output_dir: 图片保存目录
      不指定则保存到当前工作目录的 images 文件夹
      图片文件名格式：{名称}_{行号}.png（名称中的特殊字符会被清理）
    
    - name_value: 要匹配的名称值（懒加载模式，精确或模糊匹配）
      如果指定，只提取匹配该名称的行，跳过其他行，提高效率
      适用于只需要特定行的图片的场景
      示例: "张三"、"A001"、"iPhone 15"
    
    - max_rows: 最大解析行数（仅在不指定name_value时生效）
      默认值: 5行（防止意外处理大量数据）
      如果指定为0或负数，则解析所有行（谨慎使用，可能很慢）
      示例: 10（解析前10行）、0（解析所有行）
    
    - include_base64: 是否在返回结果中包含base64编码的图片数据
      默认值: False（推荐，保持响应轻量）
      设置为True时：返回结果中每个成功提取的图片会包含base64字段
      使用场景：
        - 单张图片提取（name_value模式）：可以设置为True，方便直接使用base64
        - 批量提取（max_rows>1）：强烈建议保持False，因为：
          * base64编码会使响应体积增加约33%
          * 多张图片的base64会导致JSON响应非常大（可能几MB到几十MB）
          * 传输和解析时间显著增加
          * 内存占用大幅提升
      如果批量提取后需要base64，建议使用get_image工具按需获取
      示例: true（包含base64）、false（不包含，默认）
    
    【返回值】
    返回JSON字符串，包含以下字段：
    - total: 处理的总行数（排除空行）
    - success: 成功提取图片的数量
    - no_image: 没有图片的数量
    - errors: 处理错误的数量
    - output_dir: 图片保存的目录路径
    - limited: 是否受到行数限制（true/false）
    - max_rows: 实际使用的最大行数限制
    - total_available_rows: Excel中可用的总行数（仅在limited=true时返回）
    - message: 处理结果提示信息（包含处理统计和操作建议）
    - results: 数组，每行的详细处理结果
      成功提取的项（status='ok'）包含：
        - name: 名称/标识（从name_column读取的值）
        - row: Excel行号（从2开始，第1行是标题）
        - image: 图片文件的完整路径（可直接用于读取文件）
        - preview_url: 图片预览地址（HTTP URL，可通过浏览器访问，格式：http://127.0.0.1:8001/preview/{文件名}）
        - status: 'ok'（成功）
        - base64: Base64编码的图片数据（仅当include_base64=true时包含，格式：data:image/png;base64,{base64字符串}）
      失败的项包含：
        - name: 名称/标识
        - row: Excel行号
        - status: 'no_image'（该行没有图片）或'error'（处理出错）
        - error: 错误信息（仅当status='error'时）
    
    【使用示例】
    
    **Dify平台示例（推荐）：**
    1. 处理用户上传的Excel文件（前3行）:
      extract_images(
        excel_path="{{sys.files[0].url}}",
        sheet_name="Product list",
        name_column="Categories",
        max_rows=3
      )
    
    2. 处理用户上传的Excel文件（所有行）:
      extract_images(
        excel_path="{{sys.files[0].url}}",
        sheet_name="Product list",
        name_column="Categories",
        max_rows=0
      )
    
    **本地文件示例：**
    3. 默认调用（只解析前5行，不包含base64）:
      extract_images(excel_path="C:/products.xlsx")
    
    4. 指定解析行数:
      extract_images(excel_path="C:/products.xlsx", max_rows=10)
    
    5. 解析所有行（谨慎使用）:
      extract_images(excel_path="C:/products.xlsx", max_rows=0)
    
    6. 懒加载模式（只提取匹配的行，单张图片可包含base64）:
      extract_images(excel_path="C:/员工.xlsx", name_value="张三", include_base64=true)
    
    7. 指定列和懒加载:
      extract_images(excel_path="C:/员工.xlsx", sheet_name="员工表", name_column="姓名", image_column="照片", name_value="张三")
    
    8. 批量提取并包含base64（不推荐，响应会很大）:
      extract_images(excel_path="C:/products.xlsx", max_rows=10, include_base64=true)
    
    【性能建议】
    - 批量提取（>1张图片）：include_base64保持False，需要时用get_image工具获取
    - 单张提取（name_value模式）：可以设置include_base64=true
    - 大量数据：使用name_value懒加载模式，避免一次性处理所有行
    """
    try:
        result = await extractor.extract(
            excel_path=excel_path,
            sheet_name=sheet_name,
            name_column=name_column,
            image_column=image_column,
            output_dir=output_dir,
            name_value=name_value,
            max_rows=max_rows,
            include_base64=include_base64
        )
        
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


@mcp.tool()
async def get_image(name: str, format: str = "path") -> str:
    """
    根据名称查询已提取的图片。
    
    在已提取的数据中查找指定名称对应的图片。支持模糊匹配。
    
    【参数】
    - name: 要查询的名称/标识（必填）
      示例: "iPhone 15"、"张三"、"设备A001"
    
    - format: 返回格式（可选）
      - "path": 返回图片文件路径（默认）
      - "base64": 返回Base64编码
    
    【返回值】
    - name: 匹配到的名称
    - image: 图片文件路径
    - preview_url: 图片预览地址（HTTP URL，供其他服务器访问）
    - row: 在Excel中的行号
    - base64: Base64编码（仅当format="base64"时）
    
    【注意】
    需要先调用 extract_images 提取图片后才能查询。
    """
    try:
        result = await extractor.get_image(name, format)
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


@mcp.tool()
async def upload_and_extract(
    file_path: str,
    sheet_name: str | None = None,
    name_column: str | None = None,
    image_column: str | None = None,
    output_dir: str | None = None,
    name_value: str | None = None,
    max_rows: int | None = None,
    include_base64: bool = False
) -> str:
    """
    上传Excel文件并提取图片（通过文件路径）。
    
    此工具支持从已上传到服务器的文件路径提取图片。
    文件需要先通过HTTP POST /upload接口上传，或直接放置在服务器可访问的路径。
    
    【必填参数】
    - file_path: 服务器上的Excel文件路径（上传后的文件路径）
      示例: "./uploads/abc123.xlsx"、"C:/temp/file.xlsx"
    
    【可选参数】
    与 extract_images 工具相同，包括：
    - sheet_name: 工作表名称
    - name_column: 名称/标识所在列
    - image_column: 图片所在列
    - output_dir: 图片保存目录
    - name_value: 要匹配的名称值（懒加载模式）
    - max_rows: 最大解析行数
    - include_base64: 是否包含base64编码
    
    【返回值】
    与 extract_images 工具相同，返回JSON字符串。
    
    【使用示例】
    # 先通过HTTP上传文件到 /upload 接口，获得文件路径后调用
    upload_and_extract(
        file_path="./uploads/abc123.xlsx",
        sheet_name="Product list",
        name_column="Categories",
        max_rows=3
    )
    """
    try:
        result = await extractor.extract(
            excel_path=file_path,
            sheet_name=sheet_name,
            name_column=name_column,
            image_column=image_column,
            output_dir=output_dir,
            name_value=name_value,
            max_rows=max_rows,
            include_base64=include_base64
        )
        
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


@mcp.tool()
async def list_items(limit: int = 100) -> str:
    """
    列出所有已提取的名称-图片映射。
    
    【参数】
    - limit: 返回数量限制（默认100，设为0返回全部）
    
    【返回值】
    - total: 总数量
    - items: 列表，每项包含name、image、preview_url、row
    
    【注意】
    如果返回为空，请先调用 extract_images 提取图片。
    """
    try:
        result = await extractor.list_all(limit)
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


def run_preview_server(port: int = 8001):
    """在后台运行图片预览服务器"""
    import time
    time.sleep(1)  # 等待主线程初始化完成
    try:
        uvicorn.run(preview_app, host="0.0.0.0", port=port, log_level="error")
    except Exception as e:
        print(f"预览服务器启动失败: {e}")

if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--preview-port", type=int, default=8001)
    parser.add_argument("--transport", default="sse", choices=["stdio", "sse"])
    args = parser.parse_args()
    
    # 更新预览URL
    extractor.preview_base_url = get_preview_url(args.preview_port)
    
    # 启动图片预览服务器（仅在SSE模式下）
    if args.transport == "sse":
        preview_thread = threading.Thread(
            target=run_preview_server,
            args=(args.preview_port,),
            daemon=True
        )
        preview_thread.start()
    
    print("=" * 50)
    print("Excel图片提取 MCP服务")
    print("=" * 50)
    
    if args.transport == "stdio":
        mcp.run(transport="stdio")
    else:
        mcp.settings.port = args.port
        mcp.settings.host = "0.0.0.0"  # 绑定到所有网络接口，允许Docker容器访问
        print(f"MCP服务地址: http://0.0.0.0:{args.port}/sse")
        print(f"图片预览地址: http://0.0.0.0:{args.preview_port}/preview/<文件名>")
        print(f"文件上传地址: http://0.0.0.0:{args.preview_port}/upload")
        print("=" * 50)
        mcp.run(transport="sse")
