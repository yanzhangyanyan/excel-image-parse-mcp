# Excel图片提取 MCP服务

从Excel文件中提取名称与图片的映射关系。

**适用场景：** 商品图片、人员照片、资产图片、设备图片等任何需要名称-图片对应的场景。

## 安装

### 方式一：从源码安装（推荐）

```bash
# 克隆或下载项目
cd pythonExcelImage

# 安装依赖
pip install -r requirements.txt
```

### 方式二：打包安装

```bash
# 构建分发包
python -m build

# 安装到系统
pip install dist/excel_image_extractor-1.0.0-py3-none-any.whl

# 或直接安装源码包
pip install .
```

## 运行说明

### 基本运行

```bash
# 启动服务（SSE模式，默认端口8000，预览端口8001）
python mcp_excel_image_parser.py

# 指定MCP服务端口
python mcp_excel_image_parser.py --port 8000

# 指定预览服务端口
python mcp_excel_image_parser.py --preview-port 8001

# 同时指定两个端口
python mcp_excel_image_parser.py --port 8000 --preview-port 8001

# stdio模式（用于Claude Desktop等）
python mcp_excel_image_parser.py --transport stdio
```

### 运行参数说明

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `--port` | 8000 | MCP服务端口（SSE模式） |
| `--preview-port` | 8001 | 图片预览服务端口 |
| `--transport` | sse | 传输模式：`sse` 或 `stdio` |

### 验证运行

启动服务后，你会看到类似输出：

```
==================================================
Excel图片提取 MCP服务
==================================================
MCP服务地址: http://0.0.0.0:8000/sse
图片预览地址: http://0.0.0.0:8001/preview/<文件名>
==================================================
```

### 测试服务

```bash
# 测试MCP服务连接
curl http://127.0.0.1:8000/sse

# 测试图片预览（需要先提取图片）
# 浏览器访问: http://127.0.0.1:8001/preview/A11_5.png
```

---

## 集成配置

### Cursor IDE

编辑配置文件 `~/.cursor/mcp.json`（Windows: `C:\Users\用户名\.cursor\mcp.json`）：

```json
{
  "mcpServers": {
    "excel-image-extractor": {
      "url": "http://127.0.0.1:8000/sse",
      "timeout": 300
    }
  }
}
```

配置后重启Cursor，在MCP面板中应显示绿色状态。

### Dify

1. 进入 **Dify控制台** → **工具** → **自定义工具**
2. 选择 **MCP工具** 类型
3. 配置连接信息：
   - **服务地址**: `http://你的服务器IP:8000/sse`
   - **超时时间**: 300秒（图片提取可能需要较长时间）
4. 保存后在工作流中即可使用

**Dify工作流示例：**
```
开始 → 用户上传Excel文件 → 获取sys.files[0].url → 调用extract_images → 返回提取结果
```

**Dify配置说明：**
- 在Dify应用中启用"文件上传"功能
- 在工作流中使用 `{{sys.files[0].url}}` 获取文件URL
- 将URL传递给 `excel_path` 参数
- 服务会自动从URL下载文件并处理，处理完成后自动清理临时文件

**Dify Docker 环境配置：**

如果 Dify 运行在 Docker 容器中，MCP 服务器运行在宿主机上，需要按以下方式配置：

1. **Windows/Mac Docker Desktop：**
   ```json
   {
     "excel-image-extractor": {
       "transport": "sse",
       "url": "http://host.docker.internal:8000/sse"
     }
   }
   ```

2. **Linux Docker：**
   - 方式一：使用宿主机 IP 地址
     ```json
     {
       "excel-image-extractor": {
         "transport": "sse",
         "url": "http://宿主机IP:8000/sse"
       }
     }
     ```
   - 方式二：使用 `host` 网络模式运行 Dify 容器
     ```bash
     docker run --network host ...
     ```
     然后配置：
     ```json
     {
       "excel-image-extractor": {
         "transport": "sse",
         "url": "http://127.0.0.1:8000/sse"
       }
     }
     ```

3. **确保 MCP 服务器正在运行：**
   ```bash
   python mcp_excel_image_parser.py --port 8000
   ```
   服务器会绑定到 `0.0.0.0:8000`，并已配置允许 `host.docker.internal` 访问，解决 DNS rebinding 保护问题。

4. **验证连接：**
   - 在 Dify 容器内测试：`curl http://host.docker.internal:8000/sse`（Windows/Mac）
   - 或在宿主机测试：`curl http://127.0.0.1:8000/sse`

5. **如果遇到 421 错误：**
   - 确保使用最新版本的代码（已配置 transport_security）
   - 重启 MCP 服务器
   - 检查防火墙设置
   - 对于 Linux Docker，如果 `host.docker.internal` 不可用，使用宿主机 IP 地址

### Claude Desktop

编辑配置文件 `claude_desktop_config.json`：

```json
{
  "mcpServers": {
    "excel-image-extractor": {
      "command": "python",
      "args": ["/完整路径/mcp_excel_image_parser.py", "--transport", "stdio"]
    }
  }
}
```

### 通用HTTP调用

服务启动后，任何支持SSE的客户端都可以连接：

```
SSE端点: http://服务器IP:8000/sse
协议: MCP (Model Context Protocol)
```

**测试连接：**
```bash
curl http://127.0.0.1:8000/sse
```

### 文件上传接口

服务提供HTTP文件上传接口，支持远程直接上传Excel文件：

**上传地址：** `http://服务器IP:8001/upload`

**请求方式：** POST (multipart/form-data)

**参数：**
- `file`: Excel文件（必填，.xlsx或.xlsm格式）
- `sheet_name`: 工作表名称（可选）
- `name_column`: 名称/标识列（可选）
- `image_column`: 图片列（可选）
- `name_value`: 要匹配的名称值（可选，懒加载模式）
- `max_rows`: 最大解析行数（可选，字符串格式，如"3"）
- `include_base64`: 是否包含base64（可选，字符串格式，"true"或"false"）

**使用示例：**
```bash
# 使用curl上传文件
curl -X POST "http://127.0.0.1:8001/upload" \
  -F "file=@/path/to/file.xlsx" \
  -F "sheet_name=Product list" \
  -F "name_column=Categories" \
  -F "max_rows=3"

# 使用Python requests
import requests
with open("file.xlsx", "rb") as f:
    response = requests.post(
        "http://127.0.0.1:8001/upload",
        files={"file": f},
        data={
            "sheet_name": "Product list",
            "name_column": "Categories",
            "max_rows": "3"
        }
    )
    print(response.json())
```

**返回格式：** JSON格式，与 `extract_images` 工具返回值相同。

---

## 工具说明

### extract_images

从Excel文件提取名称-图片映射。

| 参数 | 必填 | 默认值 | 说明 |
|------|:----:|--------|------|
| excel_path | ✓ | - | Excel文件完整路径或URL（支持本地路径和HTTP/HTTPS URL） |
| sheet_name | | 第一个工作表 | 工作表名称（底部标签名） |
| name_column | | A列 | 名称/标识所在列（列字母如A或列标题） |
| image_column | | 同行任意图片 | 图片所在列 |
| output_dir | | ./images | 图片保存目录 |

**调用示例：**
```
# 本地文件
extract_images(excel_path="C:/data/products.xlsx")

# URL文件（Dify平台支持）
extract_images(excel_path="https://storage.dify.ai/files/abc123.xlsx")

# 完整参数
extract_images(
  excel_path="C:/data/员工信息.xlsx",
  sheet_name="员工表",
  name_column="姓名",
  image_column="照片",
  output_dir="C:/output/photos"
)
```

**Dify平台使用：**
在Dify工作流中，可以通过 `{{sys.files[0].url}}` 获取文件URL并传递给工具：
```
extract_images(
  excel_path="{{sys.files[0].url}}",
  sheet_name="Product list",
  name_column="Categories",
  max_rows=3
)
```

### get_image

根据名称查询已提取的图片。

| 参数 | 必填 | 默认值 | 说明 |
|------|:----:|--------|------|
| name | ✓ | - | 名称/标识 |
| format | | path | 返回格式：path或base64 |

**调用示例：**
```
get_image(name="张三")
get_image(name="A001", format="base64")
```

### upload_and_extract

上传Excel文件并提取图片（通过文件路径）。

此工具支持从已上传到服务器的文件路径提取图片。文件需要先通过HTTP POST /upload接口上传，或直接放置在服务器可访问的路径。

| 参数 | 必填 | 默认值 | 说明 |
|------|:----:|--------|------|
| file_path | ✓ | - | 服务器上的Excel文件路径 |
| sheet_name | | - | 工作表名称 |
| name_column | | - | 名称/标识所在列 |
| image_column | | - | 图片所在列 |
| output_dir | | - | 图片保存目录 |
| name_value | | - | 要匹配的名称值（懒加载模式） |
| max_rows | | - | 最大解析行数 |
| include_base64 | | false | 是否包含base64编码 |

**调用示例：**
```
upload_and_extract(
    file_path="./uploads/abc123.xlsx",
    sheet_name="Product list",
    name_column="Categories",
    max_rows=3
)
```

### list_items

列出所有已提取的名称-图片映射。

| 参数 | 默认值 | 说明 |
|------|--------|------|
| limit | 100 | 返回数量限制，0表示全部 |

---

## 部署说明

### 服务器部署

```bash
# 后台运行
nohup python mcp_excel_image_parser.py --port 8000 > mcp.log 2>&1 &

# 或使用systemd
# 创建 /etc/systemd/system/mcp-excel.service
```

### Docker部署

```dockerfile
FROM python:3.11-slim
WORKDIR /app
COPY . .
RUN pip install -r requirements.txt
EXPOSE 8000
CMD ["python", "mcp_excel_image_parser.py"]
```

### 防火墙配置

确保端口8000（或自定义端口）对客户端开放：
```bash
# Linux
sudo ufw allow 8000

# Windows
netsh advfirewall firewall add rule name="MCP Excel" dir=in action=allow protocol=tcp localport=8000
```

---

## 打包说明

### 构建分发包

项目使用标准的 Python 打包方式（基于 `pyproject.toml`）：

```bash
# 安装构建工具
pip install build

# 构建分发包（生成 wheel 和 source distribution）
python -m build

# 构建结果在 dist/ 目录：
# - excel_image_extractor-1.0.0-py3-none-any.whl (wheel包)
# - excel_image_extractor-1.0.0.tar.gz (源码包)
```

### 安装打包后的文件

```bash
# 安装 wheel 包（推荐，更快）
pip install dist/excel_image_extractor-1.0.0-py3-none-any.whl

# 或安装源码包
pip install dist/excel_image_extractor-1.0.0.tar.gz

# 安装后可直接运行（如果配置了 entry_points）
excel-image-extractor
```

### 发布到 PyPI（可选）

```bash
# 安装 twine
pip install twine

# 上传到 PyPI
twine upload dist/*

# 或上传到测试 PyPI
twine upload --repository testpypi dist/*
```

---

## 文件说明

| 文件/目录 | 说明 |
|-----------|------|
| `mcp_excel_image_parser.py` | MCP服务入口文件 |
| `excel_image_extractor.py` | Excel图片提取核心模块 |
| `requirements.txt` | Python依赖列表 |
| `pyproject.toml` | 项目打包配置文件 |
| `extracted_images.json` | 提取结果缓存（运行时自动生成） |
| `images/` | 图片保存目录（运行时自动生成） |
| `uploads/` | 上传文件临时目录（运行时自动生成） |
| `dist/` | 打包输出目录（构建后生成） |
| `build/` | 构建临时目录（构建时生成） |

---

## 常见问题

### 1. 端口被占用

如果默认端口被占用，使用 `--port` 和 `--preview-port` 指定其他端口：

```bash
python mcp_excel_image_parser.py --port 9000 --preview-port 9001
```

### 2. Docker 环境连接错误（421 Misdirected Request）

**问题：** 从 Docker 容器访问时出现 `421 Misdirected Request` 错误。

**原因：** FastMCP 的 DNS rebinding 保护机制阻止了来自 Docker 容器的请求。

**解决方案：**
1. 确保使用最新版本的代码（已配置 transport_security 允许 `host.docker.internal`）
2. 重启 MCP 服务器
3. 在 Dify 配置中使用 `http://host.docker.internal:8000/sse`（Windows/Mac）
4. 对于 Linux Docker，如果 `host.docker.internal` 不可用：
   - 使用宿主机 IP 地址：`http://宿主机IP:8000/sse`
   - 或使用 `--network host` 模式运行 Dify 容器

### 3. 图片预览无法访问

- 确保预览服务已启动（SSE模式下自动启动）
- 检查防火墙设置
- 确认预览端口与 `--preview-port` 参数一致

### 4. Excel文件无法打开

- 确保文件路径正确（支持绝对路径和相对路径）
- 检查文件是否被其他程序占用
- 确认文件格式为 `.xlsx`（不支持 `.xls`）

### 5. 依赖安装失败

```bash
# 升级 pip
python -m pip install --upgrade pip

# 使用国内镜像源（可选）
pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
```

---

## 开发说明

### 项目结构

```
pythonExcelImage/
├── mcp_excel_image_parser.py    # MCP服务主程序
├── excel_image_extractor.py     # 核心提取逻辑
├── requirements.txt              # 依赖列表
├── pyproject.toml                # 打包配置
├── README.md                     # 项目文档
├── extracted_images.json         # 缓存文件（自动生成）
└── images/                       # 图片目录（自动生成）
```

### 开发环境设置

```bash
# 创建虚拟环境（推荐）
python -m venv venv

# 激活虚拟环境
# Windows:
venv\Scripts\activate
# Linux/Mac:
source venv/bin/activate

# 安装开发依赖
pip install -r requirements.txt
```
