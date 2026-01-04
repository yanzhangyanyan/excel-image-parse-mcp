"""
Excel图片提取模块

从Excel文件中提取指定列的名称/标识与对应图片的映射关系。
通用设计，适用于商品、人员、资产等任何需要名称-图片对应的场景。
支持懒加载模式：仅提取匹配指定名称的行。
"""

import os
import json
import base64
import uuid
import requests
from pathlib import Path
from typing import Dict, Any, Optional
from datetime import datetime
from urllib.parse import urlparse

import openpyxl
from openpyxl.utils import column_index_from_string


class ExcelImageExtractor:
    """Excel图片提取器"""
    
    def __init__(self, preview_base_url: str = "http://127.0.0.1:8000"):
        self.data: Dict[str, Dict] = {}
        self.cache_file = Path("extracted_images.json")
        self.preview_base_url = preview_base_url.rstrip('/')
        self._load_cache()
    
    def _load_cache(self):
        """加载缓存文件"""
        if self.cache_file.exists():
            try:
                with open(self.cache_file, 'r', encoding='utf-8') as f:
                    self.data = json.load(f)
            except:
                self.data = {}
    
    def _save_cache(self):
        """保存缓存到文件"""
        with open(self.cache_file, 'w', encoding='utf-8') as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)
    
    def _is_file_modified(self, file_path: Path, cached_time: str) -> bool:
        """检查文件是否被修改（通过修改时间）"""
        if not file_path.exists():
            return True
        try:
            file_mtime = datetime.fromtimestamp(file_path.stat().st_mtime)
            cached_dt = datetime.fromisoformat(cached_time)
            return file_mtime > cached_dt
        except:
            return True
    
    def _clear_file_cache(self, file_path: str):
        """清除指定文件的所有缓存项"""
        file_path_str = str(Path(file_path).resolve())
        keys_to_remove = []
        for key, value in self.data.items():
            if value.get('file') == file_path_str:
                keys_to_remove.append(key)
        for key in keys_to_remove:
            del self.data[key]
        if keys_to_remove:
            self._save_cache()
    
    def _parse_column(self, worksheet, column: str) -> int:
        """解析列标识，返回列索引（1-based）"""
        if not column:
            return 1
        
        column = str(column).strip()
        
        # 纯数字
        if column.isdigit():
            return int(column)
        
        # 列字母（1-3个字母，如A、AB、ZZZ）
        if column.isalpha() and len(column) <= 3:
            try:
                return column_index_from_string(column.upper())
            except:
                pass
        
        # 按标题查找
        for idx, cell in enumerate(worksheet[1], 1):
            if cell.value and str(cell.value).strip() == column:
                return idx
        
        raise ValueError(f"未找到列: {column}")
    
    def _find_image(self, worksheet, row: int, col: int = None):
        """查找指定位置的图片"""
        if not hasattr(worksheet, '_images'):
            return None
        
        for img in worksheet._images:
            anchor = img.anchor
            if hasattr(anchor, '_from'):
                img_row = anchor._from.row + 1
                img_col = anchor._from.col + 1
                if img_row == row:
                    if col is None or img_col == col:
                        return img
        return None
    
    async def extract(
        self,
        excel_path: str,
        sheet_name: str = None,
        name_column: str = None,
        image_column: str = None,
        output_dir: str = None,
        name_value: str = None,
        max_rows: int = None,
        include_base64: bool = False
    ) -> Dict[str, Any]:
        """
        从Excel提取名称-图片映射（懒加载模式）
        
        Args:
            excel_path: Excel文件路径或URL（支持本地路径和HTTP/HTTPS URL）
            sheet_name: 工作表名称（默认第一个）
            name_column: 名称/标识列（默认A列）
            image_column: 图片列（默认同行任意图片）
            output_dir: 输出目录（默认./images）
            name_value: 要匹配的名称值（如果指定，只提取匹配的行）
            max_rows: 最大解析行数（仅在不指定name_value时生效，默认5行）
            include_base64: 是否在返回结果中包含base64编码（默认False，批量提取时建议保持False以避免响应过大）
        """
        # 检查是否是URL
        is_url = excel_path.startswith(('http://', 'https://'))
        temp_file_path = None
        
        if is_url:
            # 从URL下载文件
            try:
                response = requests.get(excel_path, timeout=300, stream=True)
                response.raise_for_status()
                
                # 从URL提取文件名，如果没有则使用UUID
                parsed_url = urlparse(excel_path)
                url_filename = os.path.basename(parsed_url.path)
                if not url_filename or '.' not in url_filename:
                    url_filename = f"{uuid.uuid4()}.xlsx"
                
                # 保存到临时目录
                temp_dir = Path.cwd() / "uploads"
                temp_dir.mkdir(exist_ok=True)
                temp_file_path = temp_dir / f"{uuid.uuid4()}_{url_filename}"
                
                with open(temp_file_path, 'wb') as f:
                    for chunk in response.iter_content(chunk_size=8192):
                        f.write(chunk)
                
                excel_path = str(temp_file_path)
            except requests.RequestException as e:
                return {"error": f"无法从URL下载文件: {e}"}
            except Exception as e:
                if temp_file_path and temp_file_path.exists():
                    temp_file_path.unlink()
                return {"error": f"下载文件时出错: {e}"}
        
        path = Path(excel_path)
        if not path.exists():
            if temp_file_path and temp_file_path.exists():
                temp_file_path.unlink()
            return {"error": f"文件不存在: {excel_path}"}
        
        path_str = str(path.resolve())
        
        # 检查并清理过期缓存（如果Excel文件被修改了）
        keys_to_check = [k for k, v in self.data.items() if v.get('file') == path_str]
        for key in keys_to_check:
            cached = self.data[key]
            if self._is_file_modified(path, cached.get('time', '')):
                self._clear_file_cache(path_str)
                break
        
        output = Path(output_dir) if output_dir else Path.cwd() / "images"
        output.mkdir(parents=True, exist_ok=True)
        
        # 使用 try-finally 确保临时文件被清理
        try:
            try:
                wb = openpyxl.load_workbook(path)
            except Exception as e:
                if temp_file_path and temp_file_path.exists():
                    temp_file_path.unlink()
                return {"error": f"无法打开文件: {e}"}
            
            # 工作表
            if sheet_name:
                if sheet_name not in wb.sheetnames:
                    wb.close()
                    if temp_file_path and temp_file_path.exists():
                        temp_file_path.unlink()
                    return {"error": f"工作表不存在: {sheet_name}，可用: {wb.sheetnames}"}
                ws = wb[sheet_name]
            else:
                ws = wb.active
                sheet_name = ws.title
            
            # 列索引
            try:
                name_idx = self._parse_column(ws, name_column) if name_column else 1
                img_idx = self._parse_column(ws, image_column) if image_column else None
            except ValueError as e:
                wb.close()
                if temp_file_path and temp_file_path.exists():
                    temp_file_path.unlink()
                return {"error": str(e)}
            
            # 懒加载模式：如果指定了name_value，只匹配一条
            if name_value:
                name_value = str(name_value).strip()
            # 先检查缓存（仅当文件未被修改时，且name_value不为None）
            if name_value and name_value in self.data:
                cached = self.data[name_value]
                if cached.get('file') == path_str and cached.get('sheet') == sheet_name:
                    filepath = Path(cached['image'])
                    if filepath.exists() and not self._is_file_modified(path, cached.get('time', '')):
                        preview_url = f"{self.preview_base_url}/preview/{filepath.name}"
                        result_item = {
                            'name': name_value,
                            'row': cached.get('row'),
                            'image': str(filepath),
                            'preview_url': preview_url,
                            'status': 'ok'
                        }
                        if include_base64:
                            with open(filepath, 'rb') as f:
                                result_item['base64'] = base64.b64encode(f.read()).decode('utf-8')
                        wb.close()
                        if temp_file_path and temp_file_path.exists():
                            temp_file_path.unlink()
                        return {
                            'total': 1,
                            'success': 1,
                            'no_image': 0,
                            'errors': 0,
                            'output_dir': str(output),
                            'results': [result_item]
                        }
            
            # 在Excel中查找匹配的行
            found = False
            for row in range(2, ws.max_row + 1):
                cell_value = ws.cell(row=row, column=name_idx).value
                if not cell_value:
                    continue
                
                cell_str = str(cell_value).strip()
                # 只有当name_value不为None时才进行匹配
                if name_value and (cell_str == name_value or name_value.lower() in cell_str.lower()):
                    found = True
                    name = cell_str
                    img = self._find_image(ws, row, img_idx)
                    
                    if img:
                        try:
                            data = img._data()
                            safe = "".join(c for c in name if c.isalnum() or c in ' -_').replace(' ', '_')
                            filename = f"{safe}_{row}.png"
                            filepath = output / filename
                            
                            with open(filepath, 'wb') as f:
                                f.write(data)
                            
                            preview_url = f"{self.preview_base_url}/preview/{filename}"
                            
                            self.data[name] = {
                                'image': str(filepath),
                                'row': row,
                                'file': path_str,
                                'sheet': sheet_name,
                                'time': datetime.now().isoformat()
                            }
                            self._save_cache()
                            
                            result_item = {
                                'name': name,
                                'row': row,
                                'image': str(filepath),
                                'preview_url': preview_url,
                                'status': 'ok'
                            }
                            if include_base64:
                                result_item['base64'] = base64.b64encode(data).decode('utf-8')
                            
                            wb.close()
                            if temp_file_path and temp_file_path.exists():
                                temp_file_path.unlink()
                            return {
                                'total': 1,
                                'success': 1,
                                'no_image': 0,
                                'errors': 0,
                                'output_dir': str(output),
                                'results': [result_item]
                            }
                        except Exception as e:
                            wb.close()
                            if temp_file_path and temp_file_path.exists():
                                temp_file_path.unlink()
                            return {
                                'total': 1,
                                'success': 0,
                                'no_image': 0,
                                'errors': 1,
                                'output_dir': str(output),
                                'results': [{'name': name_value, 'row': row, 'status': 'error', 'error': str(e)}]
                            }
                    else:
                        wb.close()
                        if temp_file_path and temp_file_path.exists():
                            temp_file_path.unlink()
                        return {
                            'total': 1,
                            'success': 0,
                            'no_image': 1,
                            'errors': 0,
                            'output_dir': str(output),
                            'results': [{'name': name_value, 'row': row, 'status': 'no_image'}]
                        }
            
            wb.close()
            # 只有当name_value不为None且未找到匹配时才返回错误
            if name_value and not found:
                if temp_file_path and temp_file_path.exists():
                    temp_file_path.unlink()
                return {
                    'total': 0,
                    'success': 0,
                    'no_image': 0,
                    'errors': 0,
                    'output_dir': str(output),
                    'results': [],
                    'message': f'未找到匹配的名称: {name_value}'
                }
            
            # 批量模式：提取指定行数（默认5行）
            if max_rows is None:
                max_rows = 5
            
            total_rows = ws.max_row - 1  # 排除标题行
            processed_rows = 0
            results = []
            limited = False
            
            # 如果max_rows <= 0，则解析所有行
            parse_all = max_rows <= 0
            
            for row in range(2, ws.max_row + 1):
                if not parse_all and processed_rows >= max_rows:
                    limited = True
                    break
                
                name = ws.cell(row=row, column=name_idx).value
                if not name or str(name).strip() == "":
                    continue
                
                processed_rows += 1
                name = str(name).strip()
                img = self._find_image(ws, row, img_idx)
                
                if img:
                    try:
                        data = img._data()
                        safe = "".join(c for c in name if c.isalnum() or c in ' -_').replace(' ', '_')
                        filename = f"{safe}_{row}.png"
                        filepath = output / filename
                        
                        with open(filepath, 'wb') as f:
                            f.write(data)
                        
                        preview_url = f"{self.preview_base_url}/preview/{filename}"
                        
                        self.data[name] = {
                            'image': str(filepath),
                            'row': row,
                            'file': path_str,
                            'sheet': sheet_name,
                            'time': datetime.now().isoformat()
                        }
                        result_item = {
                            'name': name,
                            'row': row,
                            'image': str(filepath),
                            'preview_url': preview_url,
                            'status': 'ok'
                        }
                        if include_base64:
                            result_item['base64'] = base64.b64encode(data).decode('utf-8')
                        results.append(result_item)
                    except Exception as e:
                        results.append({'name': name, 'row': row, 'status': 'error', 'error': str(e)})
                else:
                    results.append({'name': name, 'row': row, 'status': 'no_image'})
            
            wb.close()
            self._save_cache()
            
            ok = sum(1 for r in results if r['status'] == 'ok')
            no_img = sum(1 for r in results if r['status'] == 'no_image')
            err = sum(1 for r in results if r['status'] == 'error')
            
            response = {
                'total': len(results),
                'success': ok,
                'no_image': no_img,
                'errors': err,
                'output_dir': str(output),
                'results': results
            }
            
            # 添加提示信息
            if limited:
                response['message'] = f'已限制解析行数：仅处理了前 {max_rows} 行数据（共 {total_rows} 行）。如需处理更多行，请指定 max_rows 参数（设为0可解析所有行）。'
                response['limited'] = True
                response['max_rows'] = max_rows
                response['total_available_rows'] = total_rows
            elif parse_all:
                response['message'] = f'成功处理所有 {len(results)} 行数据（共 {total_rows} 行）'
                response['limited'] = False
            else:
                response['message'] = f'成功处理 {len(results)} 行数据（默认限制为 {max_rows} 行，如需处理更多请指定 max_rows 参数）'
                response['limited'] = False
                response['max_rows'] = max_rows
            
            return response
        finally:
            # 确保临时文件被清理
            if temp_file_path and temp_file_path.exists():
                temp_file_path.unlink()
    
    async def get_image(self, name: str, format_type: str = "path") -> Dict[str, Any]:
        """获取图片"""
        name = name.strip()
        
        # 精确匹配
        if name not in self.data:
            # 模糊匹配
            for key in self.data:
                if name.lower() in key.lower() or key.lower() in name.lower():
                    name = key
                    break
            else:
                return {"error": f"未找到: {name}"}
        
        info = self.data[name]
        filepath = Path(info['image'])
        
        if not filepath.exists():
            return {"error": "图片文件不存在"}
        
        preview_url = f"{self.preview_base_url}/preview/{filepath.name}"
        result = {
            'name': name,
            'image': str(filepath),
            'preview_url': preview_url,
            'row': info.get('row')
        }
        
        if format_type == "base64":
            with open(filepath, 'rb') as f:
                result['base64'] = base64.b64encode(f.read()).decode('utf-8')
        
        return result
    
    async def list_all(self, limit: int = 100) -> Dict[str, Any]:
        """列出所有"""
        items = list(self.data.items())
        if limit > 0:
            items = items[:limit]
        
        result_items = []
        for k, v in items:
            filepath = Path(v.get('image', ''))
            preview_url = f"{self.preview_base_url}/preview/{filepath.name}" if filepath.exists() else None
            result_items.append({
                'name': k,
                'image': v.get('image'),
                'preview_url': preview_url,
                'row': v.get('row')
            })
        
        return {
            'total': len(self.data),
            'items': result_items
        }
