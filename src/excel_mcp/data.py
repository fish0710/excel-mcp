from pathlib import Path
from typing import Any, Dict, List, Optional, Union
import logging
import pandas as pd
import numpy as np
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.utils import get_column_letter

from .exceptions import DataError
from .cell_utils import parse_cell_range

logger = logging.getLogger(__name__)

def read_excel_range(
    filepath: Path | str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    preview_only: bool = False
) -> list[dict[str, Any]]:
    """Read data from Excel range with optional preview mode using pandas for improved performance"""
    try:
        # 解析单元格范围
        if ':' in start_cell:
            start_cell, end_cell = start_cell.split(':')
            
        # 获取开始坐标
        try:
            start_coords = parse_cell_range(f"{start_cell}:{start_cell}")
            if not start_coords or not all(coord is not None for coord in start_coords[:2]):
                raise DataError(f"Invalid start cell reference: {start_cell}")
            start_row, start_col = start_coords[0], start_coords[1]
        except ValueError as e:
            raise DataError(f"Invalid start cell format: {str(e)}")

        # 确定结束坐标
        if end_cell:
            try:
                end_coords = parse_cell_range(f"{end_cell}:{end_cell}")
                if not end_coords or not all(coord is not None for coord in end_coords[:2]):
                    raise DataError(f"Invalid end cell reference: {end_cell}")
                end_row, end_col = end_coords[0], end_coords[1]
            except ValueError as e:
                raise DataError(f"Invalid end cell format: {str(e)}")
        else:
            # 对于单个单元格，使用相同的坐标
            end_row, end_col = start_row, start_col
        
        # 使用pandas读取Excel数据
        excel_file = pd.ExcelFile(filepath, engine='openpyxl')
        
        # 检查sheet是否存在
        if sheet_name not in excel_file.sheet_names:
            raise DataError(f"Sheet '{sheet_name}' not found")
        
        # 使用pandas读取整个工作表
        df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
        
        # 验证范围是否有效
        if start_row > len(df) or start_col > len(df.columns):
            max_row = len(df)
            max_col = len(df.columns)
            raise DataError(
                f"Start cell out of bounds. Sheet dimensions are "
                f"A1:{get_column_letter(max_col)}{max_row}"
            )
        
        # 调整索引（pandas是0-based，Excel是1-based）
        start_row_idx = start_row - 1
        start_col_idx = start_col - 1
        end_row_idx = min(end_row - 1, len(df) - 1) if end_row else len(df) - 1
        end_col_idx = min(end_col - 1, len(df.columns) - 1) if end_col else len(df.columns) - 1
        
        # 如果是预览模式，限制行数
        if preview_only:
            end_row_idx = min(start_row_idx + 5, end_row_idx)
        
        # 提取子数据框
        subset_df = df.iloc[start_row_idx:end_row_idx+1, start_col_idx:end_col_idx+1]
        
        # 如果是单行或者单个单元格
        if start_row == end_row:
            headers = [f"Column_{i+1}" for i in range(subset_df.shape[1])]
            subset_df.columns = headers
            # 转换为字典列表
            result = subset_df.replace({np.nan: None}).to_dict('records')
        else:
            # 使用第一行作为标题
            headers = subset_df.iloc[0].fillna(lambda x: f"Column_{x.name+1}").tolist()
            data_df = subset_df.iloc[1:]
            data_df.columns = headers
            # 转换为字典列表
            result = data_df.replace({np.nan: None}).to_dict('records')
        
        # 过滤掉空行
        result = [row for row in result if any(v is not None for v in row.values())]
        
        return result
    except DataError as e:
        logger.error(str(e))
        raise
    except Exception as e:
        logger.error(f"Failed to read Excel range: {e}")
        raise DataError(str(e))

def write_data(
    filepath: str,
    sheet_name: str | None,
    data: list[dict[str, Any]] | None,
    start_cell: str = "A1",
    write_headers: bool = True,
) -> dict[str, str]:
    """Write data to Excel sheet with pandas for improved performance"""
    try:
        if not data:
            raise DataError("No data provided to write")
        
        # 验证开始单元格
        try:
            start_coords = parse_cell_range(start_cell)
            if not start_coords or not all(coord is not None for coord in start_coords[:2]):
                raise DataError(f"Invalid start cell reference: {start_cell}")
            start_row, start_col = start_coords[0], start_coords[1]
        except ValueError as e:
            raise DataError(f"Invalid start cell format: {str(e)}")
            
        # 将数据转换为pandas DataFrame
        df = pd.DataFrame(data)
        
        # 检查是否第一行包含了标题
        first_row = data[0]
        has_headers = all(
            isinstance(value, str) and value.strip() == key.strip()
            for key, value in first_row.items()
        )
        
        # 如果第一行包含标题并且需要写入标题，则跳过第一行数据
        if has_headers and write_headers:
            df = df.iloc[1:]
            
        # 读取现有Excel文件
        try:
            existing_df = pd.read_excel(filepath, sheet_name=None, engine='openpyxl')
        except Exception:
            # 如果文件不存在或无法读取，创建新的ExcelWriter
            existing_df = {}
            
        # 使用ExcelWriter保持其他工作表不变
        with pd.ExcelWriter(filepath, engine='openpyxl', mode='a' if existing_df else 'w') as writer:
            # 如果sheet_name已存在，需要先读取它
            if sheet_name in existing_df:
                # 读取现有数据
                old_df = existing_df[sheet_name]
                
                # 调整索引（pandas是0-based，Excel是1-based）
                start_row_idx = start_row - 1
                start_col_idx = start_col - 1
                
                # 将新数据写入指定单元格
                # 创建足够大的DataFrame
                max_row = max(len(old_df), start_row_idx + len(df) + (1 if write_headers else 0))
                max_col = max(len(old_df.columns), start_col_idx + len(df.columns))
                new_df = pd.DataFrame(index=range(max_row), columns=range(max_col))
                
                # 复制原有数据
                for i in range(len(old_df)):
                    for j in range(len(old_df.columns)):
                        if i < len(old_df) and j < len(old_df.columns):
                            new_df.iloc[i, j] = old_df.iloc[i, j]
                            
                # 写入标题（如果需要）
                if write_headers:
                    for j, header in enumerate(df.columns):
                        new_df.iloc[start_row_idx, start_col_idx + j] = header
                    start_row_idx += 1
                    
                # 写入数据
                for i in range(len(df)):
                    for j, col in enumerate(df.columns):
                        new_df.iloc[start_row_idx + i, start_col_idx + j] = df.iloc[i, j]
                        
                # 写入工作表
                new_df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
            else:
                # 如果是新工作表，直接写入
                if write_headers:
                    df.to_excel(writer, sheet_name=sheet_name, startrow=start_row-1, startcol=start_col-1, index=False)
                else:
                    df.to_excel(writer, sheet_name=sheet_name, startrow=start_row-1, startcol=start_col-1, index=False, header=False)

        return {"message": f"Data written to {sheet_name}", "active_sheet": sheet_name}
    except DataError as e:
        logger.error(str(e))
        raise
    except Exception as e:
        logger.error(f"Failed to write data: {e}")
        raise DataError(str(e))

def batch_process_data(
    filepath: str,
    sheet_name: str,
    operations: list[dict],
    save_intervals: int = 100
) -> dict[str, Any]:
    """批量处理Excel数据，提高大数据集的性能
    
    Args:
        filepath: Excel文件路径
        sheet_name: 工作表名称
        operations: 操作列表，每个操作是一个字典，包含 'type' 和其他相关参数
                   支持的操作类型: 'filter', 'transform', 'aggregate', 'sort'
        save_intervals: 每处理多少行保存一次，提高大数据处理的可靠性
        
    Returns:
        处理结果的字典
    """
    try:
        # 使用pandas读取工作表
        df = pd.read_excel(filepath, sheet_name=sheet_name)
        original_row_count = len(df)
        
        # 执行操作
        for i, op in enumerate(operations):
            op_type = op.get('type')
            if op_type == 'filter':
                # 过滤数据
                column = op.get('column')
                condition = op.get('condition')
                value = op.get('value')
                
                if condition == 'equals':
                    df = df[df[column] == value]
                elif condition == 'not_equals':
                    df = df[df[column] != value]
                elif condition == 'greater_than':
                    df = df[df[column] > value]
                elif condition == 'less_than':
                    df = df[df[column] < value]
                elif condition == 'contains':
                    df = df[df[column].astype(str).str.contains(str(value), na=False)]
                    
            elif op_type == 'transform':
                # 转换数据
                column = op.get('column')
                transform = op.get('transform')
                new_column = op.get('new_column', column)
                
                if transform == 'upper':
                    df[new_column] = df[column].astype(str).str.upper()
                elif transform == 'lower':
                    df[new_column] = df[column].astype(str).str.lower()
                elif transform == 'capitalize':
                    df[new_column] = df[column].astype(str).str.capitalize()
                elif transform == 'round':
                    decimals = op.get('decimals', 0)
                    df[new_column] = df[column].round(decimals)
                    
            elif op_type == 'aggregate':
                # 聚合数据
                group_by = op.get('group_by', [])
                agg_cols = op.get('agg_cols', {})
                
                if group_by:
                    df = df.groupby(group_by).agg(agg_cols).reset_index()
                    
            elif op_type == 'sort':
                # 排序数据
                columns = op.get('columns', [])
                ascending = op.get('ascending', True)
                
                if columns:
                    df = df.sort_values(by=columns, ascending=ascending)
                    
            # 定期保存以提高可靠性
            if (i + 1) % save_intervals == 0:
                with pd.ExcelWriter(filepath, engine='openpyxl', mode='a') as writer:
                    temp_sheet = f"{sheet_name}_temp_{i}"
                    df.to_excel(writer, sheet_name=temp_sheet, index=False)
        
        # 将结果写回原始工作表
        with pd.ExcelWriter(filepath, engine='openpyxl', mode='a') as writer:
            df.to_excel(writer, sheet_name=f"{sheet_name}_processed", index=False)
            
        return {
            "message": f"Batch processing completed. Original rows: {original_row_count}, Final rows: {len(df)}",
            "original_row_count": original_row_count,
            "final_row_count": len(df),
            "operations_applied": len(operations)
        }
        
    except Exception as e:
        logger.error(f"Failed in batch processing: {e}")
        raise DataError(str(e))

def convert_format(
    input_filepath: str,
    output_filepath: str,
    output_format: str,
    sheet_name: str = None,
    encoding: str = 'utf-8'
) -> dict[str, Any]:
    """将Excel文件转换为其他格式，如CSV、JSON、HTML等
    
    Args:
        input_filepath: 输入Excel文件路径
        output_filepath: 输出文件路径
        output_format: 输出格式 ('csv', 'json', 'html', 'parquet', 'feather')
        sheet_name: 要转换的工作表名称，默认为None（转换所有工作表）
        encoding: 输出文件编码
        
    Returns:
        转换结果的字典
    """
    try:
        # 读取Excel文件
        if sheet_name:
            # 读取特定工作表
            df = pd.read_excel(input_filepath, sheet_name=sheet_name)
            dfs = {sheet_name: df}
        else:
            # 读取所有工作表
            dfs = pd.read_excel(input_filepath, sheet_name=None)
            
        # 根据输出格式执行转换
        if output_format.lower() == 'csv':
            # 对于CSV，如果有多个工作表，则创建多个CSV文件
            if len(dfs) > 1 and sheet_name is None:
                results = []
                for name, sheet_df in dfs.items():
                    sheet_output = output_filepath.replace('.csv', f'_{name}.csv')
                    sheet_df.to_csv(sheet_output, index=False, encoding=encoding)
                    results.append(sheet_output)
                return {
                    "message": f"Converted {len(results)} sheets to CSV format",
                    "output_files": results
                }
            else:
                # 单个工作表直接转换
                list(dfs.values())[0].to_csv(output_filepath, index=False, encoding=encoding)
                
        elif output_format.lower() == 'json':
            # 对于JSON，如果有多个工作表，创建一个包含所有工作表的JSON
            if len(dfs) > 1 and sheet_name is None:
                result = {name: df.replace({np.nan: None}).to_dict('records') for name, df in dfs.items()}
                with open(output_filepath, 'w', encoding=encoding) as f:
                    import json
                    json.dump(result, f, ensure_ascii=False, indent=2)
            else:
                # 单个工作表直接转换
                list(dfs.values())[0].to_json(output_filepath, orient='records', indent=2)
                
        elif output_format.lower() == 'html':
            # 对于HTML，如果有多个工作表，创建包含所有工作表的HTML
            if len(dfs) > 1 and sheet_name is None:
                with open(output_filepath, 'w', encoding=encoding) as f:
                    f.write('<html><head><title>Excel Conversion</title></head><body>')
                    for name, df in dfs.items():
                        f.write(f'<h2>{name}</h2>')
                        f.write(df.to_html(index=False))
                    f.write('</body></html>')
            else:
                # 单个工作表直接转换
                with open(output_filepath, 'w', encoding=encoding) as f:
                    f.write(list(dfs.values())[0].to_html(index=False))
                    
        elif output_format.lower() == 'parquet':
            # 对于Parquet格式
            if len(dfs) > 1 and sheet_name is None:
                results = []
                for name, sheet_df in dfs.items():
                    sheet_output = output_filepath.replace('.parquet', f'_{name}.parquet')
                    sheet_df.to_parquet(sheet_output, index=False)
                    results.append(sheet_output)
                return {
                    "message": f"Converted {len(results)} sheets to Parquet format",
                    "output_files": results
                }
            else:
                list(dfs.values())[0].to_parquet(output_filepath, index=False)
                
        elif output_format.lower() == 'feather':
            # 对于Feather格式
            if len(dfs) > 1 and sheet_name is None:
                results = []
                for name, sheet_df in dfs.items():
                    sheet_output = output_filepath.replace('.feather', f'_{name}.feather')
                    sheet_df.to_feather(sheet_output)
                    results.append(sheet_output)
                return {
                    "message": f"Converted {len(results)} sheets to Feather format",
                    "output_files": results
                }
            else:
                list(dfs.values())[0].to_feather(output_filepath)
        else:
            raise DataError(f"Unsupported output format: {output_format}")
            
        return {
            "message": f"Converted Excel to {output_format.upper()} format successfully",
            "output_file": output_filepath
        }
        
    except Exception as e:
        logger.error(f"Failed to convert format: {e}")
        raise DataError(str(e))
