from typing import Any, Dict, List, Optional, Union, Tuple
import logging
import pandas as pd
import numpy as np
import re

from .workbook import get_or_create_workbook
from .cell_utils import validate_cell_reference
from .exceptions import ValidationError, CalculationError
from .validation import validate_formula

logger = logging.getLogger(__name__)

def apply_formula(
    filepath: str,
    sheet_name: str,
    cell: str,
    formula: str
) -> dict[str, Any]:
    """Apply any Excel formula to a cell."""
    try:
        if not validate_cell_reference(cell):
            raise ValidationError(f"Invalid cell reference: {cell}")
            
        wb = get_or_create_workbook(filepath)
        if sheet_name not in wb.sheetnames:
            raise ValidationError(f"Sheet '{sheet_name}' not found")
            
        sheet = wb[sheet_name]
        
        # Ensure formula starts with =
        if not formula.startswith('='):
            formula = f'={formula}'
            
        # Validate formula syntax
        is_valid, message = validate_formula(formula)
        if not is_valid:
            raise CalculationError(f"Invalid formula syntax: {message}")
            
        try:
            # Apply formula to the cell
            cell_obj = sheet[cell]
            cell_obj.value = formula
        except Exception as e:
            raise CalculationError(f"Failed to apply formula to cell: {str(e)}")
            
        try:
            wb.save(filepath)
        except Exception as e:
            raise CalculationError(f"Failed to save workbook after applying formula: {str(e)}")
        
        return {
            "message": f"Applied formula '{formula}' to cell {cell}",
            "cell": cell,
            "formula": formula
        }
        
    except (ValidationError, CalculationError) as e:
        logger.error(str(e))
        raise
    except Exception as e:
        logger.error(f"Failed to apply formula: {e}")
        raise CalculationError(str(e))

def batch_apply_formulas(
    filepath: str,
    sheet_name: str,
    formulas: List[Dict[str, str]]
) -> Dict[str, Any]:
    """批量应用公式到多个单元格，提高性能。
    
    Args:
        filepath: Excel文件路径
        sheet_name: 工作表名称
        formulas: 公式列表，每个元素是包含cell和formula键的字典
        
    Returns:
        包含处理结果的字典
    """
    try:
        wb = get_or_create_workbook(filepath)
        if sheet_name not in wb.sheetnames:
            raise ValidationError(f"Sheet '{sheet_name}' not found")
            
        sheet = wb[sheet_name]
        
        applied_count = 0
        failed_formulas = []
        
        for formula_item in formulas:
            cell = formula_item.get('cell')
            formula = formula_item.get('formula')
            
            if not cell or not formula:
                failed_formulas.append({
                    "cell": cell or "unknown",
                    "formula": formula or "unknown",
                    "error": "Missing cell or formula"
                })
                continue
                
            if not validate_cell_reference(cell):
                failed_formulas.append({
                    "cell": cell,
                    "formula": formula,
                    "error": f"Invalid cell reference: {cell}"
                })
                continue
                
            # Ensure formula starts with =
            if not formula.startswith('='):
                formula = f'={formula}'
                
            # Validate formula syntax
            is_valid, message = validate_formula(formula)
            if not is_valid:
                failed_formulas.append({
                    "cell": cell,
                    "formula": formula,
                    "error": f"Invalid formula syntax: {message}"
                })
                continue
                
            try:
                # Apply formula to the cell
                cell_obj = sheet[cell]
                cell_obj.value = formula
                applied_count += 1
            except Exception as e:
                failed_formulas.append({
                    "cell": cell,
                    "formula": formula,
                    "error": f"Failed to apply formula: {str(e)}"
                })
                
        # Save workbook
        try:
            wb.save(filepath)
        except Exception as e:
            raise CalculationError(f"Failed to save workbook after applying formulas: {str(e)}")
            
        return {
            "message": f"Applied {applied_count} formulas successfully",
            "applied_count": applied_count,
            "failed_count": len(failed_formulas),
            "failed_formulas": failed_formulas
        }
        
    except (ValidationError, CalculationError) as e:
        logger.error(str(e))
        raise
    except Exception as e:
        logger.error(f"Failed to batch apply formulas: {e}")
        raise CalculationError(str(e))

def apply_array_formula(
    filepath: str,
    sheet_name: str,
    start_cell: str,
    end_cell: str,
    formula: str
) -> Dict[str, Any]:
    """将数组公式应用到单元格区域
    
    Args:
        filepath: Excel文件路径
        sheet_name: 工作表名称
        start_cell: 开始单元格
        end_cell: 结束单元格
        formula: 数组公式
        
    Returns:
        包含处理结果的字典
    """
    try:
        if not validate_cell_reference(start_cell) or not validate_cell_reference(end_cell):
            raise ValidationError(f"Invalid cell references: {start_cell}:{end_cell}")
            
        wb = get_or_create_workbook(filepath)
        if sheet_name not in wb.sheetnames:
            raise ValidationError(f"Sheet '{sheet_name}' not found")
            
        sheet = wb[sheet_name]
        
        # Ensure formula starts with =
        if not formula.startswith('='):
            formula = f'={formula}'
            
        # Validate formula syntax
        is_valid, message = validate_formula(formula)
        if not is_valid:
            raise CalculationError(f"Invalid formula syntax: {message}")
            
        try:
            # Apply array formula in Excel
            from openpyxl.worksheet.formula import ArrayFormula
            array_range = f"{start_cell}:{end_cell}"
            sheet[start_cell] = ArrayFormula(array_range, formula)
        except Exception as e:
            raise CalculationError(f"Failed to apply array formula: {str(e)}")
            
        # Save workbook
        try:
            wb.save(filepath)
        except Exception as e:
            raise CalculationError(f"Failed to save workbook after applying array formula: {str(e)}")
            
        return {
            "message": f"Applied array formula '{formula}' to range {start_cell}:{end_cell}",
            "range": f"{start_cell}:{end_cell}",
            "formula": formula
        }
        
    except (ValidationError, CalculationError) as e:
        logger.error(str(e))
        raise
    except Exception as e:
        logger.error(f"Failed to apply array formula: {e}")
        raise CalculationError(str(e))

def calculate_with_pandas(
    filepath: str,
    sheet_name: str,
    range_ref: str,
    operation: str,
    output_cell: str = None
) -> Dict[str, Any]:
    """使用pandas进行高性能计算，并将结果写入Excel
    
    Args:
        filepath: Excel文件路径
        sheet_name: 工作表名称
        range_ref: 数据范围引用，如"A1:C10"
        operation: 执行的操作，如"sum", "mean", "max", "min", "count", "corr"
        output_cell: 将结果输出到的单元格，如果为None则只返回结果
        
    Returns:
        包含计算结果的字典
    """
    try:
        # Read Excel data into pandas
        df = pd.read_excel(filepath, sheet_name=sheet_name, header=None)
        
        # Parse range reference
        if ':' in range_ref:
            start_cell, end_cell = range_ref.split(':')
        else:
            start_cell, end_cell = range_ref, range_ref
            
        # Parse cell reference
        from .cell_utils import parse_cell_range
        coords = parse_cell_range(f"{start_cell}:{end_cell}")
        if not coords or not all(coord is not None for coord in coords):
            raise ValidationError(f"Invalid range reference: {range_ref}")
            
        start_row, start_col, end_row, end_col = coords
        
        # Adjust to pandas 0-based indexing
        start_row -= 1
        start_col -= 1
        end_row = min(end_row - 1, len(df) - 1) if end_row else len(df) - 1
        end_col = min(end_col - 1, len(df.columns) - 1) if end_col else len(df.columns) - 1
        
        # Extract data subset
        data_df = df.iloc[start_row:end_row+1, start_col:end_col+1]
        
        # Execute specified operation
        result = None
        operation = operation.lower()
        
        # Ensure data is numeric
        numeric_df = data_df.apply(pd.to_numeric, errors='coerce')
        
        if operation == "sum":
            result = numeric_df.sum().sum()
        elif operation == "mean":
            result = numeric_df.mean().mean()
        elif operation == "max":
            result = numeric_df.max().max()
        elif operation == "min":
            result = numeric_df.min().min()
        elif operation == "count":
            result = numeric_df.count().sum()
        elif operation == "corr":
            # Correlation requires at least two columns
            if data_df.shape[1] < 2:
                raise CalculationError("Correlation requires at least two columns of data")
            # Calculate correlation of first column with others
            corr_results = {}
            first_col = numeric_df.iloc[:, 0]
            for i in range(1, numeric_df.shape[1]):
                col_name = f"Column_{i+1}"
                corr = first_col.corr(numeric_df.iloc[:, i])
                corr_results[col_name] = corr
            result = corr_results
        else:
            raise CalculationError(f"Unsupported operation: {operation}")
            
        # If specified output cell, write result to Excel
        if output_cell:
            if not validate_cell_reference(output_cell):
                raise ValidationError(f"Invalid output cell reference: {output_cell}")
                
            wb = get_or_create_workbook(filepath)
            sheet = wb[sheet_name]
            
            # Write result
            if isinstance(result, dict):
                # For dictionary results (e.g., correlation), write to multiple cells
                from openpyxl.utils import get_column_letter
                output_row, output_col = parse_cell_range(f"{output_cell}:{output_cell}")[:2]
                
                for i, (key, value) in enumerate(result.items()):
                    cell_ref = f"{get_column_letter(output_col)}{output_row + i}"
                    sheet[cell_ref] = f"{key}: {value:.4f}"
            else:
                # Write single value
                sheet[output_cell] = result
                
            # Save workbook
            wb.save(filepath)
            
        return {
            "message": f"Calculated {operation} on range {range_ref}",
            "result": result,
            "output_cell": output_cell
        }
        
    except (ValidationError, CalculationError) as e:
        logger.error(str(e))
        raise
    except Exception as e:
        logger.error(f"Failed to calculate with pandas: {e}")
        raise CalculationError(str(e))