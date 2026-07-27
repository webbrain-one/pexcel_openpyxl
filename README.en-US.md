# pexcel

## Introduction

```
An upper-layer application encapsulated based on openpyxl, ready to use out of the box.
Export data with only three lines of code.
Currently only supports data export (for those interested in import, please refer to the openpyxl official website).

Currently supports the following:
    Custom table names
    Custom sheet names
    Dynamic filling of header lists
    Dynamic filling of data lists
    Setting font styles and header background colors
    Custom row heights and column widths
    Support for sorting and filtering
    User-friendly cell merging functionality
    Support for multiple sheets within a single Excel file
    Support for customizing two-level, three-level, and multi-level complex headers based on merged cells
```

## Install openpyxl

```
pip install openpyxl
```


## Qucik Start

> ![quickstart](https://gitee.com/WorldLine/pexecl/raw/master/images/pexcel_quickstart.png)

```python


import openpyxl

from style.default import ExcelFontStyle
from core.base import TableCommon


if __name__ == '__main__':
    """
        Size:
            Export a 5x4 table
        Header:
            Single-row header
            Table headers are A, B, C; header text format is bold;
            Center alignment; filtering and sorting functionality provided for each column (enabled by default, can be disabled by setting sort_filter=false)
        Data:
            Each row is an element of info_list

        If it is just a simple table (single-row header), you only need to understand the parameters:
        TableCommon.excel_common
            :param workbook: excel
            :param worksheet: sheet
            :param sheet_name: sheet name
            :param target_name: save directory path, defaults to the current directory
            :param subject_list: header information, see default parameters for format
            :param info_list: data collection, see default parameters for format
            :param max_row: number of rows occupied by the header
            :param max_col: number of columns occupied by the header
            :return: Excel
    """
    # Create an Excel workbook file
    wb = openpyxl.Workbook()
    # Get the current default sheet
    ws = wb.active
    # Fill default sheet data, style, filters, etc.
    TableCommon.excel_write_common(wb=wb, ws=ws, sheet_name='Appche_ABC',
                             target_name='pexcel_appche_project.xlsx',
                             subject_list=['A', 'B', 'C'],
                             info_list=[
                                    ['Accumulo', 'Bahir', 'Cassandra'],
                                    ['ActiveMQ', 'Beam', 'Celix'],
                                    ['Airflow', 'Brooklyn', 'Clerezza'],
                                    ['Avro', 'BVal', 'CXF']
                                ],
                             save=True,
                             style=ExcelFontStyle.get_default_style(),
                             header_style=ExcelFontStyle.get_header_style(),
                             max_row=1,
                             max_col=3,
                             col_wide_map={1: 40, 2: 40, 3: 40})
```

## other

For complex headers, please refer to the `case package`


![](https://gitee.com/WorldLine/pexecl/raw/master/images/pexcel_secondary.png)


![](https://gitee.com/WorldLine/pexecl/raw/master/images/pexecl_muti.png)
