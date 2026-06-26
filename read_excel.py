 import pandas as pd

# 读取Excel文件
excel_file = r'd:\web\人物志\全网最全鬼畜全明星总表_豆包AI生成.xlsx'

# 尝试读取Excel文件
try:
    # 读取所有工作表
    xls = pd.ExcelFile(excel_file)
    print("工作表列表:", xls.sheet_names)
    
    # 读取第一个工作表
    df = pd.read_excel(excel_file, sheet_name=0)
    
    print("\n列名:")
    for col in df.columns:
        print(f"  - {col}")
    
    print(f"\n总行数: {len(df)}")
    
    print("\n前5行数据:")
    for i in range(min(5, len(df))):
        print(f"\n第{i+1}行:")
        for col in df.columns:
            print(f"  {col}: {df.iloc[i][col]}")
    
except Exception as e:
    print(f"读取Excel文件时出错: {e}")
    import traceback
    traceback.print_exc()