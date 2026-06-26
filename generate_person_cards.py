import pandas as pd

# 读取Excel文件
excel_file = r'd:\web\人物志\全网最全鬼畜全明星总表_豆包AI生成.xlsx'

try:
    # 读取第一个工作表
    df = pd.read_excel(excel_file, sheet_name=0)
    
    # 重命名列
    df.columns = ['姓名', '标签', '简介', '成名事迹', '出处', '搜索词']
    
    # 过滤掉标题行和分类行
    people_data = []
    for i in range(len(df)):
        row = df.iloc[i]
        # 跳过标题行和分类行（分类行通常只有第一列有内容）
        if pd.notna(row['姓名']) and not row['姓名'].startswith('一、') and not row['姓名'].startswith('二、') and not row['姓名'].startswith('三、') and not row['姓名'].startswith('四、') and not row['姓名'].startswith('五、') and not row['姓名'].startswith('六、'):
            if row['姓名'] != '姓名/称呼':  # 跳过表头
                people_data.append({
                    'name': row['姓名'],
                    'tags': row['标签'] if pd.notna(row['标签']) else '',
                    'description': row['简介'] if pd.notna(row['简介']) else '',
                    'famous_achievement': row['成名事迹'] if pd.notna(row['成名事迹']) else '',
                    'source': row['出处'] if pd.notna(row['出处']) else '',
                    'search_keywords': row['搜索词'] if pd.notna(row['搜索词']) else ''
                })
    
    print(f"提取到 {len(people_data)} 个人物数据")
    
    # 生成人物卡片HTML
    html_cards = ""
    for i, person in enumerate(people_data[:12]):  # 只显示前12个
        html_cards += f'''
        <!-- 人物卡片 {i+1} -->
        <div class="person-card">
            <div class="person-header">
                <h3 class="person-name">{person['name']}</h3>
                <span class="person-tags">{person['tags']}</span>
            </div>
            <div class="person-body">
                <p class="person-description">{person['description']}</p>
                <div class="person-info">
                    <div class="info-item">
                        <span class="info-label">成名事迹：</span>
                        <span class="info-value">{person['famous_achievement']}</span>
                    </div>
                    <div class="info-item">
                        <span class="info-label">出处：</span>
                        <span class="info-value">{person['source']}</span>
                    </div>
                    <div class="info-item">
                        <span class="info-label">搜索词：</span>
                        <span class="info-value">{person['search_keywords']}</span>
                    </div>
                </div>
            </div>
        </div>'''
    
    # 保存到文件
    with open('person_cards.html', 'w', encoding='utf-8') as f:
        f.write(html_cards)
    
    print("人物卡片HTML已生成到 person_cards.html")
    
except Exception as e:
    print(f"处理Excel文件时出错: {e}")
    import traceback
    traceback.print_exc()