import pandas as pd

df = pd.read_excel('temp_update.xlsx', engine='openpyxl')

updates = {
    '长白山职业技术学院': 'http://www.cbsvtc.com.cn/',
    '吉林水利电力职业学院': 'https://www.jlsy.edu.cn/',
    '长春健康职业学院': 'https://www.ccvch.com/',
    '长春早期教育职业学院': 'https://www.cczjxy.com/',
    '梅河口康美职业技术学院': 'http://www.mhkkmzyjsxy.com/',
}

for idx, row in df.iterrows():
    school_name = str(row['学校名称']).strip()
    if school_name in updates:
        df.at[idx, '官方网站'] = updates[school_name]
        print(f"Updated: {school_name} -> {updates[school_name]}")

df.to_excel('temp_update.xlsx', index=False)
print(f"\nSaved to temp_update.xlsx")

# Stats
missing = df['官方网站'].isna().sum()
print(f"Total: {len(df)}, Missing: {missing}, With URL: {len(df)-missing}, Completion: {(len(df)-missing)/len(df)*100:.1f}%")