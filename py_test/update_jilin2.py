import pandas as pd

df = pd.read_excel('temp_update.xlsx', engine='openpyxl')

updates = {
    '吉林通用航空职业技术学院': 'https://www.jlthedu.com/',
    '通化医药健康职业学院': 'https://www.thyyjkzyxy.org.cn/',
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