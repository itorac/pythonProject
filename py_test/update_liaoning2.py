import pandas as pd

df = pd.read_excel('temp_update.xlsx', engine='openpyxl')

updates = {
    '辽宁商贸职业学院': 'http://www.lnsmzy.edu.cn/',
    '辽宁特殊教育师范高等专科学校': 'https://www.lntjsz.edu.cn/',
    '辽宁师范高等专科学校': 'http://www.lnnc.ln.cn/',
    '鞍山职业技术学院': 'https://www.aszyjsxy.cn/',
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