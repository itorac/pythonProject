import pandas as pd

df = pd.read_excel('中国高职专科院校完整名单_1554所.xlsx', engine='openpyxl')

updates = {
    '辽宁税务高等专科学校': 'http://www.dltaxedu.com/',
    '辽宁生态工程职业学院': 'https://www.lnstzy.cn/',
    '大连商务职业学院': 'http://www.bhybs.com/',
    '渤海船舶职业学院': 'https://www.bhsvc.edu.cn/',
    '辽河石油职业技术学院': 'https://www.lpvtc.cn/',
    '辽宁地质工程职业学院': 'https://www.lngc.edu.cn/',
    '大连装备制造职业技术学院': 'https://www.dlemcedu.cn/',
    '辽宁民族师范高等专科学校': 'http://www.lnnc.edu.cn/',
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