# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
df = pd.read_excel('D:/workspace/test/中国高职专科院校完整名单_1554所.xlsx')

updates = {
    # 合肥
    '安徽粮食工程职业学院': 'https://www.ahle.com/',
    '安徽印刷包装职业技术学院': 'https://www.ahyspz.cn/',
    '合肥幼儿师范高等专科学校': 'https://www.hfpec.edu.cn/',
    '安徽长江职业学院': 'https://www.ahcjxxy.cn/',
    '合肥科技职业学院': 'https://www.hustep.cn/',
    '安徽涉外经济职业学院': 'https://www.ahswjj.cn/',
    '安徽文达信息工程学院': 'https://www.wdxy.cn/',
    '合肥经济学院': 'https://www.hfec.edu.cn/',
    '合肥学院': 'https://www.hfuu.edu.cn/',
    '巢湖学院': 'https://www.chu.edu.cn/',
    '合肥师范学院': 'https://www.hfnu.edu.cn/',
    '安徽新华学院': 'https://www.xhu.edu.cn/',
    '安徽三联学院': 'https://www.sanlian.net.cn/',
    '合肥城市学院': 'https://www.cua.hf.cn/',
    '安徽医科大学临床医学院': 'https://www.aydmcc.cn/',
    
    # 武汉
    '武汉纺织大学': 'https://www.wtu.edu.cn/',
    '武汉轻工大学': 'https://www.whpu.edu.cn/',
    '武汉工程大学': 'https://www.wit.edu.cn/',
    '武汉生物工程学院': 'https://www.whsw.edu.cn/',
    '武汉东湖学院': 'https://www.wdh.net.cn/',
    '武汉设计工程学院': 'https://www.whsi.edu.cn/',
    '武汉工程科技学院': 'https://www.wkes.edu.cn/',
    '武汉工商学院': 'https://www.whicu.com/',
    '武汉华夏理工学院': 'https://www.whcx.edu.cn/',
    '武汉交通职业学院': 'https://www.whjtzy.com/',
    '武汉警官职业学院': 'https://www.whpa.cn/',
    '武汉民政职业学院': 'https://www.whmzxy.cn/',
    '武汉铁路职业技术学院': 'https://www.whrvc.edu.cn/',
    
    # 上海
    '上海建桥学院': 'https://www.gench.edu.cn/',
    '上海视觉艺术学院': 'https://www.siva.edu.cn/',
    '上海政法学院': 'https://www.shupl.edu.cn/',
    '上海戏剧学院': 'https://www.sta.edu.cn/',
    '上海电机学院': 'https://www.sdju.edu.cn/',
    '上海第二工业大学': 'https://www.sspu.cn/',
    '上海应用技术大学': 'https://www.sit.edu.cn/',
    '上海商学院': 'https://www.sbs.edu.cn/',
    '上海外国语大学': 'https://www.shisu.edu.cn/',
    '上海对外经贸大学': 'https://www.suibe.edu.cn/',
    '上海工程技术大学': 'https://www.sues.edu.cn/',
    
    # 南昌
    '江西科技学院': 'https://www.jxut.edu.cn/',
    '江西应用科技学院': 'https://www.asc.edu.cn/',
    '南昌理工学院': 'https://www.nclg.com.cn/',
    '南昌工学院': 'https://www.ncpu.edu.cn/',
    '江西服装学院': 'https://www.jxfz.edu.cn/',
    '江西科技师范大学': 'https://www.jxstnu.edu.cn/',
    '南昌师范学院': 'https://www.ncnu.edu.cn/',
    '江西财经大学': 'https://www.jxufe.edu.cn/',
    '华东交通大学': 'https://www.ecjtu.edu.cn/',
    '南昌航空大学': 'https://www.nchu.edu.cn/',
    
    # 成都
    '成都大学': 'https://www.cdu.edu.cn/',
    '成都医学院': 'https://www.cmc.edu.cn/',
    '成都师范学院': 'https://www.cdnc.edu.cn/',
    '四川文理学院': 'https://www.sasu.edu.cn/',
    '四川旅游学院': 'https://www.sctu.edu.cn/',
    '四川电影电视学院': 'https://www.scmfc.cn/',
    '成都文理学院': 'https://www.cdcas.edu.cn/',
    '四川传媒学院': 'https://www.scmc.com.cn/',
    '四川工业科技学院': 'https://www.scit.cn/',
    '四川国际标榜职业学院': 'https://www.sdbasu.edu.cn/',
    
    # 广州
    '华南理工大学广州学院': 'https://www.gcu.edu.cn/',
    '中山大学南方学院': 'https://www.nfzsc.edu.cn/',
    '华南农业大学珠江学院': 'https://www.zhsc.edu.cn/',
    '广东财经大学华商学院': 'https://www.gdhsc.edu.cn/',
    '广东技术师范大学天河学院': 'https://www.thxy.cn/',
    '广州大学华软软件学院': 'https://www.sise.com.cn/',
    '广州大学松田学院': 'https://www.tiana.edu.cn/',
    '广州工商学院': 'https://www.gzgsxy.cn/',
    '广州美术学院': 'https://www.gzarts.edu.cn/',
    
    # 哈尔滨
    '哈尔滨学院': 'https://www.hrbu.edu.cn/',
    '哈尔滨金融学院': 'https://www.hrbffc.edu.cn/',
    '哈尔滨商业大学': 'https://www.hrbcu.edu.cn/',
    '哈尔滨师范大学': 'https://www.hrbnu.edu.cn/',
    '哈尔滨医科大学': 'https://www.hrbmu.edu.cn/',
    '黑龙江中医药大学': 'https://www.hljcm.edu.cn/',
    '哈尔滨工程大学': 'https://www.hrbeu.edu.cn/',
    '哈尔滨理工大学': 'https://www.hrbust.edu.cn/',
    
    # 贵阳
    '贵州医科大学': 'https://www.gmc.edu.cn/',
    '贵州中医药大学': 'https://www.gzhtcm.edu.cn/',
    '贵州师范大学': 'https://www.gznu.edu.cn/',
    '贵州民族大学': 'https://www.gznmu.edu.cn/',
    '贵州财经大学': 'https://www.gzcjdx.edu.cn/',
    '贵州理工学院': 'https://www.git.edu.cn/',
    '贵阳学院': 'https://www.gyu.cn/',
    '贵阳信息科技学院': 'https://www.gzu1.edu.cn/',
    
    # 沈阳
    '沈阳航空航天大学': 'https://www.sau.edu.cn/',
    '沈阳理工大学': 'https://www.sylu.edu.cn/',
    '沈阳化工大学': 'https://www.syuct.edu.cn/',
    '沈阳建筑大学': 'https://www.sjzu.edu.cn/',
    '沈阳农业大学': 'https://www.syau.edu.cn/',
    '沈阳大学': 'https://www.syu.edu.cn/',
    
    # 南宁
    '广西大学': 'https://www.gxu.edu.cn/',
    '广西师范大学': 'https://www.gxnu.edu.cn/',
    '广西民族大学': 'https://www.gxun.edu.cn/',
    '广西医科大学': 'https://www.gxmu.edu.cn/',
    '广西中医药大学': 'https://www.gxtcmu.edu.cn/',
    '广西财经学院': 'https://www.gxcy.edu.cn/',
    
    # 石家庄
    '河北地质大学': 'https://www.hgu.edu.cn/',
    '河北经贸大学': 'https://www.hueb.edu.cn/',
    '河北科技大学': 'https://www.hebust.edu.cn/',
    '河北师范大学': 'https://www.hebtu.edu.cn/',
    '河北医科大学': 'https://www.hebmu.edu.cn/',
    '河北建筑工程学院': 'https://www.hebiace.edu.cn/',
    
    # 长春
    '长春大学': 'https://www.ccu.edu.cn/',
    '长春师范大学': 'https://www.ccsfu.edu.cn/',
    '长春中医药大学': 'https://www.ccucm.edu.cn/',
    '长春理工大学': 'https://www.cust.edu.cn/',
    '吉林农业大学': 'https://www.jlau.edu.cn/',
    '东北电力大学': 'https://www.nedu.edu.cn/',
    
    # 太原
    '山西大学': 'https://www.sxu.edu.cn/',
    '太原理工大学': 'https://www.tyut.edu.cn/',
    '中北大学': 'https://www.nuc.edu.cn/',
    '山西医科大学': 'https://www.sxmu.edu.cn/',
    '山西财经大学': 'https://www.sxufe.edu.cn/',
    
    # 西安
    '西北大学': 'https://www.nwu.edu.cn/',
    '西安交通大学': 'https://www.xjtu.edu.cn/',
    '西北工业大学': 'https://www.nwpu.edu.cn/',
    '西安电子科技大学': 'https://www.xidian.edu.cn/',
    '陕西师范大学': 'https://www.snnu.edu.cn/',
    '西安建筑科技大学': 'https://www.xauat.edu.cn/',
    
    # 福州
    '福州大学': 'https://www.fzu.edu.cn/',
    '福建师范大学': 'https://www.fjnu.edu.cn/',
    '福建农林大学': 'https://www.fafu.edu.cn/',
    '福建医科大学': 'https://www.fjmu.edu.cn/',
    '福建中医药大学': 'https://www.fjtcm.edu.cn/',
    
    # 厦门
    '厦门大学': 'https://www.xmu.edu.cn/',
    '华侨大学': 'https://www.hqu.edu.cn/',
    '集美大学': 'https://www.jmu.edu.cn/',
    '厦门理工学院': 'https://www.xmut.edu.cn/',
    '厦门医学院': 'https://www.xmmc.edu.cn/',
    
    # 泉州
    '华侨大学': 'https://www.hqu.edu.cn/',
    '泉州师范学院': 'https://www.qztc.edu.cn/',
    '闽南理工学院': 'https://www.mnul.cn/',
    
    # 苏州
    '苏州大学': 'https://www.suda.edu.cn/',
    '苏州科技大学': 'https://www.usts.edu.cn/',
    '常熟理工学院': 'https://www.cslg.cn/',
    
    # 南京
    '南京大学': 'https://www.nju.edu.cn/',
    '东南大学': 'https://www.seu.edu.cn/',
    '南京航空航天大学': 'https://www.nuaa.edu.cn/',
    '南京理工大学': 'https://www.njust.edu.cn/',
    '南京师范大学': 'https://www.njnu.edu.cn/',
    
    # 杭州
    '浙江大学': 'https://www.zju.edu.cn/',
    '杭州电子科技大学': 'https://www.hdu.edu.cn/',
    '浙江工业大学': 'https://www.zjut.edu.cn/',
    '浙江理工大学': 'https://www.zstu.edu.cn/',
    '浙江工商大学': 'https://www.zjgsu.edu.cn/',
    '杭州师范大学': 'https://www.hznu.edu.cn/',
    
    # 合肥
    '中国科学技术大学': 'https://www.ustc.edu.cn/',
    '安徽大学': 'https://www.ahu.edu.cn/',
    '合肥工业大学': 'https://www.hfut.edu.cn/',
    
    # 武汉
    '武汉大学': 'https://www.whu.edu.cn/',
    '华中科技大学': 'https://www.hust.edu.cn/',
    '武汉理工大学': 'https://www.whut.edu.cn/',
    '华中师范大学': 'https://www.ccnu.edu.cn/',
    '中南财经政法大学': 'https://www.zuel.edu.cn/',
    '华中农业大学': 'https://www.hzau.edu.cn/',
    
    # 上海
    '复旦大学': 'https://www.fudan.edu.cn/',
    '上海交通大学': 'https://www.sjtu.edu.cn/',
    '同济大学': 'https://www.tongji.edu.cn/',
    '华东师范大学': 'https://www.ecnu.edu.cn/',
    '上海大学': 'https://www.shu.edu.cn/',
    
    # 广州
    '中山大学': 'https://www.sysu.edu.cn/',
    '华南理工大学': 'https://www.scut.edu.cn/',
    '暨南大学': 'https://www.jnu.edu.cn/',
    '华南师范大学': 'https://www.scnu.edu.cn/',
    '广州大学': 'https://www.gzhu.edu.cn/',
    
    # 成都
    '四川大学': 'https://www.scu.edu.cn/',
    '电子科技大学': 'https://www.uestc.edu.cn/',
    '西南交通大学': 'https://www.swjtu.edu.cn/',
    '四川农业大学': 'https://www.sicau.edu.cn/',
    '西南财经大学': 'https://www.swufe.edu.cn/',
}

for name, url in updates.items():
    mask = (df['学校名称'] == name) & (df['官方网站'].isna())
    df.loc[mask, '官方网站'] = url

count = sum(1 for name in updates if ((df['学校名称'] == name) & (df['官方网站'].notna())).sum())
print(f'Updated {count} more schools')

df.to_excel('D:/workspace/test/temp_update.xlsx', index=False)
print(f'Total with website: {df["官方网站"].notna().sum()}')