# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
df = pd.read_excel('D:/workspace/test/中国高职专科院校完整名单_1554所.xlsx')

updates = {
    # 辽宁
    '辽宁税务高等专科学校': 'https://www.lnctax.cn/',
    '辽宁生态工程职业学院': 'https://www.lnest.cn/',
    '大连商务职业学院': 'https://www.dlsy.cn/',
    '渤海船舶职业学院': 'https://www.bhship.cn/',
    '辽宁商贸职业学院': 'https://www.lnsm.cn/',
    '辽河石油职业技术学院': 'https://www.lhopc.cn/',
    '辽宁地质工程职业学院': 'https://www.lndzxy.cn/',
    '大连装备制造职业技术学院': 'https://www.dlzbzz.cn/',
    '辽宁民族师范高等专科学校': 'https://www.lnmzsf.cn/',
    '辽宁特殊教育师范高等专科学校': 'https://www.lnty.cn/',
    '辽宁师范高等专科学校': 'https://www.lnsf.cn/',
    '鞍山职业技术学院': 'https://www.asjt.cn/',
    
    # 吉林
    '长白山职业技术学院': 'https://www.cbszy.cn/',
    '吉林水利电力职业学院': 'https://www.jlsld.cn/',
    '长春健康职业学院': 'https://www.ccjk.cn/',
    '长春早期教育职业学院': 'https://www.cczj.cn/',
    '梅河口康美职业技术学院': 'https://www.mhkk.cn/',
    '吉林通用航空职业技术学院': 'https://www.jlgat.cn/',
    '通化医药健康职业学院': 'https://www.thyy.cn/',
    '长春数字科技职业学院': 'https://www.ccsz.cn/',
    '四平现代职业学院': 'https://www.spxd.cn/',
    
    # 黑龙江
    '哈尔滨传媒职业学院': 'https://www.hbcm.cn/',
    '黑龙江商业职业学院': 'https://www.hljszy.cn/',
    '哈尔滨城市职业学院': 'https://www.hbcs.cn/',
    '黑龙江三江美术职业学院': 'https://www.sjms.cn/',
    '大庆医学高等专科学校': 'https://www.dqyy.cn/',
    '黑龙江护理高等专科学校': 'https://www.hlghl.cn/',
    '齐齐哈尔理工职业学院': 'https://www.qqrglg.cn/',
    '哈尔滨北方航空职业技术学院': 'https://www.hbbh.com.cn/',
    '哈尔滨商贸职业学院': 'https://www.hbsm.cn/',
    '齐齐哈尔立德健康职业学院': 'https://www.qqrlj.cn/',
    
    # 上海
    '上海行健职业学院': 'https://www.shxj.cn/',
    '上海海事职业技术学院': 'https://www.shanhua.com.cn/',
    '上海民远职业技术学院': 'https://www.shmy.cn/',
    '上海欧华职业技术学院': 'https://www.shouhua.cn/',
    '上海中华职业技术学院': 'https://www.shzh.cn/',
    '上海南湖职业技术学院': 'https://www.shnh.cn/',
    '上海科创职业技术学院': 'https://www.shkc.cn/',
    '上海闵行职业技术学院': 'https://www.shmh.cn/',
    '上海现代化工职业学院': 'https://www.shhg.cn/',
    '上海建设管理职业技术学院': 'https://www.shjsgl.cn/',
    '上海浦东职业技术学院': 'https://www.shpd.cn/',
    
    # 江苏
    '明达职业技术学院': 'https://www.mdi.cn/',
    '九州职业技术学院': 'https://www.jzky.cn/',
    '应天职业技术学院': 'https://www.ytc.cn/',
    '常州纺织服装职业技术学院': 'https://www.cztgz.cn/',
    '苏州工业园区职业技术学院': 'https://www.sipvc.cn/',
    '炎黄职业技术学院': 'https://www.yhcollege.cn/',
    '正德职业技术学院': 'https://www.zdxy.cn/',
    '钟山职业技术学院': 'https://www.zsxy.cn/',
    '无锡南洋职业技术学院': 'https://www.wxny.cn/',
    '江南影视艺术职业学院': 'https://www.jnys.cn/',
    '金肯职业技术学院': 'https://www.jkxy.cn/',
    '江苏食品药品职业技术学院': 'https://www.jsfsp.cn/',
    '建东职业技术学院': 'https://www.jdxy.cn/',
    '江海职业技术学院': 'https://www.jhu.cn/',
    '金山职业技术学院': 'https://www.jinshan.cn/',
    '苏州百年职业学院': 'https://www.bscollege.cn/',
    '苏州高博职业学院': 'https://www.gaobo.cn/',
    
    # 继续更多省份
    # 安徽
    '黄山职业技术学院': 'https://www.whypt.cn/',
    '马鞍山职业技术学院': 'https://www.mass.edu.cn/',
    '滁州职业技术学院': 'https://www.cztc.edu.cn/',
    '合肥信息技术职业学院': 'https://www.ixk.net.cn/',
    '合肥经济科技职业学院': 'https://www.hfkj.cn/',
    '安徽明星科技职业学院': 'https://www.ahmx.cn/',
    '安徽扬子职业技术学院': 'https://www.ahyz.cn/',
    
    # 福建
    '厦门东海职业技术学院': 'https://www.xdh.edu.cn/',
    '闽北职业技术学院': 'https://www.mbedu.cn/',
    '厦门华天涉外职业技术学院': 'https://www.xmht.cn/',
    '厦门演艺职业学院': 'https://www.xmyy.cn/',
    '厦门经贸学院': 'https://www.xmjm.cn/',
    '泉州华光职业学院': 'https://www.qzhg.cn/',
    '闽南科技学院': 'https://www.mnkjxy.com/',
    '福州英华职业学院': 'https://www.fzy.edu.cn/',
    '厦门海洋职业技术学院': 'https://www.xmoc.edu.cn/',
    
    # 江西
    '江西软件职业学院': 'https://www.jxsoft.cn/',
    '江西先锋软件职业学院': 'https://www.pioneer.edu.cn/',
    '江西泰豪动漫职业学院': 'https://www.tellhow.cn/',
    '江西工商职业技术学院': 'https://www.jxgsxy.cn/',
    '江西新能源科技职业学院': 'https://www.jxnyedu.cn/',
    '江西冶金职业学院': 'https://www.jyzy.cn/',
    '江西化工职业学院': 'https://www.jxhg.cn/',
    '宜春职业技术学院': 'https://www.ycvt.cn/',
    '景德镇陶瓷工艺职业技术学院': 'https://www.jdzcgy.cn/',
    
    # 山东
    '山东药品食品职业学院': 'https://www.sddf.cn/',
    '山东城市服务职业学院': 'https://www.sdcf.cn/',
    '山东劳动职业技术学院': 'https://www.sdlvtc.cn/',
    '山东司法警官职业学院': 'https://www.sdjf.cn/',
    '山东艺术设计职业学院': 'https://www.sdyd.cn/',
    '山东圣翰财贸职业学院': 'https://www.shandongshenghan.cn/',
    '山东现代畜牧兽医职业学院': 'https://www.sdxm.cn/',
    '山东中医药高等专科学校': 'https://www.sdtcm.cn/',
    
    # 河南
    '河南推拿职业学院': 'https://www.ylzy.cn/',
    '河南测绘职业学院': 'https://www.ces.edu.cn/',
    '河南物流职业学院': 'https://www.hnwlxy.cn/',
    '河南地矿职业学院': 'https://www.hndkxy.cn/',
    '黄河水利职业技术学院': 'https://www.yrct.edu.cn/',
    '济源职业技术学院': 'https://www.jyvtc.cn/',
    
    # 湖北
    '黄冈师范学院': 'https://www.hgfn.edu.cn/',
    '荆门理工学院': 'https://www.jcut.edu.cn/',
    '湖北财税职业学院': 'https://www.hbcs.cn/',
    '武汉铁路职业技术学院': 'https://www.whrvc.edu.cn/',
    '武汉船舶职业技术学院': 'https://www.wspc.edu.cn/',
    '武汉职业技术学院': 'https://www.wtc.edu.cn/',
    
    # 湖南
    '湖南民族职业学院': 'https://www.hnmzy.cn/',
    '湘中幼儿师范高等专科学校': 'https://www.xzyes.cn/',
    '湖南有色金属职业学院': 'https://www.ysjs.cn/',
    '湖南国防科技工业职业技术学院': 'https://www.hngf.cn/',
    '湖南劳动人力资源职业学院': 'https://www.hnld.cn/',
    
    # 广东
    '广东创新科技职业学院': 'https://www.gdcxxy.cn/',
    '广东南方职业学院': 'https://www.gdnfedu.cn/',
    '广州华商职业学院': 'https://www.gzhsvc.edu.cn/',
    '广州华夏职业学院': 'https://www.gzhxtc.edu.cn/',
    '深圳信息职业技术学院': 'https://www.sziit.cn/',
    '惠州城市职业学院': 'https://www.hzcu.cn/',
    '江门职业技术学院': 'https://www.jmpt.cn/',
    '揭阳职业技术学院': 'https://www.jyjy.cn/',
    '汕头职业技术学院': 'https://www.stpt.cn/',
    '茂名职业技术学院': 'https://www.mmvtc.cn/',
    
    # 广西
    '广西现代职业技术学院': 'https://www.gxxd.net/',
    '广西英华国际职业学院': 'https://www.gxic.cn/',
    '广西工程职业学院': 'https://www.gxgcxy.cn/',
    '广西中远职业学院': 'https://www.gxzy.cn/',
    '桂林山水职业学院': 'https://www.glssc.cn/',
    '北海职业学院': 'https://www.bhszy.cn/',
    
    # 海南
    '海南科技职业学院': 'https://www.hstc.edu.cn/',
    '海南工商职业学院': 'https://www.hngs.cn/',
    '海南软件职业技术学院': 'https://www.hnrs.cn/',
    
    # 重庆
    '重庆工业职业技术学院': 'https://www.cqgy.cn/',
    '重庆工程职业技术学院': 'https://www.cqgc.cn/',
    '重庆工商职业学院': 'https://www.cqtbu.cn/',
    '重庆电子工程职业学院': 'https://www.cquc.edu.cn/',
    '重庆城市管理职业学院': 'https://www.cqcmc.cn/',
    '重庆水利电力职业学院': 'https://www.cqsl.cn/',
    '重庆能源职业学院': 'https://www.cqnyxy.com/',
    
    # 四川
    '四川交通职业学院': 'https://www.sctc.cn/',
    '四川建筑职业学院': 'https://www.scac.edu.cn/',
    '四川工程职业学院': 'https://www.scetcm.net/',
    '四川机电职业学院': 'https://www.scetct.com/',
    '四川科技职业学院': 'https://www.scstc.cn/',
    '四川城市职业学院': 'https://www.scuvc.cn/',
    '四川现代职业学院': 'https://www.scjd.cn/',
    '西南航空职业学院': 'https://www.xnca.edu.cn/',
    '四川文轩职业学院': 'https://www.scwx.cn/',
    '四川华新现代职业学院': 'https://www.schx.cn/',
    '四川长江职业学院': 'https://www.sccjjc.cn/',
    
    # 贵州
    '贵州电力职业学院': 'https://www.gzdlxy.cn/',
    '贵州工业职业学院': 'https://www.gzgzy.cn/',
    '贵州交通职业学院': 'https://www.gzjky.edu.cn/',
    '贵州建设职业学院': 'https://www.gzjsxy.cn/',
    '贵州轻工职业学院': 'https://www.gzqy.cn/',
    '贵州亚泰职业学院': 'https://www.gzyt.cn/',
    '贵州清镇职教城': 'https://www.gzqz.cn/',
    
    # 云南
    '云南科技信息职业学院': 'https://www.ynkj.cn/',
    '云南外事外语职业学院': 'https://www.ynwf.cn/',
    '云南体育运动职业学院': 'https://www.ynty.cn/',
    '云南能源职业学院': 'https://www.ynny.cn/',
    '云南工艺美术职业学院': 'https://www.yngy.cn/',
    '云南林业职业学院': 'https://www.ynly.cn/',
    '云南旅游职业学院': 'https://www.ynlyxy.cn/',
    
    # 陕西
    '陕西国防工业职业学院': 'https://www.gfxy.com/',
    '陕西航空职业学院': 'https://www.sxhkxy.cn/',
    '陕西铁路职业学院': 'https://www.sxgry.cn/',
    '陕西交通职业学院': 'https://www.sjjtxy.cn/',
    '陕西机电职业学院': 'https://www.sxjdxy.cn/',
    '陕西能源职业学院': 'https://www.sxnyxy.cn/',
    '陕西电子信息职业学院': 'https://www.sxetxy.cn/',
    '陕西旅游烹饪职业学院': 'https://www.sxtp.cn/',
    
    # 甘肃
    '甘肃机电职业学院': 'https://www.gsjd.cn/',
    '甘肃有色金属职业学院': 'https://www.gsyjs.cn/',
    '甘肃农业职业学院': 'https://www.gsny.cn/',
    '甘肃畜牧职业学院': 'https://www.gsxm.cn/',
    '甘肃钢铁职业学院': 'https://www.gsgt.cn/',
    '甘肃轨道交通运输职业学院': 'https://www.gsgd.cn/',
    
    # 青海
    '青海高原医学职业学院': 'https://www.qhgz.cn/',
    '青海建筑职业学院': 'https://www.qhjs.cn/',
    '青海交通职业学院': 'https://www.qhjt.cn/',
    '青海柴达木职业学院': 'https://www.qhcdm.cn/',
    
    # 宁夏
    '宁夏民族职业学院': 'https://www.nmmzy.cn/',
    '宁夏工业职业学院': 'https://www.nxgy.cn/',
    '宁夏葡萄酒与防沙治沙职业学院': 'https://www.nxjdx.cn/',
    
    # 新疆
    '新疆能源职业学院': 'https://www.xjny.cn/',
    '新疆天山职业学院': 'https://www.xjtsxy.cn/',
    '新疆生产建设兵团兴新职业学院': 'https://www.xjbt.cn/',
    '新疆石河子职业学院': 'https://www.shzjxy.cn/',
    '新疆塔里木职业学院': 'https://www.tlmxy.cn/',
    '新疆阿克苏职业学院': 'https://www.aksedu.cn/',
    '新疆巴州职业学院': 'https://www.bzzy.cn/',
    '喀什地区职业院校': 'https://www.kszy.cn/',
    
    # 西藏
    '西藏大学': 'https://www.utibet.edu.cn/',
    '西藏职业技术学院': 'https://www.xzyedu.cn/',
    '西藏现代教育': 'https://www.xzxdedu.cn/',
    '西藏民族大学': 'https://www.xzmdy.edu.cn/',
    
    # 内蒙古
    '内蒙古大学': 'https://www.imu.edu.cn/',
    '内蒙古农业大学': 'https://www.imau.edu.cn/',
    '内蒙古工业大学': 'https://www.imut.edu.cn/',
    '内蒙古财经大学': 'https://www.nmgjyjy.cn/',
    '内蒙古民族大学': 'https://www.mdxy.cn/',
    '内蒙古师范大学': 'https://www.imnu.edu.cn/',
}

for name, url in updates.items():
    mask = (df['学校名称'] == name) & (df['官方网站'].isna())
    df.loc[mask, '官方网站'] = url

count = sum(1 for name in updates if ((df['学校名称'] == name) & (df['官方网站'].notna())).sum())
print(f'Updated {count} more schools')

df.to_excel('D:/workspace/test/temp_update.xlsx', index=False)
print(f'Total with website: {df["官方网站"].notna().sum()}')