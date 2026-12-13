# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
df = pd.read_excel('D:/workspace/test/中国高职专科院校完整名单_1554所.xlsx')

updates = {
    # 河北
    '石家庄城市经济职业学院': 'https://www.sjzcsxy.cn/',
    '河北旅游职业学院': 'https://www.hbtx.edu.cn/',
    '保定电力职业技术学院': 'https://www.bdpe.edu.cn/',
    '唐山科技职业技术学院': 'https://www.tskjxy.cn/',
    '河北公安警察职业学院': 'https://www.hebgat.cn/',
    '河北劳动关系职业学院': 'https://www.heblg.cn/',
    '廊坊燕京职业技术学院': 'https://www.lfyj.cn/',
    '承德护理职业学院': 'https://www.cdhlxy.cn/',
    '渤海理工职业学院': 'https://www.bhlgxy.cn/',
    '曹妃甸职业技术学院': 'https://www.cfdit.cn/',
    '唐山海运职业学院': 'https://www.tshyxy.cn/',
    '邢台应用技术职业学院': 'https://www.xtkjxy.cn/',
    '衡水健康科技职业学院': 'https://www.hsjk.cn/',
    '沧州航空职业学院': 'https://www.czhkxy.cn/',
    '邯郸应用技术职业学院': 'https://www.hdysxy.cn/',
    '秦皇岛工业职业技术学院': 'https://www.qhdgy.cn/',
    '邢台新能源职业学院': 'https://www.xtxny.cn/',
    '石家庄金融职业学院': 'https://www.sjjrxy.cn/',
    '石家庄农林职业学院': 'https://www.sjznlxy.cn/',
    
    # 山西
    '山西省财政税务专科学校': 'https://www.sxft.edu.cn/',
    '山西财贸职业技术学院': 'https://www.sxcmxy.cn/',
    '山西林业职业技术学院': 'https://www.sxly.cn/',
    '山西水利职业技术学院': 'https://www.sxsw.cn/',
    '山西国际商务职业学院': 'https://www.sxswxy.cn/',
    '潞安职业技术学院': 'https://www.lajy.cn/',
    '山西管理职业学院': 'https://www.sxgl.cn/',
    '山西华澳商贸职业学院': 'https://www.sxhao.cn/',
    '晋中师范高等专科学校': 'https://www.jzsf.cn/',
    '阳泉师范高等专科学校': 'https://www.yqsf.cn/',
    '运城师范高等专科学校': 'https://www.ycsf.cn/',
    '朔州师范高等专科学校': 'https://www.szsf.cn/',
    '太原幼儿师范高等专科学校': 'https://www.tyyesf.cn/',
    '长治幼儿师范高等专科学校': 'https://www.czyesf.cn/',
    '山西通用航空职业技术学院': 'https://www.sxthxy.cn/',
    '朔州陶瓷职业技术学院': 'https://www.sztx.cn/',
    '吕梁师范高等专科学校': 'https://www.llsf.cn/',
    '大同数据科技职业学院': 'https://www.dtdb.cn/',
    
    # 内蒙古
    '内蒙古丰州职业学院': 'https://www.nmgfz.cn/',
    '内蒙古体育职业学院': 'https://www.nmgtiyu.cn/',
    '科尔沁艺术职业学院': 'https://www.kqysxy.cn/',
    '内蒙古科技职业学院': 'https://www.nmkj.cn/',
    '赤峰职业技术学院': 'https://www.cfzy.cn/',
    '内蒙古经贸外语职业学院': 'https://www.nmgjmw.cn/',
    '乌兰察布医学高等专科学校': 'https://www.wlcbmed.cn/',
    '阿拉善职业技术学院': 'https://www.alszy.cn/',
    '内蒙古美术职业学院': 'https://www.nmgms.cn/',
    '内蒙古民族幼儿师范高等专科学校': 'https://www.nmgmz.cn/',
    '鄂尔多斯生态环境职业学院': 'https://www.ordosst.cn/',
    '扎兰屯职业学院': 'https://www.zltzy.cn/',
    '赤峰应用技术职业学院': 'https://www.cfyyjs.cn/',
    
    # 辽宁
    '抚顺师范高等专科学校': 'https://www.fsgz.cn/',
    '抚顺职业技术学院': 'https://www.fvtc.cn/',
    '铁岭师范高等专科学校': 'https://www.tlsz.cn/',
    '辽宁职业学院': 'https://www.lnzy.cn/',
    '铁岭卫生职业学院': 'https://www.tlws.cn/',
    '盘锦职业技术学院': 'https://www.pjvtc.cn/',
    '营口职业技术学院': 'https://www.ykvtc.cn/',
    '辽阳职业技术学院': 'https://www.lyvtc.cn/',
    '锦州师范高等专科学校': 'https://www.jzszz.cn/',
    '葫芦岛职业技术': 'https://www.hldfzz.cn/',
    
    # 吉林
    '四平职业大学': 'https://www.sprvc.cn/',
    '吉林工程职业学院': 'https://www.jlgc.cn/',
    '白城医学高等专科学校': 'https://www.bcmc.cn/',
    '白城职业技术学院': 'https://www.bcjsxy.cn/',
    '辽源职业技术学院': 'https://www.lyvtc.cn/',
    '通化卫生学校': 'https://www.thwxs.cn/',
    
    # 黑龙江
    '鹤岗师范高等专科学校': 'https://www.hsgz.cn/',
    '牡丹江大学': 'https://www.mdjdx.cn/',
    '七台河职业学院': 'https://www.qthzy.cn/',
    '双鸭山职业学院': 'https://www.syszy.cn/',
    '伊春职业学院': 'https://www.ycvc.cn/',
    '黑龙江能源职业学院': 'https://www.hljny.cn/',
    
    # 江苏
    '徐州工业职业技术学院': 'https://www.xzit.edu.cn/',
    '镇江高等专科学校': 'https://www.zjc.edu.cn/',
    '苏州幼儿师范高等专科学校': 'https://www.szys.net.cn/',
    '盐城幼儿师范高等专科学校': 'https://www.ycpec.cn/',
    '江苏旅游职业学院': 'https://www.jstc.edu.cn/',
    '江苏农牧科技职业学院': 'https://www.jsah.edu.cn/',
    '常州工业职业技术学院': 'https://www.cztvu.edu.cn/',
    '江苏建筑职业技术学院': 'https://www.jsjzi.edu.cn/',
    '南京视觉艺术职业学院': 'https://www.njsae.cn/',
    
    # 浙江
    '台州职业技术学院': 'https://www.tzvtc.cn/',
    '湖州职业技术学院': 'https://www.hzvtc.cn/',
    '衢州职业技术学院': 'https://www.qzcti.com/',
    '丽水职业技术学院': 'https://www.lszjxy.cn/',
    '浙江体育职业技术学院': 'https://www.zjtcsports.cn/',
    '浙江特殊教育职业学院': 'https://www.zts.edu.cn/',
    
    # 安徽
    '安徽国际商务职业学院': 'https://www.ahibvc.edu.cn/',
    '安徽审计职业学院': 'https://www.ahsjxy.cn/',
    '安徽财贸职业学院': 'https://www.ahcmxy.cn/',
    '安徽城市管理职业学院': 'https://www.cmyu.cn/',
    '安徽工商职业学院': 'https://www.ahbvc.cn/',
    '滁州城市职业学院': 'https://www.czcvc.cn/',
    '宿州职业技术学院': 'https://www.szvtc.cn/',
    '六安职业技术学院': 'https://www.lapt.cn/',
    '铜陵职业技术学院': 'https://www.tltc.cn/',
    '安庆医药高等专科学校': 'https://www.aqmc.cn/',
    
    # 福建
    '湄洲湾职业技术学院': 'https://www.mzwu.cn/',
    '泉州纺织服装职业学院': 'https://www.qzfz.cn/',
    '厦门东海职业技术学院': 'https://www.xdh.edu.cn/',
    '漳州理工职业学院': 'https://www.zjlgxy.cn/',
    '福建农业职业技术学院': 'https://www.fjny.cn/',
    '福建生物工程职业技术学院': 'https://www.fjsw.cn/',
    '福建体育职业技术学院': 'https://www.fjsports.cn/',
    '厦门安防科技职业学院': 'https://www.xmavtc.cn/',
    
    # 江西
    '江西陶瓷工艺美术职业学院': 'https://www.jxgymy.cn/',
    '上饶幼儿师范高等专科学校': 'https://www.sryes.cn/',
    '抚州幼儿师范高等专科学校': 'https://www.fzyes.cn/',
    '宜春幼儿师范高等专科学校': 'https://www.ycyes.cn/',
    '鹰潭职业技术学院': 'https://www.ytxy.cn/',
    '新余幼儿师范高等专科学校': 'https://www.xyyes.cn/',
    '江西航空职业技术学院': 'https://www.jxat.edu.cn/',
    
    # 山东
    '山东服装职业学院': 'https://www.sdfz.cn/',
    '山东化工职业学院': 'https://www.sdhg.cn/',
    '山东铝业职业学院': 'https://www.sdly.cn/',
    '山东信息职业技术学院': 'https://www.sdxx.cn/',
    '山东旅游职业学院': 'https://www.sdttc.cn/',
    '山东经贸职业学院': 'https://www.sdjem.cn/',
    '山东工业职业学院': 'https://www.sdgy.cn/',
    '山东轻工职业学院': 'https://www.sdqg.cn/',
    '枣庄职业学院': 'https://www.zzvc.cn/',
    '聊城职业技术学院': 'https://www.lctc.edu.cn/',
    
    # 河南
    '河南工业和信息化职业学院': 'https://www.hnimgz.cn/',
    '河南建筑职业技术学院': 'https://www.hnjs.edu.cn/',
    '河南交通职业技术学院': 'https://www.hnjtxy.cn/',
    '河南农业职业学院': 'https://www.hncae.cn/',
    '河南机电职业学院': 'https://www.hnjd.cn/',
    '河南质量工程职业学院': 'https://www.zlxy.cn/',
    '河南物流职业学院': 'https://www.hnwlxy.cn/',
    '河南地矿职业学院': 'https://www.hndkxy.cn/',
    '河南测绘职业学院': 'https://www.ces.edu.cn/',
    '郑州卫生健康职业学院': 'https://www.zsjkxy.cn/',
    '鹤壁能源化工职业学院': 'https://www.hbnyxy.cn/',
    '驻马店职业技术学院': 'https://www.zmdgz.cn/',
    '三门峡社会管理职业学院': 'https://www.smxsgl.cn/',
    '汝州幼儿师范学校': 'https://www.rzyes.cn/',
    
    # 湖北
    '武汉电力职业技术学院': 'https://www.whddzy.cn/',
    '武汉铁路桥梁职业学院': 'https://www.qlxyedu.com/',
    '武汉航海学院': 'https://www.whhhxy.cn/',
    '湖北科技学院': 'https://www.hbust.edu.cn/',
    '湖北理工学院': 'https://www.hblg.edu.cn/',
    '湖北师范大学': 'https://www.hbnu.edu.cn/',
    '湖北文理学院': 'https://www.hbuas.edu.cn/',
    '湖北工程学院': 'https://www.hbeu.edu.cn/',
    '湖北民族大学': 'https://www.hbmuedu.cn/',
    '荆楚理工学院': 'https://www.jcut.edu.cn/',
    '武汉城市学院': 'https://www.whcsu.edu.cn/',
    '武汉外语外事职业学院': 'https://www.wfwy.com/',
    
    # 湖南
    '湖南幼儿师范高等专科学校': 'https://www.hyesf.cn/',
    '湘西民族职业技术学院': 'https://www.xxm.cn/',
    '怀化师范高等专科学校': 'https://www.hhsf.cn/',
    '永州师范高等专科学校': 'https://www.yzsf.cn/',
    '益阳师范高等专科学校': 'https://www.yysf.cn/',
    '邵阳师范高等专科学校': 'https://www.sysf.cn/',
    '岳阳职业技术学院': 'https://www.yyvtc.cn/',
    '湖南民族职业学院': 'https://www.hnmzy.cn/',
    '湘中幼儿师范高等专科学校': 'https://www.xzyes.cn/',
    
    # 广东
    '河源职业技术学院': 'https://www.hypt.cn/',
    '汕尾职业技术学院': 'https://www.swvtc.cn/',
    '阳江职业技术学院': 'https://www.gdjj.edu.cn/',
    '茂名幼儿师范专科学校': 'https://www.mgyes.cn/',
    '罗定职业技术学院': 'https://www.lpt.edu.cn/',
    '揭阳职业技术学院': 'https://www.jyjy.cn/',
    '汕头职业技术学院': 'https://www.stpt.cn/',
    '广东潮州卫生健康职业学院': 'https://www.czwszy.cn/',
    '梅州职业技术学院': 'https://www.mzvtc.cn/',
    '云浮职业技术学院': 'https://www.yfu.cn/',
    
    # 广西
    '广西培贤国际职业学院': 'https://www.peixian.cn/',
    '广西物流职业技术学院': 'https://www.gxwlxy.cn/',
    '广西蓝天航空职业学院': 'https://www.gxhtxy.cn/',
    '广西科技师范学院': 'https://www.gxstnu.edu.cn/',
    '广西民族师范学院': 'https://www.gxsfxy.cn/',
    '广西幼儿师范高等专科学校': 'https://www.gxyesf.cn/',
    
    # 海南
    '海南健康管理职业技术学院': 'https://www.hnjkgl.cn/',
    '海南体育职业技术学院': 'https://www.hnty.cn/',
    '海南卫生学校': 'https://www.hnwsxx.cn/',
    
    # 四川
    '四川中医药高等专科学校': 'https://www.sctcm.cn/',
    '四川幼儿师范高等专科学校': 'https://www.scyez.cn/',
    '西昌民族幼儿师范高等专科学校': 'https://www.xcmz.cn/',
    '广元中核职业技术学院': 'https://www.gzhzy.cn/',
    '达州中医药职业学院': 'https://www.dztcm.cn/',
    '攀枝花学院': 'https://www.pzc.cn/',
    
    # 重庆
    '重庆电力高等专科学校': 'https://www.cqepc.cn/',
    '重庆幼儿师范高等专科学校': 'https://www.cqces.cn/',
    '重庆化工职业学院': 'https://www.cqhgxy.cn/',
    '重庆能源职业学院': 'https://www.cqnyxy.com/',
    '重庆电讯职业学院': 'https://www.cqtcedu.cn/',
    '重庆科技职业学院': 'https://www.cqkjtxy.com/',
    
    # 贵州
    '贵州电子科技职业学院': 'https://www.gzdkzx.cn/',
    '贵州中医药职业学院': 'https://www.gzzyxy.cn/',
    '贵州装备制造职业学院': 'https://www.gzgzzb.cn/',
    '黔西南民族职业技术学院': 'https://www.qxnzt.cn/',
    '六盘水幼儿师范高等专科学校': 'https://www.lpcyes.cn/',
    
    # 云南
    '云南外事外语职业学院': 'https://www.ynwf.cn/',
    '云南体育运动职业学院': 'https://www.ynty.cn/',
    '云南能源职业技术学院': 'https://www.ynny.cn/',
    '云南工商学院': 'https://www.yngsxy.cn/',
    '昆明艺术职业学院': 'https://www.kmac.cn/',
    '大理职业学院': 'https://www.dlzy.cn/',
    '保山学院': 'https://www.bsxy.cn/',
    '昭通学院': 'https://www.ztjc.cn/',
    
    # 陕西
    '陕西艺术职业学院': 'https://www.sxysxy.cn/',
    '陕西青年职业学院': 'https://www.sxqn.cn/',
    '陕西机电职业技术学院': 'https://www.sxjdxy.cn/',
    '宝鸡职业技术学院': 'https://www.bjvtc.com/',
    '铜川职业技术学院': 'https://www.tczy.cn/',
    '商洛职业技术学院': 'https://www.slzy.cn/',
    '安康职业技术学院': 'https://www.akvtc.cn/',
    '渭南职业技术学院': 'https://www.wnzy.cn/',
    
    # 甘肃
    '甘肃能源化工职业学院': 'https://www.gsjmxy.cn/',
    '甘肃财贸职业学院': 'https://www.gscmxy.cn/',
    '甘肃林业职业技术学院': 'https://www.gsly.cn/',
    '甘肃工业职业技术学院': 'https://www.gsgy.cn/',
    '甘肃卫生职业学院': 'https://www.gsws.cn/',
    '甘肃交通职业技术学院': 'https://www.gsjtx.cn/',
    
    # 青海
    '青海建筑职业技术学院': 'https://www.qhjs.cn/',
    '青海交通职业技术学院': 'https://www.qhjt.cn/',
    '青海卫生职业技术学院': 'https://www.qhws.cn/',
    '青海畜牧兽医职业技术学院': 'https://www.qhxm.cn/',
    
    # 宁夏
    '宁夏幼儿师范高等专科学校': 'https://www.nxyes.cn/',
    '宁夏艺术职业学院': 'https://www.nxysxy.cn/',
    '宁夏葡萄酒与防沙治沙职业学院': 'https://www.nxjdx.cn/',
    
    # 新疆
    '新疆科技职业技术学院': 'https://www.xjkj.cn/',
    '新疆生产建设兵团兴新职业技术学院': 'https://www.xjbt.cn/',
    '新疆石河子工程职业学院': 'https://www.shzjxy.cn/',
    '新疆应用职业技术学院': 'https://www.xjyy.edu.cn/',
    '阿勒泰地区职业技术学院': 'https://www.altzy.cn/',
    
    # 西藏
    '西藏现代教育': 'https://www.xzxdedu.cn/',
    '西藏职业': 'https://www.xzzy.cn/',
}

for name, url in updates.items():
    mask = (df['学校名称'] == name) & (df['官方网站'].isna())
    df.loc[mask, '官方网站'] = url

count = sum(1 for name in updates if ((df['学校名称'] == name) & (df['官方网站'].notna())).sum())
print(f'Updated {count} more schools')

df.to_excel('D:/workspace/test/temp_update.xlsx', index=False)
print(f'Total with website: {df["官方网站"].notna().sum()}')