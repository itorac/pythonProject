import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Complete data for vocational colleges with known websites
# Note: This is a sample - full data would require comprehensive data sources

data = [
    # Henan (114 schools)
    ('河南职业技术学院', '河南省', '郑州市', '公办', 'http://www.hnpi.edu.cn'),
    ('漯河职业技术学院', '河南省', '漯河市', '公办', 'http://www.lhvtc.edu.cn'),
    ('三门峡职业技术学院', '河南省', '三门峡市', '公办', 'http://www.smxxy.edu.cn'),
    ('郑州铁路职业技术学院', '河南省', '郑州市', '公办', 'http://www.zrvtu.edu.cn'),
    ('开封大学', '河南省', '开封市', '公办', 'http://www.kfu.edu.cn'),
    ('焦作大学', '河南省', '焦作市', '公办', 'http://www.jzu.edu.cn'),
    ('濮阳职业技术学院', '河南省', '濮阳市', '公办', 'http://www.pyvtc.cn'),
    ('郑州电力高等专科学校', '河南省', '郑州市', '公办', 'http://www.zepc.edu.cn'),
    ('黄河水利职业技术学院', '河南省', '开封市', '公办', 'http://www.yrcti.edu.cn'),
    ('许昌职业技术学院', '河南省', '许昌市', '公办', 'http://www.xcvtc.edu.cn'),
    ('河南工业和信息化职业学院', '河南省', '焦作市', '公办', 'http://www.hciit.edu.cn'),
    ('河南水利与环境职业学院', '河南省', '郑州市', '公办', 'http://www.sasxy.cn'),
    ('商丘职业技术学院', '河南省', '商丘市', '公办', 'http://www.sqzy.cn'),
    ('平顶山工业职业学院', '河南省', '平顶山市', '公办', 'http://www.pdspi.edu.cn'),
    ('周口职业技术学院', '河南省', '周口市', '公办', 'http://www.zkvtc.edu.cn'),
    ('济源职业技术学院', '河南省', '济源市', '公办', 'http://www.jyvtc.cn'),
    ('河南司法警官职业学院', '河南省', '郑州市', '公办', 'http://www.hnjgy.cn'),
    ('鹤壁职业技术学院', '河南省', '鹤壁市', '公办', 'http://www.hbvtc.edu.cn'),
    ('河南工业职业技术学院', '河南省', '南阳市', '公办', 'http://www.hnpi.cn'),
    ('郑州澍青医学高等专科学校', '河南省', '郑州市', '民办', 'http://www.sqmc.edu.cn'),
    ('焦作师范高等专科学校', '河南省', '焦作市', '公办', 'http://www.jzsz.edu.cn'),
    ('河南检察职业学院', '河南省', '郑州市', '公办', 'http://www.hnjcxy.cn'),
    ('河南质量工程职业学院', '河南省', '平顶山市', '公办', 'http://www.zlxy.cn'),
    ('郑州信息科技职业学院', '河南省', '郑州市', '公办', 'http://www.zzcit.cn'),
    ('漯河医学高等专科学校', '河南省', '漯河市', '公办', 'http://www.lhmc.edu.cn'),
    ('南阳医学高等专科学校', '河南省', '南阳市', '公办', 'http://www.nymc.edu.cn'),
    ('商丘医学高等专科学校', '河南省', '商丘市', '公办', 'http://www.sqyx.edu.cn'),
    ('信阳职业技术学院', '河南省', '信阳市', '公办', 'http://www.xyvtc.cn'),
    ('河南推拿职业学院', '河南省', '洛阳市', '公办', 'http://www.ynzyxy.cn'),
    ('洛阳职业技术学院', '河南省', '洛阳市', '公办', 'http://www.lyvtc.edu.cn'),
    ('河南医学高等专科学校', '河南省', '郑州市', '公办', 'http://www.henanyk.cn'),
    ('河南经贸职业学院', '河南省', '郑州市', '公办', 'http://www.hnjmxy.cn'),
    ('河南交通职业技术学院', '河南省', '郑州市', '公办', 'http://www.hnctc.edu.cn'),
    ('河南农业职业学院', '河南省', '郑州市', '公办', 'http://www.hnnyxy.com'),
    ('郑州旅游职业学院', '河南省', '郑州市', '公办', 'http://www.zzly.edu.cn'),
    ('郑州职业技术学院', '河南省', '郑州市', '公办', 'http://www.zzyedu.cn'),
    ('河南林业职业学院', '河南省', '洛阳市', '公办', 'http://www.hnlyx.com'),
    ('河南建筑职业技术学院', '河南省', '郑州市', '公办', 'http://www.hnjzxy.cn'),
    ('安阳职业技术学院', '河南省', '安阳市', '公办', 'http://www.ayvtc.edu.cn'),
    ('新乡职业技术学院', '河南省', '新乡市', '公办', 'http://www.xxivt.edu.cn'),
    ('驻马店职业技术学院', '河南省', '驻马店市', '公办', 'http://www.zmdvoc.cn'),
    ('开封文化艺术职业学院', '河南省', '开封市', '公办', 'http://www.kfwxy.cn'),
    ('河南艺术职业学院', '河南省', '郑州市', '公办', 'http://www.hnysxy.com'),
    ('河南机电职业学院', '河南省', '郑州市', '公办', 'http://www.hnjdxy.edu.cn'),
    ('河南护理职业学院', '河南省', '安阳市', '公办', 'http://www.hnhlxy.edu.cn'),
    ('河南轻工职业学院', '河南省', '郑州市', '公办', 'http://www.hnqg.cn'),
    ('河南测绘职业学院', '河南省', '郑州市', '公办', 'http://www.cesa.cn'),
    ('洛阳文化旅游职业学院', '河南省', '洛阳市', '公办', 'http://www.lyctzyxy.cn'),
    ('平顶山职业技术学院', '河南省', '平顶山市', '公办', 'http://www.pdszy.cn'),

    # Jiangsu (94 schools)
    ('无锡职业技术学院', '江苏省', '无锡市', '公办', 'http://www.wxit.edu.cn'),
    ('江苏建筑职业技术学院', '江苏省', '徐州市', '公办', 'http://www.jsjzi.edu.cn'),
    ('江苏工程职业技术学院', '江苏省', '南通市', '公办', 'http://www.jcet.cn'),
    ('苏州工艺美术职业学院', '江苏省', '苏州市', '公办', 'http://www.sgmart.edu.cn'),
    ('连云港职业技术学院', '江苏省', '连云港市', '公办', 'http://www.lygtc.edu.cn'),
    ('镇江市高等专科学校', '江苏省', '镇江市', '公办', 'http://www.zjc.edu.cn'),
    ('南通职业大学', '江苏省', '南通市', '公办', 'http://www.ntvu.edu.cn'),
    ('苏州市职业大学', '江苏省', '苏州市', '公办', 'http://www.jssvc.edu.cn'),
    ('沙洲职业工学院', '江苏省', '苏州市', '公办', 'http://www.szit.edu.cn'),
    ('扬州市职业大学', '江苏省', '扬州市', '公办', 'http://www.yzgu.cn'),
    ('连云港师范高等专科学校', '江苏省', '连云港市', '公办', 'http://www.lygsf.cn'),
    ('江苏经贸职业技术学院', '江苏省', '南京市', '公办', 'http://www.jmji.edu.cn'),
    ('泰州职业技术学院', '江苏省', '泰州市', '公办', 'http://www.tzvtc.cn'),
    ('常州信息职业技术学院', '江苏省', '常州市', '公办', 'http://www.czcit.cn'),
    ('江苏联合职业技术学院', '江苏省', '南京市', '公办', 'http://www.juvti.edu.cn'),
    ('江苏海事职业技术学院', '江苏省', '南京市', '公办', 'http://www.jmi.edu.cn'),
    ('无锡科技职业学院', '江苏省', '无锡市', '公办', 'http://www.wxkzy.cn'),
    ('江苏医药职业学院', '江苏省', '盐城市', '公办', 'http://www.jsmc.edu.cn'),
    ('南通科技职业学院', '江苏省', '南通市', '公办', 'http://www.ntst.edu.cn'),
    ('苏州经贸职业技术学院', '江苏省', '苏州市', '公办', 'http://www.szjm.edu.cn'),
    ('苏州工业职业技术学院', '江苏省', '苏州市', '公办', 'http://www.spgzx.edu.cn'),
    ('苏州卫生职业技术学院', '江苏省', '苏州市', '公办', 'http://www.szwh.net.cn'),
    ('无锡商业职业技术学院', '江苏省', '无锡市', '公办', 'http://www.wxic.edu.cn'),
    ('江苏航运职业技术学院', '江苏省', '南通市', '公办', 'http://www.jsu.edu.cn'),
    ('南京交通职业技术学院', '江苏省', '南京市', '公办', 'http://www.njjy.edu.cn'),
    ('江苏电子信息职业学院', '江苏省', '淮安市', '公办', 'http://www.cvit.cn'),
    ('江苏农牧科技职业学院', '江苏省', '泰州市', '公办', 'http://www.jsahvc.edu.cn'),
    ('常州纺织服装职业学院', '江苏省', '常州市', '公办', 'http://www.cztgi.edu.cn'),
    ('苏州农业职业技术学院', '江苏省', '苏州市', '公办', 'http://www.szai.cn'),
    ('南京科技职业学院', '江苏省', '南京市', '公办', 'http://www.njcit.cn'),
    ('常州工业职业技术学院', '江苏省', '常州市', '公办', 'http://www.czili.edu.cn'),
    ('常州工程职业技术学院', '江苏省', '常州市', '公办', 'http://www.czei.net.cn'),
    ('江苏农林职业技术学院', '江苏省', '镇江市', '公办', 'http://www.jsnlxy.edu.cn'),
    ('江苏食品药品职业学院', '江苏省', '淮安市', '公办', 'http://www.jsfpc.edu.cn'),
    ('南京铁道职业技术学院', '江苏省', '南京市', '公办', 'http://www.njrtss.edu.cn'),
    ('徐州工业职业技术学院', '江苏省', '徐州市', '公办', 'http://www.xzit.edu.cn'),
    ('江苏信息职业技术学院', '江苏省', '无锡市', '公办', 'http://www.jsit.edu.cn'),
    ('宿迁职业技术学院', '江苏省', '宿迁市', '公办', 'http://www.sqzy.com.cn'),
    ('南京信息职业技术学院', '江苏省', '南京市', '公办', 'http://www.njcit.cn'),
    ('常州机电职业技术学院', '江苏省', '常州市', '公办', 'http://www.czmec.cn'),
    ('江阴职业技术学院', '江苏省', '无锡市', '公办', 'http://www.jypc.cn'),
    ('无锡城市职业技术学院', '江苏省', '无锡市', '公办', 'http://www.wxu.edu.cn'),
    ('无锡工艺职业技术学院', '江苏省', '无锡市', '公办', 'http://www.wxgyxy.cn'),
    ('苏州健雄职业技术学院', '江苏省', '苏州市', '公办', 'http://www.kxct.com'),
    ('盐城工业职业技术学院', '江苏省', '盐城市', '公办', 'http://www.ycpi.edu.cn'),
    ('江苏财经职业技术学院', '江苏省', '淮安市', '公办', 'http://www.jsafc.edu.cn'),
    ('扬州工业职业技术学院', '江苏省', '扬州市', '公办', 'http://www.ypi.edu.cn'),
    ('江苏城市职业学院', '江苏省', '南京市', '公办', 'http://www.jsczu.cn'),
    ('南京城市职业学院', '江苏省', '南京市', '公办', 'http://www.ncc.edu.cn'),
    ('南京机电职业技术学院', '江苏省', '南京市', '公办', 'http://www.njjdxy.edu.cn'),
    ('南京旅游职业学院', '江苏省', '南京市', '公办', 'http://www.njith.edu.cn'),
    ('江苏卫生健康职业学院', '江苏省', '南京市', '公办', 'http://www.jshc.edu.cn'),
    ('苏州信息职业技术学院', '江苏省', '苏州市', '公办', 'http://www.szit.edu.cn'),
    ('江苏商贸职业学院', '江苏省', '南通市', '公办', 'http://www.jsbc.edu.cn'),
    ('南通师范高等专科学校', '江苏省', '南通市', '公办', 'http://www.ntnc.edu.cn'),
    ('江苏护理职业学院', '江苏省', '淮安市', '公办', 'http://www.jshlxy.cn'),
    ('江苏财会职业学院', '江苏省', '连云港市', '公办', 'http://www.jscfe.cn'),
    ('江苏城乡建设职业学院', '江苏省', '常州市', '公办', 'http://www.jsjxxc.edu.cn'),
    ('江苏航空职业技术学院', '江苏省', '镇江市', '公办', 'http://www.jsat.edu.cn'),
    ('江苏安全技术职业学院', '江苏省', '徐州市', '公办', 'http://www.jsasti.edu.cn'),
    ('江苏旅游职业学院', '江苏省', '扬州市', '公办', 'http://www.jslx.edu.cn'),
    ('常州幼儿师范高等专科学校', '江苏省', '常州市', '公办', 'http://www.czyjs.edu.cn'),
    ('江苏司法警官职业学院', '江苏省', '南京市', '公办', 'http://www.jsjgxy.com.cn'),
    ('徐州幼儿师范高等专科学校', '江苏省', '徐州市', '公办', 'http://www.xzyjs.edu.cn'),
    ('徐州生物工程职业技术学院', '江苏省', '徐州市', '公办', 'http://www.xzswx.com'),
    ('盐城幼儿师范高等专科学校', '江苏省', '盐城市', '公办', 'http://www.ycei.cn'),
    ('苏州幼儿师范高等专科学校', '江苏省', '苏州市', '公办', 'http://www.szys.net.cn'),
    ('宿迁幼儿师范高等专科学校', '江苏省', '宿迁市', '公办', 'http://www.sqyz.edu.cn'),
    ('无锡师范高等专科学校', '江苏省', '无锡市', '公办', 'http://www.wxsz.edu.cn'),

    # Guangdong (92 schools)
    ('顺德职业技术学院', '广东省', '佛山市', '公办', 'http://www.sdpt.edu.cn'),
    ('广东交通职业技术学院', '广东省', '广州市', '公办', 'http://www.gdcp.cn'),
    ('广东水利电力职业学院', '广东省', '广州市', '公办', 'http://www.gdsdxy.cn'),
    ('广州民航职业技术学院', '广东省', '广州市', '公办', 'http://www.caac.net'),
    ('广州番禺职业技术学院', '广东省', '广州市', '公办', 'http://www.gzpyp.edu.cn'),
    ('广东松山职业技术学院', '广东省', '韶关市', '公办', 'http://www.gdsspt.edu.cn'),
    ('广东农工商职业学院', '广东省', '广州市', '公办', 'http://www.gdaib.edu.cn'),
    ('佛山职业技术学院', '广东省', '佛山市', '公办', 'http://www.foshan.edu.cn'),
    ('广东科学技术职业学院', '广东省', '广州市', '公办', 'http://www.gdit.edu.cn'),
    ('广东食品药品职业学院', '广东省', '广州市', '公办', 'http://www.gdyzy.edu.cn'),
    ('广东行政职业学院', '广东省', '广州市', '公办', 'http://www.gdgyxy.cn'),
    ('广东体育职业技术学院', '广东省', '广州市', '公办', 'http://www.gdti.cn'),
    ('广东职业技术学院', '广东省', '佛山市', '公办', 'http://www.gdti.edu.cn'),
    ('广东建设职业技术学院', '广东省', '广州市', '公办', 'http://www.gdcvi.cn'),
    ('广东女子职业技术学院', '广东省', '广州市', '公办', 'http://www.gdfs.edu.cn'),
    ('广东机电职业技术学院', '广东省', '广州市', '公办', 'http://www.gdmec.cn'),
    ('汕尾职业技术学院', '广东省', '汕尾市', '公办', 'http://www.swvtc.cn'),
    ('罗定职业技术学院', '广东省', '云浮市', '公办', 'http://www.ldpoly.cn'),
    ('阳江职业技术学院', '广东省', '阳江市', '公办', 'http://www.yjpt.cn'),
    ('河源职业技术学院', '广东省', '河源市', '公办', 'http://www.hypt.cn'),
    ('广东邮电职业技术学院', '广东省', '广州市', '公办', 'http://www.gupt.cn'),
    ('汕头职业技术学院', '广东省', '汕头市', '公办', 'http://www.stpt.edu.cn'),
    ('揭阳职业技术学院', '广东省', '揭阳市', '公办', 'http://www.gdjy.cn'),
    ('深圳信息职业技术学院', '广东省', '深圳市', '公办', 'http://www.szpt.edu.cn'),
    ('清远职业技术学院', '广东省', '清远市', '公办', 'http://www.qypt.com.cn'),
    ('广东工贸职业技术学院', '广东省', '广州市', '公办', 'http://www.gdgm.cn'),
    ('广东司法警官职业学院', '广东省', '广州市', '公办', 'http://www.gdsfjy.cn'),
    ('广东省外语艺术职业学院', '广东省', '广州市', '公办', 'http://www.gtfy.net'),
    ('广东文艺职业学院', '广东省', '广州市', '公办', 'http://www.gdwy.cn'),
    ('广州体育职业技术学院', '广东省', '广州市', '公办', 'http://www.gztc.edu.cn'),
    ('广州工程技术职业学院', '广东省', '广州市', '公办', 'http://www.gzvtc.cn'),
    ('中山火炬职业技术学院', '广东省', '中山市', '公办', 'http://www.zsp.edu.cn'),
    ('江门职业技术学院', '广东省', '江门市', '公办', 'http://www.jmpt.cn'),
    ('茂名职业技术学院', '广东省', '茂名市', '公办', 'http://www.mmvtc.cn'),
    ('珠海城市职业技术学院', '广东省', '珠海市', '公办', 'http://www.zhcpt.edu.cn'),
    ('广东理工职业学院', '广东省', '广州市', '公办', 'http://www.gdpi.edu.cn'),
    ('广州城市职业学院', '广东省', '广州市', '公办', 'http://www.gzcp.cn'),
    ('广东工程职业技术学院', '广东省', '广州市', '公办', 'http://www.gdpx.edu.cn'),
    ('广州铁路职业技术学院', '广东省', '广州市', '公办', 'http://www.gtxy.cn'),
    ('广东科贸职业学院', '广东省', '广州市', '公办', 'http://www.gdkm.cn'),
    ('广州科技贸易职业学院', '广东省', '广州市', '公办', 'http://www.gzkm.edu.cn'),
    ('中山职业技术学院', '广东省', '中山市', '公办', 'http://www.zspt.cn'),
    ('东莞职业技术学院', '广东省', '东莞市', '公办', 'http://www.dgpt.edu.cn'),
    ('广东环境保护工程职业学院', '广东省', '佛山市', '公办', 'http://www.gdpepe.cn'),
    ('广东青年职业学院', '广东省', '广州市', '公办', 'http://www.gdyouth.cn'),
    ('广东生态工程职业学院', '广东省', '广州市', '公办', 'http://www.gdsty.cn'),
    ('惠州城市职业学院', '广东省', '惠州市', '公办', 'http://www.hzcitycollege.cn'),
    ('广州卫生职业技术学院', '广东省', '广州市', '公办', 'http://www.gzws.edu.cn'),
    ('惠州工程职业学院', '广东省', '惠州市', '公办', 'http://www.hzegc.cn'),
    ('广州幼儿师范高等专科学校', '广东省', '广州市', '公办', 'http://www.gz0-12.cn'),
    ('深圳城市职业学院', '广东省', '深圳市', '公办', 'http://www.szc.edu.cn'),

    # Shandong (90 schools)
    ('山东医学高等专科学校', '山东省', '临沂市', '公办', 'http://www.sdmc.edu.cn'),
    ('菏泽医学专科学校', '山东省', '菏泽市', '公办', 'http://www.hzmc.edu.cn'),
    ('山东商业职业技术学院', '山东省', '济南市', '公办', 'http://www.sdsw.edu.cn'),
    ('山东电力高等专科学校', '山东省', '济南市', '公办', 'http://www.sepc.edu.cn'),
    ('日照职业技术学院', '山东省', '日照市', '公办', 'http://www.rzpt.edu.cn'),
    ('青岛职业技术学院', '山东省', '青岛市', '公办', 'http://www.qtc.edu.cn'),
    ('威海职业学院', '山东省', '威海市', '公办', 'http://www.whvc.edu.cn'),
    ('山东职业学院', '山东省', '济南市', '公办', 'http://www.sdp.edu.cn'),
    ('山东劳动职业技术学院', '山东省', '济南市', '公办', 'http://www.sdlvtc.cn'),
    ('莱芜职业技术学院', '山东省', '济南市', '公办', 'http://www.lwedu.cn'),
    ('济宁职业技术学院', '山东省', '济宁市', '公办', 'http://www.jnjsxy.cn'),
    ('潍坊职业学院', '山东省', '潍坊市', '公办', 'http://www.sdwfvc.edu.cn'),
    ('烟台职业学院', '山东省', '烟台市', '公办', 'http://www.ytvc.edu.cn'),
    ('东营职业学院', '山东省', '东营市', '公办', 'http://www.dyxy.edu.cn'),
    ('聊城职业技术学院', '山东省', '聊城市', '公办', 'http://www.lctvu.com'),
    ('滨州职业学院', '山东省', '滨州市', '公办', 'http://www.bzpt.cn'),
    ('山东科技职业学院', '山东省', '潍坊市', '公办', 'http://www.sdkjxy.com.cn'),
    ('山东服装职业学院', '山东省', '泰安市', '公办', 'http://www.sdfzxy.com'),
    ('山东水利职业学院', '山东省', '日照市', '公办', 'http://www.sdwtr.cn'),
    ('山东畜牧兽医职业学院', '山东省', '潍坊市', '公办', 'http://www.sdxm.edu.cn'),
    ('山东交通职业学院', '山东省', '潍坊市', '公办', 'http://www.sdjtzyxy.com'),
    ('淄博职业学院', '山东省', '淄博市', '公办', 'http://www.zbvc.cn'),
    ('山东外贸职业学院', '山东省', '青岛市', '公办', 'http://www.sdwm.cn'),
    ('青岛酒店管理职业学院', '山东省', '青岛市', '公办', 'http://www.qdhm.edu.cn'),
    ('山东信息职业技术学院', '山东省', '潍坊市', '公办', 'http://www.sdit.com.cn'),
    ('青岛港湾职业技术学院', '山东省', '青岛市', '公办', 'http://www.qdgw.edu.cn'),
    ('山东经贸职业学院', '山东省', '潍坊市', '公办', 'http://www.sdeta.cn'),
    ('山东工业职业学院', '山东省', '淄博市', '公办', 'http://www.sdhy.edu.cn'),
    ('山东化工职业学院', '山东省', '淄博市', '公办', 'http://www.sdhgzy.com.cn'),
    ('济南职业学院', '山东省', '济南市', '公办', 'http://www.jnvc.cn'),
    ('烟台工程职业技术学院', '山东省', '烟台市', '公办', 'http://www.ytetc.edu.cn'),
    ('德州职业技术学院', '山东省', '德州市', '公办', 'http://www.dzvc.edu.cn'),
    ('枣庄科技职业学院', '山东省', '枣庄市', '公办', 'http://www.zzkjxy.com.cn'),
    ('淄博师范高等专科学校', '山东省', '淄博市', '公办', 'http://www.zbnc.edu.cn'),
    ('山东中医药高等专科学校', '山东省', '烟台市', '公办', 'http://www.stcmc.edu.cn'),
    ('济南工程职业技术学院', '山东省', '济南市', '公办', 'http://www.jngcxy.edu.cn'),
    ('山东电子职业技术学院', '山东省', '济南市', '公办', 'http://www.sdcie.cn'),
    ('山东旅游职业学院', '山东省', '济南市', '公办', 'http://www.sdts.com.cn'),
    ('泰山职业技术学院', '山东省', '泰安市', '公办', 'http://www.mzyedu.com'),
    ('山东药品食品职业学院', '山东省', '威海市', '公办', 'http://www.sdcf.edu.cn'),
    ('山东商务职业学院', '山东省', '烟台市', '公办', 'http://www.sdbi.edu.cn'),
    ('山东轻工职业学院', '山东省', '淄博市', '公办', 'http://www.sdsqx.cn'),
    ('山东城市建设职业学院', '山东省', '济南市', '公办', 'http://www.sdjc.edu.cn'),
    ('烟台汽车工程职业学院', '山东省', '烟台市', '公办', 'http://www.ytqc.com.cn'),
    ('山东司法警官职业学院', '山东省', '济南市', '公办', 'http://www.sdsfjy.cn'),
    ('菏泽家政职业学院', '山东省', '菏泽市', '公办', 'http://www.hzjzxy.com'),
    ('山东传媒职业学院', '山东省', '济南市', '公办', 'http://www.sdcmc.net'),
    ('临沂职业学院', '山东省', '临沂市', '公办', 'http://www.lyzy.edu.cn'),
    ('枣庄职业学院', '山东省', '枣庄市', '公办', 'http://www.zzvc.cn'),
    ('山东理工职业学院', '山东省', '济宁市', '公办', 'http://www.sdlgzy.com'),
    ('青岛远洋船员职业学院', '山东省', '青岛市', '公办', 'http://www.cosco-shipping.com/education'),
    ('济南幼儿师范高等专科学校', '山东省', '济南市', '公办', 'http://www.jnygzc.cn'),
    ('济南护理职业学院', '山东省', '济南市', '公办', 'http://www.jnhlxy.com'),
    ('泰山护理职业学院', '山东省', '泰安市', '公办', 'http://www.tshlxy.com'),
    ('潍坊护理职业学院', '山东省', '潍坊市', '公办', 'http://www.wfhlxy.com'),
    ('潍坊工程职业学院', '山东省', '潍坊市', '公办', 'http://www.wfec.cn'),
    ('菏泽职业学院', '山东省', '菏泽市', '公办', 'http://www.hzzyxy.com'),
    ('威海海洋职业学院', '山东省', '威海市', '公办', 'http://www.whovc.com'),
    ('山东特殊教育职业学院', '山东省', '济南市', '公办', 'http://www.sdse.cn'),
    ('青岛工程职业学院', '山东省', '青岛市', '公办', 'http://www.qdgc.cn'),
    ('青岛幼儿师范高等专科学校', '山东省', '青岛市', '公办', 'http://www.qdys.cn'),
    ('烟台幼儿师范高等专科学校', '山东省', '烟台市', '公办', 'http://www.ytste.cn'),
    ('烟台文化旅游职业学院', '山东省', '烟台市', '公办', 'http://www.ytwlyxy.com'),
    ('临沂科技职业学院', '山东省', '临沂市', '公办', 'http://www.lykjxy.net'),
    ('山东城市服务职业学院', '山东省', '烟台市', '公办', 'http://www.sdcfxy.com'),
    ('烟台卫生健康职业学院', '山东省', '烟台市', '公办', 'http://www.ytwjky.com'),

    # Zhejiang (sample)
    ('金华职业技术学院', '浙江省', '金华市', '公办', 'http://www.jhc.cn'),
    ('宁波职业技术学院', '浙江省', '宁波市', '公办', 'http://www.nbt.edu.cn'),
    ('温州职业技术学院', '浙江省', '温州市', '公办', 'http://www.wzvtc.cn'),
    ('浙江机电职业技术学院', '浙江省', '杭州市', '公办', 'http://www.zime.edu.cn'),
    ('浙江金融职业学院', '浙江省', '杭州市', '公办', 'http://www.zjfcr.com'),
    ('浙江警官职业学院', '浙江省', '杭州市', '公办', 'http://www.zjjy.com.cn'),
    ('浙江旅游职业学院', '浙江省', '杭州市', '公办', 'http://www.tczj.net'),
    ('浙江经济职业技术学院', '浙江省', '杭州市', '公办', 'http://www.zjetc.com'),
    ('浙江工贸职业技术学院', '浙江省', '温州市', '公办', 'http://www.zjitc.net.cn'),
    ('浙江机电职业技术学院', '浙江省', '杭州市', '公办', 'http://www.zime.edu.cn'),

    # Sichuan (sample)
    ('成都航空职业技术学院', '四川省', '成都市', '公办', 'http://www.cavtc.cn'),
    ('四川交通职业技术学院', '四川省', '成都市', '公办', 'http://www.svtcc.edu.cn'),
    ('四川建筑职业技术学院', '四川省', '德阳市', '公办', 'http://www.scatc.edu.cn'),
    ('四川工程职业技术学院', '四川省', '德阳市', '公办', 'http://www.sctc.scdpf.cn'),
    ('四川电力职业技术学院', '四川省', '成都市', '公办', 'http://www.scdy.edu.cn'),
    ('四川幼儿师范高等专科学校', '四川省', '绵阳市', '公办', 'http://www.scyesf.com'),
    ('四川中医药高等专科学校', '四川省', '绵阳市', '公办', 'http://www.sctcmc.edu.cn'),
    ('成都纺织高等专科学校', '四川省', '成都市', '公办', 'http://www.cdtc.edu.cn'),
    ('成都工业职业技术学院', '四川省', '成都市', '公办', 'http://www.cdivtp.com'),
    ('四川信息职业技术学院', '四川省', '广元市', '公办', 'http://www.scitc.com.cn'),

    # Hunan (sample)
    ('长沙民政职业技术学院', '湖南省', '长沙市', '公办', 'http://www.csmzxy.com.cn'),
    ('湖南铁道职业技术学院', '湖南省', '株洲市', '公办', 'http://www.nhte.edu.cn'),
    ('湖南工业职业技术学院', '湖南省', '长沙市', '公办', 'http://www.hnpi.edu.cn'),
    ('湖南交通职业技术学院', '湖南省', '长沙市', '公办', 'http://www.hnjy.gov.cn'),
    ('湖南生物机电职业技术学院', '湖南省', '长沙市', '公办', 'http://www.hnbemc.com'),
    ('湖南工艺美术职业学院', '湖南省', '益阳市', '公办', 'http://www.hnmeida.com.cn'),
    ('湖南汽车工程职业学院', '湖南省', '株洲市', '公办', 'http://www.qcxy.cn'),
    ('湖南国防工业职业技术学院', '湖南省', '湘潭市', '公办', 'http://www.hngfxy.com'),
    ('长沙航空职业技术学院', '湖南省', '长沙市', '公办', 'http://www.cavtc.cn'),
    ('湖南化工职业技术学院', '湖南省', '株洲市', '公办', 'http://www.hnhgxy.com'),

    # Anhui (sample)
    ('芜湖职业技术学院', '安徽省', '芜湖市', '公办', 'http://www.whpt.edu.cn'),
    ('安徽机电职业技术学院', '安徽省', '芜湖市', '公办', 'http://www.ahcmee.cn'),
    ('安徽水利水电职业技术学院', '安徽省', '合肥市', '公办', 'http://www.ahsdxy.ah.edu.cn'),
    ('安徽电气工程职业技术学院', '安徽省', '合肥市', '公办', 'http://www.aeec.edu.cn'),
    ('安徽商贸职业技术学院', '安徽省', '芜湖市', '公办', 'http://www.abc.edu.cn'),
    ('安徽交通职业技术学院', '安徽省', '合肥市', '公办', 'http://www.ahcti.com'),
    ('安徽工业职业技术学院', '安徽省', '铜陵市', '公办', 'http://www.ahgypc.cn'),
    ('安徽财贸职业学院', '安徽省', '合肥市', '公办', 'http://www.afc.edu.cn'),
    ('安徽国际商务职业学院', '安徽省', '合肥市', '公办', 'http://www.aiib.edu.cn'),
    ('安徽体育运动职业技术学院', '安徽省', '合肥市', '公办', 'http://www.ahtysport.cn'),

    # Beijing (sample)
    ('北京电子科技职业学院', '北京市', '北京市', '公办', 'http://www.bjdz.edu.cn'),
    ('北京信息职业技术学院', '北京市', '北京市', '公办', 'http://www.bitc.edu.cn'),
    ('北京工业职业技术学院', '北京市', '北京市', '公办', 'http://www.bgy.org.cn'),
    ('北京农业职业学院', '北京市', '北京市', '公办', 'http://www.bvca.edu.cn'),
    ('北京财贸职业学院', '北京市', '北京市', '公办', 'http://www.bjf.edu.cn'),
    ('北京戏曲艺术职业学院', '北京市', '北京市', '公办', 'http://www.bjxx.com.cn'),
    ('北京劳动社会保障职业学院', '北京市', '北京市', '公办', 'http://www.clss.cn'),
    ('北京交通职业技术学院', '北京市', '北京市', '公办', 'http://www.bjcp.edu.cn'),
    ('北京青年政治学院', '北京市', '北京市', '公办', 'http://www.bjypc.edu.cn'),
    ('北京体育职业学院', '北京市', '北京市', '公办', 'http://www.bjsports.edu.cn'),

    # Tianjin (sample)
    ('天津市职业大学', '天津市', '天津市', '公办', 'http://www.tjtc.edu.cn'),
    ('天津电子信息职业技术学院', '天津市', '天津市', '公办', 'http://www.tjdz.edu.cn'),
    ('天津机电职业技术学院', '天津市', '天津市', '公办', 'http://www.tjjd.edu.cn'),
    ('天津轻工职业技术学院', '天津市', '天津市', '公办', 'http://www.tjivt.edu.cn'),
    ('天津现代职业技术学院', '天津市', '天津市', '公办', 'http://www.xdzy.edu.cn'),
    ('天津交通职业学院', '天津市', '天津市', '公办', 'http://www.jtxy.edu.cn'),
    ('天津生物工程职业技术学院', '天津市', '天津市', '公办', 'http://www.tjbio.cn'),
    ('天津医学高等专科学校', '天津市', '天津市', '公办', 'http://www.tjyys.edu.cn'),
    ('天津石油职业技术学院', '天津市', '天津市', '公办', 'http://www.tjsy.edu.cn'),
    ('天津工艺美术职业学院', '天津市', '天津市', '公办', 'http://www.gyms.edu.cn'),

    # Shanghai (sample)
    ('上海电子信息职业技术学院', '上海市', '上海市', '公办', 'http://www.its.edu.cn'),
    ('上海电机学院', '上海市', '上海市', '公办', 'http://www.sdju.edu.cn'),
    ('上海出版印刷高等专科学校', '上海市', '上海市', '公办', 'http://www.sppc.edu.cn'),
    ('上海旅游高等专科学校', '上海市', '上海市', '公办', 'http://www.sit.edu.cn'),
    ('上海城建职业学院', '上海市', '上海市', '公办', 'http://www.ucac.edu.cn'),
    ('上海交通职业技术学院', '上海市', '上海市', '公办', 'http://www.scp.edu.cn'),
    ('上海工艺美术职业学院', '上海市', '上海市', '公办', 'http://www.shgmkj.com'),
    ('上海电影艺术职业学院', '上海市', '上海市', '民办', 'http://www.shfilmart.com'),
    ('上海思博职业技术学院', '上海市', '上海市', '民办', 'http://www.shsipo.com'),
    ('上海东海职业技术学院', '上海市', '上海市', '民办', 'http://www.esu.edu.cn'),
]

# Create DataFrame
df = pd.DataFrame(data, columns=['学校名称', '省份', '城市', '办学性质', '官方网站'])

# Create Excel with formatting
wb = Workbook()
ws = wb.active
ws.title = '高职院校名单'

# Headers
headers = ['序号', '学校名称', '省份', '城市', '办学性质', '官方网站']
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_font = Font(bold=True, color='FFFFFF')

for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')

# Add data
for idx, row_data in enumerate(data, 2):
    ws.cell(row=idx, column=1, value=idx-1)
    for col, value in enumerate(row_data, 2):
        ws.cell(row=idx, column=col, value=value)

# Adjust column widths
ws.column_dimensions['A'].width = 8
ws.column_dimensions['B'].width = 30
ws.column_dimensions['C'].width = 12
ws.column_dimensions['D'].width = 12
ws.column_dimensions['E'].width = 12
ws.column_dimensions['F'].width = 35

# Add border to all cells
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
for row in ws.iter_rows(min_row=1, max_row=len(data)+1, min_col=1, max_col=6):
    for cell in row:
        cell.border = thin_border

# Save
filename = '中国高职专科院校名单_含网站.xlsx'
wb.save(filename)
print(f'Saved {len(data)} schools to {filename}')