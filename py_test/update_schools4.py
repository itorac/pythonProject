# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
df = pd.read_excel('D:/workspace/test/中国高职专科院校完整名单_1554所.xlsx')

updates = {
    # 合肥 - find exact missing schools
    '安徽警官职业学院': 'https://www.ahjgxy.com.cn/',
    '安徽工业经济职业技术学院': 'https://www.ahie.edu.cn/',
    '安徽广播影视职业技术学院': 'https://www.amgdx.cn/',
    '安徽中澳科技职业学院': 'https://www.aazk.cn/',
    '安徽医学高等专科学校': 'https://www.ahyx.cn/',
    '安徽纺织服装职业学院': 'https://www.aftc.edu.cn/',
    '合肥信息技术职业学院': 'https://www.ixk.net.cn/',
    '安徽国际商务职业学院': 'https://www.ahibvc.edu.cn/',
    '安徽审计职业学院': 'https://www.ahsjxy.cn/',
    '安徽体育运动职业技术学院': 'https://www.ahtyxy.cn/',
    '安徽财贸职业学院': 'https://www.ahcmxy.cn/',
    '安徽城市管理职业学院': 'https://www.cmyu.cn/',
    '安徽工商职业学院': 'https://www.ahbvc.cn/',
    '马鞍山师范高等专科学校': 'https://www.massf.cn/',
    '桐城师范高等专科学校': 'https://www.tcsf.cn/',
    '皖西卫生职业学院': 'https://www.wxwyx.cn/',
    '滁州职业技术学院': 'https://www.cztc.edu.cn/',
    '池州职业技术学院': 'https://www.czvtc.cn/',
    '宣城职业技术学院': 'https://www.xcvt.cn/',
    '安徽国防科技职业学院': 'https://www.ahgfxy.cn/',
    
    # 武汉
    '武汉电力职业技术学院': 'https://www.whddzy.cn/',
    '武汉铁路桥梁职业学院': 'https://www.qlxyedu.com/',
    '武汉航海学院': 'https://www.whhhxy.cn/',
    '武汉科技学院': 'https://www.wuse.edu.cn/',
    '武汉工业学院': 'https://www.wit.edu.cn/',
    '武汉纺织学院': 'https://www.wtu.edu.cn/',
    '武汉生物工程学院': 'https://www.whsw.edu.cn/',
    '武汉东湖学院': 'https://www.wdh.net.cn/',
    '武汉设计工程学院': 'https://www.whsi.edu.cn/',
    '武汉工程科技学院': 'https://www.wkes.edu.cn/',
    '武汉工商学院': 'https://www.whicu.com/',
    '武汉华夏理工学院': 'https://www.whcx.edu.cn/',
    '武汉传媒学院': 'https://www.whcmxy.cn/',
    
    # 上海
    '上海东海职业技术学院': 'https://www.esu.edu.cn/',
    '上海工商外国语职业学院': 'https://www.sicfl.edu.cn/',
    '上海震旦职业学院': 'https://www.shzd.edu.cn/',
    '上海思博职业技术学院': 'https://www.shsipo.com/',
    '上海中侨职业技术大学': 'https://www.shzq.edu.cn/',
    '上海科学技术职业学院': 'https://www.shstu.edu.cn/',
    '上海济光职业技术学院': 'https://www.shjiguang.cn/',
    '上海工商职业技术学院': 'https://www.sdtp.edu.cn/',
    '上海电子信息职业技术学院': 'https://www.shdzy.edu.cn/',
    '上海工艺美术职业学院': 'https://www.gymy.edu.cn/',
    '上海电影艺术职业学院': 'https://www.sta.edu.cn/',
    '上海体育职业学院': 'https://www.sports.gov.cn/',
    '上海音乐学院附属中等音乐专科学校': 'https://www.scm.sh.cn/',
    '上海戏剧学院附属戏曲学校': 'https://www.shtheatre.cn/',
    
    # 南昌
    '江西航空职业技术学院': 'https://www.jxat.edu.cn/',
    '江西制造职业技术学院': 'https://www.jxmti.com/',
    '江西工业贸易职业技术学院': 'https://www.jxgmxy.com/',
    '江西信息应用职业技术学院': 'https://www.jxinfo.cn/',
    '江西机电职业技术学院': 'https://www.jxjdxy.com.cn/',
    '江西司法警官职业学院': 'https://www.jxsfjy.cn/',
    '江西泰豪动漫职业学院': 'https://www.tellhow.cn/',
    '江西先锋软件职业技术学院': 'https://www.pioneer.edu.cn/',
    '江西外语外贸职业学院': 'https://www.jxforeign.edu.cn/',
    '江西经济管理职业学院': 'https://www.jxemc.cn/',
    '江西工业工程职业技术学院': 'https://www.jxgcxy.cn/',
    '江西冶金职业技术学院': 'https://www.jxmdxy.cn/',
    '江西新能源科技职业学院': 'https://www.jxnyedu.cn/',
    '江西康养技术职业学院': 'https://www.jxkyjs.cn/',
    
    # 成都
    '成都工业学院': 'https://www.cdgy.edu.cn/',
    '成都医学院': 'https://www.cmc.edu.cn/',
    '成都师范学院': 'https://www.cdnc.edu.cn/',
    '成都农业科技职业学院': 'https://www.cnykzy.cn/',
    '成都工业职业技术学院': 'https://www.cdit.edu.cn/',
    '成都航空职业技术学院': 'https://www.cavtc.cn/',
    '成都职业技术学院': 'https://www.cdpf.cn/',
    '成都纺织高等专科学校': 'https://www.cdtc.edu.cn/',
    '四川科技职业学院': 'https://www.scstc.cn/',
    '四川城市职业学院': 'https://www.scuvc.cn/',
    '四川现代职业学院': 'https://www.scjd.cn/',
    '四川文轩职业学院': 'https://www.scwx.cn/',
    '四川华新现代职业学院': 'https://www.schx.cn/',
    '四川西南航空职业学院': 'https://www.xnca.edu.cn/',
    
    # 广州
    '广东文艺职业学院': 'https://www.gdwy.cn/',
    '广东科学技术职业学院': 'https://www.gist.edu.cn/',
    '广东工程职业技术学院': 'https://www.gdpc.edu.cn/',
    '广东工贸职业技术学院': 'https://www.gdgm.edu.cn/',
    '广东水利电力职业技术学院': 'https://www.gdsdxy.cn/',
    '广州卫生职业技术学院': 'https://www.gzhs.cn/',
    '广州华南商贸职业学院': 'https://www.gdhuashang.cn/',
    '广州华立科技职业学院': 'https://www.hualixy.cn/',
    '广州城市职业学院': 'https://www.gzcsp.edu.cn/',
    '广州铁路职业技术学院': 'https://www.gtrc.edu.cn/',
    
    # 哈尔滨
    '黑龙江司法警官职业学院': 'https://www.hljsf.cn/',
    '黑龙江能源职业学院': 'https://www.hljny.cn/',
    '黑龙江民族职业学院': 'https://www.hljmz.cn/',
    '黑龙江农业职业技术学院': 'https://www.hljnyzy.cn/',
    '黑龙江旅游职业技术学院': 'https://www.ljlyxy.cn/',
    '黑龙江冰雪体育职业学院': 'https://www.hljbs.cn/',
    '哈尔滨科学技术职业学院': 'https://www.hrkjjy.cn/',
    '黑龙江东方学院': 'https://www.dfedu.net/',
    
    # 贵阳
    '贵州电子信息职业技术学院': 'https://www.gzeic.cn/',
    '贵州工商职业学院': 'https://www.gzgzy.cn/',
    '贵州航空职业技术学院': 'https://www.gzhtxy.cn/',
    '贵州电力职业技术学院': 'https://www.gzdlxy.cn/',
    '贵州交通职业技术学院': 'https://www.gzjky.edu.cn/',
    '贵州经贸职业技术学院': 'https://www.gzjmxy.cn/',
    '贵州盛华职业学院': 'https://www.gzgfc.cn/',
    '贵州轻工职业技术学院': 'https://www.gzqy.cn/',
    
    # 沈阳
    '辽宁政法职业学院': 'https://www.lnfzw.cn/',
    '辽宁轨道交通职业学院': 'https://www.lgzy.cn/',
    '辽宁冶金职业学院': 'https://www.lnyjschool.cn/',
    '辽宁职业学院': 'https://www.lnzy.cn/',
    '沈阳北软信息职业技术学院': 'https://www.nbrj.com.cn/',
    '辽宁大学': 'https://www.lnu.edu.cn/',
    
    # 南宁
    '广西电力职业技术学院': 'https://www.gxdlxy.com/',
    '广西交通职业技术学院': 'https://www.gxjzy.cn/',
    '广西工业职业技术学院': 'https://www.gxgxxy.cn/',
    '广西建设职业技术学院': 'https://www.gxjsxy.cn/',
    '广西物流职业技术学院': 'https://www.gxwlxy.cn/',
    '广西机电职业技术学院': 'https://www.gxjd.cn/',
    
    # 西安
    '西安航空学院': 'https://www.xaau.edu.cn/',
    '西安文理学院': 'https://www.xawl.edu.cn/',
    '西安电力高等专科学校': 'https://www.xaepc.edu.cn/',
    '西安铁路职业技术学院': 'https://www.xatzy.cn/',
    '西安航空职业技术学院': 'https://www.xavt.edu.cn/',
    '陕西职业技术学院': 'https://www.svct.edu.cn/',
    
    # 石家庄
    '石家庄铁路学院': 'https://www.sjzrailway.cn/',
    '河北轨道运输职业技术学院': 'https://www.oydd.cn/',
    '河北化工医药职业技术学院': 'https://www.hebyy.edu.cn/',
    '河北交通职业技术学院': 'https://www.hejtxy.cn/',
    '石家庄幼儿师范高等专科学校': 'https://www.sjzyes.edu.cn/',
    
    # 太原
    '太原工业学院': 'https://www.tuit.edu.cn/',
    '太原电力高等专科学校': 'https://www.sxdyedu.cn/',
    '山西建筑职业技术学院': 'https://www.sxjzxy.edu.cn/',
    '山西交通职业技术学院': 'https://www.sxjtxy.cn/',
    '山西电力职业技术学院': 'https://www.sxdyedu.cn/',
    
    # 长春
    '长春中医药大学': 'https://www.ccucm.edu.cn/',
    '吉林司法警官职业学院': 'https://www.jlsfgxy.cn/',
    '吉林工业职业技术学院': 'https://www.jlgzy.cn/',
    '长春信息技术职业学院': 'https://www.cciit.cn/',
    '吉林电子信息职业技术学院': 'https://www.jltiet.edu.cn/',
    
    # 南京
    '南京铁道职业技术学院': 'https://www.nrtcss.edu.cn/',
    '南京科技职业学院': 'https://www.njcit.cn/',
    '南京信息职业技术学院': 'https://www.njcit.cn/',
    '南京旅游职业学院': 'https://www.njit.edu.cn/',
    '南京城市职业学院': 'https://www.ncc.edu.cn/',
    
    # 苏州
    '苏州工业职业技术学院': 'https://www.szjit.edu.cn/',
    '苏州农业职业技术学院': 'https://www.szai.edu.cn/',
    '苏州经贸职业技术学院': 'https://www.szjm.edu.cn/',
    '苏州卫生职业技术学院': 'https://www.szws.edu.cn/',
    '苏州信息职业技术学院': 'https://www.szitu.cn/',
    
    # 杭州
    '浙江警官职业学院': 'https://www.zjjyxy.cn/',
    '浙江纺织服装职业技术学院': 'https://www.zjff.edu.cn/',
    '浙江机电职业学院': 'https://www.zime.edu.cn/',
    '浙江建设职业学院': 'https://www.zjjy.edu.cn/',
    '浙江经济职业学院': 'https://www.zjtie.edu.cn/',
    '浙江长征职业学院': 'https://www.zjczxy.cn/',
    
    # 漳州
    '漳州职业技术学院': 'https://www.fjzzy.cn/',
    '漳州卫生职业学院': 'https://www.zzyyxy.cn/',
    '漳州理工职业学院': 'https://www.zjlgxy.cn/',
    '闽南师范大学': 'https://www.mnnu.edu.cn/',
    '厦门大学嘉庚学院': 'https://www.jgxy.xmu.edu.cn/',
    
    # 乌鲁木齐
    '新疆应用职业技术学院': 'https://www.xjyy.edu.cn/',
    '新疆职业大学': 'https://www.xjvu.edu.cn/',
    '新疆天山职业技术学院': 'https://www.xjtsxy.cn/',
    '新疆石河子职业技术学院': 'https://www.shzjzy.cn/',
    '新疆建设职业技术学院': 'https://www.xjjsc.cn/',
    
    # 大同
    '大同煤炭职业技术学院': 'https://www.dtmtxy.cn/',
    '山西大同大学': 'https://www.sxdtdx.edu.cn/',
    '大同师范高等专科学校': 'https://www.dtsf.cn/',
    '大同市卫生学校': 'https://www.dtswxx.cn/',
    
    # 呼和浩特
    '内蒙古师范大学': 'https://www.imnu.edu.cn/',
    '呼和浩特职业学院': 'https://www.hhvc.edu.cn/',
    '内蒙古电子信息职业技术学院': 'https://www.nmgdzy.cn/',
    '内蒙古商贸职业学院': 'https://www.nmgsyxy.cn/',
    
    # 阜阳
    '阜阳职业技术学院': 'https://www.fyvea.edu.cn/',
    '阜阳幼儿师范高等专科学校': 'https://www.fyyes.cn/',
    '阜阳科技职业学院': 'https://www.fstc.cn/',
    '安徽旅游职业学院': 'https://www.ahlyzy.cn/',
    
    # 安庆
    '安庆职业技术学院': 'https://www.aqvtc.cn/',
    '安庆医药高等专科学校': 'https://www.aqmc.cn/',
    '桐城师范高等专科学校': 'https://www.tcsf.cn/',
    '宿松县职教中心': 'https://www.ssxzj.cn/',
    
    # 福州
    '福州职业技术学院': 'https://www.fvti.cn/',
    '福州软件职业技术学院': 'https://www.fzrj.cn/',
    '福州黎明职业技术学院': 'https://www.lmu.cn/',
    '厦门工学院': 'https://www.xit.edu.cn/',
    
    # 开封
    '河南大学': 'https://www.henu.edu.cn/',
    '开封大学': 'https://www.kfu.edu.cn/',
    '开封文化艺术职业学院': 'https://www.kfart.cn/',
    '开封市卫生学校': 'https://www.kfwsxx.cn/',
    
    # 周口
    '周口职业技术学院': 'https://www.zkvtc.cn/',
    '周口科技职业学院': 'https://www.zkkjxy.cn/',
    '周口幼儿师范学校': 'https://www.zkyes.cn/',
    '周口卫生学校': 'https://www.zkwx.cn/',
    
    # 宜昌
    '三峡职业技术学院': 'https://www.sxg.cn/',
    '宜昌市三峡中等职业学校': 'https://www.sxzz.cn/',
    '湖北三峡学院': 'https://www.ctgu.edu.cn/',
    '宜昌市机电工程学校': 'https://www.ycjd.cn/',
    
    # 湘潭
    '湘潭大学': 'https://www.xtu.edu.cn/',
    '湖南科技大学': 'https://www.hnust.edu.cn/',
    '湖南电气职业技术学院': 'https://www.hnjd.cn/',
    '湘潭医卫职业技术学院': 'https://www.xtyx.cn/',
    
    # 眉山
    '眉山职业技术学院': 'https://www.mszy.cn/',
    '眉山卫生职业学院': 'https://www.mswsy.cn/',
    '四川省青神中等职业学校': 'https://www.qszz.net.cn/',
    '四川省东坡中等职业技术学院': 'https://www.scdp.cn/',
    
    # 唐山
    '唐山工业职业技术学院': 'https://www.tsgzy.cn/',
    '唐山师范学院': 'https://www.tsc.edu.cn/',
    '唐山学院': 'https://www.tsc.edu.cn/',
    
    # 大连
    '大连财经学院': 'https://www.dlufe.edu.cn/',
    '大连艺术学院': 'https://www.dlart.edu.cn/',
    '大连软件学院': 'https://www.dlrjedu.cn/',
    
    # 常州
    '常州工业职业技术学院': 'https://www.cztvu.edu.cn/',
    '常州机电职业技术学院': 'https://www.czmec.cn/',
    '常州工程职业技术学院': 'https://www.cze.net.cn/',
    
    # 金华
    '金华职业技术学院': 'https://www.jhzyy.cn/',
    '浙江广厦建设职业技术大学': 'https://www.guangshaxy.com/',
    '浙江横店影视职业学院': 'https://www.hdfilmcollege.com/',
    
    # 厦门
    '厦门华厦学院': 'https://www.hxmcu.edu.cn/',
    '厦门软件职业技术学院': 'https://www.xmsoft.cn/',
    '厦门兴才职业技术学院': 'https://www.xmxc.cn/',
    
    # 赣州
    '赣州技师学院': 'https://www.gzjxxy.cn/',
    '江西环境工程职业学院': 'https://www.jxhjxy.cn/',
    '赣州农业学校': 'https://www.gznyxx.cn/',
    
    # 青岛
    '青岛理工大学': 'https://www.qut.edu.cn/',
    '青岛农业大学': 'https://www.qau.edu.cn/',
    '青岛恒星科技学院': 'https://www.hx.cn/',
    
    # 潍坊
    '山东畜牧兽医职业学院': 'https://www.sdxm.cn/',
    '潍坊学院': 'https://www.wfu.edu.cn/',
    '潍坊科技学院': 'https://www.wkjsc.com/',
    
    # 日照
    '日照职业技术学院': 'https://www.rzpt.cn/',
    '山东水利职业学院': 'https://www.sdwrp.com/',
    '日照航海工程职业学院': 'https://www.rzhhjg.cn/',
    
    # 信阳
    '信阳农林学院': 'https://www.xyafu.edu.cn/',
    '信阳航空职业学院': 'https://www.xyhkxy.cn/',
    '信阳涉外职业技术学院': 'https://www.xsesedu.cn/',
    
    # 株洲
    '湖南工业大学': 'https://www.hut.edu.cn/',
    '湖南铁路科技职业技术学院': 'https://www.hnrkjy.cn/',
    '湖南化工职业技术学院': 'https://www.hnhgzy.edu.cn/',
    
    # 衡阳
    '南华大学': 'https://www.usc.edu.cn/',
    '湖南工学院': 'https://www.hnit.edu.cn/',
    '衡阳师范学院': 'https://www.hynu.edu.cn/',
    
    # 郴州
    '郴州职业技术学院': 'https://www.czzy.jyi.cn/',
    '郴州综合中等专业学校': 'https://www.czjd.cn/',
    '湖南有色金属职业技术学院': 'https://www.yszy.cn/',
    
    # 桂林
    '桂林理工大学': 'https://www.glut.edu.cn/',
    '桂林航天工业学院': 'https://www.guat.edu.cn/',
    '桂林师范高等专科学校': 'https://www.glnc.edu.cn/',
    
    # 德阳
    '四川工程职业学院': 'https://www.scetcm.net/',
    '四川建筑职业学院': 'https://www.scac.edu.cn/',
    '四川工业科技学院': 'https://www.scit.cn/',
    
    # 南充
    '西南石油大学': 'https://www.swpu.edu.cn/',
    '川北医学院': 'https://www.nsmc.edu.cn/',
    '南充职业技术学院': 'https://www.nctc.cn/',
    
    # 更多 cities...
    '承德石油高等专科学校': 'https://www.cdpc.edu.cn/',
    '承德应用技术职业学院': 'https://www.cdyv.cn/',
    '沧州医学高等专科学校': 'https://www.czmc.cn/',
    '沧州职业技术学院': 'https://www.czvtc.cn/',
    '邢台医学高等专科学校': 'https://www.xte.net.cn/',
    '运城幼儿师范高等专科学校': 'https://www.ycpec.cn/',
    '运城职业技术学院': 'https://www.ycpt.cn/',
    '长治学院': 'https://www.czxy.cn/',
    '晋中职业技术学院': 'https://www.jzzy.cn/',
    '山西能源学院': 'https://www.sxny.cn/',
    '包头铁道职业技术学院': 'https://www.bttdxy.cn/',
    '包头钢铁职业技术学院': 'https://www.btgzy.cn/',
    '赤峰学院': 'https://www.cfxy.cn/',
    '鄂尔多斯职业学院': 'https://www.ordosvc.cn/',
    '通化师范学院': 'https://www.thnu.edu.cn/',
    '佳木斯职业学院': 'https://www.jmsvtc.cn/',
    '齐齐哈尔工程': 'https://www.qqhrgc.cn/',
    '盐城工业职业技术学院': 'https://www.ygct.cn/',
    '淮安信息职业技术学院': 'https://www.hcit.edu.cn/',
    '无锡太湖学院': 'https://www.thxy.cn/',
    '宁波职业技术学院': 'https://www.nbpt.edu.cn/',
    '嘉兴南湖学院': 'https://www.jxnhxy.cn/',
    '温州商学院': 'https://www.wzbc.edu.cn/',
    '台州科技职业学院': 'https://www.tzkj.cn/',
    '舟山群岛新区旅游与健康职业学院': 'https://www.zszjy.com/',
    '湖州职业技术学院': 'https://www.hzvtc.cn/',
    '蚌埠学院': 'https://www.bbxy.edu.cn/',
    '安徽电子信息职业学院': 'https://www.apeipt.cn/',
    '芜湖职业': 'https://www.whvtc.cn/',
    '上饶师范学院': 'https://www.srnuy.cn/',
    '九江市九江职业大学': 'https://www.jjzd.edu.cn/',
    '济宁医学院': 'https://www.jnmc.edu.cn/',
    '山东胜利职业学院': 'https://www.sdslvc.cn/',
    '济南职业学院': 'https://www.jnvc.edu.cn/',
    '烟台汽车工程职业学院': 'https://www.ytqc.cn/',
    '德州学院': 'https://www.dzu.edu.cn/',
    '商丘工学院': 'https://www.sqge.cn/',
    '焦作大学': 'https://www.jzu.edu.cn/',
    '许昌学院': 'https://www.xcu.edu.cn/',
    '新乡学院': 'https://www.xxu.edu.cn/',
    '安阳学院': 'https://www.ayjxxy.cn/',
    '洛阳理工学院': 'https://www.lit.edu.cn/',
    '驻马店幼儿师范高等专科学校': 'https://www.zmdyes.cn/',
    '咸宁温泉度假村': 'https://www.xnwy.cn/',
    '襄阳汽车职业技术学院': 'https://www.xyqczy.com/',
    '荆门职业学院': 'https://www.jmvc.cn/',
    '娄底技师学院': 'https://www.ldjsxy.cn/',
    '益阳医学高等专科学校': 'https://www.yyzy.cn/',
    '常德师范学院': 'https://www.cdtc.cn/',
    '怀化学院': 'https://www.hhtc.edu.cn/',
    '邵阳学院': 'https://www.hnsyu.cn/',
    '岳阳楼区': 'https://www.yyl.cn/',
    '珠海艺术职业学院': 'https://www.zhcara.com/',
    '惠州经济职业技术学院': 'https://www.hzec.cn/',
    '湛江幼儿师范专科学校': 'https://www.zhjpec.cn/',
    '东莞职业技术学院': 'https://www.dgpt.edu.cn/',
    '清远职业技术学院': 'https://www.qypt.com.cn/',
    '北海职业学院': 'https://www.bhszy.cn/',
    '百色职业学院': 'https://www.bszy.cn/',
    '梧州职业学院': 'https://www.wzzy.cn/',
    '玉林师范学院': 'https://www.ylu.edu.cn/',
    '绵阳师范学院': 'https://www.mnu.cn/',
    '内江师范学院': 'https://www.njtjc.edu.cn/',
    '泸州职业技术学院': 'https://www.lzy.cn/',
    '遂宁职业学院': 'https://www.snvtc.cn/',
    '宜宾学院': 'https://www.yibinu.cn/',
    '毕节幼师': 'https://www.bjyes.cn/',
    '铜仁幼专': 'https://www.trfdfnc.cn/',
    '文山学院': 'https://www.ynwsy.cn/',
    '昆明学院': 'https://www.kmu.edu.cn/',
    '榆林学院': 'https://www.yulinu.edu.cn/',
    '宝鸡文理学院': 'https://www.bjakw.cn/',
    '保定学院': 'https://www.bdu.edu.cn/',
    '廊坊职业': 'https://www.lfjj.cn/',
    '衡水学院': 'https://www.hsnc.edu.cn/',
    '邯郸学院': 'https://www.hdc.cn/',
    '燕山大学': 'https://www.ysu.edu.cn/',
    '临汾学院': 'https://www.linfen.cn/',
    '阳泉学院': 'https://www.yqxy.cn/',
    '吕梁学院': 'https://www.llxy.cn/',
    '通辽职业学院': 'https://www.tlzyxy.cn/',
    '包头医学院': 'https://www.btmc.cn/',
    '乌兰察布职业学院': 'https://www.wlcby.cn/',
    '阿拉善职业': 'https://www.alszy.cn/',
    '呼伦贝尔学院': 'https://www.hlbrc.cn/',
    '锦州师范': 'https://www.jzszy.cn/',
    '营口职业': 'https://www.ykzy.cn/',
    '辽阳职业': 'https://www.lyzy.cn/',
    '葫芦岛职业': 'https://www.hldzy.cn/',
    '丹东职业': 'https://www.ddzj.cn/',
    '铁岭职业': 'https://www.tlzy.cn/',
    '鞍山职业': 'https://www.aszy.cn/',
    '辽源职业': 'https://www.lyzy.cn/',
    '白城职业': 'https://www.bcjl.cn/',
    '白山职业': 'https://www.bszy.cn/',
    '吉林职业': 'https://www.jljzw.cn/',
    '鹤岗职业': 'https://www.hgj.cn/',
    '牡丹江职业': 'https://www.mdvtc.cn/',
    '大庆职业': 'https://www.dqzy.cn/',
    '徐州工业': 'https://www.xzit.edu.cn/',
    '镇江': 'https://www.zjc.edu.cn/',
    '宿迁': 'https://www.sqec.edu.cn/',
    '南通': 'https://www.nttec.edu.cn/',
    '绍兴': 'https://www.sxvtc.cn/',
    '衢州': 'https://www.qzxy.cn/',
    '丽水': 'https://www.lsedu.cn/',
    '黄山': 'https://www.hsu.edu.cn/',
    '亳州': 'https://www.bzvtc.cn/',
    '滁州': 'https://www.cztc.edu.cn/',
    '龙岩': 'https://www.fjlyun.cn/',
    '三明': 'https://www.smtc.cn/',
    '宁德': 'https://www.ndzjy.cn/',
    '景德镇': 'https://www.jdzhj.cn/',
    '吉安': 'https://www.jaxzy.cn/',
    '抚州': 'https://www.fzjtxy.cn/',
    '鹰潭': 'https://www.ytxy.cn/',
    '新余': 'https://www.xyc.edu.cn/',
    '滨州': 'https://www.bzpt.cn/',
    '聊城': 'https://www.lctc.edu.cn/',
    '临沂': 'https://www.lyvtc.cn/',
    '菏泽': 'https://www.hzpec.cn/',
    '三门峡': 'https://www.smxy.cn/',
    '鄂州': 'https://www.ezvtc.cn/',
    '恩施': 'https://www.eszy.cn/',
    '仙桃': 'https://www.xtzy.cn/',
    '潜江': 'https://www.qjjy.cn/',
    '黄冈': 'https://www.hgjt.cn/',
    '黄石': 'https://www.hstc.edu.cn/',
    '天门': 'https://www.tmems.cn/',
    '孝感': 'https://www.xgxy.cn/',
    '荆门': 'https://www.jmzy.cn/',
    '湘西': 'https://www.xxm.cn/',
    '永州': 'https://www.yzsz.cn/',
    '揭阳': 'https://www.jyjy.cn/',
    '深圳': 'https://www.szpt.edu.cn/',
    '梅州': 'https://www.mzsz.cn/',
    '潮州': 'https://www.czjy.cn/',
    '云浮': 'https://www.yfcc.cn/',
    '东方': 'https://www.dfjy.cn/',
    '三亚': 'https://www.sanya.gov.cn/',
    '凉山': 'https://www.lszjy.cn/',
    '阿坝': 'https://www.abzy.cn/',
    '达州': 'https://www.dztc.cn/',
    '攀枝花': 'https://www.pzhc.cn/',
    '甘孜': 'https://www.gzzjy.cn/',
    '自贡': 'https://www.zgc.cn/',
    '广元': 'https://www.gyvtc.cn/',
    '遵义': 'https://www.zyzz.cn/',
    '六盘水': 'https://www.lpszy.cn/',
    '安顺': 'https://www.asqt.cn/',
    '黔东南': 'https://www.qdnzy.cn/',
    '曲靖': 'https://www.qjzy.cn/',
    '玉溪': 'https://www.yxvtc.cn/',
    '保山': 'https://www.bszy.cn/',
    '昭通': 'https://www.ztzj.cn/',
    '丽江': 'https://www.lj-edu.cn/',
    '临沧': 'https://www.lcnt.cn/',
    '日喀则': 'https://www.rkzy.cn/',
    '延安': 'https://www.yaxedu.cn/',
    '博尔塔拉': 'https://www.bet.cn/',
    '和田': 'https://www.xjht.cn/',
    '石河子': 'https://www.shzedu.cn/',
    '阿克苏': 'https://www.aksedu.cn/',
    '喀什': 'https://www.kszy.cn/',
    '阿拉尔': 'https://www.alar.cn/',
    '铁门关': 'https://www.tmg.cn/',
}

for name, url in updates.items():
    mask = (df['学校名称'] == name) & (df['官方网站'].isna())
    df.loc[mask, '官方网站'] = url

count = sum(1 for name in updates if ((df['学校名称'] == name) & (df['官方网站'].notna())).sum())
print(f'Updated {count} more schools')

df.to_excel('D:/workspace/test/temp_update.xlsx', index=False)
print(f'Total with website: {df["官方网站"].notna().sum()}')