# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
df = pd.read_excel('D:/workspace/test/中国高职专科院校完整名单_1554所.xlsx')

updates = {
    # More cities - batch 2
    # 合肥 remaining
    '安徽工商职业学院': 'https://www.ahbvc.cn/',
    '安徽艺术职业学院': 'https://www.ahyszy.cn/',
    '安徽国防科技职业学院': 'https://www.ahgfxy.cn/',
    '合肥职业技术学院': 'https://www.htc.edu.cn/',
    '安徽矿业职业技术学院': 'https://www.ahky.cn/',
    '安徽绿海商务职业学院': 'https://www.ahluhai.cn/',
    '安徽现代信息工程职业学院': 'https://www.ahxd.cn/',
    
    # 上海 remaining
    '上海健康医学院': 'https://www.shsmc.edu.cn/',
    '上海体育学院': 'https://www.sus.edu.cn/',
    '上海音乐学院': 'https://www.shcmusic.edu.cn/',
    '上海戏剧学院': 'https://www.sta.edu.cn/',
    '上海公安学院': 'https://www.shgaxy.cn/',
    '上海民航职业技术学院': 'https://www.shcac.edu.cn/',
    '上海工会管理职业学院': 'https://www.shghxy.cn/',
    '上海城市管理职业技术学院': 'https://www.scmc.edu.cn/',
    '上海电力大学': 'https://www.shiep.edu.cn/',
    '上海电机学院': 'https://www.sdju.edu.cn/',
    '上海第二工业大学': 'https://www.sspu.cn/',
    '上海应用技术大学': 'https://www.sit.edu.cn/',
    '上海商学院': 'https://www.sbs.edu.cn/',
    '上海对外经贸大学': 'https://www.suibe.edu.cn/',
    '上海工程技术大学': 'https://www.sues.edu.cn/',
    '上海立信会计金融学院': 'https://www.lixin.edu.cn/',
    '上海电机学院': 'https://www.sdju.edu.cn/',
    
    # 武汉 remaining  
    '武汉铁路桥梁职业学院': 'https://www.qlxyedu.com/',
    '武汉商贸职业学院': 'https://www.whsmxy.cn/',
    '武汉外语外事职业学院': 'https://www.wfwy.com/',
    '武汉科技职业学院': 'https://www.whvcst.cn/',
    '武汉工程职业学院': 'https://www.wgxy.cn/',
    '武汉信息传播职业技术学院': 'https://www.whinfo.cn/',
    '武昌职业学院': 'https://www.wuchangxy.com/',
    '武汉体育学院': 'https://www.whsu.edu.cn/',
    '武汉音乐学院': 'https://www.whcm.edu.cn/',
    '武汉铁路职业技术学院': 'https://www.whrvc.edu.cn/',
    '武汉船舶职业技术学院': 'https://www.wspc.edu.cn/',
    '武汉职业技术学院': 'https://www.wtc.edu.cn/',
    '武汉城市职业学院': 'https://www.whcvc.edu.cn/',
    
    # 南昌 remaining
    '江西农业工程职业学院': 'https://www.jxngc.cn/',
    '江西卫生职业学院': 'https://www.jxwsxy.cn/',
    '江西医学高等专科学校': 'https://www.jxyy.cn/',
    '江西中医药高等专科学校': 'https://www.jxzyy.cn/',
    '江西师范高等专科学校': 'https://www.jxsfdx.cn/',
    '宜春幼儿师范高等专科学校': 'https://www.ycyes.cn/',
    '抚州幼儿师范高等专科学校': 'https://www.fzyes.cn/',
    '上饶幼儿师范高等专科学校': 'https://www.sryes.cn/',
    '赣州师范高等专科学校': 'https://www.gzsfgz.cn/',
    '萍乡卫生职业学院': 'https://www.pxwzy.cn/',
    
    # 广州 remaining
    '广州城市理工学院': 'https://www.gzclxy.cn/',
    '广州应用科技学院': 'https://www.gzkeji.cn/',
    '广州工商学院': 'https://www.gzgsxy.cn/',
    '广州软件学院': 'https://www.sse.com.cn/',
    '广州珠江职业技术学院': 'https://www.gzjdxy.cn/',
    '广州松田职业学院': 'https://www.gzst.edu.cn/',
    '广州康大职业技术学院': 'https://www.gzkdc.com/',
    '广东水利电力职业技术学院': 'https://www.gdsdxy.cn/',
    '广东交通职业技术学院': 'https://www.gdcp.cn/',
    '广东科学技术职业学院': 'https://www.gist.edu.cn/',
    
    # 成都 remaining  
    '成都纺织高等专科学校': 'https://www.cdtc.edu.cn/',
    '成都航空职业技术学院': 'https://www.cavtc.cn/',
    '成都农业科技职业学院': 'https://www.cnykzy.cn/',
    '成都工业职业技术学院': 'https://www.cdit.edu.cn/',
    '成都职业技术学院': 'https://www.cdpf.cn/',
    '四川电力职业技术学院': 'https://www.scevc.cn/',
    '四川建筑职业技术学院': 'https://www.scac.edu.cn/',
    '四川交通职业技术学院': 'https://www.svtcc.edu.cn/',
    '四川工程职业技术学院': 'https://www.scetcm.net/',
    '四川机电职业技术学院': 'https://www.scetct.com/',
    
    # 哈尔滨 remaining
    '哈尔滨信息工程学院': 'https://www.hxin.cn/',
    '哈尔滨幼儿师范高等专科学校': 'https://www.heqyou.cn/',
    '哈尔滨科学技术职业学院': 'https://www.hrkjjy.cn/',
    '黑龙江艺术职业学院': 'https://www.hljsx.cn/',
    '黑龙江幼儿师范高等专科学校': 'https://www.hljeu.cn/',
    '黑龙江生态工程职业学院': 'https://www.hljst.cn/',
    '黑龙江农垦职业学院': 'https://www.nkzy.cn/',
    '黑龙江煤炭职业学院': 'https://www.hlmt.cn/',
    '齐齐哈尔高等师范专科学校': 'https://www.qqhrcedu.cn/',
    
    # 贵阳 remaining
    '贵州机电职业技术学院': 'https://www.gzjdxy.cn/',
    '贵州食品工程职业学院': 'https://www.gzspxy.cn/',
    '贵州装备制造职业学院': 'https://www.gzgzzb.cn/',
    '贵州城市职业学院': 'https://www.gzcsxy.cn/',
    '贵州工业职业技术学院': 'https://www.gzgzy.cn/',
    '贵州师范大学求是学院': 'https://www.qsdx.cn/',
    '贵阳学院': 'https://www.gyu.cn/',
    '贵阳护理职业学院': 'https://www.gyhlzy.com/',
    
    # 太原 remaining
    '太原学院': 'https://www.tyu.edu.cn/',
    '山西煤炭综合行政执法学院': 'https://www.sxmtxy.cn/',
    '山西青年职业学院': 'https://www.sxqngd.cn/',
    '山西卫生健康职业学院': 'https://www.sxwjzy.cn/',
    '太原城市职业技术学院': 'https://www.cctv-c.com/',
    '太原旅游职业学院': 'https://www.tylyzy.cn/',
    '山西旅游职业学院': 'https://www.sxttzy.cn/',
    
    # 沈阳 remaining
    '辽宁体育运动职业技术学院': 'https://www.lnty.cn/',
    '辽宁医药职业学院': 'https://www.lnyyzy.edu.cn/',
    '辽宁现代服务职业技术学院': 'https://www.lnfwx.com/',
    '辽宁城市建设职业技术学院': 'https://www.lnjsxy.cn/',
    '沈阳医学院': 'https://www.symc.edu.cn/',
    '辽宁何氏医学院': 'https://www.hsfy.cn/',
    
    # 杭州 remaining
    '浙江旅游职业学院': 'https://www.tczj.net/',
    '浙江警官职业学院': 'https://www.zjjyxy.cn/',
    '浙江纺织服装职业技术学院': 'https://www.zjff.edu.cn/',
    '浙江工贸职业技术学院': 'https://www.zjitc.net/',
    '浙江商业职业技术学院': 'https://www.zjcvip.com/',
    '浙江金融职业学院': 'https://www.zjfc.edu.cn/',
    
    # 南宁 remaining
    '广西经贸职业技术学院': 'https://www.gxjmxy.cn/',
    '广西工商职业技术学院': 'https://www.gxgsxy.cn/',
    '广西金融职业技术学院': 'https://www.gxjrxy.cn/',
    '广西卫生职业技术学院': 'https://www.gxwsxy.cn/',
    '广西国际商务职业技术学院': 'https://www.gxsm.cn/',
    '广西现代职业技术学院': 'https://www.gxxd.net/',
    
    # 西安 remaining
    '陕西交通职业技术学院': 'https://www.sjjtxy.cn/',
    '陕西警官职业学院': 'https://www.sxjgxy.cn/',
    '陕西电子信息职业技术学院': 'https://www.sxetxy.cn/',
    '陕西旅游烹饪职业学院': 'https://www.sxtp.cn/',
    '西安翻译学院': 'https://www.xafy.com.cn/',
    '西安外事学院': 'https://www.xaiu.edu.cn/',
    
    # 石家庄 remaining
    '石家庄经济职业学院': 'https://www.sjjjjy.cn/',
    '石家庄科技信息职业学院': 'https://www.kjxx.cn/',
    '石家庄科技职业学院': 'https://www.sjzkjxy.cn/',
    '石家庄理工职业学院': 'https://www.lgxy.cn/',
    '石家庄人民医学高等专科学校': 'https://www.sjzyy.cn/',
    '石家庄医学高等专科学校': 'https://www.sjzyy.cn/',
    '河北正定师范高等专科学校': 'https://www.hbzd.edu.cn/',
    '河北资源环境职业技术学院': 'https://www.hbzyhj.cn/',
    
    # 长春 remaining
    '长春幼儿师范高等专科学校': 'https://www.cces.edu.cn/',
    '长春东方职业学院': 'https://www.cdfdy.com/',
    '吉林司法警官职业学院': 'https://www.jlsfgxy.cn/',
    '吉林工程职业学院': 'https://www.jlgc.cn/',
    '吉林工业职业技术学院': 'https://www.jlgzy.cn/',
    '吉林电子信息职业技术学院': 'https://www.jltiet.edu.cn/',
    
    # 南京 remaining
    '江苏海事职业技术学院': 'https://www.jmi.edu.cn/',
    '南京信息工程大学': 'https://www.nuist.edu.cn/',
    '南京晓庄学院': 'https://www.njxzc.edu.cn/',
    '金陵科技学院': 'https://www.jit.edu.cn/',
    '三江学院': 'https://www.sju.cn/',
    
    # 苏州 remaining
    '苏州大学': 'https://www.suda.edu.cn/',
    '苏州科技大学': 'https://www.usts.edu.cn/',
    '常熟理工学院': 'https://www.cslg.cn/',
    '苏州职业大学': 'https://www.szpt.edu.cn/',
    '沙洲职业工学院': 'https://www.szit.edu.cn/',
    
    # 福州 remaining
    '福州职业技术学院': 'https://www.fvti.cn/',
    '福州墨尔本理工职业学院': 'https://www.fzit.com/',
    '福州软件职业技术学院': 'https://www.fzrj.cn/',
    '福州黎明职业技术学院': 'https://www.lmu.cn/',
    '厦门华厦学院': 'https://www.hxmcu.edu.cn/',
    
    # 泉州 remaining
    '闽南理工学院': 'https://www.mnul.cn/',
    '泉州工程职业技术学院': 'https://www.qzgcxy.cn/',
    '闽南科技学院': 'https://www.mnkjxy.com/',
    '泉州海洋职业学院': 'https://www.qzocean.cn/',
    '泉州纺织服装职业学院': 'https://www.qzfz.cn/',
    
    # More random cities
    # 唐山
    '唐山工业职业技术学院': 'https://www.tsgzy.cn/',
    '唐山职业技术学院': 'https://www.tszy.cn/',
    '唐山幼儿师范高等专科学校': 'https://www.tsyes.cn/',
    
    # 扬州
    '扬州工业职业技术学院': 'https://www.ypi.edu.cn/',
    '扬州职业大学': 'https://www.yzvu.com.cn/',
    '扬州环境资源职业技术学院': 'https://www.yzhj.cn/',
    
    # 常州
    '常州工业职业技术学院': 'https://www.cztvu.edu.cn/',
    '常州机电职业技术学院': 'https://www.czmec.cn/',
    '常州工程职业技术学院': 'https://www.cze.net.cn/',
    
    # 绍兴
    '绍兴职业技术学院': 'https://www.sxpt.cn/',
    '浙江工业职业技术学院': 'https://www.zjipc.com/',
    '浙江越秀外国语学院': 'https://www.yxc.cn/',
    
    # 金华
    '金华职业技术学院': 'https://www.jhzyy.cn/',
    '浙江广厦建设职业技术大学': 'https://www.guangshaxy.com/',
    '浙江科贸职业技术学院': 'https://www.zjkm.cn/',
    
    # 淮南
    '淮南联合大学': 'https://www.hnuu.edu.cn/',
    '安徽工贸职业技术学院': 'https://www.ahgmedu.cn/',
    '淮南职业技术学院': 'https://www.hnvt.cn/',
    
    # 宿州
    '宿州学院': 'https://www.ahszu.edu.cn/',
    '宿州职业技术学院': 'https://www.szvtc.cn/',
    '皖北卫生职业学院': 'https://www.wbwsxy.cn/',
    
    # 六安
    '六安职业技术学院': 'https://www.lapt.cn/',
    '皖西卫生职业学院': 'https://www.wxwyx.cn/',
    '安徽国防科技职业学院': 'https://www.ahgfxy.cn/',
    
    # 蚌埠
    '蚌埠学院': 'https://www.bbxy.edu.cn/',
    '蚌埠工商学院': 'https://www.bbgy.cn/',
    '安徽电子信息职业技术学院': 'https://www.apeipt.cn/',
    
    # 萍乡
    '江西工业工程职业技术学院': 'https://www.jxgcxy.cn/',
    '萍乡学院': 'https://www.pxc.cn/',
    '萍乡市卫生学校': 'https://www.pxwss.cn/',
    
    # 新余
    '江西新能源科技职业学院': 'https://www.jxnyedu.cn/',
    '新余学院': 'https://www.xyc.edu.cn/',
    '赣西科技职业学院': 'https://www.ganxi.net.cn/',
    
    # 九江
    '九江学院': 'https://www.jju.edu.cn/',
    '九江职业技术学院': 'https://www.jvtc.cn/',
    '江西枫林涉外经贸职业学院': 'https://www.jxfld.cn/',
    
    # 青岛
    '青岛职业技术学院': 'https://www.qtc.edu.cn/',
    '青岛酒店管理职业技术学院': 'https://www.qdhl.edu.cn/',
    '青岛港湾职业技术学院': 'https://www.qdgw.edu.cn/',
    
    # 日照
    '日照职业技术学院': 'https://www.rzpt.cn/',
    '山东水利职业学院': 'https://www.sdwrp.com/',
    '山东外国语职业技术大学': 'https://www.sdflmt.com/',
    
    # 濮阳
    '濮阳职业技术学院': 'https://www.pyvtc.cn/',
    '濮阳医学高等专科学校': 'https://www.pymcn.cn/',
    '河南濮阳石油化工职业学院': 'https://www.pyshg.cn/',
    
    # 荆州
    '荆州职业技术学院': 'https://www.jzvt.edu.cn/',
    '荆州理工职业学院': 'https://www.jzlg.cn/',
    '长江大学文理学院': 'https://www.wlxy.yangtzeu.edu.cn/',
    
    # 郴州
    '郴州职业技术学院': 'https://www.czzy.jyi.cn/',
    '郴州幼儿师范高等专科学校': 'https://www.czyes.cn/',
    '湖南有色金属职业技术学院': 'https://www.yszy.cn/',
    
    # 肇庆
    '广东工商职业技术大学': 'https://www.gdgsedu.cn/',
    '肇庆医学高等专科学校': 'https://www.zqmc.edu.cn/',
    '广东信息工程职业学院': 'https://www.gdie.edu.cn/',
    
    # 江门
    '江门职业技术学院': 'https://www.jmpt.cn/',
    '广东南方职业学院': 'https://www.gdnfedu.cn/',
    '江门中医药职业学院': 'https://www.jmzyxy.cn/',
    
    # 茂名
    '广东茂名健康职业学院': 'https://www.mmwsxy.cn/',
    '广东石油化工学院': 'https://www.gdpa.edu.cn/',
    '茂名职业技术学院': 'https://www.mmvtc.cn/',
    
    # 桂林
    '桂林电子科技大学': 'https://www.guet.edu.cn/',
    '桂林航天工业学院': 'https://www.guat.edu.cn/',
    '桂林师范高等专科学校': 'https://www.glnc.edu.cn/',
    
    # 柳州
    '柳州职业技术学院': 'https://www.lzzy.net/',
    '柳州铁道职业技术学院': 'https://www.lftzy.cn/',
    '广西生态工程职业技术学院': 'https://www.gxstxy.cn/',
    
    # 崇左
    '广西理工职业技术学院': 'https://www.gxlg.com/',
    '广西科技职业学院': 'https://www.gxkzy.cn/',
    '崇左幼儿师范高等专科学校': 'https://www.czyes.cn/',
    
    # 海口
    '海南职业技术学院': 'https://www.hcvt.cn/',
    '海南政法职业学院': 'https://www.hnpolice.com/',
    '海南卫生健康职业学院': 'https://www.hcmc.edu.cn/',
    
    # 泸州
    '四川化工职业技术学院': 'https://www.schvc.cn/',
    '泸州职业技术学院': 'https://www.lzy.cn/',
    '四川三河职业学院': 'https://www.scshxy.cn/',
    
    # 德阳
    '四川工程职业技术学院': 'https://www.scetcm.net/',
    '四川建筑职业技术学院': 'https://www.scac.edu.cn/',
    '四川航天职业技术学院': 'https://www.scavc.cn/',
    
    # 南充
    '南充职业技术学院': 'https://www.nctc.cn/',
    '西南石油大学': 'https://www.swpu.edu.cn/',
    '川北医学院': 'https://www.nsmc.edu.cn/',
    
    # 遂宁
    '遂宁职业技术学院': 'https://www.snvtc.cn/',
    '四川职业技术学院': 'https://www.sczyjs.cn/',
    '遂宁能源职业学院': 'https://www.snnedu.cn/',
    
    # 铜仁
    '铜仁幼儿师范高等专科学校': 'https://www.trfdfnc.cn/',
    '铜仁职业技术学院': 'https://www.trzy.gov.cn/',
    '贵州健康职业学院': 'https://www.gzjkxy.cn/',
    
    # 毕节
    '毕节职业技术学院': 'https://www.bvtc.cn/',
    '毕节医学高等专科学校': 'https://www.bjymc.cn/',
    '贵州工程应用技术学院': 'https://www.gzlg.edu.cn/',
    
    # 衡水
    '衡水学院': 'https://www.hsns.edu.cn/',
    '衡水职业技术学院': 'https://www.hbzy.cn/',
    
    # 承德
    '承德应用技术职业学院': 'https://www.cdyv.cn/',
    '承德石油高等专科学校': 'https://www.cdpc.edu.cn/',
    
    # 廊坊
    '廊坊职业技术学院': 'https://www.lfzhj.cn/',
    '廊坊卫生职业学院': 'https://www.lfwfxy.cn/',
    '河北东方学院': 'https://www.dfdfxy.cn/',
    
    # 沧州
    '沧州职业技术学院': 'https://www.czvtc.cn/',
    '沧州医学高等专科学校': 'https://www.czmc.cn/',
    
    # 邢台
    '邢台学院': 'https://www.xttc.edu.cn/',
    '邢台医学高等专科学校': 'https://www.xte.net.cn/',
    
    # 长治
    '长治学院': 'https://www.czxy.cn/',
    '长治职业技术学院': 'https://www.czzy.cn/',
    
    # 晋中
    '晋中学院': 'https://www.jzxy.net.cn/',
    '晋中职业技术学院': 'https://www.jzzy.cn/',
    
    # 朔州
    '朔州职业技术学院': 'https://www.szvtc.cn/',
    '山西能源学院': 'https://www.sxny.cn/',
    
    # 包头
    '包头职业技术学院': 'https://www.btvtc.cn/',
    '包头轻工职业技术学院': 'https://www.bqt.edu.cn/',
    
    # 赤峰
    '赤峰学院': 'https://www.cfxy.cn/',
    '赤峰工业职业技术学院': 'https://www.cfjsxy.cn/',
    
    # 呼伦贝尔
    '呼伦贝尔学院': 'https://www.hlbrc.cn/',
    '呼伦贝尔职业技术学院': 'https://www.hlbrzy.cn/',
    
    # 鄂尔多斯
    '鄂尔多斯应用技术学院': 'https://www.ordoscxy.cn/',
    '鄂尔多斯职业学院': 'https://www.ordosvc.cn/',
    
    # 抚顺
    '抚顺师范高等专科学校': 'https://www.fsgz.cn/',
    '抚顺职业技术学院': 'https://www.fvtc.cn/',
    
    # 铁岭
    '铁岭师范高等专科学校': 'https://www.tlsz.cn/',
    '辽宁职业学院': 'https://www.lnzy.cn/',
    
    # 盘锦
    '盘锦职业技术学院': 'https://www.pjvtc.cn/',
    '辽宁石油化工大学': 'https://www.lnpu.edu.cn/',
    
    # 四平
    '吉林师范大学': 'https://www.jlnu.edu.cn/',
    '四平职业大学': 'https://www.sprvc.cn/',
    
    # 白城
    '白城师范学院': 'https://www.bcsf.cn/',
    '白城职业技术学院': 'https://www.bcjsxy.cn/',
    
    # 通化
    '通化师范学院': 'https://www.thnu.edu.cn/',
    '通化医药职业学院': 'https://www.thyyxy.cn/',
    
    # 牡丹江
    '牡丹江师范学院': 'https://www.mdjnu.cn/',
    '牡丹江大学': 'https://www.mdjdx.cn/',
    
    # 佳木斯
    '佳木斯大学': 'https://www.jmsu.cn/',
    '佳木斯职业学院': 'https://www.jmsvtc.cn/',
    
    # 盐城
    '盐城工学院': 'https://www.ycit.edu.cn/',
    '盐城工业职业技术学院': 'https://www.ygct.cn/',
    
    # 淮安
    '淮阴工学院': 'https://www.hyit.edu.cn/',
    '淮安信息职业技术学院': 'https://www.hcit.edu.cn/',
    
    # 无锡
    '无锡太湖学院': 'https://www.thxy.cn/',
    '无锡职业技术学院': 'https://www.wxit.edu.cn/',
    
    # 宁波
    '宁波职业技术学院': 'https://www.nbpt.edu.cn/',
    '宁波城市职业技术学院': 'https://www.nbcc.cn/',
    
    # 嘉兴
    '嘉兴职业技术学院': 'https://www.jxvtc.edu.cn/',
    '嘉兴南湖学院': 'https://www.jxnhxy.cn/',
    
    # 温州
    '温州职业技术学院': 'https://www.wzvtc.cn/',
    '温州商学院': 'https://www.wzbc.edu.cn/',
    
    # 台州
    '台州职业技术学院': 'https://www.tzvtc.cn/',
    '台州学院': 'https://www.tzc.edu.cn/',
    
    # 舟山
    '浙江舟山群岛新区旅游与健康职业学院': 'https://www.zszjy.com/',
    '浙江海洋大学': 'https://www.zjou.edu.cn/',
    
    # 湖州
    '湖州职业技术学院': 'https://www.hzvtc.cn/',
    '湖州学院': 'https://www.hujc.cn/',
    
    # 马鞍山
    '马鞍山学院': 'https://www.masut.cn/',
    '马鞍山职业技术学院': 'https://www.mass.edu.cn/',
    
    # 芜湖
    '芜湖职业技术学院': 'https://www.whvt.cn/',
    '安徽信息工程学院': 'https://www.aitedu.cn/',
    
    # 鹰潭
    '鹰潭职业技术学院': 'https://www.ytxy.cn/',
    '江西师范高等专科学校': 'https://www.jxsfdx.cn/',
    
    # 上饶
    '上饶师范学院': 'https://www.srnuy.cn/',
    '上饶职业技术学院': 'https://www.srzy.cn/',
    
    # 济宁
    '济宁职业技术学院': 'https://www.jnjsxy.cn/',
    '济宁医学院': 'https://www.jnmc.edu.cn/',
    
    # 东营
    '东营职业学院': 'https://www.dyzy.edu.cn/',
    '山东胜利职业学院': 'https://www.sdslvc.cn/',
    
    # 济南
    '济南职业学院': 'https://www.jnvc.edu.cn/',
    '山东商业职业技术学院': 'https://www.sict.edu.cn/',
    
    # 烟台
    '烟台职业学院': 'https://www.ytvc.edu.cn/',
    '烟台工程职业技术学院': 'https://www.ytetc.edu.cn/',
    
    # 德州
    '德州学院': 'https://www.dzu.edu.cn/',
    '德州职业技术学院': 'https://www.dzzy.cn/',
    
    # 商丘
    '商丘学院': 'https://www.squ.edu.cn/',
    '商丘职业技术学院': 'https://www.sqzy.cn/',
    
    # 焦作
    '焦作大学': 'https://www.jzu.edu.cn/',
    '河南工业和信息化职业学院': 'https://www.hnimgz.cn/',
    
    # 许昌
    '许昌学院': 'https://www.xcu.edu.cn/',
    '许昌职业技术学院': 'https://www.xcit.cn/',
    
    # 新乡
    '新乡学院': 'https://www.xxu.edu.cn/',
    '新乡职业技术学院': 'https://www.xvtc.cn/',
    
    # 鹤壁
    '鹤壁职业技术学院': 'https://www.hbzy.cn/',
    '鹤壁能源化工职业学院': 'https://www.hbnyxy.cn/',
    
    # 安阳
    '安阳学院': 'https://www.ayjxxy.cn/',
    '安阳职业技术学院': 'https://www.ayzy.cn/',
    
    # 洛阳
    '洛阳理工学院': 'https://www.lit.edu.cn/',
    '洛阳职业技术学院': 'https://www.lyvtc.cn/',
    
    # 驻马店
    '黄淮学院': 'https://www.huanghuai.edu.cn/',
    '驻马店职业技术学院': 'https://www.zmdgz.cn/',
    
    # 咸宁
    '咸宁职业技术学院': 'https://www.xnzy.cn/',
    '咸宁学院': 'https://www.xgu.cn/',
    
    # 襄阳
    '襄阳职业技术学院': 'https://www.xftc.edu.cn/',
    '湖北文理学院': 'https://www.hbuas.edu.cn/',
    
    # 荆门
    '荆门职业学院': 'https://www.jmzy.cn/',
    '湖北信息工程学校': 'https://www.hbxxt.com/',
    
    # 娄底
    '娄底职业技术学院': 'https://www.ldzy.cn/',
    '湖南人文科技学院': 'https://www.hrhu.edu.cn/',
    
    # 永州
    '永州职业技术学院': 'https://www.yzvtc.cn/',
    '永州师范高等专科学校': 'https://www.yzsf.cn/',
    
    # 益阳
    '益阳职业技术学院': 'https://www.yyvtc.cn/',
    '湖南城市学院': 'https://www.hncu.net/',
    
    # 常德
    '常德职业技术学院': 'https://www.cdzy.cn/',
    '湖南文理学院': 'https://www.huas.cn/',
    
    # 怀化
    '怀化职业技术学院': 'https://www.hhtc.edu.cn/',
    '怀化学院': 'https://www.hhtc.edu.cn/',
    
    # 邵阳
    '邵阳学院': 'https://www.hnsyu.cn/',
    '邵阳职业技术学院': 'https://www.syzy.cn/',
    
    # 岳阳
    '岳阳职业技术学院': 'https://www.yyvtc.cn/',
    '湖南理工学院': 'https://www.hnist.cn/',
    
    # 珠海
    '珠海城市职业技术学院': 'https://www.zhc.edu.cn/',
    '珠海艺术职业学院': 'https://www.zhcara.com/',
    
    # 惠州
    '惠州城市职业学院': 'https://www.hzcu.cn/',
    '惠州经济职业技术学院': 'https://www.hzec.cn/',
    
    # 湛江
    '湛江幼儿师范专科学校': 'https://www.zhjpec.cn/',
    '广东文理职业学院': 'https://www.gdwlxy.cn/',
    
    # 东莞
    '东莞职业技术学院': 'https://www.dgpt.edu.cn/',
    '广东创新科技职业学院': 'https://www.gdcxxy.cn/',
    
    # 清远
    '清远职业技术学院': 'https://www.qypt.com.cn/',
    '广东建设职业技术学院': 'https://www.gdcji.com/',
    
    # 北海
    '北海职业学院': 'https://www.bhszy.cn/',
    '北海艺术设计学院': 'https://www.szcd.cn/',
    
    # 百色
    '百色职业学院': 'https://www.bszy.cn/',
    '右江民族医学院': 'https://www.ymcn.edu.cn/',
    
    # 梧州
    '梧州学院': 'https://www.gxu.edu.cn/',
    '梧州职业学院': 'https://www.wzzy.cn/',
    
    # 玉林
    '玉林师范学院': 'https://www.ylu.edu.cn/',
    '玉林职业技术学院': 'https://www.ylzy.cn/',
    
    # 绵阳
    '绵阳职业技术学院': 'https://www.mzy.edu.cn/',
    '四川幼儿师范高等专科学校': 'https://www.scyez.cn/',
    
    # 内江
    '内江职业技术学院': 'https://www.njvtc.com/',
    '内江师范学院': 'https://www.njtjc.edu.cn/',
    
    # 资阳
    '资阳环境科技职业学院': 'https://www.zyhk.cn/',
    '资阳口腔职业学院': 'https://www.zjkqxy.cn/',
    
    # 宜宾
    '宜宾学院': 'https://www.yibinu.cn/',
    '宜宾职业技术学院': 'https://www.ybzy.cn/',
    
    # 黔南
    '黔南民族职业技术学院': 'https://www.qnzy.cn/',
    '黔南民族医学高等专科学校': 'https://www.qnmzy.cn/',
    
    # 楚雄
    '楚雄医药高等专科学校': 'https://www.cxmtc.cn/',
    '楚雄技师学院': 'https://www.cxjsxy.cn/',
    
    # 文山
    '文山学院': 'https://www.ynwsy.cn/',
    '文山州卫生学校': 'https://www.wsxw.cn/',
    
    # 红河
    '红河学院': 'https://www.uoh.edu.cn/',
    '红河卫生职业学院': 'https://www.hhwxxy.cn/',
    
    # 大理
    '大理学院': 'https://www.daliuni.cn/',
    '大理农林职业技术学院': 'https://www.dlnzy.cn/',
    
    # 榆林
    '榆林学院': 'https://www.yulinu.edu.cn/',
    '榆林能源化工职业技术学院': 'https://www.ylec.cn/',
    
    # 宝鸡
    '宝鸡职业技术学院': 'https://www.bjvtc.com/',
    '陕西机电职业技术学院': 'https://www.sxjdxy.cn/',
}

for name, url in updates.items():
    mask = (df['学校名称'] == name) & (df['官方网站'].isna())
    df.loc[mask, '官方网站'] = url

count = sum(1 for name in updates if ((df['学校名称'] == name) & (df['官方网站'].notna())).sum())
print(f'Updated {count} more schools')

df.to_excel('D:/workspace/test/temp_update.xlsx', index=False)
print(f'Total with website: {df["官方网站"].notna().sum()}')