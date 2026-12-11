"""
Movie Script & Bible Suite Processor (纯 Python 标准库实现):
  - Pure-stdlib OOXML `.xlsx` reader (with styles/bold, sharedStrings, inlineStr, hidden sheets, dynamic header detection) & multi-sheet writer
  - Built-in 2,000+ character Traditional-to-Simplified Chinese mapping (`t2s`)
  - 6A 大电影排查神话: Mode A (已有中文选段 .docx) & Mode B (电影分行 .xlsx) -> #DDEBF7 标色中英/三语底稿 (+ 可选一键零散改点 + 未匹配报告)
  - 6B 大电影圣经经文提取与《圣经库》匹配: 提取经文块、T2S/去标点/去前缀、句数差异与断句截取 (`库比中文多` / `库比中文少` / `标点或前缀差异` / `未找到`) -> .xlsx + 三列 .docx
  - 9A 排查改编稿神话（行级差异登记）: Gods words 与 Script 跨表按时间码/行号关联提取最新 Target/Adaptation，T2S+英文锚点匹配最新三语总库，逐行比对并输出 `改编稿神话改动登记表.xlsx` & `.docx`
  - 9B 音频稿实质性改点双栏对比: 逐段对比音频稿英文/外文与最新总库，过滤完全一致与纯标点差异，输出 `音频稿实质性改点对比表.xlsx` & `.docx`
"""

from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import difflib
import os
from pathlib import Path
import re
import sys
import threading
import time
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts() -> None:
    candidates: List[Path] = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass = Path(getattr(sys, "_MEIPASS"))
        candidates.append(meipass / "skill_scripts")
        candidates.append(meipass)
    here = Path(__file__).resolve().parent
    candidates.append(here.parent / ".agents" / "skills" / "scattered-revision" / "scripts")
    candidates.append(here / "skill_scripts")
    for p in candidates:
        if p.exists() and str(p) not in sys.path:
            sys.path.insert(0, str(p))


_ensure_skill_scripts()

import docx_xml_utils  # noqa: E402
from library_index import normalize_cn, normalize_cn_loose, split_cn_sentences  # noqa: E402
import pipeline as _pipeline_mod  # noqa: E402
import sermon_checker as _sermon_mod  # noqa: E402
import word_counter as _word_counter_mod  # noqa: E402

W = docx_xml_utils.W
NS = docx_xml_utils.NS
XML_SPACE = docx_xml_utils.XML_SPACE

MOVIE_SHD_HEX = "DDEBF7"
MOVIE_SHD_MARK = f"shd:{MOVIE_SHD_HEX}"

# ---------------------------------------------------------------------------
# 1. Built-in Traditional-to-Simplified Chinese Mapping (~2,016 chars)
# ---------------------------------------------------------------------------

_TRAD_CHARS = (
    "內勻弔戶冊朮氾丟亙伕伋兇吋汙汍汎佇佔佈兌別刪呎吳呂吶囪壯夾妝抆決沖沒災禿見貝車迆並亞來併侖兒兩劻協卹姍妳屆岡彿拋東歿況爭狀玨秈糾羋臥軋長門俠侶係侷兗冑剎剋則勁卻奐姪姦帥彥恆柵枴洶洩為牴祇紂紅紀紉紇約紆耑苧觔計訂訃貞負軍軌郃閂韋頁風飛倣倖倆們倀個倫倉凍剛剝員娛孫宮峽島峴師庫徑恥悅挾捍時晉書氣涇浬浹烏狹狽玆珮畝皰砲祕祐紡紗紋純紐紕級紜納紙紛脅脈芻荊茲衹記訐討訌訕訊託訓訖豈財貢軒軔迺迴釘針釗釙閃陣陝陘隻飢馬鬥偺偽偉偵側務動區參啞問唸啣國堅堊執夠婁婦專將屜屝崢崙崗帶帳張強彫從徠悽悵捲掃掛捫掄掙採捨敗啟敘斬晝晞勗桿棄梔條梟殺毬氫涼淺淵淒淚淪淨牽猙現產畢異眾硃絆絃統紹紼絀細紳組終紲紱缽習脣脫脩莢莖莊莧處術袞覓規訪訝訣訥許設訟訛訢販責貫貨貪貧軛軟這連逕釵釦釣釧釩閉陳陸陰頂頃魚鳥鹵麥傢備傑傖傘凱剴創勞勝勛喪單喲喚喬喫圍堯場報堝壺媧尋嵐幀幃幾廁廂廄復惡悶愜惻惱揀揮換揚揹棗棟棧棲欽殘殼氬湧湊減渦湯測渾渙無猶琺甦畫痙痠發盜睏硯稈稅筆筍絞結絨絕絲絡給絢絳肅腎脹華菴著萊萇虛視註詠評詞証詁詔詛詐詆訴診訶貯貼貳貽賁費賀貴買貶貿貸軻軸軼週進郵鄉鈔鈕鈣鈉鈞鈍鈐鈑閔閏開閑間閒閎隊階陽隄雲韌項順須飪飯飩飲飭馮馭黃亂傭債傳僅傾傷傯僇剷勦勢勣匯嗎嗇嗚嗆園圓塗塊塢塒塋奧媽媼幹廈弒彙徬愛慄慍愾愴愷損搶搖搗搆暉暈暘會業極楊楨楓歲毀溝滅溼溫準滄煙煩煉煬煥爺獅瑯琿當痲痺痳盞睞睪睜祿萬稜稟節筧粵經絹綁綏絛義羨聖腸腳腫腦葷葦葉萵虜號蛻蜆補裝裡裊詫該詳試詩詰誇詼詣誠話誅詭詢詮詬賊資賈賄貲賃賂賅跡較載軾輊農運遊達違過鄒鈷鉗鈸鈽鉀鈾鉛鉋鉤鉑鈴鉉鉍鉅鈹鈿鉚閘隕雋電預頑頓頊頒頌飼飴飽飾馳馱馴鳩僥僕僑僱劃匱厭嘗嘔嘆嘍嘖嗶團圖塵墊塹壽夢奪奩嫗寧實寢對屢嶄嶇幣幗彆徹慇態慣慟慚慘摟摑摻暢榮槓構槍榦槃氳滾漬漢滿滯漸漲漣滬漁滲滌滷熒爾犖獄瑤瑣瑪瘧瘍瘋瘓盡監碩禎禍種稱窪窩箋箏箇箄綻綰綜綽綾綠緊綴網綱綺綢綿綵綸維緒緇綬罰聞臺與蒞蓋蓀蒼蝕製誦誌語誣認誡誤說誥誨誘誑誚貍賓賑賒趙趕跼輔輒輕輓遠遜遙遞鉸銀銅銘銖鉻銓銜銨銑閡閨閩閣閥閤際頗領颯颱餃餅餌餉駁骯鳴鳶鳳麼齊億儀價儂儈儉儅凜劇劉劍劊厲嘮嘩噓噴嘯嘰墳墜墮嫻嬋嫵嬌嬈寬審寫層幟廢廚廟廝廣廠彈慶慮憂慼慫憐憫憚憤憮摯撲撈撐撥撓撫撚撢撳敵數暫暱樣槨樁樞標樓槳樂樅樑歐歎殤毆漿潑潔澆潛潰潤澗潯潟熱犛獎瑩瘡皚皺盤瞇確碼穀窯窮範締練緯緻緘緬緝編緣線緞緩綞緙緲緹罵罷膠膚蓮蔭蔣蔔蔥蔆蝦蝸衛衝複誼諒談諄誕請諸課諉諂調誰論諍誶誹諛豎豬賠賞賦賤賬賭賢賣賜質賡踫踐踡輝輛輟輩輦輪輜輞輥適遷鄰鄭鄧醃鋅銻銷鋪銬鋤鋁銳銼鋒鋇鋰銲閭閱鞏頡頜颳養餓餒餘駝駐駟駛駑駕駒駙髮鬧魷魯鴆鴉麩齒儘儔儐儕冪劑噹噸噥噯墾壇奮嬝學導彊憲憑憊懍憶戰擁擋撻據擄擇撿擔撾曆曉曄曇暸樸樺橫樹橢橋機橈歷澱濃澤濁澠熾燉燐燒燈燙燜燄獨璣甌瘺盧瞞磚磧禦積穎穌窺簑築篤篩縊縑縈縛縣縞縝縉縐膩興艙蕩蕭蕪螞螢褲親覦諦諺諫諱謀諜諧諮諾謁謂諷諭諳諶諼貓賴踴輻輯輸輳辦選遲遼遺鄴錠錶鋸錳錯錢鋼錫錄錚錐錦錕錮錙閻隨險霑靜靦頰頸頻頷頭頹頤館餞餛餡餚駭駢駱鬨鮑鴕鴣鴦鴨鴛龍龜優償儲勵嚀嚇壓壎嬰嬪嬤尷屨嶼嶺嶽嶸幫彌應懇戲擊擠擰擬擱斂斃曖檔檢檜櫛檣殮氈濘濱濟濛濤濫澀濕濰營燦燭燬燴牆獰獲環璦癆療盪瞭矯磯禪簍篠糞糢糝縮績繆縷縲繃縫總縱繅縴縹繈縵縯聲聰聯聳膿膽臉膾臨舉艱薑薔薊虧螻蟈褻褸覬謎謗謙講謊謠謝謄謐賺賽購賻趨轄輾轂轅輿還邁醞醜鍍鎂錨鍵鍊鍥鍋錘鍾鍬鍛鍰鍔闊闋闌闈闆隱隸雖韓顆颶餵騁駿鮮鮫鮪鮭鴻鴿點齋叢嚕嚮壙壘嬸懣擴擲擾攆擺擻擷斷檳櫃檻檸檯歟歸殯瀉瀋濾瀆濺瀏燼燾獷獵甕癘瞼礎禮穡穢竄竅簫簞簣簡糧織繕繞繚繡繒罈翹職聶臍臏舊薩藍薺薦蟯蟬蟲覲觴謨謹謬謫豐贅蹣蹤蹕軀轉轍邇醫醬釐鎔鎊鎖鎢鎳鎮鎬鎰鎘鎗闔闖闐闕離雜雙雛雞霤鞦額顏題顎顓颺餾餿餽騎鬆魎鯊鯉鯽鯀鵑鵝鵠鼕嚥壞壟壢寵龐廬懲懷懶攏曠櫥櫝櫚櫓瀟瀨瀝瀕瀘爍牘犢獸獺璽瓊疇癟癡矇礙禱穫穩簾簽簷繫繭繹繩繪羅繳臘藝藪藥藷蟻蠅襠襖譜識證譚譎譏譙贈贊蹺轔轎辭邊鏡鏑鏟鏃鏈鏜鏝鏢鏍鏘鏤鏗鏨關隴難霧韜韻類願顛颼饅饉騖騙鬍鯨鯧鯖鯛鶉鵡鵲鵪鵬麗勸嚨嚶嚴孃寶懸懺攔攙朧櫬瀾瀰瀲爐獻瓏癢癥礦礪礬礫竇競籌籃糰辮繽繼罌臚艦藹藺蘆蘋蘇蘊蠔襤覺觸議譯譟譫贏贍躉釋鐘鐃鏽闡飄饒饑騫騰騷鰓鰍鹹麵黨齟齣齡儷儸囁囀囂屬懼懾攝攜斕櫻欄櫺殲爛犧瓖瓔癩矓籐纏續蘗蘭蘚蠣蠟襪襬覽譴護譽贓躊躍躋轟辯鐮鐳鐵鐺鐸鐲鐫闢響顧顥饗驅驃驀騾髏鰭鰥鶯鶴鷂齜齦齧儼儻囈囉孿巔巒彎攤權歡灑灘玀疊癮癬籠籟聾聽臟襲襯讀贖贗躑躓轡酈鑄鑑鑒霽韃韁顫驕驍髒鬚鱉鰱鰾鰻鷓鷗鼴齬齪龔囌巖戀攣攪曬瓚竊籤籥纓纖纔蘿蠱變邐邏鑣鑠鑤靨顯饜驚驛驗體鱔鱗鱖鷥黴囑壩攬癱癲羈蠶讓讒讖艷贛釀靂靈靄韆顰驟鬢魘鱟鷹鷺鹼鹽鼇齷齲廳欖灣籬籮蠻觀躡釁鑲鑰顱饞髖黌灤矚讚鑷韉驢驥纜讜躪釅鑽鑾鑼鱷鱸黷豔鑿鸚驪鬱鸛鸞籲説啓録産衆爲麽蹟讃裏昇綫麪菸慾牀藉僞羣峯衞擡擭敎敍朢欵滙竈牕畧眞秊糉糴繮舡蔕虖衖襃覩詘譭讎讕豵贇贜蹌軏迍遆邨醖鉢鉇銕鎪鏵鐕閙阬雧靣鞀韈韤頄頠颭餤饍馛騐騭鬬鬭魕魮鯁鰌鳧鵷鶹鸕麭黿鼂"
)
_SIMP_CHARS = (
    "内匀吊户册术泛丢亘夫汲凶寸污丸泛伫占布兑别删尺吴吕呐囱壮夹妆擦决冲没灾秃见贝车迤并亚来并仑儿两匡协恤姗你届冈佛抛东殁况争状珏籼纠芈卧轧长门侠侣系局兖胄刹克则劲却奂侄奸帅彦恒栅拐汹泄为抵只纣红纪纫纥约纡端苎筋计订讣贞负军轨合闩韦页风飞仿幸俩们伥个伦仓冻刚剥员娱孙宫峡岛岘师库径耻悦挟扞时晋书气泾里浃乌狭狈兹佩亩疱炮秘佑纺纱纹纯纽纰级纭纳纸纷胁脉刍荆兹只记讦讨讧讪讯托训讫岂财贡轩轫乃回钉针钊钋闪阵陕陉只饥马斗咱伪伟侦侧务动区参哑问念衔国坚垩执够娄妇专将屉扉峥仑岗带帐张强雕从徕凄怅卷扫挂扪抡挣采舍败启叙斩昼曦勖杆弃栀条枭杀球氢凉浅渊凄泪沦净牵狰现产毕异众朱绊弦统绍绋绌细绅组终绁绂钵习唇脱修荚茎庄苋处术衮觅规访讶诀讷许设讼讹欣贩责贯货贪贫轭软这连迳钗扣钓钏钒闭陈陆阴顶顷鱼鸟卤麦家备杰伧伞凯剀创劳胜勋丧单哟唤乔吃围尧场报埚壶娲寻岚帧帏几厕厢厩复恶闷惬恻恼拣挥换扬背枣栋栈栖钦残壳氩涌凑减涡汤测浑涣无犹珐苏画痉酸发盗困砚秆税笔笋绞结绒绝丝络给绚绦肃肾胀华庵着莱苌虚视注咏评词证诂诏诅诈诋诉诊诃贮贴贰贻贲费贺贵买贬贸贷轲轴轶周进邮乡钞钮钙钠钧钝钤钣闵闰开闲间闲闳队阶阳堤云韧项顺须饪饭饨饮饬冯驭黄乱佣债传仅倾伤偬戮铲剿势积汇吗啬呜呛园圆涂块坞埘茔奥妈媪干厦弑汇旁爱栗愠忾怆恺损抢摇捣构晖晕阳会业极杨桢枫岁毁沟灭湿温准沧烟烦炼炀焕爷狮琅珲当麻痹麻盏睐睾睁禄万棱禀节笕粤经绢绑绥绦义羡圣肠脚肿脑荤苇叶莴虏号蜕蚬补装里袅诧该详试诗诘夸诙诣诚话诛诡询诠诟贼资贾贿赀赁赂赅迹较载轼轾农运游达违过邹钴钳钹布钾铀铅刨钩铂铃铉铋钜铍钿铆闸陨隽电预顽顿顼颁颂饲饴饱饰驰驮驯鸠侥仆侨雇划匮厌尝呕叹喽啧哔团图尘垫堑寿梦夺奁妪宁实寝对屡崭岖币帼别彻殷态惯恸惭惨搂掴掺畅荣杠构枪干盘氲滚渍汉满滞渐涨涟沪渔渗涤卤荧尔荦狱瑶琐玛疟疡疯痪尽监硕祯祸种称洼窝笺筝个箅绽绾综绰绫绿紧缀网纲绮绸绵彩纶维绪缁绶罚闻台与莅盖荪苍蚀制诵志语诬认诫误说诰诲诱诳诮狸宾赈赊赵赶局辅辄轻挽远逊遥递铰银铜铭铢铬铨衔铵铣阂闺闽阁阀合际颇领飒台饺饼饵饷驳肮鸣鸢凤么齐亿仪价侬侩俭当凛剧刘剑刽厉唠哗嘘喷啸叽坟坠堕娴婵妩娇娆宽审写层帜废厨庙厮广厂弹庆虑忧戚怂怜悯惮愤怃挚扑捞撑拨挠抚捻掸揿敌数暂昵样椁桩枢标楼桨乐枞梁欧叹殇殴浆泼洁浇潜溃润涧浔泻热犁奖莹疮皑皱盘眯确码谷窑穷范缔练纬致缄缅缉编缘线缎缓缍缂缈缇骂罢胶肤莲荫蒋卜葱菱虾蜗卫冲复谊谅谈谆诞请诸课诿谄调谁论诤谇诽谀竖猪赔赏赋贱账赌贤卖赐质赓碰践蜷辉辆辍辈辇轮辎辋辊适迁邻郑邓腌锌锑销铺铐锄铝锐锉锋钡锂焊闾阅巩颉颌刮养饿馁余驼驻驷驶驽驾驹驸发闹鱿鲁鸩鸦麸齿尽俦傧侪幂剂当吨哝嗳垦坛奋袅学导强宪凭惫檩忆战拥挡挞据掳择捡担挝历晓晔昙了朴桦横树椭桥机桡历淀浓泽浊渑炽炖磷烧灯烫焖焰独玑瓯瘘卢瞒砖碛御积颖稣窥蓑筑笃筛缢缣萦缚县缟缜缙绉腻兴舱荡萧芜蚂萤裤亲觎谛谚谏讳谋谍谐谘诺谒谓讽谕谙谌谖猫赖踊辐辑输辏办选迟辽遗邺锭表锯锰错钱钢锡录铮锥锦锟锢锱阎随险沾静腼颊颈频颔头颓颐馆饯馄馅肴骇骈骆哄鲍鸵鸪鸯鸭鸳龙龟优偿储励咛吓压埙婴嫔嬷尴屦屿岭岳嵘帮弥应恳戏击挤拧拟搁敛毙暧档检桧栉樯殓毡泞滨济蒙涛滥涩湿潍营灿烛毁烩墙狞获环瑷痨疗荡了矫矶禅篓筱粪馍糁缩绩缪缕缧绷缝总纵缫纤缥襁缦演声聪联耸脓胆脸脍临举艰姜蔷蓟亏蝼蝈亵褛觊谜谤谦讲谎谣谢誊谧赚赛购赙趋辖辗毂辕舆还迈酝丑镀镁锚键链锲锅锤钟锹锻锾锷阔阕阑闱板隐隶虽韩颗飓喂骋骏鲜鲛鲔鲑鸿鸽点斋丛噜向圹垒婶懑扩掷扰撵摆擞撷断槟柜槛柠台欤归殡泻渖滤渎溅浏烬焘犷猎瓮疠睑础礼穑秽窜窍箫箪篑简粮织缮绕缭绣缯坛翘职聂脐膑旧萨蓝荠荐蛲蝉虫觐觞谟谨谬谪丰赘蹒踪跸躯转辙迩医酱厘熔镑锁钨镍镇镐镒镉枪阖闯阗阙离杂双雏鸡溜秋额颜题颚颛扬馏馊馈骑松魉鲨鲤鲫鲧鹃鹅鹄冬咽坏垄坜宠庞庐惩怀懒拢旷橱椟榈橹潇濑沥濒泸烁牍犊兽獭玺琼畴瘪痴蒙碍祷获稳帘签檐系茧绎绳绘罗缴腊艺薮药薯蚁蝇裆袄谱识证谭谲讥谯赠赞跷辚轿辞边镜镝铲镞链镗镘镖镙锵镂铿錾关陇难雾韬韵类愿颠飕馒馑骛骗胡鲸鲳鲭鲷鹑鹉鹊鹌鹏丽劝咙嘤严娘宝悬忏拦搀胧榇澜弥潋炉献珑痒症矿砺矾砾窦竞筹篮团辫缤继罂胪舰蔼蔺芦苹苏蕴蚝褴觉触议译噪谵赢赡趸释钟铙锈阐飘饶饥骞腾骚鳃鳅咸面党龃出龄俪罗嗫啭嚣属惧慑摄携斓樱栏棂歼烂牺镶璎癞胧藤缠续蘖兰藓蛎蜡袜摆览谴护誉赃踌跃跻轰辩镰镭铁铛铎镯镌辟响顾颢飨驱骠蓦骡髅鳍鳏莺鹤鹞龇龈啮俨傥呓罗孪巅峦弯摊权欢洒滩猡叠瘾癣笼籁聋听脏袭衬读赎赝踯踬辔郦铸监鉴霁鞑缰颤骄骁脏须鳖鲢鳔鳗鹧鸥鼹龉龊龚苏岩恋挛搅晒瓒窃签龠缨纤才萝蛊变逦逻镳铄刨靥显餍惊驿验体鳝鳞鳜鸶霉嘱坝揽瘫癫羁蚕让谗谶艳赣酿雳灵霭千颦骤鬓魇鲎鹰鹭碱盐鳌龌龋厅榄湾篱箩蛮观蹑衅镶钥颅馋髋黉滦瞩赞镊鞯驴骥缆谠躏酽钻銮锣鳄鲈黩艳凿鹦骊郁鹳鸾吁说启录产众为么迹赞里升线面烟欲床借伪群峰卫抬获教叙望款汇灶窗略真年粽籴缰船蒂呼巷褒睹诎毁仇谰豮赟赃跄轵屯递村酝钵施铁搜铧铁闹坑集面鼗袜袜颧伟飐啖膳馎验骘斗斗鬼鲾鲠鳅凫鹓鹠鸬麦鼋朝"
)

_T2S_TRANS = str.maketrans(_TRAD_CHARS, _SIMP_CHARS)

_WS_RE = re.compile(r"[\s\u3000\u200b\u200c\ufeff]+")
_CELL_REF_COL_RE = re.compile(r"^([A-Za-z]+)")
_TIMECODE_RE = re.compile(r"^\d{2}:\d{2}:\d{2}[:.]\d{2}$")
_WORD_TOK_RE = re.compile(r"[^\W_]+(?:['’][^\W_]+)*", re.UNICODE)
_EN_WORD_RE = re.compile(r"[A-Za-z0-9]+(?:['’][A-Za-z0-9]+)*")
_PRONOUN_TAG_RE = re.compile(r"\(\s*(?:s|pl)\s*\)", re.IGNORECASE)
_FOOTNOTE_TAG_RE = re.compile(r"\[[a-z]\]", re.IGNORECASE)
_ELLIPSIS_RE = re.compile(r"(?:…+|⋯+|\.{3,}|(?:\.\s+){2,}\.)")

_CITATION_TAIL_RE = re.compile(
    r"(?:[\s\u3000—\-―·・]*(?:[（\(]\s*(?:摘自|选自|出自|改编自)?\s*《[^》]+》[^）\)]*[）\)]|"
    r"《[^》]+》|"
    r"(?:摘自|选自|Excerpted\s+from|Adapted\s+from|from)\s*[:：]?\s*The\s+Word[^;\n]*|"
    r"\(\s*(?:The\s+Word|Vol\.|Excerpted\s+from|Adapted\s+from)[^)]*\)))+[\s\u3000。.，,；;]*$",
    re.IGNORECASE,
)
_PURE_CITATION_LINE_RE = re.compile(
    r"^[\s\u3000—\-―·・。.，,；;:：”\"'’」』（）\(\)]*(?:摘自|选自|出自|改编自|Excerpted\s+from|Adapted\s+from|from\s+)?[\s\u3000]*"
    r"(?:《[^》]*》|The\s+Word[,\s]+Vol\.[^;\n]*|\(\s*(?:The\s+Word|Vol\.|Excerpted|Adapted)[^)]*\))"
    r"[\s\u3000—\-―·・。.，,；;:：”\"'’」』（）\(\).]*$",
    re.IGNORECASE,
)
_BOOK_CIT_EXTRACT_RE = re.compile(r"《([^》]{2,120})》")
_OUTER_QUOTE_CHARS = "“”\"'‘’「」『』«»„‚"

_INTRODUCER_CN_RE = re.compile(
    r"^[\s\u3000「『“\"‘'，,。；;—\-]*(?:[^。\n「『“\"]{0,24}?)(?:全能神|主耶稣|耶稣基督|耶稣|耶和华神|耶和华|经上|圣经上|经文|使徒保罗|保罗|彼得|约翰|大卫|先知|神的话|主的话|神|主)"
    r"[^\n“”「『\"。？！：:]{0,16}?(?:说|道|记载|记着说|所说|告诫|教导|应许|预言|警告|启示|回答|问)\s*[：:,，]\s*"
)
_INTRODUCER_EN_RE = re.compile(
    r"^[\s,;.\-—\"“]*(?:As\s+)?(?:Almighty\s+God|The\s+Lord\s+Jesus|Lord\s+Jesus|Jesus\s+Christ|Jesus|Jehovah\s+God|Jehovah|God|The\s+Scriptures?|The\s+Bible|Paul|Peter|John)"
    r"[^:\n“”\"]{0,36}?(?:says?|said|states?|stated|spoke|wrote|prophesied|taught|declares?|declared|asked)\s*[,:]\s*",
    re.IGNORECASE,
)

_NON_GOD_FILTER_KEYWORDS = (
    "圣经",
    "图解",
    "书名",
    "俗语",
    "撒但毒素",
    "词汇表",
)

_LIB_CACHE_LOCK = threading.Lock()
_TRI_INDEX_CACHE: Dict[str, Tuple[tuple, Any]] = {}


def t2s(text: str) -> str:
    """Convert Traditional Chinese characters to Simplified Chinese using built-in 2,000+ char map."""
    if not text:
        return ""
    return text.translate(_T2S_TRANS)


def normalize_cn_t2s(text: str) -> str:
    return normalize_cn(t2s(text))


def normalize_cn_loose_t2s(text: str) -> str:
    return normalize_cn_loose(t2s(text))


# ---------------------------------------------------------------------------
# 2. Pure-Stdlib OOXML `.xlsx` Reader (styles/bold, sharedStrings, hidden)
# ---------------------------------------------------------------------------

def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _col_index_to_letter(col_idx_1based: int) -> str:
    res = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def _parse_xlsx_styles_bold(styles_bytes: bytes) -> List[bool]:
    """Return list `xf_idx -> is_bold` from `xl/styles.xml`."""
    try:
        root = docx_xml_utils.parse_safe_openxml_bytes(styles_bytes)
    except Exception:
        return []

    fonts_bold: List[bool] = []
    fonts_el = None
    cell_xfs_el = None
    for ch in root:
        loc = _local_name(ch.tag)
        if loc == "fonts":
            fonts_el = ch
        elif loc == "cellXfs":
            cell_xfs_el = ch

    if fonts_el is not None:
        for f_el in fonts_el:
            if _local_name(f_el.tag) != "font":
                continue
            is_b = False
            for sub in f_el:
                if _local_name(sub.tag) == "b":
                    val = (sub.attrib.get("val") or "1").strip().lower()
                    is_b = val not in ("0", "false", "off", "no")
                    break
            fonts_bold.append(is_b)

    xf_bold: List[bool] = []
    if cell_xfs_el is not None:
        for xf_el in cell_xfs_el:
            if _local_name(xf_el.tag) != "xf":
                continue
            try:
                f_id = int(xf_el.attrib.get("fontId", "0") or 0)
            except ValueError:
                f_id = 0
            xf_bold.append(fonts_bold[f_id] if 0 <= f_id < len(fonts_bold) else False)
    return xf_bold


def _parse_shared_strings_with_bold(ss_bytes: bytes) -> Tuple[List[str], List[bool]]:
    """Parse `xl/sharedStrings.xml`, returning `(texts, rich_bold_flags)`."""
    root = docx_xml_utils.parse_safe_openxml_bytes(ss_bytes)
    texts: List[str] = []
    rich_bold: List[bool] = []
    for si in root:
        if _local_name(si.tag) != "si":
            continue
        runs = [ch for ch in si if _local_name(ch.tag) == "r"]
        if runs:
            parts: List[str] = []
            has_nonempty_run = False
            all_runs_bold = True
            for r_el in runs:
                r_txt = "".join(el.text or "" for el in r_el.iter() if _local_name(el.tag) == "t")
                parts.append(r_txt)
                if r_txt.strip():
                    has_nonempty_run = True
                    rpr = next((sub for sub in r_el if _local_name(sub.tag) == "rPr"), None)
                    r_is_b = False
                    if rpr is not None:
                        b_el = next((sub for sub in rpr if _local_name(sub.tag) == "b"), None)
                        if b_el is not None:
                            val = (b_el.attrib.get("val") or "1").strip().lower()
                            r_is_b = val not in ("0", "false", "off", "no")
                    if not r_is_b:
                        all_runs_bold = False
            texts.append("".join(parts))
            rich_bold.append(bool(has_nonempty_run and all_runs_bold))
        else:
            parts = [el.text or "" for el in si.iter() if _local_name(el.tag) == "t"]
            texts.append("".join(parts))
            rich_bold.append(False)
    return texts, rich_bold


def read_xlsx_workbook(
    xlsx_path: Union[str, Path],
    include_hidden: bool = True,
) -> Dict[str, Any]:
    """
    Read all sheets from an `.xlsx` file using pure Python stdlib.
    Returns `{
        "path": Path,
        "sheets": [
            {
                "name": str,
                "state": "visible" | "hidden" | "veryHidden",
                "rows": [[{"value": str, "is_bold": bool, "style_id": int}, ...], ...],
            },
            ...
        ],
        "sheets_by_name": {lower_name: sheet_dict},
    }`.
    """
    p = Path(xlsx_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到 Excel 文件：{p}")

    with zipfile.ZipFile(p, "r") as zf:
        docx_xml_utils._validate_docx_zip(zf)
        names_set = set(zf.namelist())

        ss_texts: List[str] = []
        ss_bold: List[bool] = []
        if "xl/sharedStrings.xml" in names_set:
            ss_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/sharedStrings.xml")
            ss_texts, ss_bold = _parse_shared_strings_with_bold(ss_bytes)

        xf_bold: List[bool] = []
        if "xl/styles.xml" in names_set:
            st_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/styles.xml")
            xf_bold = _parse_xlsx_styles_bold(st_bytes)

        wb_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/workbook.xml")
        wb_root = docx_xml_utils.parse_safe_openxml_bytes(wb_bytes)

        rels_map: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names_set:
            rels_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/_rels/workbook.xml.rels")
            rels_root = docx_xml_utils.parse_safe_openxml_bytes(rels_bytes)
            for rel in rels_root:
                if _local_name(rel.tag) == "Relationship":
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "")
                    if rid and tgt:
                        rels_map[rid] = tgt.lstrip("/")

        sheets_out: List[Dict[str, Any]] = []
        sheets_by_name: Dict[str, Dict[str, Any]] = {}

        for idx_s, sh in enumerate(wb_root.iter()):
            if _local_name(sh.tag) != "sheet":
                continue
            sh_name = sh.attrib.get("name", f"Sheet{idx_s + 1}")
            sh_state = sh.attrib.get("state", "visible") or "visible"
            if not include_hidden and sh_state != "visible":
                continue
            rid = ""
            for k, v in sh.attrib.items():
                if k.endswith("}id") or k == "r:id":
                    rid = v
                    break
            target = rels_map.get(rid, f"worksheets/sheet{idx_s + 1}.xml")
            if not target.startswith("xl/"):
                target = "xl/" + target.lstrip("/")
            if target not in names_set:
                continue

            sh_bytes = docx_xml_utils.read_docx_member_bounded(zf, target)
            sh_root = docx_xml_utils.parse_safe_openxml_bytes(sh_bytes)

            rows_parsed: List[List[Dict[str, Any]]] = []
            sheet_data_el = next((ch for ch in sh_root if _local_name(ch.tag) == "sheetData"), None)
            row_iter = sheet_data_el if sheet_data_el is not None else sh_root.iter()

            last_row_num = 0
            for row_el in row_iter:
                if _local_name(row_el.tag) != "row":
                    continue
                try:
                    r_num = int(row_el.attrib.get("r", "0") or 0)
                except ValueError:
                    r_num = 0
                if r_num > last_row_num + 1:
                    for _ in range(r_num - last_row_num - 1):
                        rows_parsed.append([])
                if r_num > 0:
                    last_row_num = r_num
                else:
                    last_row_num += 1

                row_cells: Dict[int, Dict[str, Any]] = {}
                max_col = -1
                auto_col = 0
                for c_el in row_el:
                    if _local_name(c_el.tag) != "c":
                        continue
                    ref = c_el.attrib.get("r", "")
                    m_col = _CELL_REF_COL_RE.match(ref)
                    col_idx = _col_letters_to_index(m_col.group(1)) if m_col else auto_col
                    auto_col = col_idx + 1
                    ctype = c_el.attrib.get("t", "")
                    try:
                        style_id = int(c_el.attrib.get("s", "0") or 0)
                    except ValueError:
                        style_id = 0
                    cell_bold = xf_bold[style_id] if 0 <= style_id < len(xf_bold) else False

                    val_str = ""
                    if ctype == "inlineStr":
                        val_str = "".join(el.text or "" for el in c_el.iter() if _local_name(el.tag) == "t")
                    else:
                        v_el = next((ch for ch in c_el if _local_name(ch.tag) == "v"), None)
                        raw_v = (v_el.text or "") if v_el is not None else ""
                        if ctype == "s":
                            try:
                                s_i = int(raw_v)
                                if 0 <= s_i < len(ss_texts):
                                    val_str = ss_texts[s_i]
                                    if not cell_bold and ss_bold[s_i]:
                                        cell_bold = True
                            except ValueError:
                                val_str = ""
                        elif ctype == "b":
                            val_str = "TRUE" if raw_v == "1" else "FALSE"
                        else:
                            val_str = raw_v

                    row_cells[col_idx] = {
                        "value": val_str,
                        "is_bold": bool(cell_bold),
                        "style_id": style_id,
                    }
                    if col_idx > max_col:
                        max_col = col_idx

                if max_col < 0:
                    rows_parsed.append([])
                else:
                    empty_cell = {"value": "", "is_bold": False, "style_id": 0}
                    rows_parsed.append([row_cells.get(i, empty_cell) for i in range(max_col + 1)])

            sh_obj = {
                "name": sh_name,
                "state": sh_state,
                "rows": rows_parsed,
            }
            sheets_out.append(sh_obj)
            sheets_by_name[sh_name.strip().lower()] = sh_obj

    return {
        "path": p,
        "sheets": sheets_out,
        "sheets_by_name": sheets_by_name,
    }


def _clean_header_token(raw: str) -> str:
    s = (raw or "").splitlines()[0].strip()
    s = re.sub(r"\([^)]*\)|（[^）]*）|\[[^\]]*\]", "", s)
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def detect_script_columns(
    rows: Sequence[Sequence[Dict[str, Any]]],
    max_scan_rows: int = 12,
) -> Tuple[int, Dict[str, int]]:
    """
    Dynamically detect column indices for `Line`, `In Time`, `Out Time`, `Character`,
    `Chinese`, `English`, `Target Language`, `筛选列`, `Adaptation`, `Notes`.
    Returns `(header_row_idx, col_map)`. If no header row found, returns `(-1, inferred_map)`.
    """
    alias_rules: List[Tuple[str, Tuple[str, ...]]] = [
        ("line", ("line", "行号", "序号", "no.")),
        ("in_time", ("in time", "intime", "start time", "入点", "开始时间")),
        ("out_time", ("out time", "outtime", "end time", "出点", "结束时间")),
        ("character", ("character", "角色", "人物", "speaker")),
        ("orig_en", ("旧版英文", "原英文", "old english", "original english")),
        ("orig_cn", ("原中文", "old chinese")),
        ("cn", ("chinese", "中文", "中文原文", "cn")),
        ("en", ("english", "英文", "en")),
        ("target", ("target language", "target lnaguage", "target", "目标语言", "外文", "译文", "外语")),
        ("filter", ("筛选列", "筛选", "filter", "category")),
        ("adaptation", ("adaptation", "改编", "改编后", "adapted")),
        ("notes", ("church notes", "adaptor's notes", "notes", "备注")),
    ]

    best_hdr_idx = -1
    best_map: Dict[str, int] = {}
    best_hits = 0

    for r_i, row in enumerate(rows[:max_scan_rows]):
        cur_map: Dict[str, int] = {}
        for c_i, cell in enumerate(row):
            raw_v = str(cell.get("value", "") or "").strip()
            if not raw_v:
                continue
            tok = _clean_header_token(raw_v)
            raw_low = raw_v.lower()
            matched_key = ""
            for key, aliases in alias_rules:
                if tok in aliases or any(tok == al or raw_low.startswith(al) for al in aliases):
                    matched_key = key
                    break
            if matched_key and matched_key not in cur_map:
                cur_map[matched_key] = c_i
        core_hits = sum(1 for k in ("line", "in_time", "out_time", "cn", "en", "target", "filter", "adaptation") if k in cur_map)
        if core_hits >= 2 and core_hits > best_hits:
            best_hits = core_hits
            best_hdr_idx = r_i
            best_map = cur_map

    if best_hdr_idx >= 0:
        return best_hdr_idx, best_map

    # Fallback for headerless sheets (`Gods word`, `Gods words`, `Bible verses`)
    for row in rows[:20]:
        if len(row) >= 6:
            c1 = str(row[1].get("value", "") or "").strip()
            c2 = str(row[2].get("value", "") or "").strip()
            if _TIMECODE_RE.match(c1) and _TIMECODE_RE.match(c2):
                inferred = {"line": 0, "in_time": 1, "out_time": 2, "character": 3, "cn": 4, "en": 5}
                if len(row) >= 7:
                    inferred["target"] = 6
                return -1, inferred
    return -1, {}


# ---------------------------------------------------------------------------
# 3. Pure-Stdlib OOXML `.xlsx` Writer
# ---------------------------------------------------------------------------

def _xml_escape_cell(text: str) -> str:
    cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text or ""))
    return (
        cleaned.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _sanitize_sheet_name(name: str, used: Set[str]) -> str:
    clean = re.sub(r'[:\\/?*\[\]]', "_", (name or "Sheet").strip()) or "Sheet"
    clean = clean[:31]
    base = clean
    idx = 2
    while clean.lower() in used:
        sfx = f"_{idx}"
        clean = base[: 31 - len(sfx)] + sfx
        idx += 1
    used.add(clean.lower())
    return clean


def _build_xlsx_worksheet_xml(
    rows_data: Sequence[Tuple[Sequence[Any], int]],
    col_widths: Sequence[float],
    freeze_top_row: bool = True,
) -> bytes:
    """
    `style_id`:
      0: normal wrapText + top-aligned + thin border
      1: header bold + #E2E8F0 fill
      2: section divider bold + #DBEAFE fill
      3: warning/attention #FEF3C7 fill (amber)
      4: unmatched/error #FEE2E2 fill (red)
      5: ok/matched #DCFCE7 fill (green)
      6: minor change #FEF9C3 fill (yellow)
    """
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    ]
    if freeze_top_row:
        lines.append(
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            "</sheetView></sheetViews>"
        )
    if col_widths:
        lines.append("<cols>")
        for idx, w in enumerate(col_widths, start=1):
            lines.append(f'<col min="{idx}" max="{idx}" width="{w}" customWidth="1"/>')
        lines.append("</cols>")
    lines.append("<sheetData>")

    for r_i, (cells, st_id) in enumerate(rows_data, start=1):
        lines.append(f'<row r="{r_i}">')
        for c_i, val in enumerate(cells, start=1):
            c_ref = f"{_col_index_to_letter(c_i)}{r_i}"
            esc = _xml_escape_cell("" if val is None else str(val))
            lines.append(
                f'<c r="{c_ref}" s="{int(st_id)}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>'
            )
        lines.append("</row>")

    lines.append("</sheetData></worksheet>")
    return "".join(lines).encode("utf-8")


def write_xlsx_workbook(
    xlsx_path: Union[str, Path],
    sheets: Sequence[Dict[str, Any]],
) -> Path:
    """Write a multi-sheet `.xlsx` file using 100% pure Python stdlib."""
    out_p = Path(xlsx_path).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)
    if not sheets:
        sheets = [{"name": "Sheet1", "rows": [(("说明",), 1), (("无数据",), 0)], "col_widths": (40.0,)}]

    used_names: Set[str] = set()
    sheet_entries: List[Tuple[str, bytes]] = []
    for sh in sheets:
        sname = _sanitize_sheet_name(str(sh.get("name", "Sheet")), used_names)
        sbytes = _build_xlsx_worksheet_xml(
            rows_data=sh.get("rows") or [],
            col_widths=sh.get("col_widths") or (),
            freeze_top_row=bool(sh.get("freeze_top_row", True)),
        )
        sheet_entries.append((sname, sbytes))

    overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    wb_sheets_xml: List[str] = []
    wb_rels_xml: List[str] = []
    for idx, (sname, _) in enumerate(sheet_entries, start=1):
        overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        esc_name = _xml_escape_cell(sname)
        wb_sheets_xml.append(f'<sheet name="{esc_name}" sheetId="{idx}" r:id="rId{idx}"/>')
        wb_rels_xml.append(
            f'<Relationship Id="rId{idx}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
    style_rid = len(sheet_entries) + 1
    wb_rels_xml.append(
        f'<Relationship Id="rId{style_rid}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )

    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(overrides)
        + "</Types>"
    ).encode("utf-8")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        + "".join(wb_sheets_xml)
        + "</sheets></workbook>"
    ).encode("utf-8")

    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(wb_rels_xml)
        + "</Relationships>"
    ).encode("utf-8")

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="10.5"/><name val="Microsoft YaHei UI"/></font>'
        '<font><b/><sz val="10.5"/><name val="Microsoft YaHei UI"/></font>'
        "</fonts>"
        '<fills count="8">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF9C3"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        "<border>"
        '<left style="thin"><color rgb="FFCBD5E1"/></left>'
        '<right style="thin"><color rgb="FFCBD5E1"/></right>'
        '<top style="thin"><color rgb="FFCBD5E1"/></top>'
        '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
        "<diagonal/></border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="7">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        "</cellXfs>"
        "</styleSheet>"
    ).encode("utf-8")

    target_p = out_p
    for attempt in range(1, 20):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", ct_xml)
                zf.writestr("_rels/.rels", root_rels)
                zf.writestr("xl/workbook.xml", wb_xml)
                zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
                zf.writestr("xl/styles.xml", styles_xml)
                for idx, (_, sbytes) in enumerate(sheet_entries, start=1):
                    zf.writestr(f"xl/worksheets/sheet{idx}.xml", sbytes)
            return target_p
        except PermissionError:
            target_p = out_p.with_name(f"{out_p.stem}_新{attempt if attempt > 1 else ''}{out_p.suffix}")
    raise PermissionError(f"无法写入 Excel 文件（可能已在 Excel 中打开）：{out_p}")


# ---------------------------------------------------------------------------
# 4. Shared T2S-Aware Bilingual / Trilingual Library Index
# ---------------------------------------------------------------------------

def _build_cn_loose_t2s_with_map(raw_cn: str) -> Tuple[str, List[int]]:
    loose_chars: List[str] = []
    idx_map: List[int] = []
    for i, ch in enumerate(raw_cn or ""):
        ch_s = t2s(ch)
        if re.match(r"[\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]", ch_s):
            loose_chars.append(ch_s.lower())
            idx_map.append(i)
    return "".join(loose_chars), idx_map


def _parse_single_lib_docx_trilingual(task: Tuple[int, str, str]) -> List[Dict[str, Any]]:
    file_order, rel_posix, abs_path_str = task
    p = Path(abs_path_str)
    stem_disp = _sermon_mod._clean_library_article_display_title(p.stem)
    is_vol3_part3 = bool(re.match(r"^3-\d+", p.name.strip()))
    try:
        with zipfile.ZipFile(abs_path_str, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
    except Exception:
        return []

    body = root.find("w:body", NS)
    if body is None:
        return []

    tbl_count = len(body.findall("w:tbl", NS))
    rows_out: List[Dict[str, Any]] = []
    pending_headings: List[str] = []
    section_topic_title = ""
    tbl_seq = 0

    for ch in body:
        loc = _local_name(ch.tag)
        if loc == "p":
            pt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if pt and len(pt) <= 200:
                pending_headings.append(pt)
                clean_pt = _sermon_mod._clean_library_article_display_title(pt)
                if (
                    clean_pt
                    and re.search(r"[\u4e00-\u9fff]", clean_pt)
                    and not re.match(r"^选段\s*\d+$", clean_pt)
                    and not re.match(r"^(?:话在肉身显现|第[一二三四五六七八九十]+卷|卷[一二三四五六七八九十]+)", clean_pt)
                ):
                    section_topic_title = clean_pt
        elif loc == "tbl":
            trs = ch.findall("w:tr", NS)
            r0_cn = ""
            if trs:
                tcs0 = trs[0].findall("w:tc", NS)
                if tcs0:
                    r0_cn = _sermon_mod._extract_cell_text_accepted(tcs0[0]).strip()

            if pending_headings and re.search(r"[\u4e00-\u9fff]", pending_headings[-1]):
                art_title = _sermon_mod._clean_library_article_display_title(pending_headings[-1])
            elif (
                r0_cn
                and len(r0_cn) <= 90
                and "\n" not in r0_cn
                and "。" not in r0_cn
                and re.search(r"[\u4e00-\u9fff]", r0_cn)
            ):
                art_title = _sermon_mod._clean_library_article_display_title(r0_cn)
            elif pending_headings:
                art_title = _sermon_mod._clean_library_article_display_title(pending_headings[-1])
            else:
                art_title = stem_disp

            if re.match(r"^选段\s*\d+$", art_title) and section_topic_title and section_topic_title != art_title:
                art_title = f"{section_topic_title} · {art_title}"

            title_keys: Set[str] = set()
            extra_cands = [art_title, stem_disp, section_topic_title] + pending_headings[-2:]
            if is_vol3_part3:
                extra_cands.append("第三部分")
            for cand_t in extra_cands:
                if not cand_t:
                    continue
                nk = _sermon_mod._norm_lib_title_key(t2s(cand_t))
                if nk:
                    title_keys.add(nk)
                for sub_t in re.split(r"[・·•>›/]+", cand_t):
                    snk = _sermon_mod._norm_lib_title_key(t2s(sub_t))
                    if snk:
                        title_keys.add(snk)

            cur_art_title = art_title
            for r_idx, tr in enumerate(trs):
                tcs = tr.findall("w:tc", NS)
                if len(tcs) < 2:
                    continue
                cn_txt = _sermon_mod._extract_cell_text_accepted(tcs[0])
                en_txt = _sermon_mod._extract_cell_text_accepted(tcs[1])
                tgt_txt = _sermon_mod._extract_cell_text_accepted(tcs[2]) if len(tcs) >= 3 else ""
                cn_loose, loose_map = _build_cn_loose_t2s_with_map(cn_txt)
                if not cn_loose:
                    continue

                if (
                    r_idx == 0
                    and len(trs) >= 2
                    and len(cn_txt.strip()) <= 90
                    and not any(p_ch in cn_txt for p_ch in "。？！；")
                    and _sermon_mod._norm_lib_title_key(t2s(cn_txt)) in title_keys
                ):
                    continue

                if tbl_count == 1 and len(trs) > 40 and len(cn_txt.strip()) <= 50 and "。" not in cn_txt and "\n" not in cn_txt.strip():
                    if re.match(r"^(?:第[一二三四五六七八九十百\d]+篇|\d+(?:-\d+)*\s+\S+)", cn_txt.strip()):
                        cur_art_title = _sermon_mod._clean_library_article_display_title(cn_txt.strip())

                row_title_keys = set(title_keys)
                rnk = _sermon_mod._norm_lib_title_key(t2s(cur_art_title))
                if rnk:
                    row_title_keys.add(rnk)

                en_words_set = frozenset(
                    m.group(0).lower()
                    for m in _EN_WORD_RE.finditer(_FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", en_txt)))
                    if len(m.group(0)) >= 4
                )

                rows_out.append({
                    "para_key": f"{normalize_cn_t2s(cur_art_title)}::{normalize_cn_t2s(cn_txt)}",
                    "sort_key": (file_order, tbl_seq, r_idx),
                    "abs_path": abs_path_str,
                    "rel_path": rel_posix,
                    "tbl_idx": tbl_seq,
                    "row_idx": r_idx,
                    "article_title": cur_art_title or stem_disp,
                    "title_keys": frozenset(row_title_keys),
                    "cn_text": cn_txt,
                    "en_text": en_txt,
                    "target_text": tgt_txt,
                    "cn_t2s": t2s(cn_txt),
                    "cn_loose": cn_loose,
                    "loose_to_raw": loose_map,
                    "en_words_set": en_words_set,
                    "is_trilingual": len(tcs) >= 3 and bool(tgt_txt.strip()),
                })
            pending_headings = []
            tbl_seq += 1

    return rows_out


class TrilingualLibraryIndex:
    """Fast T2S-aware 4-gram + English-anchor index for 2-col CN-EN masters and 3-col trilingual libraries."""

    def __init__(self, rows: List[Dict[str, Any]], file_count: int):
        self.rows = rows
        self.file_count = file_count
        self.gram4_postings: Dict[str, List[int]] = {}
        self.en_word_postings: Dict[str, List[int]] = {}
        self.title_to_rows: Dict[str, List[int]] = {}
        self.has_trilingual = any(r.get("is_trilingual") for r in rows)

        for idx, r in enumerate(rows):
            for tk in r["title_keys"]:
                self.title_to_rows.setdefault(tk, []).append(idx)
            s = r["cn_loose"]
            n = len(s)
            if n >= 4:
                seen_g: Set[str] = set()
                step = 1 if n <= 120 else 2
                for pos in range(0, n - 3, step):
                    g = s[pos : pos + 4]
                    if g not in seen_g:
                        seen_g.add(g)
                        self.gram4_postings.setdefault(g, []).append(idx)
                last_g = s[n - 4 : n]
                if last_g not in seen_g:
                    self.gram4_postings.setdefault(last_g, []).append(idx)
            for ew in r.get("en_words_set", ()):
                self.en_word_postings.setdefault(ew, []).append(idx)

    def retrieve_candidates(
        self,
        query_cn: str,
        en_query: str = "",
        citation_hint: str = "",
        top_k: int = 36,
    ) -> List[Dict[str, Any]]:
        q_loose = normalize_cn_loose_t2s(query_cn)
        cand_scores: Dict[int, float] = {}

        if len(q_loose) >= 4:
            q_grams = {q_loose[i : i + 4] for i in range(len(q_loose) - 3)}
            for g in q_grams:
                plist = self.gram4_postings.get(g)
                if plist:
                    for r_i in plist:
                        cand_scores[r_i] = cand_scores.get(r_i, 0.0) + 1.0

        hint_key = _sermon_mod._norm_lib_title_key(t2s(citation_hint)) if citation_hint else ""
        if hint_key:
            for tk, r_list in self.title_to_rows.items():
                if hint_key == tk or (len(hint_key) >= 3 and (hint_key in tk or tk in hint_key)):
                    for r_i in r_list:
                        cand_scores[r_i] = cand_scores.get(r_i, 0.0) + 6.0

        # English anchor supplement / fallback
        if en_query:
            en_clean = _FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", en_query.lower()))
            q_en_words = [m.group(0) for m in _EN_WORD_RE.finditer(en_clean) if len(m.group(0)) >= 4]
            if q_en_words:
                en_hits: Dict[int, int] = {}
                for ew in set(q_en_words):
                    for r_i in self.en_word_postings.get(ew, ()):
                        en_hits[r_i] = en_hits.get(r_i, 0) + 1
                if en_hits:
                    top_en = sorted(en_hits.items(), key=lambda kv: kv[1], reverse=True)[:15]
                    for r_i, cnt in top_en:
                        cand_scores[r_i] = cand_scores.get(r_i, 0.0) + (cnt / max(1, len(set(q_en_words)))) * 8.0

        if not cand_scores:
            if len(q_loose) >= 2:
                return [r for r in self.rows if q_loose in r["cn_loose"]][:top_k]
            return []

        ranked = sorted(cand_scores.items(), key=lambda kv: kv[1], reverse=True)[:top_k]
        return [self.rows[r_i] for r_i, _ in ranked]


def load_trilingual_library_index(
    lib_path: Union[str, Path],
    log_fn: Optional[Callable[[str], None]] = None,
) -> TrilingualLibraryIndex:
    t0 = time.perf_counter()
    lib_p = Path(lib_path).resolve()
    if not lib_p.exists():
        raise FileNotFoundError(f"找不到总库路径：{lib_p}")

    files_meta: List[Tuple[str, str, int, int]] = []
    if lib_p.is_file():
        st = lib_p.stat()
        files_meta.append((lib_p.name, str(lib_p), st.st_mtime_ns, st.st_size))
    else:
        for root_d, dirnames, filenames in os.walk(lib_p):
            dirnames[:] = [
                d for d in sorted(dirnames)
                if not d.startswith(".") and not any(k in d.lower() for k in ("output", "temp", "初筛", "排查神话"))
            ]
            for fn in sorted(filenames):
                if not fn.lower().endswith(".docx") or _sermon_mod._is_generated_sermon_artifact(fn):
                    continue
                fp = Path(root_d) / fn
                try:
                    st = fp.stat()
                except OSError:
                    continue
                rel = fp.relative_to(lib_p).as_posix()
                files_meta.append((rel, str(fp.resolve()), st.st_mtime_ns, st.st_size))

    def _nat_key(item: Tuple[str, str, int, int]) -> List[Any]:
        return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", item[0])]

    files_meta.sort(key=_nat_key)
    sig = tuple((rel, mt, sz) for rel, _, mt, sz in files_meta)
    cache_key = os.path.normcase(str(lib_p))

    with _LIB_CACHE_LOCK:
        cached = _TRI_INDEX_CACHE.get(cache_key)
        if cached is not None and cached[0] == sig:
            if log_fn:
                log_fn(
                    f"📚 总库索引命中内存缓存：{cached[1].file_count} 份文档、"
                    f"{len(cached[1].rows)} 个段落（0.00s）"
                )
            return cached[1]

        tasks = [(i, rel, abs_s) for i, (rel, abs_s, _, _) in enumerate(files_meta)]
        all_rows: List[Dict[str, Any]] = []
        if tasks:
            workers = max(1, min(8, len(tasks)))
            if workers == 1:
                parsed = [_parse_single_lib_docx_trilingual(tasks[0])]
            else:
                with ThreadPoolExecutor(max_workers=workers) as ex:
                    parsed = list(ex.map(_parse_single_lib_docx_trilingual, tasks))
            for r_sub in parsed:
                all_rows.extend(r_sub)

        idx_obj = TrilingualLibraryIndex(all_rows, len(files_meta))
        _TRI_INDEX_CACHE[cache_key] = (sig, idx_obj)
        if log_fn:
            log_fn(
                f"📚 总库索引加载完成：{len(files_meta)} 份文档、{len(all_rows)} 个段落"
                f"（耗时 {time.perf_counter() - t0:.2f}s）"
            )
        return idx_obj


def _locate_zh_span_t2s(
    row: Dict[str, Any],
    zh_segment: str,
) -> Optional[Tuple[Tuple[int, int], float]]:
    """Locate `[raw_start, raw_end)` in `row['cn_text']` for `zh_segment` (T2S-normalized)."""
    q_loose = normalize_cn_loose_t2s(zh_segment)
    if len(q_loose) < 3:
        return None
    lib_loose = row["cn_loose"]
    lmap = row["loose_to_raw"]
    raw_cn = row["cn_text"]
    if not lib_loose:
        return None

    # 1. Exact substring in loose T2S
    pos = lib_loose.find(q_loose)
    if pos != -1:
        rs = lmap[pos]
        re_idx = lmap[pos + len(q_loose) - 1] + 1
        rs, re_idx = _sermon_mod._expand_span_terminal_punct(raw_cn, rs, re_idx)
        return (rs, re_idx), 1.0

    # 2. Sliding SequenceMatcher over loose T2S
    m_len = len(q_loose)
    n_len = len(lib_loose)
    win = min(n_len, max(m_len + 16, int(m_len * 1.35)))
    step = max(1, m_len // 5)
    offsets = list(range(0, max(1, n_len - win + 1), step))
    if n_len > win and (n_len - win) not in offsets:
        offsets.append(n_len - win)

    best_score = 0.0
    best_span_loose: Optional[Tuple[int, int]] = None
    for w0 in offsets:
        sub = lib_loose[w0 : w0 + win]
        sm = difflib.SequenceMatcher(None, q_loose, sub, autojunk=False)
        blocks = [b for b in sm.get_matching_blocks() if b.size >= 2]
        if not blocks:
            continue
        # Prune accidental tiny edge fragments separated by wide gaps
        while len(blocks) >= 2 and blocks[0].size <= 3 and (blocks[1].b - (blocks[0].b + blocks[0].size)) > 20:
            blocks.pop(0)
        while len(blocks) >= 2 and blocks[-1].size <= 3 and (blocks[-1].b - (blocks[-2].b + blocks[-2].size)) > 20:
            blocks.pop()
        matched = sum(b.size for b in blocks)
        recall = matched / max(1, m_len)
        span_len = max(1, (blocks[-1].b + blocks[-1].size) - blocks[0].b)
        f1 = (2.0 * matched) / (m_len + span_len)
        sc = 0.55 * recall + 0.45 * f1
        if sc > best_score:
            best_score = sc
            best_span_loose = (w0 + blocks[0].b, w0 + blocks[-1].b + blocks[-1].size)

    if best_span_loose is None or best_score < 0.52:
        return None
    ls, le = best_span_loose
    rs = lmap[max(0, min(len(lmap) - 1, ls))]
    re_idx = lmap[max(0, min(len(lmap) - 1, le - 1))] + 1
    rs, re_idx = _sermon_mod._expand_span_terminal_punct(raw_cn, rs, re_idx)
    return (rs, re_idx), best_score


def match_block_to_library(
    zh_text: str,
    en_text: str,
    citation_hint: str,
    lib_idx: TrilingualLibraryIndex,
) -> Optional[Dict[str, Any]]:
    """
    Match a movie God's-words block `(zh_text, en_text, citation_hint)` against `lib_idx`,
    supporting T2S Chinese, internal ellipsis `……` split spans, and English-anchor fallback.
    """
    clean_zh = _CITATION_TAIL_RE.sub("", t2s(zh_text or "")).strip()
    clean_zh = _INTRODUCER_CN_RE.sub("", clean_zh).strip().strip(_OUTER_QUOTE_CHARS).strip()
    clean_en = _CITATION_TAIL_RE.sub("", en_text or "").strip()
    clean_en = _INTRODUCER_EN_RE.sub("", clean_en).strip().strip(_OUTER_QUOTE_CHARS).strip()

    if not clean_zh and not clean_en:
        return None

    cands = lib_idx.retrieve_candidates(clean_zh, en_query=clean_en, citation_hint=citation_hint, top_k=36)
    if not cands:
        return None

    hint_key = _sermon_mod._norm_lib_title_key(t2s(citation_hint)) if citation_hint else ""
    segs_zh = [s.strip().strip(_OUTER_QUOTE_CHARS).strip() for s in _ELLIPSIS_RE.split(clean_zh) if len(normalize_cn_loose_t2s(s)) >= 4]
    if not segs_zh and clean_zh:
        segs_zh = [clean_zh]

    segs_en = [s.strip().strip(_OUTER_QUOTE_CHARS).strip() for s in _ELLIPSIS_RE.split(clean_en) if s.strip()]
    if not segs_en and clean_en:
        segs_en = [clean_en]

    best_res: Optional[Dict[str, Any]] = None
    best_total_score = -1.0

    for cand in cands:
        zh_spans: List[Tuple[int, int]] = []
        seg_scores: List[float] = []
        for sz in segs_zh:
            loc = _locate_zh_span_t2s(cand, sz)
            if loc is not None:
                zh_spans.append(loc[0])
                seg_scores.append(loc[1])

        cn_sim = (sum(seg_scores) / len(segs_zh)) if segs_zh and seg_scores else 0.0
        en_ov = _sermon_mod._en_lexical_overlap(clean_en, cand["en_text"]) if clean_en else 0.0

        # Accept strong Chinese match, OR strong English sequence+lexical anchor fallback
        if cn_sim < 0.50:
            if en_ov < 0.72 or not clean_en:
                continue
            q_en_w = [t[2] for t in _tokenize_unicode_spans(_FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", clean_en)))]
            c_en_w = [t[2] for t in _tokenize_unicode_spans(_FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", cand["en_text"])))]
            if len(q_en_w) < 8 or not c_en_w:
                continue
            sm_en = difflib.SequenceMatcher(None, q_en_w, c_en_w, autojunk=False)
            en_blocks = [b for b in sm_en.get_matching_blocks() if b.size >= 2]
            en_seq_rec = sum(b.size for b in en_blocks) / max(1, len(q_en_w))
            if en_seq_rec < 0.58:
                continue

        title_bonus = 0.0
        if hint_key:
            if hint_key in cand["title_keys"]:
                title_bonus = 0.25
            elif any(len(hint_key) >= 3 and (hint_key in tk or tk in hint_key) for tk in cand["title_keys"]):
                title_bonus = 0.14

        total_score = cn_sim * 0.68 + en_ov * 0.28 + title_bonus
        if total_score > best_total_score:
            best_total_score = total_score

            # Compute used spans for Chinese and English
            if not zh_spans:
                # English-anchor fallback: map proportionally from English span
                en_sp_fb = _sermon_mod.locate_en_used_span(
                    cand["en_text"],
                    clean_en,
                    (0, len(cand["cn_text"])),
                    len(cand["cn_text"]),
                    cand["cn_text"],
                )
                n_en_lib = max(1, len(cand["en_text"]))
                n_cn_lib = len(cand["cn_text"])
                r0 = en_sp_fb[0] / n_en_lib
                r1 = en_sp_fb[1] / n_en_lib
                zh_spans = [(max(0, int(round(r0 * n_cn_lib))), min(n_cn_lib, max(1, int(round(r1 * n_cn_lib)))))]

            en_spans: List[Tuple[int, int]] = []
            if len(zh_spans) > 1 and len(segs_en) == len(zh_spans):
                for zs, se in zip(zh_spans, segs_en):
                    es = _sermon_mod.locate_en_used_span(
                        cand["en_text"], se, zs, len(cand["cn_text"]), cand["cn_text"]
                    )
                    en_spans.append(es)
            elif len(zh_spans) > 1:
                for zs in zh_spans:
                    es = _sermon_mod.locate_en_used_span(
                        cand["en_text"], clean_en, zs, len(cand["cn_text"]), cand["cn_text"]
                    )
                    en_spans.append(es)
            else:
                es = _sermon_mod.locate_en_used_span(
                    cand["en_text"], clean_en, zh_spans[0], len(cand["cn_text"]), cand["cn_text"]
                )
                en_spans.append(es)

            merged_zh = _sermon_mod._merge_intervals(zh_spans)
            merged_en = _sermon_mod._merge_intervals(en_spans)
            best_res = {
                "row": cand,
                "zh_spans": merged_zh,
                "en_spans": merged_en,
                "cn_sim": round(cn_sim, 4),
                "en_overlap": round(en_ov, 4),
                "score": round(total_score, 4),
                "matched_via": "english_fallback" if cn_sim < 0.50 else "chinese_t2s",
            }

    return best_res


# ---------------------------------------------------------------------------
# 5. Movie Script Extraction & Cross-Referencing
# ---------------------------------------------------------------------------

def _is_citation_only_row(cn_txt: str, en_txt: str, char_txt: str) -> bool:
    cn_s = t2s((cn_txt or "").strip())
    en_s = (en_txt or "").strip()
    ch_s = (char_txt or "").strip().lower()
    if _PURE_CITATION_LINE_RE.match(cn_s) or (not cn_s and _PURE_CITATION_LINE_RE.match(en_s)):
        return True
    if ch_s == "subtitle" and ("摘自" in cn_s or "excerpted" in en_s.lower() or "《话" in cn_s or "the word" in en_s.lower()):
        return True
    return False


def _extract_citation_hint_from_text(cn_txt: str, en_txt: str = "", filter_val: str = "") -> str:
    if filter_val:
        f_clean = t2s(filter_val).strip()
        if not any(k in f_clean for k in _NON_GOD_FILTER_KEYWORDS):
            first_ln = f_clean.splitlines()[0].strip()
            if first_ln:
                return first_ln
    m = _BOOK_CIT_EXTRACT_RE.search(t2s(cn_txt or ""))
    if m:
        inner = m.group(1).strip()
        if inner not in ("话在肉身显现", "话・卷一 神的显现与作工"):
            return inner
    return ""


def _build_script_crossref_indices(wb: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any], str]:
    """
    Parse `Script` sheet (including variants like `Script（副本）`, `Script (Copy)`, `剧本`, or any main script worksheet)
    and build lookup indices by timecode, line, and T2S Chinese.
    """
    script_sh = None
    # 1. Exact "script" match first
    for nm_low, sh in wb["sheets_by_name"].items():
        if nm_low == "script":
            script_sh = sh
            break
    # 2. Prefix / substring match (e.g. `Script（副本）`, `Script_1`, `剧本`) excluding dedicated extract tabs (`Gods word`, `Bible`)
    if script_sh is None:
        for nm_low, sh in wb["sheets_by_name"].items():
            if any(x in nm_low for x in ("god", "神话", "bible", "经文", "hymn", "诗歌")):
                continue
            if "script" in nm_low or "剧本" in nm_low or "分行" in nm_low:
                script_sh = sh
                break
    # 3. Structural fallback: pick any sheet whose top rows match script columns (`cn` + `in_time`/`line`/`character`)
    if script_sh is None:
        for sh in wb.get("sheets") or []:
            nm_low = str(sh.get("name") or "").strip().lower()
            if any(x in nm_low for x in ("god", "神话", "bible", "经文", "hymn", "诗歌")):
                continue
            h_i, c_m = detect_script_columns(sh.get("rows") or [])
            if "cn" in c_m and any(k in c_m for k in ("in_time", "line", "character")):
                script_sh = sh
                break
    if script_sh is None:
        return [], {"by_time": {}, "by_in_time": {}, "by_line": {}, "by_cn": {}}, ""

    rows = script_sh["rows"]
    hdr_idx, col_map = detect_script_columns(rows)
    start_idx = hdr_idx + 1 if hdr_idx >= 0 else 0

    def _get(row: Sequence[Dict[str, Any]], key: str) -> str:
        ci = col_map.get(key)
        if ci is None or ci >= len(row):
            return ""
        return str(row[ci].get("value", "") or "").strip()

    def _is_bold(row: Sequence[Dict[str, Any]], key: str) -> bool:
        ci = col_map.get(key)
        if ci is None or ci >= len(row):
            return False
        return bool(row[ci].get("is_bold", False))

    script_rows: List[Dict[str, Any]] = []
    by_time: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    by_in_time: Dict[str, List[Dict[str, Any]]] = {}
    by_line: Dict[str, List[Dict[str, Any]]] = {}
    by_cn: Dict[str, List[Dict[str, Any]]] = {}

    for r_idx in range(start_idx, len(rows)):
        raw_r = rows[r_idx]
        if not raw_r or not any(str(c.get("value", "") or "").strip() for c in raw_r):
            continue
        line_s = _get(raw_r, "line")
        if line_s.endswith(".0") and line_s[:-2].isdigit():
            line_s = line_s[:-2]
        in_t = _get(raw_r, "in_time")
        out_t = _get(raw_r, "out_time")
        cn = _get(raw_r, "cn")
        en = _get(raw_r, "en")
        tgt = _get(raw_r, "target")
        adapt = _get(raw_r, "adaptation")
        flt = _get(raw_r, "filter")
        char_s = _get(raw_r, "character")
        notes = _get(raw_r, "notes")
        cn_loose = normalize_cn_loose_t2s(cn)

        rec = {
            "row_idx": r_idx,
            "line": line_s,
            "in_time": in_t,
            "out_time": out_t,
            "character": char_s,
            "cn": cn,
            "cn_t2s": t2s(cn),
            "cn_loose": cn_loose,
            "en": en,
            "target": tgt,
            "adaptation": adapt,
            "filter": flt,
            "notes": notes,
            "cn_bold": _is_bold(raw_r, "cn"),
            "en_bold": _is_bold(raw_r, "en"),
        }
        script_rows.append(rec)
        if in_t and out_t:
            by_time.setdefault((in_t, out_t), []).append(rec)
        if in_t:
            by_in_time.setdefault(in_t, []).append(rec)
        if line_s:
            by_line.setdefault(line_s, []).append(rec)
        if cn_loose:
            by_cn.setdefault(cn_loose, []).append(rec)

    return script_rows, {
        "by_time": by_time,
        "by_in_time": by_in_time,
        "by_line": by_line,
        "by_cn": by_cn,
    }, str(script_sh.get("name") or "Script")


def _crossref_row_with_script(
    line_s: str,
    in_t: str,
    out_t: str,
    cn_s: str,
    indices: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    q_loose = normalize_cn_loose_t2s(cn_s)

    def _pick_best(cands: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
        if not cands:
            return None
        if len(cands) == 1:
            return cands[0]
        if q_loose:
            for c in cands:
                if c["cn_loose"] == q_loose:
                    return c
            return max(
                cands,
                key=lambda c: difflib.SequenceMatcher(None, q_loose, c["cn_loose"], autojunk=False).ratio(),
            )
        return cands[0]

    if in_t and out_t:
        hit = _pick_best(indices["by_time"].get((in_t, out_t), []))
        if hit is not None:
            return hit
    if in_t:
        hit = _pick_best(indices["by_in_time"].get(in_t, []))
        if hit is not None and (not q_loose or difflib.SequenceMatcher(None, q_loose, hit["cn_loose"]).ratio() >= 0.45):
            return hit
    if line_s:
        hit = _pick_best(indices["by_line"].get(line_s, []))
        if hit is not None and (not q_loose or difflib.SequenceMatcher(None, q_loose, hit["cn_loose"]).ratio() >= 0.65):
            return hit
    if q_loose and q_loose in indices["by_cn"]:
        return indices["by_cn"][q_loose][0]
    return None


def _is_book_title_dialogue_only(rows_in_block: Sequence[Dict[str, Any]]) -> bool:
    """Detect single-line dialogue mentioning `《话在肉身显现》` book title rather than quoting God's words."""
    if len(rows_in_block) != 1:
        return False
    r = rows_in_block[0]
    flt = t2s(r.get("filter", "")).strip()
    if "书名" in flt:
        return True
    cn = t2s(r.get("cn", "")).strip()
    if "《话在肉身显现》" in cn and "摘自" not in cn and not re.search(r"^[「“]", cn):
        return True
    if "《话在肉身显现》" in cn and "这本书" in cn and "摘自" not in cn:
        return True
    return False


def _merge_block_lines_cn(lines: Sequence[str]) -> str:
    out_parts: List[str] = []
    for ln in lines:
        s = (ln or "").strip()
        if not s:
            continue
        if out_parts and out_parts[-1][-1].isascii() and out_parts[-1][-1].isalnum() and s[0].isascii() and s[0].isalnum():
            out_parts.append(" " + s)
        else:
            out_parts.append(s)
    return "".join(out_parts)


def _merge_block_lines_space(lines: Sequence[str]) -> str:
    parts = [re.sub(r"\s+", " ", (ln or "").strip()) for ln in lines if (ln or "").strip()]
    return " ".join(parts)


def extract_script_god_words_blocks(
    xlsx_path: Union[str, Path],
    skip_book_mention_dialogue: bool = True,
) -> Dict[str, Any]:
    """
    Extract God's words blocks from `Gods word` / `Gods words` sheet (cross-referenced with `Script`),
    or directly from `Script` via `筛选列` / bold / `摘自《话在肉身显现》` when dedicated sheet is missing.
    """
    wb = read_xlsx_workbook(xlsx_path, include_hidden=False)
    script_rows, script_indices, script_sh_name = _build_script_crossref_indices(wb)

    gw_sheet = None
    for cand_nm in ("gods words", "gods word", "god's words", "god's word", "神话"):
        if cand_nm in wb["sheets_by_name"]:
            gw_sheet = wb["sheets_by_name"][cand_nm]
            break
    if gw_sheet is None:
        for nm_low, sh in wb["sheets_by_name"].items():
            if any(k in nm_low for k in ("gods word", "god's word", "神话选段")):
                gw_sheet = sh
                break

    raw_blocks: List[List[Dict[str, Any]]] = []
    source_sheet_name = ""

    if gw_sheet is not None:
        source_sheet_name = gw_sheet["name"]
        rows = gw_sheet["rows"]
        hdr_idx, col_map = detect_script_columns(rows)
        if not col_map:
            col_map = {"line": 0, "in_time": 1, "out_time": 2, "character": 3, "cn": 4, "en": 5, "target": 6}
        start_idx = hdr_idx + 1 if hdr_idx >= 0 else 0

        cur_blk: List[Dict[str, Any]] = []
        for r_i in range(start_idx, len(rows)):
            raw_r = rows[r_i]
            if not raw_r or not any(str(c.get("value", "") or "").strip() for c in raw_r):
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue

            def _gv(k: str) -> str:
                ci = col_map.get(k)
                return str(raw_r[ci].get("value", "") or "").strip() if (ci is not None and ci < len(raw_r)) else ""

            line_s = _gv("line")
            if line_s.endswith(".0") and line_s[:-2].isdigit():
                line_s = line_s[:-2]
            in_t = _gv("in_time")
            out_t = _gv("out_time")
            char_s = _gv("character")
            cn_s = _gv("cn")
            en_s = _gv("en")
            tgt_s = _gv("target")

            # Skip summary/header banner rows like `神话时长：11分`
            if not line_s and not _TIMECODE_RE.match(in_t) and not cn_s:
                continue
            if "神话时长" in en_s or "神话时长" in cn_s:
                continue

            xref = _crossref_row_with_script(line_s, in_t, out_t, cn_s, script_indices)
            eff_line = xref["line"] if (xref and xref.get("line")) else line_s
            eff_cn = xref["cn"] if (xref and xref.get("cn")) else cn_s
            eff_en = xref["en"] if (xref and xref.get("en")) else en_s
            eff_tgt = xref["target"] if (xref and xref.get("target")) else tgt_s
            eff_adapt = xref.get("adaptation", "") if xref else ""
            eff_flt = xref.get("filter", "") if xref else ""
            eff_char = char_s or (xref.get("character", "") if xref else "")

            row_obj = {
                "line": eff_line or line_s,
                "gw_line": line_s,
                "in_time": in_t or (xref.get("in_time", "") if xref else ""),
                "out_time": out_t or (xref.get("out_time", "") if xref else ""),
                "character": eff_char,
                "cn": eff_cn,
                "cn_t2s": t2s(eff_cn),
                "en": eff_en,
                "target": eff_tgt,
                "adaptation": eff_adapt,
                "filter": eff_flt,
                "is_citation": _is_citation_only_row(eff_cn, eff_en, eff_char),
            }

            # Split contiguous blocks if previous ended with closing quote + citation, or next starts new quote after closing quote
            if cur_blk:
                prev = cur_blk[-1]
                prev_cn_clean = t2s(prev["cn"]).strip()
                cur_cn_clean = t2s(row_obj["cn"]).strip()
                prev_closed = prev["is_citation"] or prev_cn_clean.endswith(("」", "”", "）", ")")) and (
                    "摘自" in prev_cn_clean or "《话" in prev_cn_clean
                )
                if prev_closed and not row_obj["is_citation"]:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                elif (
                    not row_obj["is_citation"]
                    and prev_cn_clean.endswith(("」", "”"))
                    and cur_cn_clean.startswith(("「", "“"))
                ):
                    raw_blocks.append(cur_blk)
                    cur_blk = []

            cur_blk.append(row_obj)
            if row_obj["is_citation"]:
                raw_blocks.append(cur_blk)
                cur_blk = []

        if cur_blk:
            raw_blocks.append(cur_blk)

    # Fallback to Script sheet scan if Gods word/words sheet missing or empty
    if not raw_blocks and script_rows:
        source_sheet_name = script_sh_name or "Script"
        cur_blk = []
        for idx_sr, sr in enumerate(script_rows):
            flt = t2s(sr.get("filter", "")).strip()
            cn_t = sr.get("cn_t2s", "").strip()
            en_s = sr.get("en", "").strip()
            char_low = (sr.get("character") or "").strip().lower()
            is_cit_row = _is_citation_only_row(sr["cn"], sr["en"], sr["character"])

            # Skip non-speech bold movie titles & chapter captions (`Title`, `Caption` without sentence punctuation)
            if char_low in ("title", "caption") and not is_cit_row:
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue

            # Skip bold Bible verses immediately followed by a Bible verse reference row like `（马太福音18:3）`
            if not flt and not is_cit_row:
                is_bible_quote = False
                for look_ahead in range(idx_sr + 1, min(len(script_rows), idx_sr + 4)):
                    nxt_sr = script_rows[look_ahead]
                    nxt_cn = (nxt_sr.get("cn_t2s") or "").strip()
                    nxt_en = (nxt_sr.get("en") or "").strip()
                    nxt_ch = (nxt_sr.get("character") or "").strip().lower()
                    if nxt_ch == "subtitle" and re.search(r"[:：]\s*\d+", nxt_cn + " " + nxt_en) and "《话" not in nxt_cn:
                        is_bible_quote = True
                        break
                    if not (nxt_sr.get("cn_bold") or nxt_sr.get("en_bold")):
                        break
                if is_bible_quote:
                    if cur_blk:
                        raw_blocks.append(cur_blk)
                        cur_blk = []
                    continue

            is_non_god = any(k in flt for k in _NON_GOD_FILTER_KEYWORDS) or ("神话诗歌" in flt and "。" not in cn_t)
            is_god_row = (
                (bool(flt) and not is_non_god)
                or (sr.get("cn_bold") and (sr.get("en_bold") or not en_s) and not is_non_god and bool(cn_t))
                or is_cit_row
                or ("摘自《话在肉身显现》" in cn_t)
                or ("excerpted from the word" in en_s.lower())
            )
            if not is_god_row:
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue
            row_obj = {
                "line": sr["line"],
                "gw_line": sr["line"],
                "in_time": sr["in_time"],
                "out_time": sr["out_time"],
                "character": sr["character"],
                "cn": sr["cn"],
                "cn_t2s": cn_t,
                "en": sr["en"],
                "target": sr["target"],
                "adaptation": sr["adaptation"],
                "filter": sr["filter"],
                "is_citation": is_cit_row,
            }
            if cur_blk:
                prev = cur_blk[-1]
                prev_cn_clean = t2s(prev["cn"]).strip()
                cur_cn_clean = cn_t
                prev_closed = prev["is_citation"] or (
                    prev_cn_clean.endswith(("」", "”", "）", ")"))
                    and ("摘自" in prev_cn_clean or "《话" in prev_cn_clean)
                )
                if prev_closed and not row_obj["is_citation"]:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                elif (
                    not row_obj["is_citation"]
                    and prev_cn_clean.endswith(("」", "”"))
                    and cur_cn_clean.startswith(("「", "“"))
                ):
                    raw_blocks.append(cur_blk)
                    cur_blk = []
            cur_blk.append(row_obj)
            if row_obj["is_citation"]:
                raw_blocks.append(cur_blk)
                cur_blk = []
        if cur_blk:
            raw_blocks.append(cur_blk)

    blocks_out: List[Dict[str, Any]] = []
    skipped_book_mentions = 0
    for blk in raw_blocks:
        if skip_book_mention_dialogue and _is_book_title_dialogue_only(blk):
            skipped_book_mentions += 1
            continue
        content_rows = [r for r in blk if not r["is_citation"]]
        if not content_rows:
            continue
        cit_rows = [r for r in blk if r["is_citation"]]
        cit_hint = ""
        for r in blk:
            h = _extract_citation_hint_from_text(r["cn"], r["en"], r["filter"])
            if h:
                cit_hint = h
                break

        merged_cn_raw = _merge_block_lines_cn([r["cn"] for r in content_rows])
        merged_cn_t2s = _CITATION_TAIL_RE.sub("", t2s(merged_cn_raw)).strip()
        merged_en = _CITATION_TAIL_RE.sub("", _merge_block_lines_space([r["en"] for r in content_rows])).strip()
        merged_tgt = _merge_block_lines_space(
            [(r["adaptation"] or r["target"]) for r in content_rows]
        ).strip()
        line_start = content_rows[0]["line"] or content_rows[0]["in_time"]
        line_end = content_rows[-1]["line"] or content_rows[-1]["out_time"]
        time_range = f"{content_rows[0]['in_time']} ~ {content_rows[-1]['out_time']}".strip(" ~")

        blocks_out.append({
            "block_index": len(blocks_out) + 1,
            "rows": content_rows,
            "citation_rows": cit_rows,
            "citation_hint": cit_hint,
            "line_range": f"{line_start}-{line_end}" if line_start != line_end else line_start,
            "time_range": time_range,
            "merged_cn_raw": merged_cn_raw,
            "merged_cn_t2s": merged_cn_t2s,
            "merged_en": merged_en,
            "merged_target": merged_tgt,
        })

    return {
        "source_sheet": source_sheet_name,
        "blocks": blocks_out,
        "skipped_book_mentions": skipped_book_mentions,
    }


# ---------------------------------------------------------------------------
# 6. Function 6A — 大电影前期排查神话 (Mode A .docx & Mode B .xlsx)
# ---------------------------------------------------------------------------

def _extract_mode_a_docx_blocks(docx_path: Path) -> List[Dict[str, Any]]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        docx_xml_utils._validate_docx_zip(zf)
        xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
    root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
    body = root.find("w:body", NS)
    if body is None:
        return []

    raw_texts: List[str] = []
    tbls = body.findall("w:tbl", NS)
    if tbls:
        for tbl in tbls:
            for tr in tbl.findall("w:tr", NS):
                tcs = tr.findall("w:tc", NS)
                if not tcs:
                    continue
                cn_txt = _sermon_mod._extract_cell_text_accepted(tcs[0]).strip()
                en_txt = _sermon_mod._extract_cell_text_accepted(tcs[1]).strip() if len(tcs) >= 2 else ""
                if cn_txt:
                    raw_texts.append((cn_txt, en_txt))
    else:
        for p in body.findall("w:p", NS):
            txt = "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()
            if txt:
                raw_texts.append((txt, ""))

    blocks: List[Dict[str, Any]] = []
    for idx, item in enumerate(raw_texts, start=1):
        cn_txt, en_txt = item if isinstance(item, tuple) else (item, "")
        cn_t = t2s(cn_txt).strip()
        if not cn_t or _PURE_CITATION_LINE_RE.match(cn_t):
            continue
        if len(normalize_cn_loose_t2s(cn_t)) < 6 and "。" not in cn_t:
            continue
        cit_hint = _extract_citation_hint_from_text(cn_t, en_txt)
        clean_cn = _CITATION_TAIL_RE.sub("", cn_t).strip()
        blocks.append({
            "block_index": len(blocks) + 1,
            "line_range": f"段{idx}",
            "time_range": "",
            "citation_hint": cit_hint,
            "merged_cn_raw": cn_txt,
            "merged_cn_t2s": clean_cn,
            "merged_en": en_txt,
            "merged_target": "",
        })
    return blocks


def _make_movie_shaded_cell(
    width_dxa: int,
    full_text: str,
    used_spans: Sequence[Tuple[int, int]],
    is_english: bool = False,
    font_name: str = "",
) -> ET.Element:
    tc = ET.Element(f"{W}tc")
    tcPr = ET.SubElement(tc, f"{W}tcPr")
    ET.SubElement(tcPr, f"{W}tcW", {f"{W}w": str(width_dxa), f"{W}type": "dxa"})
    ET.SubElement(tcPr, f"{W}vAlign", {f"{W}val": "top"})

    lines = full_text.split("\n") if full_text else [""]
    font_ascii = font_name or ("Georgia" if is_english else "宋体")
    base_rPr = ET.Element(f"{W}rPr")
    ET.SubElement(
        base_rPr,
        f"{W}rFonts",
        {f"{W}ascii": font_ascii, f"{W}hAnsi": font_ascii, f"{W}eastAsia": "宋体", f"{W}cs": font_ascii},
    )
    ET.SubElement(base_rPr, f"{W}sz", {f"{W}val": "24"})
    ET.SubElement(base_rPr, f"{W}szCs", {f"{W}val": "24"})

    for line_txt in lines:
        p = ET.SubElement(tc, f"{W}p")
        pPr = ET.SubElement(p, f"{W}pPr")
        ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
        ET.SubElement(
            pPr,
            f"{W}spacing",
            {f"{W}before": "0", f"{W}after": "0", f"{W}line": "400", f"{W}lineRule": "exact"},
        )
        ET.SubElement(pPr, f"{W}ind", {f"{W}firstLine": "480"})
        ET.SubElement(pPr, f"{W}jc", {f"{W}val": "both"})
        if line_txt:
            p.append(docx_xml_utils.make_run(line_txt, base_rPr=base_rPr))

    if used_spans and full_text:
        hl_tuples = [(s, e, MOVIE_SHD_MARK) for s, e in used_spans if e > s]
        if hl_tuples:
            docx_xml_utils.apply_highlights_to_col3_cell(tc, hl_tuples)
    return tc


def render_movie_shaded_docx(
    para_records: Sequence[Dict[str, Any]],
    out_path: Path,
    include_target_col: bool = False,
    target_font: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")

    sorted_records = sorted(para_records, key=lambda rec: rec["row"]["sort_key"])
    grouped: List[Tuple[str, List[Dict[str, Any]]]] = []
    title_idx: Dict[str, int] = {}
    for rec in sorted_records:
        art_t = rec["row"]["article_title"]
        if art_t not in title_idx:
            title_idx[art_t] = len(grouped)
            grouped.append((art_t, []))
        grouped[title_idx[art_t]][1].append(rec)

    has_tri = include_target_col and any(rec["row"].get("target_text") for rec in sorted_records)
    col_w = (3640, 5460, 5460) if has_tri else (5828, 8742)

    for g_i, (art_title, items) in enumerate(grouped):
        body.append(_sermon_mod._make_article_heading_paragraph(art_title, space_before=60 if g_i == 0 else 200))
        tbl = _sermon_mod._make_bordered_table(col_w)
        for rec in items:
            row = rec["row"]
            tr = ET.SubElement(tbl, f"{W}tr")
            tr.append(
                _make_movie_shaded_cell(
                    width_dxa=col_w[0],
                    full_text=row["cn_text"],
                    used_spans=rec["merged_zh_spans"],
                    is_english=False,
                )
            )
            tr.append(
                _make_movie_shaded_cell(
                    width_dxa=col_w[1],
                    full_text=row["en_text"],
                    used_spans=rec["merged_en_spans"],
                    is_english=True,
                )
            )
            if has_tri:
                tr.append(
                    _make_movie_shaded_cell(
                        width_dxa=col_w[2],
                        full_text=row.get("target_text", ""),
                        used_spans=(),
                        is_english=False,
                        font_name=target_font,
                    )
                )
        body.append(tbl)

    if not grouped:
        body.append(_sermon_mod._make_article_heading_paragraph("未在所选稿件中匹配到总库神话段落", space_before=60))

    body.append(ET.Element(f"{W}p"))
    _sermon_mod._append_landscape_sectpr(body)
    return _sermon_mod._write_standard_word_package(out_path, doc_root)


def run_movie_god_words_pipeline(
    script_path: Union[str, Path],
    master_or_lib_path: Union[str, Path],
    output_dir: Union[str, Path],
    mode: str = "auto",
    lang: str = "AUTO",
    run_scattered_rev: bool = False,
    trilingual_lib_dir: Union[str, Path] = "",
    export_trilingual_copy: bool = True,
    api_key: Any = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    enable_ai: bool = True,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Function 6A — 大电影前期排查神话:
      - Mode A (`docx`): 已有中文选段 `.docx` -> 匹配中英总库 / 三语总库 -> 输出 `#DDEBF7` 标色底稿
      - Mode B (`xlsx`): 电影分行 `.xlsx` -> 提取 `Gods word`/`Gods words`/`Script` 神话块 -> T2S 合并 -> 匹配总库 -> 输出 `#DDEBF7` 标色底稿 (+ 可选三语对照稿 & 一键零散改点)
    """
    t0 = time.perf_counter()
    inp_p = Path(script_path).resolve()
    master_p = Path(master_or_lib_path).resolve()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")

    if not inp_p.is_file():
        raise FileNotFoundError(f"找不到电影原稿文件：{inp_p}")
    if not master_p.exists():
        raise FileNotFoundError(f"找不到神话总库路径：{master_p}")

    eff_mode = (mode or "auto").strip().lower()
    if eff_mode == "auto":
        eff_mode = "docx" if inp_p.suffix.lower() == ".docx" else "xlsx"

    if progress_fn:
        progress_fn(8.0, "正在解析电影剧本提取神话选段...")
    if eff_mode == "docx":
        blocks = _extract_mode_a_docx_blocks(inp_p)
        src_sheet = "Word段落"
    else:
        ext_res = extract_script_god_words_blocks(inp_p)
        blocks = ext_res["blocks"]
        src_sheet = ext_res["source_sheet"]
    if log_fn:
        log_fn(f"🎬 电影剧本提取完成（模式 {eff_mode.upper()} / 来源 {src_sheet}）：共提取 {len(blocks)} 处神话段落")

    if progress_fn:
        progress_fn(22.0, "正在加载神话总库索引...")
    lib_idx = load_trilingual_library_index(master_p, log_fn=log_fn)

    if progress_fn:
        progress_fn(45.0, "正在比对 T2S 文本并定位总库底纹范围...")
    para_map: Dict[str, Dict[str, Any]] = {}
    matched_blocks: List[Dict[str, Any]] = []
    unmatched_blocks: List[Dict[str, Any]] = []

    for blk in blocks:
        m_res = match_block_to_library(
            zh_text=blk["merged_cn_t2s"],
            en_text=blk.get("merged_en", ""),
            citation_hint=blk.get("citation_hint", ""),
            lib_idx=lib_idx,
        )
        if m_res is None:
            unmatched_blocks.append(blk)
            if log_fn:
                log_fn(f"  ⚠️ 未匹配段落 [{blk['line_range']}]：{blk['merged_cn_t2s'][:45]}...")
            continue

        row = m_res["row"]
        pk = row["para_key"]
        if pk not in para_map:
            para_map[pk] = {
                "row": row,
                "zh_spans": [],
                "en_spans": [],
                "blocks": [],
            }
        para_map[pk]["zh_spans"].extend(m_res["zh_spans"])
        para_map[pk]["en_spans"].extend(m_res["en_spans"])
        para_map[pk]["blocks"].append(blk)
        matched_blocks.append({"block": blk, "match": m_res})

    para_records: List[Dict[str, Any]] = []
    for rec in para_map.values():
        para_records.append({
            "row": rec["row"],
            "merged_zh_spans": _sermon_mod._merge_intervals(rec["zh_spans"]),
            "merged_en_spans": _sermon_mod._merge_intervals(rec["en_spans"]),
            "blocks": rec["blocks"],
        })

    if progress_fn:
        progress_fn(68.0, "正在生成 #DDEBF7 标色中英排查底稿...")

    safe_stem = docx_xml_utils.sanitize_filename_part(inp_p.stem, fallback="MovieScript", max_len=90)
    shaded_cn_en_path = render_movie_shaded_docx(
        para_records=para_records,
        out_path=out_d / f"{safe_stem}_中英神话排查底稿_{eff_date}.docx",
        include_target_col=False,
    )
    saved_files: List[str] = [str(shaded_cn_en_path)]

    shaded_tri_path: Optional[Path] = None
    if export_trilingual_copy and lib_idx.has_trilingual:
        shaded_tri_path = render_movie_shaded_docx(
            para_records=para_records,
            out_path=out_d / f"{safe_stem}_三语神话排查底稿_{eff_date}.docx",
            include_target_col=True,
        )
        saved_files.append(str(shaded_tri_path))

    unmatched_xlsx_path: Optional[Path] = None
    if unmatched_blocks:
        um_rows: List[Tuple[Sequence[Any], int]] = [
            (("序号", "行号/位置", "时间码", "出处提示", "剧本中文 (T2S)", "剧本英文"), 1)
        ]
        for ui, ub in enumerate(unmatched_blocks, start=1):
            um_rows.append(
                (
                    (
                        str(ui),
                        ub.get("line_range", ""),
                        ub.get("time_range", ""),
                        ub.get("citation_hint", ""),
                        ub.get("merged_cn_t2s", ""),
                        ub.get("merged_en", ""),
                    ),
                    4,
                )
            )
        unmatched_xlsx_path = write_xlsx_workbook(
            out_d / f"{safe_stem}_未匹配神话报告_{eff_date}.xlsx",
            [{"name": "未匹配神话清单", "rows": um_rows, "col_widths": (8, 16, 22, 26, 55, 55)}],
        )
        saved_files.append(str(unmatched_xlsx_path))

    scattered_res: Optional[Dict[str, Any]] = None
    eff_tri_dir = Path(trilingual_lib_dir).resolve() if str(trilingual_lib_dir or "").strip() else (
        master_p if (master_p.is_dir() and lib_idx.has_trilingual) else None
    )
    if run_scattered_rev and eff_tri_dir is not None and eff_tri_dir.is_dir() and para_records:
        if progress_fn:
            progress_fn(78.0, "正在一键调用零散改点流水线生成三语改点稿...")
        if log_fn:
            log_fn(f"🔄 正在串联【零散改点一键整理】：三语总库 {eff_tri_dir.name}")
        rev_out_dir = out_d / "零散改点输出"
        scattered_res = _pipeline_mod.run_oneclick_pipeline(
            input_docx=shaded_cn_en_path,
            library_dir=str(eff_tri_dir),
            output_dir=str(rev_out_dir),
            api_key=api_key,
            model=model,
            api_mode=api_mode,
            rotation_mode=rotation_mode,
            lang=lang or "AUTO",
            doc_name=safe_stem,
            dual_outputs=True,
            enable_ai=enable_ai,
            date_str=eff_date,
            log_fn=log_fn,
            progress_fn=progress_fn,
        )
        for sf in scattered_res.get("step2_files") or ():
            if sf and Path(sf).is_file():
                saved_files.append(str(sf))

    if progress_fn:
        progress_fn(100.0, "6A 大电影排查神话完成")
    if log_fn:
        log_fn(
            f"✅ 6A 完成：提取 {len(blocks)} 处，成功匹配 {len(matched_blocks)} 处（合并为 {len(para_records)} 个总库段落），"
            f"未匹配 {len(unmatched_blocks)} 处，耗时 {time.perf_counter() - t0:.2f}s"
        )

    return {
        "mode": eff_mode,
        "total_blocks": len(blocks),
        "matched_blocks": len(matched_blocks),
        "matched_paragraphs": len(para_records),
        "unmatched_blocks": len(unmatched_blocks),
        "shaded_cn_en_path": str(shaded_cn_en_path),
        "shaded_trilingual_path": str(shaded_tri_path) if shaded_tri_path else "",
        "unmatched_report_path": str(unmatched_xlsx_path) if unmatched_xlsx_path else "",
        "scattered_result": scattered_res,
        "saved_files": saved_files,
        "elapsed_sec": round(time.perf_counter() - t0, 2),
    }


# ---------------------------------------------------------------------------
# 7. Function 6B — 大电影圣经经文提取与《圣经库》匹配
# ---------------------------------------------------------------------------

_BIBLE_BOOKS: List[Tuple[str, Tuple[str, ...]]] = [
    ("gen", ("创世记", "创", "genesis", "gen")),
    ("exod", ("出埃及记", "出", "exodus", "exod", "ex")),
    ("lev", ("利未记", "利", "leviticus", "lev")),
    ("num", ("民数记", "民", "numbers", "num")),
    ("deut", ("申命记", "申", "deuteronomy", "deut")),
    ("josh", ("约书亚记", "书", "joshua", "josh")),
    ("judg", ("士师记", "士", "judges", "judg")),
    ("ruth", ("路得记", "得", "ruth")),
    ("1sam", ("撒母耳记上", "撒上", "1samuel", "1sam")),
    ("2sam", ("撒母耳记下", "撒下", "2samuel", "2sam")),
    ("1kgs", ("列王纪上", "王上", "1kings", "1kgs")),
    ("2kgs", ("列王纪下", "王下", "2kings", "2kgs")),
    ("1chr", ("历代志上", "代上", "1chronicles", "1chr")),
    ("2chr", ("历代志下", "代下", "2chronicles", "2chr")),
    ("ezra", ("以斯拉记", "拉", "ezra")),
    ("neh", ("尼希米记", "尼", "nehemiah", "neh")),
    ("esth", ("以斯帖记", "斯", "esther", "esth")),
    ("job", ("约伯记", "伯", "job")),
    ("ps", ("诗篇", "诗", "psalms", "psalm", "ps")),
    ("prov", ("箴言", "箴", "proverbs", "prov")),
    ("eccl", ("传道书", "传", "ecclesiastes", "eccl")),
    ("song", ("雅歌", "歌", "songofsolomon", "song")),
    ("isa", ("以赛亚书", "赛", "isaiah", "isa")),
    ("jer", ("耶利米书", "耶", "jeremiah", "jer")),
    ("lam", ("耶利米哀歌", "哀", "lamentations", "lam")),
    ("ezek", ("以西结书", "结", "ezekiel", "ezek")),
    ("dan", ("但以理书", "但", "daniel", "dan")),
    ("hos", ("何西阿书", "何", "hosea", "hos")),
    ("joel", ("约珥书", "珥", "joel")),
    ("amos", ("阿摩司书", "摩", "amos")),
    ("obad", ("俄巴底亚书", "俄", "obadiah", "obad")),
    ("jonah", ("约拿书", "拿", "jonah")),
    ("mic", ("弥迦书", "弥", "micah", "mic")),
    ("nah", ("那鸿书", "鸿", "nahum", "nah")),
    ("hab", ("哈巴谷书", "哈", "habakkuk", "hab")),
    ("zeph", ("西番雅书", "番", "zephaniah", "zeph")),
    ("hag", ("哈该书", "该", "haggai", "hag")),
    ("zech", ("撒迦利亚书", "亚", "zechariah", "zech")),
    ("mal", ("玛拉基书", "玛", "malachi", "mal")),
    ("matt", ("马太福音", "太", "matthew", "matt", "mt")),
    ("mark", ("马可福音", "可", "mark", "mk")),
    ("luke", ("路加福音", "路", "luke", "lk")),
    ("john", ("约翰福音", "约", "john", "jn")),
    ("acts", ("使徒行传", "徒", "acts")),
    ("rom", ("罗马书", "罗", "romans", "rom")),
    ("1cor", ("哥林多前书", "林前", "1corinthians", "1cor")),
    ("2cor", ("哥林多后书", "林后", "2corinthians", "2cor")),
    ("gal", ("加拉太书", "加", "galatians", "gal")),
    ("eph", ("以弗所书", "弗", "ephesians", "eph")),
    ("phil", ("腓立比书", "腓", "philippians", "phil")),
    ("col", ("歌罗西书", "西", "colossians", "col")),
    ("1thess", ("帖撒罗尼迦前书", "帖前", "1thessalonians", "1thess")),
    ("2thess", ("帖撒罗尼迦后书", "帖后", "2thessalonians", "2thess")),
    ("1tim", ("提摩太前书", "提前", "1timothy", "1tim")),
    ("2tim", ("提摩太后书", "提后", "2timothy", "2tim")),
    ("titus", ("提多书", "多", "titus")),
    ("phlm", ("腓利门书", "门", "philemon", "phlm")),
    ("heb", ("希伯来书", "来", "hebrews", "heb")),
    ("jas", ("雅各书", "雅", "james", "jas")),
    ("1pet", ("彼得前书", "彼前", "1peter", "1pet")),
    ("2pet", ("彼得后书", "彼后", "2peter", "2pet")),
    ("1jn", ("约翰一书", "约一", "1john", "1jn")),
    ("2jn", ("约翰二书", "约二", "2john", "2jn")),
    ("3jn", ("约翰三书", "约三", "3john", "3jn")),
    ("jude", ("犹大书", "犹", "jude")),
    ("rev", ("启示录", "启", "revelation", "rev")),
]

_BOOK_ALIAS_TO_CODE: Dict[str, str] = {}
for _bk_code, _bk_aliases in _BIBLE_BOOKS:
    for _al in _bk_aliases:
        _BOOK_ALIAS_TO_CODE[_al] = _bk_code

_ALL_BOOK_NAMES_SORTED = sorted(_BOOK_ALIAS_TO_CODE.keys(), key=len, reverse=True)
_BIBLE_REF_PATTERN = re.compile(
    r"("
    + "|".join(re.escape(k) for k in _ALL_BOOK_NAMES_SORTED)
    + r")\s*(\d+)\s*[:：]\s*(\d+)(?:\s*[-–—~～,，]\s*(\d+))?",
    re.IGNORECASE,
)


def parse_bible_reference(text: str) -> Optional[Tuple[str, int, int, int, str]]:
    """Parse `(book_code, chapter, verse_start, verse_end, raw_match)` from text (T2S + EN)."""
    norm_txt = re.sub(r"\s+", " ", t2s(text or "")).strip()
    norm_compact = re.sub(r"(?<=[123])\s+(?=[A-Za-z])", "", norm_txt)
    m = _BIBLE_REF_PATTERN.search(norm_compact)
    if not m:
        return None
    raw_bk = m.group(1).lower().replace(" ", "")
    bk_code = _BOOK_ALIAS_TO_CODE.get(raw_bk, "")
    if not bk_code:
        return None
    chap = int(m.group(2))
    v_start = int(m.group(3))
    v_end = int(m.group(4)) if m.group(4) else v_start
    if v_end < v_start:
        v_end = v_start
    return bk_code, chap, v_start, v_end, m.group(0).strip()


def _split_sentences_keep_raw(text: str) -> List[str]:
    """Split text into sentence strings keeping original punctuation."""
    s = (text or "").strip()
    if not s:
        return []
    parts = re.split(r"(?<=[。？！?!；;.\n])(?:[”’\"'」』）\)]*\s*)", s)
    return [p.strip() for p in parts if p and p.strip()]


def _strip_introducer_and_quotes(cn_text: str) -> Tuple[str, bool]:
    s = t2s(cn_text or "").strip()
    s = _CITATION_TAIL_RE.sub("", s).strip()
    had_intro = False
    m = _INTRODUCER_CN_RE.match(s)
    if m:
        s = s[m.end():].strip()
        had_intro = True
    s_stripped = s.strip(_OUTER_QUOTE_CHARS).strip()
    if s_stripped != s:
        s = s_stripped
    return s, had_intro


def extract_script_bible_blocks(input_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """Extract Bible verse blocks from `Bible verses` sheet, `Script` sheet, or `.docx`."""
    p = Path(input_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到剧本文档：{p}")

    if p.suffix.lower() == ".docx":
        with zipfile.ZipFile(p, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
        blocks: List[Dict[str, Any]] = []
        for idx, para in enumerate(root.findall(".//w:p", NS), start=1):
            txt = "".join(t.text or "" for t in para.findall(".//w:t", NS)).strip()
            if not txt:
                continue
            ref = parse_bible_reference(txt)
            if ref is not None:
                clean_cn = _BIBLE_REF_PATTERN.sub("", t2s(txt)).strip(" （()）")
                blocks.append({
                    "block_index": len(blocks) + 1,
                    "line_range": f"段{idx}",
                    "time_range": "",
                    "cn_raw": txt,
                    "cn_t2s": clean_cn,
                    "en_raw": "",
                    "target_raw": "",
                    "citation_text": ref[4],
                    "parsed_ref": ref[:4],
                })
        return blocks

    wb = read_xlsx_workbook(p, include_hidden=False)
    _, script_indices = _build_script_crossref_indices(wb)
    bv_sheet = None
    for cand_nm in ("bible verses", "bible verse", "bible", "圣经经文", "圣经"):
        if cand_nm in wb["sheets_by_name"]:
            bv_sheet = wb["sheets_by_name"][cand_nm]
            break

    raw_blocks: List[List[Dict[str, Any]]] = []
    if bv_sheet is not None:
        rows = bv_sheet["rows"]
        hdr_idx, col_map = detect_script_columns(rows)
        if not col_map:
            col_map = {"line": 0, "in_time": 1, "out_time": 2, "character": 3, "cn": 4, "en": 5, "target": 6}
        start_idx = hdr_idx + 1 if hdr_idx >= 0 else 0
        cur_blk: List[Dict[str, Any]] = []
        for r_i in range(start_idx, len(rows)):
            raw_r = rows[r_i]
            if not raw_r or not any(str(c.get("value", "") or "").strip() for c in raw_r):
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue

            def _gv(k: str) -> str:
                ci = col_map.get(k)
                return str(raw_r[ci].get("value", "") or "").strip() if (ci is not None and ci < len(raw_r)) else ""

            line_s = _gv("line")
            if line_s.endswith(".0") and line_s[:-2].isdigit():
                line_s = line_s[:-2]
            in_t = _gv("in_time")
            out_t = _gv("out_time")
            char_s = _gv("character")
            cn_s = _gv("cn")
            en_s = _gv("en")
            tgt_s = _gv("target")
            if not line_s and not _TIMECODE_RE.match(in_t) and not cn_s:
                continue

            xref = _crossref_row_with_script(line_s, in_t, out_t, cn_s, script_indices)
            eff_cn = xref["cn"] if (xref and xref.get("cn")) else cn_s
            eff_en = xref["en"] if (xref and xref.get("en")) else en_s
            eff_tgt = (xref.get("adaptation") or xref.get("target")) if xref else tgt_s
            ref_info = parse_bible_reference(eff_cn) or parse_bible_reference(eff_en)
            is_cit = bool(ref_info and len(normalize_cn_loose_t2s(eff_cn)) <= 16)

            row_obj = {
                "line": (xref["line"] if xref and xref.get("line") else line_s),
                "in_time": in_t,
                "out_time": out_t,
                "character": char_s,
                "cn": eff_cn,
                "en": eff_en,
                "target": eff_tgt,
                "ref_info": ref_info,
                "is_citation": is_cit,
            }
            cur_blk.append(row_obj)
            if is_cit:
                raw_blocks.append(cur_blk)
                cur_blk = []
        if cur_blk:
            raw_blocks.append(cur_blk)
    else:
        script_rows, _ = _build_script_crossref_indices(wb)
        cur_blk = []
        for sr in script_rows:
            flt = t2s(sr.get("filter", "")).strip()
            ref_info = parse_bible_reference(sr["cn"]) or parse_bible_reference(sr["en"])
            if "圣经" not in flt and ref_info is None:
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue
            is_cit = bool(ref_info and len(normalize_cn_loose_t2s(sr["cn"])) <= 16)
            cur_blk.append({
                "line": sr["line"],
                "in_time": sr["in_time"],
                "out_time": sr["out_time"],
                "character": sr["character"],
                "cn": sr["cn"],
                "en": sr["en"],
                "target": sr["adaptation"] or sr["target"],
                "ref_info": ref_info,
                "is_citation": is_cit,
            })
            if is_cit:
                raw_blocks.append(cur_blk)
                cur_blk = []
        if cur_blk:
            raw_blocks.append(cur_blk)

    blocks_out: List[Dict[str, Any]] = []
    for blk in raw_blocks:
        cit_ref = None
        cit_text = ""
        for r in reversed(blk):
            if r.get("ref_info"):
                cit_ref = r["ref_info"][:4]
                cit_text = r["ref_info"][4]
                break
        content_rows = [r for r in blk if not r["is_citation"]]
        if not content_rows:
            content_rows = blk
        merged_cn = _merge_block_lines_cn([r["cn"] for r in content_rows])
        merged_cn_t2s = t2s(merged_cn).strip()
        # Strip inline citation if embedded in last content row
        merged_cn_t2s = re.sub(r"[（\(]\s*" + re.escape(cit_text) + r"\s*[）\)]\s*$", "", merged_cn_t2s).strip() if cit_text else merged_cn_t2s
        merged_en = _merge_block_lines_space([r["en"] for r in content_rows])
        merged_tgt = _merge_block_lines_space([r["target"] for r in content_rows])
        l0 = content_rows[0]["line"] or content_rows[0]["in_time"]
        l1 = blk[-1]["line"] or blk[-1]["out_time"]
        blocks_out.append({
            "block_index": len(blocks_out) + 1,
            "line_range": f"{l0}-{l1}" if l0 != l1 else l0,
            "time_range": f"{content_rows[0]['in_time']} ~ {blk[-1]['out_time']}".strip(" ~"),
            "cn_raw": merged_cn,
            "cn_t2s": merged_cn_t2s,
            "en_raw": merged_en,
            "target_raw": merged_tgt,
            "citation_text": cit_text,
            "parsed_ref": cit_ref,
        })
    return blocks_out


def load_bible_library_entries(bible_lib_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Load user-provided《圣经库》(`.xlsx` or `.docx` 3-col CN/EN/Target or 4-col Ref/CN/EN/Target).
    """
    p = Path(bible_lib_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到《圣经库》文件：{p}")

    raw_records: List[Tuple[str, str, str, str]] = []
    if p.suffix.lower() == ".docx":
        with zipfile.ZipFile(p, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
        for tr in root.findall(".//w:tbl/w:tr", NS):
            tcs = tr.findall("w:tc", NS)
            if len(tcs) < 3:
                continue
            cols = [_sermon_mod._extract_cell_text_accepted(tc).strip() for tc in tcs]
            if len(cols) >= 4 and parse_bible_reference(cols[0]) is not None:
                raw_records.append((cols[0], cols[1], cols[2], cols[3]))
            else:
                raw_records.append(("", cols[0], cols[1], cols[2]))
    else:
        wb = read_xlsx_workbook(p, include_hidden=False)
        for sh in wb["sheets"]:
            rows = sh["rows"]
            if not rows:
                continue
            hdr_idx, col_map = detect_script_columns(rows)
            # Also detect explicit Ref column if present
            ref_ci = None
            if hdr_idx >= 0:
                for ci, cell in enumerate(rows[hdr_idx]):
                    tok = _clean_header_token(str(cell.get("value", "") or ""))
                    if tok in ("ref", "reference", "出处", "经文出处", "章节", "节", "书卷", "citation"):
                        ref_ci = ci
                        break
            start_i = hdr_idx + 1 if hdr_idx >= 0 else 0
            for r in rows[start_i:]:
                vals = [str(c.get("value", "") or "").strip() for c in r]
                if not any(vals):
                    continue
                if hdr_idx >= 0 and "cn" in col_map:
                    cn_v = vals[col_map["cn"]] if col_map["cn"] < len(vals) else ""
                    en_v = vals[col_map["en"]] if ("en" in col_map and col_map["en"] < len(vals)) else ""
                    tg_v = vals[col_map["target"]] if ("target" in col_map and col_map["target"] < len(vals)) else ""
                    rf_v = vals[ref_ci] if (ref_ci is not None and ref_ci < len(vals)) else ""
                else:
                    if len(vals) >= 4 and parse_bible_reference(vals[0]) is not None:
                        rf_v, cn_v, en_v, tg_v = vals[0], vals[1], vals[2], vals[3]
                    elif len(vals) >= 3:
                        rf_v, cn_v, en_v, tg_v = "", vals[0], vals[1], vals[2]
                    elif len(vals) == 2:
                        rf_v, cn_v, en_v, tg_v = "", vals[0], "", vals[1]
                    else:
                        continue
                # Skip accidental header text
                if _clean_header_token(cn_v) in ("chinese", "中文", "cn", "经文"):
                    continue
                if cn_v:
                    raw_records.append((rf_v, cn_v, en_v, tg_v))

    entries: List[Dict[str, Any]] = []
    for ref_s, cn_s, en_s, tgt_s in raw_records:
        parsed = parse_bible_reference(ref_s) or parse_bible_reference(cn_s) or parse_bible_reference(en_s)
        cn_clean, _ = _strip_introducer_and_quotes(cn_s)
        entries.append({
            "ref_raw": ref_s or (parsed[4] if parsed else ""),
            "parsed_ref": parsed[:4] if parsed else None,
            "cn_raw": cn_s,
            "cn_t2s": t2s(cn_s),
            "cn_core": cn_clean,
            "cn_loose": normalize_cn_loose_t2s(cn_s),
            "cn_core_loose": normalize_cn_loose_t2s(cn_clean),
            "en_raw": en_s,
            "target_raw": tgt_s,
        })

    # Synthesize contiguous verse-range combinations (2..6 verses) for single-verse entries
    by_book_chap: Dict[Tuple[str, int], List[Dict[str, Any]]] = {}
    for ent in entries:
        pr = ent["parsed_ref"]
        if pr is not None and pr[2] == pr[3]:
            by_book_chap.setdefault((pr[0], pr[1]), []).append(ent)

    synthesized: List[Dict[str, Any]] = []
    for (bk, ch), ch_list in by_book_chap.items():
        ch_list.sort(key=lambda e: e["parsed_ref"][2])
        for i in range(len(ch_list)):
            for span_len in range(2, 7):
                if i + span_len > len(ch_list):
                    break
                sub = ch_list[i : i + span_len]
                # Ensure consecutive verse numbers
                ok_seq = all(sub[k]["parsed_ref"][2] + 1 == sub[k + 1]["parsed_ref"][2] for k in range(len(sub) - 1))
                if not ok_seq:
                    break
                v0 = sub[0]["parsed_ref"][2]
                v1 = sub[-1]["parsed_ref"][2]
                comb_cn = "".join(x["cn_raw"] for x in sub)
                comb_en = " ".join(x["en_raw"] for x in sub if x["en_raw"])
                comb_tg = " ".join(x["target_raw"] for x in sub if x["target_raw"])
                comb_core, _ = _strip_introducer_and_quotes(comb_cn)
                synthesized.append({
                    "ref_raw": f"{bk} {ch}:{v0}-{v1}",
                    "parsed_ref": (bk, ch, v0, v1),
                    "cn_raw": comb_cn,
                    "cn_t2s": t2s(comb_cn),
                    "cn_core": comb_core,
                    "cn_loose": normalize_cn_loose_t2s(comb_cn),
                    "cn_core_loose": normalize_cn_loose_t2s(comb_core),
                    "en_raw": comb_en,
                    "target_raw": comb_tg,
                })

    return entries + synthesized


def _attempt_sentence_extract_bible(
    script_cn_core: str,
    lib_cn: str,
    lib_en: str,
    lib_target: str,
) -> Tuple[str, str, bool, str]:
    """
    When library verse has more sentences/clauses than the script (`库比中文多`),
    attempt unambiguous sentence-level extraction for EN and Target Language.
    Returns `(extracted_en, extracted_target, extracted_ok, note)`.
    """
    q_loose = normalize_cn_loose_t2s(script_cn_core)
    if not q_loose:
        return lib_en, lib_target, False, "未截取（保持全条圣经库译文）"

    # Case A: Library has an introducer prefix or extra sentence, and sentences align 1-to-1
    lib_cn_sents = _split_sentences_keep_raw(t2s(lib_cn))
    lib_en_sents = _split_sentences_keep_raw(lib_en)
    lib_tg_sents = _split_sentences_keep_raw(lib_target)

    if len(lib_cn_sents) > 1 and len(lib_cn_sents) == len(lib_en_sents) == len(lib_tg_sents):
        matched_idxs: List[int] = []
        for idx, cs in enumerate(lib_cn_sents):
            cs_core, _ = _strip_introducer_and_quotes(cs)
            cs_l = normalize_cn_loose_t2s(cs_core)
            if not cs_l:
                continue
            if cs_l in q_loose or q_loose in cs_l:
                matched_idxs.append(idx)
            else:
                sim = difflib.SequenceMatcher(None, cs_l, q_loose, autojunk=False).ratio()
                if sim >= 0.78:
                    matched_idxs.append(idx)
        if matched_idxs and len(matched_idxs) < len(lib_cn_sents):
            ext_en = " ".join(lib_en_sents[i] for i in matched_idxs)
            ext_tg = " ".join(lib_tg_sents[i] for i in matched_idxs)
            return ext_en, ext_tg, True, f"已按句号边界精确截取第 {','.join(str(i + 1) for i in matched_idxs)}/{len(lib_cn_sents)} 句"

    # Case B: Single Chinese sentence where library begins with narrative introducer (`从那时候，耶稣就传起道来，说：“...`)
    lib_core, lib_had_intro = _strip_introducer_and_quotes(lib_cn)
    if lib_had_intro and normalize_cn_loose_t2s(lib_core) == q_loose:
        en_core = _INTRODUCER_EN_RE.sub("", lib_en).strip().strip(_OUTER_QUOTE_CHARS).strip()
        # Strip target introducer up to first colon + quote if unambiguous
        m_tg = re.match(r'^[^:„"“]{2,60}:\s*[„"“]?(.+?)[”"]?\s*$', lib_target.strip())
        if en_core and m_tg:
            return en_core, m_tg.group(1).strip(), True, "已剥离库句首叙述引导语精确截取"

    return lib_en, lib_target, False, "句数/断句无法一对一消歧，已附完整《圣经库》条文供人工复核"


def match_bible_block_to_library(
    blk: Dict[str, Any],
    entries: Sequence[Dict[str, Any]],
    enable_sentence_extract: bool = True,
) -> Dict[str, Any]:
    scr_cn_t2s = blk["cn_t2s"]
    scr_core, scr_had_intro = _strip_introducer_and_quotes(scr_cn_t2s)
    scr_loose = normalize_cn_loose_t2s(scr_cn_t2s)
    scr_core_loose = normalize_cn_loose_t2s(scr_core)
    scr_ref = blk.get("parsed_ref")

    best_entry: Optional[Dict[str, Any]] = None
    best_score = 0.0

    for ent in entries:
        ref_bonus = 0.0
        if scr_ref is not None and ent["parsed_ref"] is not None:
            if scr_ref == ent["parsed_ref"]:
                ref_bonus = 0.45
            elif scr_ref[0] == ent["parsed_ref"][0] and scr_ref[1] == ent["parsed_ref"][1]:
                if not (scr_ref[3] < ent["parsed_ref"][2] or scr_ref[2] > ent["parsed_ref"][3]):
                    ref_bonus = 0.25

        el = ent["cn_core_loose"] or ent["cn_loose"]
        if not el or not scr_core_loose:
            if ref_bonus >= 0.45:
                sc = ref_bonus
            else:
                continue
        else:
            if el == scr_core_loose:
                sim = 1.0
            elif scr_core_loose in el or el in scr_core_loose:
                sim = min(len(scr_core_loose), len(el)) / max(len(scr_core_loose), len(el))
                # Boost containment when ref matches or long overlap
                sim = 0.72 + 0.28 * sim
            else:
                sim = difflib.SequenceMatcher(None, scr_core_loose, el, autojunk=False).ratio()
            sc = sim + ref_bonus

        if sc > best_score:
            best_score = sc
            best_entry = ent

    if best_entry is None or best_score < 0.56:
        return {
            "status": "未找到",
            "entry": None,
            "extracted_en": "",
            "extracted_target": "",
            "note": "《圣经库》中未找到匹配经文",
            "score": round(best_score, 4),
        }

    lib_cn = best_entry["cn_t2s"]
    lib_core = best_entry["cn_core"]
    lib_loose = best_entry["cn_loose"]
    lib_core_loose = best_entry["cn_core_loose"]
    lib_en = best_entry["en_raw"]
    lib_tgt = best_entry["target_raw"]

    scr_sents = split_cn_sentences(scr_core)
    lib_sents = split_cn_sentences(lib_core)

    # Determine exact status
    if normalize_cn_t2s(scr_cn_t2s) == normalize_cn_t2s(lib_cn):
        status = "完全一致"
        ext_en, ext_tgt, note = lib_en, lib_tgt, "中文字句完全一致"
    elif scr_core_loose == lib_core_loose:
        status = "标点或前缀差异"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = "核心字词一致（仅含引语前缀如「主耶稣说：」或标点/引号差异）"
    elif (scr_core_loose in lib_core_loose and len(lib_core_loose) > len(scr_core_loose) + 2) or (
        len(lib_sents) > len(scr_sents) and len(scr_core_loose) < len(lib_core_loose)
    ):
        status = "库比中文多"
        if enable_sentence_extract:
            ext_en, ext_tgt, ok_ex, ex_note = _attempt_sentence_extract_bible(scr_core, lib_cn, lib_en, lib_tgt)
            note = f"《圣经库》包含更多字句（库 {len(lib_sents)} 句 vs 剧本 {len(scr_sents)} 句）；{ex_note}"
        else:
            ext_en, ext_tgt = lib_en, lib_tgt
            note = f"《圣经库》包含更多字句（库 {len(lib_sents)} 句 vs 剧本 {len(scr_sents)} 句）"
    elif (lib_core_loose in scr_core_loose and len(scr_core_loose) > len(lib_core_loose) + 2) or (
        len(scr_sents) > len(lib_sents) and len(scr_core_loose) > len(lib_core_loose)
    ):
        status = "库比中文少"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = f"剧本引用多于《圣经库》单条范围（剧本 {len(scr_sents)} 句 vs 库 {len(lib_sents)} 句），需核对漏句"
    elif scr_loose != lib_loose and difflib.SequenceMatcher(None, scr_core_loose, lib_core_loose).ratio() >= 0.88:
        status = "标点或前缀差异"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = "存在前缀、标点或个别虚词差异"
    else:
        status = "库比中文多" if len(lib_core_loose) > len(scr_core_loose) else "库比中文少"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = f"相似度 {best_score:.2f}，请人工核对经文边界"

    return {
        "status": status,
        "entry": best_entry,
        "extracted_en": ext_en,
        "extracted_target": ext_tgt,
        "note": note,
        "score": round(best_score, 4),
    }


def _render_bible_trilingual_docx(
    matched_items: Sequence[Dict[str, Any]],
    out_path: Path,
    target_font: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    col_w = (4368, 5096, 5096)  # 3 columns on Landscape A4 (14560 dxa)

    for idx, item in enumerate(matched_items):
        blk = item["block"]
        res = item["match"]
        ent = res["entry"]
        cit = blk.get("citation_text") or (ent["ref_raw"] if ent else "") or f"经文 #{idx + 1}"
        heading_txt = f"{idx + 1}. {cit}  [{res['status']}]"
        body.append(_sermon_mod._make_article_heading_paragraph(heading_txt, space_before=60 if idx == 0 else 160))

        tbl = _sermon_mod._make_bordered_table(col_w)
        tr = ET.SubElement(tbl, f"{W}tr")
        cn_disp = ent["cn_raw"] if ent else blk["cn_raw"]
        en_disp = res["extracted_en"] or (ent["en_raw"] if ent else blk["en_raw"])
        tg_disp = res["extracted_target"] or (ent["target_raw"] if ent else blk["target_raw"])
        tr.append(_make_movie_shaded_cell(col_w[0], cn_disp, (), is_english=False))
        tr.append(_make_movie_shaded_cell(col_w[1], en_disp, (), is_english=True))
        tr.append(_make_movie_shaded_cell(col_w[2], tg_disp, (), is_english=False, font_name=target_font))
        body.append(tbl)

    if not matched_items:
        body.append(_sermon_mod._make_article_heading_paragraph("未在剧本中检出圣经经文段落", space_before=60))

    body.append(ET.Element(f"{W}p"))
    _sermon_mod._append_landscape_sectpr(body)
    return _sermon_mod._write_standard_word_package(out_path, doc_root)


def run_movie_bible_pipeline(
    script_path: Union[str, Path],
    bible_lib_path: Union[str, Path],
    output_dir: Union[str, Path],
    enable_sentence_extract: bool = True,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """Function 6B — 大电影圣经经文提取与《圣经库》匹配（导出 .xlsx 与 三列 .docx）。"""
    t0 = time.perf_counter()
    inp_p = Path(script_path).resolve()
    lib_p = Path(bible_lib_path).resolve()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")

    if progress_fn:
        progress_fn(10.0, "正在从剧本提取圣经经文段落...")
    blocks = extract_script_bible_blocks(inp_p)
    if log_fn:
        log_fn(f"📖 剧本圣经经文提取完成：共 {len(blocks)} 段")

    if progress_fn:
        progress_fn(30.0, "正在加载目标语种《圣经库》...")
    entries = load_bible_library_entries(lib_p)
    if log_fn:
        log_fn(f"📚 《圣经库》加载完成：共 {len(entries)} 条（含连续节合并条目）")

    if progress_fn:
        progress_fn(55.0, "正在比对圣经经文并检测句数差异...")
    items: List[Dict[str, Any]] = []
    status_counts: Dict[str, int] = {
        "完全一致": 0,
        "标点或前缀差异": 0,
        "库比中文多": 0,
        "库比中文少": 0,
        "未找到": 0,
    }
    for blk in blocks:
        res = match_bible_block_to_library(blk, entries, enable_sentence_extract=enable_sentence_extract)
        st = res["status"]
        status_counts[st] = status_counts.get(st, 0) + 1
        items.append({"block": blk, "match": res})
        if log_fn:
            log_fn(f"  [{blk['line_range']}] {blk.get('citation_text') or '经文'} -> {st}（{res['note']}）")

    if progress_fn:
        progress_fn(80.0, "正在导出圣经匹配 .xlsx 与 3 列 .docx...")
    safe_stem = docx_xml_utils.sanitize_filename_part(inp_p.stem, fallback="MovieBible", max_len=90)

    detail_rows: List[Tuple[Sequence[Any], int]] = [
        (
            (
                "序号",
                "行号/时间码",
                "出处",
                "状态标识",
                "剧本中文",
                "圣经库中文",
                "圣经库英文 (匹配/截取)",
                "圣经库外文 (匹配/截取)",
                "圣经库完整外文",
                "剧本原英文",
                "剧本原外文",
                "差异与截取说明",
            ),
            1,
        )
    ]
    style_for_status = {
        "完全一致": 5,
        "标点或前缀差异": 6,
        "库比中文多": 3,
        "库比中文少": 3,
        "未找到": 4,
    }
    for idx, it in enumerate(items, start=1):
        blk = it["block"]
        res = it["match"]
        ent = res["entry"]
        st = res["status"]
        detail_rows.append(
            (
                (
                    str(idx),
                    f"{blk['line_range']} ({blk['time_range']})".strip(" ()"),
                    blk.get("citation_text") or (ent["ref_raw"] if ent else ""),
                    st,
                    blk["cn_raw"],
                    ent["cn_raw"] if ent else "",
                    res["extracted_en"],
                    res["extracted_target"],
                    ent["target_raw"] if ent else "",
                    blk["en_raw"],
                    blk["target_raw"],
                    res["note"],
                ),
                style_for_status.get(st, 0),
            )
        )

    summary_rows: List[Tuple[Sequence[Any], int]] = [
        (("统计项目", "数量 / 说明"), 1),
        (("剧本文档", inp_p.name), 0),
        (("《圣经库》文件", lib_p.name), 0),
        (("提取经文总段数", str(len(blocks))), 0),
        (("完全一致", str(status_counts["完全一致"])), 5),
        (("标点或前缀差异", str(status_counts["标点或前缀差异"])), 6),
        (("库比中文多", str(status_counts["库比中文多"])), 3),
        (("库比中文少", str(status_counts["库比中文少"])), 3),
        (("未找到", str(status_counts["未找到"])), 4 if status_counts["未找到"] > 0 else 5),
    ]

    xlsx_out = write_xlsx_workbook(
        out_d / f"{safe_stem}_圣经经文匹配_{eff_date}.xlsx",
        [
            {
                "name": "经文匹配明细",
                "rows": detail_rows,
                "col_widths": (7, 22, 18, 16, 38, 38, 42, 42, 42, 36, 36, 38),
            },
            {
                "name": "匹配状态汇总",
                "rows": summary_rows,
                "col_widths": (28, 45),
            },
        ],
    )
    docx_out = _render_bible_trilingual_docx(
        items,
        out_d / f"{safe_stem}_圣经经文匹配_{eff_date}.docx",
    )

    if progress_fn:
        progress_fn(100.0, "6B 圣经经文匹配完成")
    if log_fn:
        log_fn(
            f"✅ 6B 完成：共 {len(blocks)} 段 | 一致 {status_counts['完全一致']} | 标点/前缀 {status_counts['标点或前缀差异']} | "
            f"库多 {status_counts['库比中文多']} | 库少 {status_counts['库比中文少']} | 未找到 {status_counts['未找到']} "
            f"（耗时 {time.perf_counter() - t0:.2f}s）"
        )

    return {
        "total_blocks": len(blocks),
        "status_counts": status_counts,
        "items": items,
        "xlsx_path": str(xlsx_out),
        "docx_path": str(docx_out),
        "saved_files": [str(xlsx_out), str(docx_out)],
        "elapsed_sec": round(time.perf_counter() - t0, 2),
    }


# ---------------------------------------------------------------------------
# 8. Line-by-Line & Paragraph-by-Paragraph Alignment Helpers (for 9A & 9B)
# ---------------------------------------------------------------------------

def _tokenize_unicode_spans(text: str) -> List[Tuple[int, int, str]]:
    """Tokenize arbitrary Unicode script text into `(start, end, lower_word)` spans."""
    out: List[Tuple[int, int, str]] = []
    for m in _WORD_TOK_RE.finditer(text or ""):
        out.append((m.start(), m.end(), m.group(0).lower().replace("’", "'")))
    return out


def _locate_target_span_in_lib(
    lib_tgt: str,
    script_tgt_lines: Sequence[str],
    en_span: Tuple[int, int],
    lib_en_len: int,
) -> Tuple[int, int]:
    """Locate `[tgt_s, tgt_e)` in `lib_tgt` matching the block's foreign lines (or proportional fallback)."""
    n_t = len(lib_tgt or "")
    if n_t == 0:
        return (0, 0)
    if lib_en_len > 0 and en_span[0] <= 1 and en_span[1] >= lib_en_len - 1:
        return (0, n_t)

    joined_scr = " ".join(ln.strip() for ln in script_tgt_lines if ln and ln.strip())
    q_toks = [t[2] for t in _tokenize_unicode_spans(joined_scr)]
    l_toks = _tokenize_unicode_spans(lib_tgt)
    if q_toks and l_toks:
        l_words = [t[2] for t in l_toks]
        m_len = len(q_toks)
        win = min(len(l_words), max(m_len + 20, int(m_len * 1.35)))
        step = max(1, m_len // 5)
        offsets = list(range(0, max(1, len(l_words) - win + 1), step))
        if len(l_words) > win and (len(l_words) - win) not in offsets:
            offsets.append(len(l_words) - win)

        exp_r0 = (en_span[0] / lib_en_len) if lib_en_len > 0 else 0.0
        exp_r1 = (en_span[1] / lib_en_len) if lib_en_len > 0 else 1.0
        best_sc = 0.0
        best_range: Optional[Tuple[int, int, float]] = None
        for w0 in offsets:
            sub = l_words[w0 : w0 + win]
            sm = difflib.SequenceMatcher(None, q_toks, sub, autojunk=False)
            blocks = _sermon_mod._prune_outlier_edge_blocks([b for b in sm.get_matching_blocks() if b.size > 0], max_small_size=2)
            if not blocks:
                continue
            matched = sum(b.size for b in blocks)
            rec = matched / max(1, m_len)
            if rec < 0.40:
                continue
            t_s = w0 + blocks[0].b
            t_e = w0 + blocks[-1].b + blocks[-1].size - 1
            f1 = (2.0 * matched) / (m_len + max(1, t_e - t_s + 1))
            r0 = l_toks[t_s][0] / n_t
            r1 = l_toks[t_e][1] / n_t
            sc = f1 - 0.16 * (abs(r0 - exp_r0) + abs(r1 - exp_r1))
            if sc > best_sc:
                best_sc = sc
                best_range = (t_s, t_e, rec)
        if best_range is not None and best_range[2] >= 0.42:
            s_char = l_toks[best_range[0]][0]
            e_char = l_toks[best_range[1]][1]
            while e_char < n_t and lib_tgt[e_char] in ".?!;:,\"”’»)":
                e_char += 1
            return (s_char, e_char)

    # Proportional sentence fallback
    r0 = max(0.0, min(1.0, en_span[0] / max(1, lib_en_len)))
    r1 = max(r0, min(1.0, en_span[1] / max(1, lib_en_len)))
    sents = [(m.start(), m.end()) for m in re.finditer(r"[^.?!;\n]+[.?!;\"”’]*\s*", lib_tgt)]
    if sents:
        est_a = int(round(r0 * n_t))
        est_b = max(est_a + 1, int(round(r1 * n_t)))
        picked = [sp for sp in sents if sp[1] > est_a and sp[0] < est_b]
        if picked:
            return picked[0][0], picked[-1][1]
    return (int(round(r0 * n_t)), int(round(r1 * n_t)))


def _slice_lib_span_by_lines(
    lib_sub: str,
    script_lines: Sequence[str],
    is_english: bool = True,
) -> List[str]:
    """
    Slice `lib_sub` into `len(script_lines)` monotonic per-line slices aligned to `script_lines`.
    """
    k = len(script_lines)
    if k == 0:
        return []
    if k == 1:
        return [lib_sub.strip()]
    if not lib_sub.strip():
        return [""] * k

    # Build script token stream tagged with line index
    scr_tok_words: List[str] = []
    scr_tok_line: List[int] = []
    for li, ln in enumerate(script_lines):
        clean_ln = _CITATION_TAIL_RE.sub("", ln or "").strip()
        if is_english:
            clean_ln = _FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", clean_ln))
        for _, _, w in _tokenize_unicode_spans(clean_ln):
            scr_tok_words.append(w)
            scr_tok_line.append(li)

    lib_toks = _tokenize_unicode_spans(lib_sub)
    if not scr_tok_words or not lib_toks:
        # Proportional split fallback by character length
        weights = [max(1, len((ln or "").strip())) for ln in script_lines]
        tot_w = sum(weights)
        out: List[str] = []
        pos = 0
        for wi, w in enumerate(weights):
            if wi == k - 1:
                out.append(lib_sub[pos:].strip())
            else:
                tgt_pos = pos + int(round(len(lib_sub) * (w / tot_w)))
                # Snap to whitespace
                while tgt_pos < len(lib_sub) and not lib_sub[tgt_pos].isspace():
                    tgt_pos += 1
                out.append(lib_sub[pos:tgt_pos].strip())
                pos = tgt_pos
        return out

    lib_words = [t[2] for t in lib_toks]
    sm = difflib.SequenceMatcher(None, scr_tok_words, lib_words, autojunk=False)
    line_min_tok: Dict[int, int] = {}
    line_max_tok: Dict[int, int] = {}
    for b in sm.get_matching_blocks():
        if b.size <= 0:
            continue
        for off in range(b.size):
            li = scr_tok_line[b.a + off]
            lj = b.b + off
            if li not in line_min_tok or lj < line_min_tok[li]:
                line_min_tok[li] = lj
            if li not in line_max_tok or lj > line_max_tok[li]:
                line_max_tok[li] = lj

    # Fill boundaries monotonically across all k lines
    starts: List[Optional[int]] = [None] * k
    ends: List[Optional[int]] = [None] * k
    for i in range(k):
        if i in line_min_tok:
            starts[i] = lib_toks[line_min_tok[i]][0]
            e_idx = lib_toks[line_max_tok[i]][1]
            while e_idx < len(lib_sub) and lib_sub[e_idx] in ",.;:?!\"”’')]}、，。；：？！":
                e_idx += 1
            ends[i] = e_idx

    # Enforce monotonic start/end and interpolate missing lines
    starts[0] = 0
    ends[k - 1] = len(lib_sub)
    for i in range(k - 1):
        if ends[i] is not None and starts[i + 1] is not None:
            if ends[i] > starts[i + 1]:
                mid = (ends[i] + starts[i + 1]) // 2
                ends[i] = mid
                starts[i + 1] = mid
            elif ends[i] < starts[i + 1]:
                # Assign gap whitespace cleanly
                ends[i] = starts[i + 1]
        elif ends[i] is not None and starts[i + 1] is None:
            starts[i + 1] = ends[i]
        elif ends[i] is None and starts[i + 1] is not None:
            ends[i] = starts[i + 1]

    # Interpolate any remaining None gaps
    i = 0
    while i < k:
        if ends[i] is not None:
            i += 1
            continue
        j = i
        while j < k and ends[j] is None:
            j += 1
        lo = starts[i] if starts[i] is not None else 0
        hi = starts[j + 1] if (j + 1 < k and starts[j + 1] is not None) else len(lib_sub)
        seg_weights = [max(1, len((script_lines[m] or "").strip())) for m in range(i, j + 1)]
        tot_sw = sum(seg_weights)
        cur_p = lo
        for m_off, sw in enumerate(seg_weights):
            idx_m = i + m_off
            starts[idx_m] = cur_p
            if idx_m == j:
                ends[idx_m] = hi
            else:
                nxt_p = cur_p + int(round((hi - lo) * (sw / tot_sw)))
                while nxt_p < hi and not lib_sub[nxt_p].isspace():
                    nxt_p += 1
                ends[idx_m] = min(hi, nxt_p)
                cur_p = ends[idx_m] or cur_p
        i = j + 1

    slices: List[str] = []
    for i in range(k):
        s_i = starts[i] if starts[i] is not None else 0
        e_i = ends[i] if ends[i] is not None else len(lib_sub)
        slices.append(lib_sub[s_i:e_i].strip())
    return slices


def _norm_for_line_compare(text: str) -> str:
    s = (text or "").strip()
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"').replace("„", '"').replace("‚", "'")
    s = _FOOTNOTE_TAG_RE.sub("", s)
    s = re.sub(r"\s+", " ", s).strip()
    # Ignore outer quotation marks wrapping the whole line
    s = s.strip("\"'").strip()
    return s


def _norm_words_only(text: str) -> List[str]:
    s = (text or "").replace("’", "'").replace("‘", "'")
    s = _FOOTNOTE_TAG_RE.sub("", s)
    return [t[2] for t in _tokenize_unicode_spans(s)]


def _strip_word_edge_quotes(word: str) -> str:
    return (word or "").strip("\"'“”‘’„‚")


def _format_word_diff_summary(old_txt: str, new_txt: str) -> Tuple[str, float, float]:
    """
    Compute compact word-level diff summary between `old_txt` (script) and `new_txt` (latest library).
    Returns `(diff_summary, similarity_ratio, changed_word_ratio)`.
    """
    old_w = re.findall(r"\S+", _norm_for_line_compare(old_txt))
    new_w = re.findall(r"\S+", _norm_for_line_compare(new_txt))
    if not old_w and not new_w:
        return "无变动", 1.0, 0.0
    if not old_w:
        return f"[+ {' '.join(new_w)}]", 0.0, 1.0
    if not new_w:
        return f"[- {' '.join(old_w)}]", 0.0, 1.0

    old_cmp = [_strip_word_edge_quotes(w).lower() for w in old_w]
    new_cmp = [_strip_word_edge_quotes(w).lower() for w in new_w]
    sm = difflib.SequenceMatcher(None, old_cmp, new_cmp, autojunk=False)
    ratio = sm.ratio()
    chunks: List[str] = []
    changed_tokens = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        changed_tokens += max(i2 - i1, j2 - j1)
        if tag == "replace":
            chunks.append(f"[-{' '.join(old_w[i1:i2])} +{' '.join(new_w[j1:j2])}]")
        elif tag == "delete":
            chunks.append(f"[-{' '.join(old_w[i1:i2])}]")
        elif tag == "insert":
            chunks.append(f"[+{' '.join(new_w[j1:j2])}]")

    if not chunks:
        # Case/punctuation-only diff
        return "仅大小写或标点微调", round(ratio, 4), 0.05
    chg_ratio = changed_tokens / max(len(old_w), len(new_w), 1)
    summary = " ; ".join(chunks)
    if len(summary) > 300:
        summary = summary[:297] + "..."
    return summary, round(ratio, 4), round(chg_ratio, 4)


# ---------------------------------------------------------------------------
# 9. Function 9A — 排查改编稿神话（行级差异登记）
# ---------------------------------------------------------------------------

def _render_adapted_diff_docx(
    changed_rows: Sequence[Dict[str, Any]],
    out_path: Path,
    target_font: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    body.append(_sermon_mod._make_article_heading_paragraph("改编稿神话改动登记表", space_before=40))

    col_w = (900, 1400, 2100, 2540, 2540, 2540, 2540)  # 14560 dxa
    tbl = _sermon_mod._make_bordered_table(col_w)

    hdr_tr = ET.SubElement(tbl, f"{W}tr")
    for w_i, h_txt in zip(col_w, ("Line/时间", "篇目与角色", "中文", "剧本英文 vs 最新英文", "英文变动", "剧本外文 vs 最新外文", "处理建议")):
        hdr_tr.append(_sermon_mod._make_shaded_cell(w_i, h_txt, (), bold=True, first_line_indent=0, font_sz_half_pt="20", header_fill="E2E8F0"))

    for cr in changed_rows:
        tr = ET.SubElement(tbl, f"{W}tr")
        tr.append(_sermon_mod._make_shaded_cell(col_w[0], f"{cr['line']}\n{cr['in_time']}", (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_sermon_mod._make_shaded_cell(col_w[1], f"{cr['article_title']}\n[{cr['character']}]", (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_sermon_mod._make_shaded_cell(col_w[2], cr["cn"], (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_sermon_mod._make_shaded_cell(col_w[3], f"剧本：{cr['script_en']}\n总库：{cr['lib_en']}", (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_sermon_mod._make_shaded_cell(col_w[4], cr["en_diff"], (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_make_movie_shaded_cell(col_w[5], f"剧本：{cr['script_tgt']}\n总库：{cr['lib_tgt']}\n变动：{cr['tgt_diff']}", (), font_name=target_font))
        tr.append(_sermon_mod._make_shaded_cell(col_w[6], cr["suggestion"], (), first_line_indent=0, font_sz_half_pt="18"))
    body.append(tbl)

    if not changed_rows:
        body.append(_sermon_mod._make_article_heading_paragraph("所有神话说辞行均与最新三语总库一致，无改动", space_before=120))

    body.append(ET.Element(f"{W}p"))
    _sermon_mod._append_landscape_sectpr(body)
    return _sermon_mod._write_standard_word_package(out_path, doc_root)


def _is_pure_introducer_row(row: Dict[str, Any]) -> bool:
    cn_rem, had_intro = _strip_introducer_and_quotes(row.get("cn", ""))
    return bool(had_intro and not cn_rem)


def run_adapted_script_diff_pipeline(
    script_path: Union[str, Path],
    library_dir: Union[str, Path],
    output_dir: Union[str, Path],
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Function 9A — 排查改编稿神话（行级差异登记）:
      - Cross-references `Gods words` with `Script` by timecode/line
      - Maps contiguous blocks to latest trilingual library (`1-1-1 神话系列`) via T2S + English anchor fallback
      - Diffs line-by-line, skips identical lines, and outputs `改编稿神话改动登记表.xlsx` & `.docx`
    """
    t0 = time.perf_counter()
    inp_p = Path(script_path).resolve()
    lib_p = Path(library_dir).resolve()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)

    if progress_fn:
        progress_fn(10.0, "正在提取并关联 Gods words 与 Script 行...")
    ext_res = extract_script_god_words_blocks(inp_p, skip_book_mention_dialogue=True)
    blocks = ext_res["blocks"]
    if log_fn:
        log_fn(
            f"🎬 提取改编稿神话块：{len(blocks)} 块（已跳过 {ext_res['skipped_book_mentions']} 条纯书名对白）"
        )

    if progress_fn:
        progress_fn(28.0, "正在加载最新三语总库索引...")
    lib_idx = load_trilingual_library_index(lib_p, log_fn=log_fn)

    if progress_fn:
        progress_fn(52.0, "正在逐块定位段落并逐行比对英文与外文差异...")

    changed_rows: List[Dict[str, Any]] = []
    unmatched_blocks: List[Dict[str, Any]] = []
    total_lines_checked = 0
    identical_lines_skipped = 0

    for blk in blocks:
        m_res = match_block_to_library(
            zh_text=blk["merged_cn_t2s"],
            en_text=blk.get("merged_en", ""),
            citation_hint=blk.get("citation_hint", ""),
            lib_idx=lib_idx,
        )
        rows = blk["rows"]
        # Skip leading pure introducer row (e.g., `全能神说：` / `Almighty God says:`) so it doesn't skew line alignment
        if len(rows) > 1 and _is_pure_introducer_row(rows[0]):
            rows = rows[1:]
        total_lines_checked += len(rows)

        if m_res is None:
            unmatched_blocks.append(blk)
            for r in rows:
                changed_rows.append({
                    "line": r["line"],
                    "in_time": r["in_time"],
                    "out_time": r["out_time"],
                    "character": r["character"],
                    "article_title": blk.get("citation_hint") or "未匹配",
                    "cn": r["cn"],
                    "script_en": r["en"],
                    "lib_en": "【未在总库匹配到原文】",
                    "en_diff": "未匹配",
                    "script_tgt": r["adaptation"] or r["target"],
                    "lib_tgt": "【未在总库匹配到原文】",
                    "tgt_diff": "未匹配",
                    "suggestion": "改动较大建议整段重摘",
                    "severity": "unmatched",
                })
            continue

        lib_row = m_res["row"]
        en_s, en_e = m_res["en_spans"][0][0], m_res["en_spans"][-1][1]
        lib_en_sub = lib_row["en_text"][en_s:en_e]

        script_en_lines = [r["en"] for r in rows]
        script_tgt_lines = [(r["adaptation"] or r["target"]) for r in rows]

        tgt_s, tgt_e = _locate_target_span_in_lib(
            lib_row.get("target_text", ""),
            script_tgt_lines,
            (en_s, en_e),
            len(lib_row["en_text"]),
        )
        lib_tgt_sub = (lib_row.get("target_text", "") or "")[tgt_s:tgt_e]

        lib_en_slices = _slice_lib_span_by_lines(lib_en_sub, script_en_lines, is_english=True)
        lib_tgt_slices = _slice_lib_span_by_lines(lib_tgt_sub, script_tgt_lines, is_english=False)

        block_diffs_temp: List[Dict[str, Any]] = []
        major_lines_in_block = 0

        for r, scr_en_i, lib_en_i, scr_tgt_i, lib_tgt_i in zip(
            rows, script_en_lines, lib_en_slices, script_tgt_lines, lib_tgt_slices
        ):
            en_same = _norm_for_line_compare(scr_en_i) == _norm_for_line_compare(lib_en_i)
            tgt_same = _norm_for_line_compare(scr_tgt_i) == _norm_for_line_compare(lib_tgt_i)
            has_adapt = bool(r.get("adaptation")) and _norm_for_line_compare(r["adaptation"]) != _norm_for_line_compare(r["target"])

            if en_same and tgt_same and not has_adapt:
                identical_lines_skipped += 1
                continue

            if en_same:
                en_diff_str, en_sim, en_chg = "无变动", 1.0, 0.0
            else:
                en_diff_str, en_sim, en_chg = _format_word_diff_summary(scr_en_i, lib_en_i)

            if tgt_same:
                tgt_diff_str, tgt_sim, tgt_chg = (
                    "无变动（与原总库一致，Adaptation 已微调）" if has_adapt else "无变动",
                    1.0,
                    0.0,
                )
            else:
                tgt_diff_str, tgt_sim, tgt_chg = _format_word_diff_summary(scr_tgt_i, lib_tgt_i)
                if has_adapt:
                    tgt_diff_str = f"[含Adaptation改编] {tgt_diff_str}"

            is_major = (en_sim < 0.65 or en_chg > 0.40 or (lib_tgt_i and (tgt_sim < 0.65 or tgt_chg > 0.40)))
            if is_major:
                major_lines_in_block += 1

            block_diffs_temp.append({
                "line": r["line"],
                "in_time": r["in_time"],
                "out_time": r["out_time"],
                "character": r["character"],
                "article_title": lib_row["article_title"],
                "cn": r["cn"],
                "script_en": scr_en_i,
                "lib_en": lib_en_i,
                "en_diff": en_diff_str,
                "script_tgt": scr_tgt_i,
                "lib_tgt": lib_tgt_i,
                "tgt_diff": tgt_diff_str,
                "is_major": is_major,
            })

        block_heavy = len(rows) > 0 and (len(block_diffs_temp) / len(rows) > 0.55 or major_lines_in_block >= max(2, len(rows) // 2))
        for item in block_diffs_temp:
            sugg = "改动较大建议整段重摘" if (item["is_major"] or block_heavy) else "行级微调"
            item["suggestion"] = sugg
            item["severity"] = "major" if sugg.startswith("改动较大") else "minor"
            changed_rows.append(item)

    if progress_fn:
        progress_fn(82.0, "正在生成 改编稿神话改动登记表.xlsx 与 .docx...")

    xlsx_rows: List[Tuple[Sequence[Any], int]] = [
        (
            (
                "Line",
                "In Time",
                "Out Time",
                "Character",
                "Chinese",
                "剧本英文",
                "总库最新英文",
                "英文变动",
                "剧本外文",
                "总库最新外文",
                "外文变动",
                "处理建议",
            ),
            1,
        )
    ]
    for cr in changed_rows:
        st_id = 4 if cr["severity"] == "unmatched" else (3 if cr["severity"] == "major" else 6)
        xlsx_rows.append(
            (
                (
                    cr["line"],
                    cr["in_time"],
                    cr["out_time"],
                    cr["character"],
                    cr["cn"],
                    cr["script_en"],
                    cr["lib_en"],
                    cr["en_diff"],
                    cr["script_tgt"],
                    cr["lib_tgt"],
                    cr["tgt_diff"],
                    cr["suggestion"],
                ),
                st_id,
            )
        )

    summary_rows: List[Tuple[Sequence[Any], int]] = [
        (("核查项目", "统计结果"), 1),
        (("剧本文件", inp_p.name), 0),
        (("三语总库目录", lib_p.name), 0),
        (("神话总块数", str(len(blocks))), 0),
        (("总核对行数", str(total_lines_checked)), 0),
        (("跳过完全一致行数", str(identical_lines_skipped)), 5),
        (("登记改动行数", str(len(changed_rows))), 3 if changed_rows else 5),
        (("未匹配神话块数", str(len(unmatched_blocks))), 4 if unmatched_blocks else 5),
    ]

    xlsx_out = write_xlsx_workbook(
        out_d / "改编稿神话改动登记表.xlsx",
        [
            {
                "name": "改编稿神话改动登记表",
                "rows": xlsx_rows,
                "col_widths": (9, 14, 14, 18, 34, 40, 40, 34, 40, 40, 34, 24),
            },
            {
                "name": "汇总统计",
                "rows": summary_rows,
                "col_widths": (28, 46),
            },
        ],
    )
    docx_out = _render_adapted_diff_docx(changed_rows, out_d / "改编稿神话改动登记表.docx")

    if progress_fn:
        progress_fn(100.0, "9A 排查改编稿神话完成")
    if log_fn:
        log_fn(
            f"✅ 9A 完成：核对 {len(blocks)} 块 / {total_lines_checked} 行 | "
            f"跳过一致 {identical_lines_skipped} 行 | 登记改动 {len(changed_rows)} 行（耗时 {time.perf_counter() - t0:.2f}s）"
        )

    return {
        "total_blocks": len(blocks),
        "total_lines_checked": total_lines_checked,
        "identical_lines_skipped": identical_lines_skipped,
        "changed_lines_count": len(changed_rows),
        "unmatched_blocks": len(unmatched_blocks),
        "changed_rows": changed_rows,
        "xlsx_path": str(xlsx_out),
        "docx_path": str(docx_out),
        "saved_files": [str(xlsx_out), str(docx_out)],
        "elapsed_sec": round(time.perf_counter() - t0, 2),
    }


# ---------------------------------------------------------------------------
# 10. Function 9B — 音频稿实质性改点双栏对比
# ---------------------------------------------------------------------------

def _render_audio_substantive_docx(
    diff_items: Sequence[Dict[str, Any]],
    out_path: Path,
    target_font: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    body.append(_sermon_mod._make_article_heading_paragraph("音频稿实质性改点双栏对比表（英文组复核用）", space_before=40))

    col_w = (2200, 4180, 4180, 4000)  # 14560 dxa
    tbl = _sermon_mod._make_bordered_table(col_w)
    hdr = ET.SubElement(tbl, f"{W}tr")
    for w_i, h_t in zip(col_w, ("序号 / 行号 / 篇目", "音频稿原英文 (Script English)", "总库最新英文 (Latest Library)", "变动摘要 & 对应外文")):
        hdr.append(_sermon_mod._make_shaded_cell(w_i, h_t, (), bold=True, first_line_indent=0, font_sz_half_pt="20", header_fill="E2E8F0"))

    for item in diff_items:
        tr = ET.SubElement(tbl, f"{W}tr")
        meta = f"#{item['seq']} | Line {item['line_range']}\n{item['time_range']}\n《{item['article_title']}》\n{item['cn_preview']}"
        tr.append(_sermon_mod._make_shaded_cell(col_w[0], meta, (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_sermon_mod._make_shaded_cell(col_w[1], item["script_en"], (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_sermon_mod._make_shaded_cell(col_w[2], item["lib_en"], (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        extra = (
            f"英文变动：{item['en_diff']}\n\n"
            f"剧本外文：{item['script_tgt']}\n"
            f"总库外文：{item['lib_tgt']}\n"
            f"外文变动：{item['tgt_diff']}"
        )
        tr.append(_make_movie_shaded_cell(col_w[3], extra, (), font_name=target_font))
    body.append(tbl)

    if not diff_items:
        body.append(_sermon_mod._make_article_heading_paragraph("未检出实质性英文改点（所有段落均与总库一致或仅标点差异）", space_before=120))

    body.append(ET.Element(f"{W}p"))
    _sermon_mod._append_landscape_sectpr(body)
    return _sermon_mod._write_standard_word_package(out_path, doc_root)


def run_audio_substantive_diff_pipeline(
    script_path: Union[str, Path],
    library_dir: Union[str, Path],
    output_dir: Union[str, Path],
    ignore_trivial_punct: bool = True,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Function 9B — 音频稿实质性改点双栏对比:
      - Compares each God's words block in recorded script against latest library paragraph-by-paragraph
      - Filters out identical segments (and optionally pure punctuation/quote/case diffs)
      - Exports `音频稿实质性改点对比表.xlsx` & `.docx` ready for English-team substantive review
    """
    t0 = time.perf_counter()
    inp_p = Path(script_path).resolve()
    lib_p = Path(library_dir).resolve()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)

    if progress_fn:
        progress_fn(10.0, "正在从音频稿提取神话段落...")
    if inp_p.suffix.lower() == ".docx":
        blocks = _extract_mode_a_docx_blocks(inp_p)
    else:
        ext_res = extract_script_god_words_blocks(inp_p, skip_book_mention_dialogue=True)
        blocks = ext_res["blocks"]
    if log_fn:
        log_fn(f"🎙️ 音频稿神话段落提取完成：共 {len(blocks)} 段")

    if progress_fn:
        progress_fn(28.0, "正在加载最新总库索引...")
    lib_idx = load_trilingual_library_index(lib_p, log_fn=log_fn)

    if progress_fn:
        progress_fn(55.0, "正在逐段对比音频稿与总库最新英文/外文...")

    diff_items: List[Dict[str, Any]] = []
    identical_skipped = 0
    trivial_punct_skipped = 0
    unmatched_count = 0

    for blk in blocks:
        m_res = match_block_to_library(
            zh_text=blk["merged_cn_t2s"],
            en_text=blk.get("merged_en", ""),
            citation_hint=blk.get("citation_hint", ""),
            lib_idx=lib_idx,
        )
        blk_rows = blk.get("rows") or ()
        if len(blk_rows) > 1 and _is_pure_introducer_row(blk_rows[0]):
            eff_rows = blk_rows[1:]
            scr_en = _CITATION_TAIL_RE.sub("", _merge_block_lines_space([r["en"] for r in eff_rows])).strip()
            scr_tgt = _merge_block_lines_space([(r["adaptation"] or r["target"]) for r in eff_rows]).strip()
        else:
            scr_en = _INTRODUCER_EN_RE.sub("", blk.get("merged_en", "")).strip()
            scr_tgt = blk.get("merged_target", "")

        if m_res is None:
            unmatched_count += 1
            diff_items.append({
                "seq": len(diff_items) + 1,
                "line_range": blk.get("line_range", ""),
                "time_range": blk.get("time_range", ""),
                "article_title": blk.get("citation_hint") or "未匹配",
                "cn_preview": blk["merged_cn_t2s"][:120],
                "cn_full": blk["merged_cn_t2s"],
                "script_en": scr_en,
                "lib_en": "【未在总库匹配到原文】",
                "en_diff": "未匹配",
                "script_tgt": scr_tgt,
                "lib_tgt": "【未在总库匹配到原文】",
                "tgt_diff": "未匹配",
                "review_flag": "未匹配（需人工排查）",
                "severity": "unmatched",
            })
            continue

        lib_row = m_res["row"]
        en_s, en_e = m_res["en_spans"][0][0], m_res["en_spans"][-1][1]
        lib_en_span = lib_row["en_text"][en_s:en_e].strip()

        scr_tgt_lines = [scr_tgt] if scr_tgt else []
        tgt_s, tgt_e = _locate_target_span_in_lib(
            lib_row.get("target_text", ""),
            scr_tgt_lines,
            (en_s, en_e),
            len(lib_row["en_text"]),
        )
        lib_tgt_span = (lib_row.get("target_text", "") or "")[tgt_s:tgt_e].strip()

        # Check English equality & substantive difference
        en_exact_norm = _norm_for_line_compare(scr_en) == _norm_for_line_compare(lib_en_span)
        en_words_norm_eq = _norm_words_only(scr_en) == _norm_words_only(lib_en_span)
        tgt_exact_norm = _norm_for_line_compare(scr_tgt) == _norm_for_line_compare(lib_tgt_span)

        if en_exact_norm and (not lib_tgt_span or not scr_tgt or tgt_exact_norm):
            identical_skipped += 1
            continue

        if en_words_norm_eq and ignore_trivial_punct:
            trivial_punct_skipped += 1
            continue

        en_diff_str, en_sim, _ = _format_word_diff_summary(scr_en, lib_en_span)
        if not lib_tgt_span or not scr_tgt:
            tgt_diff_str = "（总库或剧本无对应外文列）"
        elif tgt_exact_norm:
            tgt_diff_str = "无变动"
        else:
            tgt_diff_str, _, _ = _format_word_diff_summary(scr_tgt, lib_tgt_span)

        review_flag = "英文实质性变动（需英文组核定）" if not en_words_norm_eq else "仅标点/外文变动"
        diff_items.append({
            "seq": len(diff_items) + 1,
            "line_range": blk.get("line_range", ""),
            "time_range": blk.get("time_range", ""),
            "article_title": lib_row["article_title"],
            "cn_preview": blk["merged_cn_t2s"][:120],
            "cn_full": blk["merged_cn_t2s"],
            "script_en": scr_en,
            "lib_en": lib_en_span,
            "en_diff": en_diff_str,
            "script_tgt": scr_tgt,
            "lib_tgt": lib_tgt_span,
            "tgt_diff": tgt_diff_str,
            "review_flag": review_flag,
            "severity": "major" if en_sim < 0.78 else "minor",
        })

    if progress_fn:
        progress_fn(82.0, "正在导出 音频稿实质性改点对比表.xlsx 与 .docx...")

    xlsx_rows: List[Tuple[Sequence[Any], int]] = [
        (
            (
                "序号",
                "行号范围",
                "时间码",
                "总库篇目",
                "剧本中文",
                "剧本英文 (音频稿)",
                "总库最新英文",
                "英文变动摘要",
                "剧本外文",
                "总库最新外文",
                "外文变动摘要",
                "复核提示",
            ),
            1,
        )
    ]
    for it in diff_items:
        st_id = 4 if it["severity"] == "unmatched" else (3 if it["severity"] == "major" else 6)
        xlsx_rows.append(
            (
                (
                    str(it["seq"]),
                    it["line_range"],
                    it["time_range"],
                    it["article_title"],
                    it["cn_full"],
                    it["script_en"],
                    it["lib_en"],
                    it["en_diff"],
                    it["script_tgt"],
                    it["lib_tgt"],
                    it["tgt_diff"],
                    it["review_flag"],
                ),
                st_id,
            )
        )

    summary_rows: List[Tuple[Sequence[Any], int]] = [
        (("统计项目", "数量 / 说明"), 1),
        (("音频稿文件", inp_p.name), 0),
        (("最新总库路径", lib_p.name), 0),
        (("神话总段数", str(len(blocks))), 0),
        (("过滤：完全一致段数", str(identical_skipped)), 5),
        (("过滤：仅标点/大小写差异段数", str(trivial_punct_skipped)), 5),
        (("保留：实质性改点段数", str(len(diff_items) - unmatched_count)), 3 if (len(diff_items) - unmatched_count) > 0 else 5),
        (("未匹配总库段数", str(unmatched_count)), 4 if unmatched_count > 0 else 5),
    ]

    xlsx_out = write_xlsx_workbook(
        out_d / "音频稿实质性改点对比表.xlsx",
        [
            {
                "name": "实质性改点双栏对比",
                "rows": xlsx_rows,
                "col_widths": (7, 14, 22, 26, 40, 52, 52, 38, 46, 46, 36, 26),
            },
            {
                "name": "统计汇总",
                "rows": summary_rows,
                "col_widths": (30, 48),
            },
        ],
    )
    docx_out = _render_audio_substantive_docx(diff_items, out_d / "音频稿实质性改点对比表.docx")

    if progress_fn:
        progress_fn(100.0, "9B 音频稿实质性改点对比完成")
    if log_fn:
        log_fn(
            f"✅ 9B 完成：总段 {len(blocks)} | 一致跳过 {identical_skipped} | 纯标点跳过 {trivial_punct_skipped} | "
            f"实质性改点 {len(diff_items)} 段（耗时 {time.perf_counter() - t0:.2f}s）"
        )

    return {
        "total_blocks": len(blocks),
        "identical_skipped": identical_skipped,
        "trivial_punct_skipped": trivial_punct_skipped,
        "substantive_changes_count": len(diff_items) - unmatched_count,
        "unmatched_blocks": unmatched_count,
        "diff_items": diff_items,
        "xlsx_path": str(xlsx_out),
        "docx_path": str(docx_out),
        "saved_files": [str(xlsx_out), str(docx_out)],
        "elapsed_sec": round(time.perf_counter() - t0, 2),
    }
