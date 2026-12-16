import hashlib
import json
import os
import re
import sys
import tempfile
import threading
import time
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Callable, Dict, List, Optional

from docx_xml_utils import (
    MAX_DOCX_MEMBER_BYTES,
    W,
    _assert_safe_openxml_bytes,
    _validate_docx_zip,
    load_config,
)

INDEX_SCHEMA_VERSION = 6
_FILES_KEY_MARKER = ',"files":{'

_TRAD_CHARS = (
    "丟並亂亙亞伋伕佇佈佔佪併來侖侶侷俁係俠倀倆倉個們倖倣倫偉側偵偺偽傑傖傘備傢傭傯傳傴債傷傾僂僅僇僉僑僕僞僥僨僱價儀儂億儅儈儉儐儔儕儘償優儲儷儸儺儻儼兇兌兒兗內兩冊冑冪凈凍凜凱別刪剄則剋剎剛剝剮剴創剷劃劇劉劊劌劍劑劻勁動勗務勛勝勞勢勣勦勱勵勸勻匭匯匱區協卹卻厙厠厭厲厴參叢吋吳吶呂呎咼員唄唸問啓啞啟啣喚喪喫喬單喲嗆嗇嗎嗚嗩嗶嘆嘍嘔嘖嘗嘜嘩嘮嘯嘰嘵嘸噁噓噠噥噦噯噲噴噸噹嚀嚇嚌嚕嚙嚥嚦嚨嚮嚳嚴嚶囀囁囂囅囈囉囌囑囪圇國圍園圓圖團坰埡執堅堊堝堯報場堿塊塋塏塒塗塢塤塵塹墊墑墜墮墳墻墾壇壎壓壘壙壚壞壟壢壩壯壺壽夠夢夥夾奐奧奩奪奬奮妝妳姍姦姪娛婁婦婭媧媯媼媽嫗嫵嫻嬈嬋嬌嬙嬝嬡嬤嬪嬰嬸孃孌孫學孿宮寢實寧審寫寬寵寶將專尋對導尷屆屍屜屝屢層屨屬岡岧峯峴島峽崍崗崙崠崢崳嵐嵒嶁嶄嶇嶗嶠嶧嶸嶺嶼嶽巋巑巒巔巖巰巹帥師帳帶幀幃幗幘幟幣幫幬幹幾庂庫廁廂廄廈廚廝廟廠廡廢廣廩廬廱廳廻弒弔弳張強彆彈彊彌彎彙彥彫彿後徑從徠復徬徵徹恆恥悅悵悶悽惡惱惲惻愛愜愨愴愷愾慄慇態慍慘慚慟慣慪慫慮慳慶慼慾憂憊憐憑憒憚憤憫憮憲憶懇應懌懍懞懟懣懨懲懶懷懸懺懼懾戀戇戉戔戧戩戰戲戶扐扠扢扺抃抆抎抴拋挶挾捨捫捲掃掄掙掛採揀揚換揮揹搆損搖搗搟搶摑摜摟摯摳摶摻撈撐撓撚撟撢撣撥撫撲撳撻撾撿擁擄擇擊擋擔據擠擡擣擬擭擯擰擱擲擴擷擺擻擼擾攄攆攏攔攖攙攛攜攝攢攣攤攪攬攷敍敎敗敘敵數斂斃斕斬斷於旂昇時晉晝晞暈暉暘暢暫暱暸曄曆曇曉曖曠曬書會朢朧朮杇東枙枴柵桿梔條梟棄棖棗棟棧棲椏楊楓楨業極榦榪榮榿槃構槍槓槧槨槳樁樂樅樑樓標樞樣樸樹樺橈橋機橢橫檁檉檔檜檢檣檯檳檸檻櫃櫓櫚櫛櫝櫞櫟櫥櫧櫨櫪櫬櫳櫸櫺櫻欄權欏欒欖欞欵欽歎歐歟歡歲歷歸歿殘殞殤殫殮殯殲殺殼毀毆毌毬毿氈氌氣氫氬氳氾汍汎汙汚決沒沖況洩洶浬浹涇涼淒淚淥淨淪淵淶淺渙減渦測渾湊湞湧湯溈準溝溫溼滄滅滌滎滙滬滯滲滷滸滾滿漁漚漢漣漬漲漸漿潁潑潔潛潟潤潯潰潷潿澀澆澇澗澠澤澩澮澱濁濃濕濘濛濟濤濫濰濱濺濼濾瀅瀆瀉瀋瀏瀕瀘瀝瀟瀠瀧瀨瀰瀲瀾灃灄灑灕灘灝灣灤災為烏烴無煉煒煙煢煥煩煬熒熗熱熾燁燄燈燉燐燒燙燜營燦燬燭燴燼燾爍爐爛爭爲爺爾牀牆牕牘牠牪牴牽犖犛犢犧狀狹狽猙猶猻獄獅獎獨獪獫獮獰獲獵獷獸獺獻獼玀玆玨珮現琺琿瑋瑣瑤瑩瑪瑯璉璣璦環璽瓊瓏瓔瓖瓚甌甕產産甦畝畢畧畫畬異當疇疊疿痙痠痲痳痺瘋瘍瘓瘞瘡瘧瘺療癆癇癉癘癟癡癢癤癥癩癬癭癮癰癱癲發皚皰皸皺皻盜盞盡監盤盧盪眞眥眾睏睜睞睪瞇瞞瞭瞼矇矓矚矯砲硃硤硨硯碩碭確碼磚磣磧磯磽礎礙礦礪礫礬礱祂祅祇祐祕祢祿禍禎禦禪禮禰禱禿秈秊稅稈稜稟種稱穀穌積穎穡穢穩穫窩窪窮窯窶窺竄竅竇竈竊競笻筆筍筧箄箇箋箏節範築篋篠篤篩篳簀簍簑簞簡簣簫簷簽簾籃籌籐籜籟籠籤籥籩籪籬籮籲粵糉糝糞糢糧糰糲糴糶糾紀紂約紅紆紇紈紉紋納紐紓純紕紗紙級紛紜紡細紱紲紳紹紺紼紿絀終絃組絆絎結絕絛絞絡絢給絨統絲絳絶絹綁綃綆綈綏經綜綞綠綢綣綫綬維綰綱網綴綵綸綹綺綻綽綾綿緄緇緊緋緒緗緘緙線緝緞締緡緣緦編緩緬緯緱緲練緶緹緻縈縉縊縋縐縑縚縛縝縞縟縣縫縭縮縯縱縲縳縴縵縶縷縹總績繃繅繆繈繒織繕繚繞繡繢繩繪繫繭繮繯繰繳繹繼繽繾纈纊續纍纏纓纔纖纘纜缽罈罌罰罵罷羅羆羈羋羣羥羨義習翹耑耬聖聞聯聰聲聳聵聶職聹聽聾肅脅脈脛脣脧脩脫脹腎腡腦腫腳腸膃膚膠膩膽膾膿臉臍臏臘臚臟臠臥臨臺與興舉舊舡艙艣艤艦艫艱艷艸芐芻苧茍茲荊莊莖莢莧華菴菸萇萊萬萵葉葒著葦葯葷蒔蒞蒼蓀蓋蓮蓯蓽蔆蔔蔕蔞蔣蔥蔦蔭蕁蕆蕎蕓蕕蕘蕢蕩蕪蕭蕷薈薊薌薑薔薟薦薧薩薺藉藍藎藝藥藪藶藷藹藺蘄蘆蘇蘊蘋蘗蘚蘞蘢蘭蘺蘿處虖虛虜號虧蛺蛻蜆蝕蝦蝸螄螞螢螻蟄蟈蟣蟬蟯蟲蟶蟻蠅蠆蠐蠑蠔蠟蠣蠱蠶蠻衆衇衊術衖衛衝衞衹袞裊裏補裝裡製複褲褳褸褻襃襖襝襠襤襪襬襯襲覈見規覓視覘覡覦覩親覬覯覲覷覺覽覿觀觔觴觶觸訂訃計訊訌討訐訓訕訖託記訛訝訟訢訣訥訪設許訴訶診註証詁詆詎詐詒詔評詘詛詞詠詡詢詣試詩詫詬詭詮詰話該詳詵詼詿誄誅誆誇誌認誑誒誕誘誚語誠誡誣誤誥誦誨說説誰課誶誹誼調諂諄談諉請諍諏諑諒論諗諛諜諞諢諤諦諧諫諭諮諱諳諶諷諸諺諼諾謀謁謂謄謅謊謎謐謔謖謗謙謚講謝謠謨謫謬謳謹謾證譎譏譖識譙譚譜譟譫譭譯議譴護譽讀讃變讎讒讓讕讖讚讜讞豈豎豐豔豬豵貍貓貝貞負財貢貧貨販貪貫責貯貰貲貳貴貶買貸貺費貼貽貿賀賁賂賃賄賅資賈賊賑賒賓賕賚賜賞賠賡賢賣賤賦賧質賬賭賴賺賻購賽賾贄贅贇贈贊贍贏贐贓贖贗贛贜趕趙趨趲跡跼踐踡踫踰踴蹌蹕蹟蹠蹣蹤蹺躉躊躋躍躑躒躓躕躚躡躥躦躪軀車軋軌軍軏軒軔軛軟軫軸軹軺軻軼軾較輅輇載輊輒輓輔輕輛輜輝輞輟輥輦輩輪輯輳輸輻輾輿轂轄轅轆轉轍轎轔轟轡轢轤辦辭辮辯農迆迍迴迺逕這連週進遆遊運過達違遙遜遞遠適遲遷選遺遼邁還邇邊邏邐邨郃郞郟郵鄆鄉鄒鄔鄖鄧鄭鄰鄲鄴鄶鄺酈醃醖醜醞醫醬釀釁釃釅釋釐釓釔釕釗釘釙針釣釤釦釧釩釬釵釷釹鈀鈁鈄鈉鈍鈐鈑鈔鈕鈞鈣鈥鈦鈧鈮鈰鈳鈴鈷鈸鈹鈺鈽鈾鈿鉀鉅鉆鉇鉈鉉鉋鉍鉑鉗鉚鉛鉞鉢鉤鉦鉬鉭鉸鉺鉻鉿銀銃銅銑銓銕銖銘銚銜銠銣銥銦銨銩銪銫銬銲銳銷銹銻銼鋁鋃鋅鋇鋌鋏鋒鋝鋟鋤鋦鋨鋪鋮鋯鋰鋱鋸鋼錁錄錆錈錐錒錕錘錙錚錛錟錠錢錦錨錫錮錯録錳錶錸鍆鍇鍊鍋鍍鍔鍘鍛鍤鍥鍬鍰鍵鍶鍺鍾鎂鎊鎔鎖鎗鎘鎢鎣鎦鎧鎩鎪鎬鎮鎰鎳鎵鏃鏇鏈鏌鏍鏑鏗鏘鏜鏝鏞鏟鏡鏢鏤鏨鏵鏷鏹鏽鐃鐉鐋鐐鐒鐓鐔鐕鐘鐙鐠鐨鐫鐮鐲鐳鐵鐸鐺鐽鐿鑄鑊鑌鑑鑒鑠鑣鑤鑭鑰鑲鑷鑼鑽鑾鑿長門閂閃閆閉開閌閎閏閑閒間閔閘閙閡閣閤閥閨閩閫閬閭閱閲閶閹閻閼閽閾閿闃闆闈闊闋闌闐闔闕闖關闞闡闢闥阨阬阯陘陜陝陣陰陳陸陽隄隉隊階隕際隨險隱隴隸隻雋雖雙雛雜雞離難雧雲電霑霤霧霽靂靄靈靚靜靣靦靨鞀鞏鞦韁韃韆韈韉韋韌韓韙韜韞韤韻響頁頂頃頄項順頇須頊頌頎頏預頑頒頓頗領頜頠頡頤頦頭頰頷頸頹頻顆題額顎顏顓願顙顛類顢顥顧顫顯顰顱顳顴風颭颮颯颱颳颶颺颼飄飆飛飢飩飪飫飭飯飲飴飼飽飾餃餅餉養餌餑餒餓餘餚餛餞餡餤館餳餵餼餽餾餿饃饅饈饉饋饌饍饑饒饗饜饞馛馬馭馮馱馳馴駁駐駑駒駔駕駘駙駛駝駟駡駢駭駱駿騁騅騍騎騏騐騖騙騫騭騮騰騶騷騸騾驀驁驂驃驄驅驊驍驏驕驗驚驛驟驢驤驥驪骯髏髒體髕髖髮鬆鬍鬚鬢鬥鬧鬨鬩鬬鬭鬮鬱魎魕魘魚魮魯魴魷鮐鮑鮒鮚鮞鮪鮫鮭鮮鯀鯁鯇鯉鯊鯔鯖鯛鯡鯢鯤鯧鯨鯪鯫鯰鯽鰈鰉鰌鰍鰒鰓鰣鰥鰨鰩鰭鰱鰲鰳鰷鰹鰻鰾鱈鱉鱒鱔鱖鱗鱘鱟鱧鱭鱷鱸鱺鳥鳧鳩鳳鳴鳶鴆鴇鴉鴕鴛鴝鴟鴣鴦鴨鴯鴰鴻鴿鵂鵑鵒鵓鵜鵝鵠鵡鵪鵬鵯鵲鵷鶇鶉鶘鶚鶩鶯鶱鶴鶹鶻鶼鶿鷂鷄鷓鷗鷙鷚鷥鷦鷯鷲鷳鷴鷸鷹鷺鸕鸚鸛鸝鸞鹵鹹鹺鹼鹽麗麥麩麪麭麵麼麽黃黌點黨黲黴黷黽黿鼂鼇鼉鼕鼴齊齋齏齒齔齙齜齟齠齡齣齦齧齪齬齲齷龍龐龔龕龜"
)
_SIMP_CHARS = (
    "丢并乱亘亚汲夫伫布占徊并来仑侣局俣系侠伥俩仓个们幸仿伦伟侧侦咱伪杰伧伞备家佣偬传伛债伤倾偻仅戮佥侨仆伪侥偾雇价仪侬亿当侩俭傧俦侪尽偿优储俪罗傩傥俨凶兑儿兖内两册胄幂净冻凛凯别删刭则克刹刚剥剐剀创铲划剧刘刽刿剑剂匡劲动勖务勋胜劳势积剿劢励劝匀匦汇匮区协恤却厍厕厌厉厣参丛寸吴呐吕尺呙员呗念问启哑启衔唤丧吃乔单哟呛啬吗呜唢哔叹喽呕啧尝唛哗唠啸叽哓呒恶嘘哒哝哕嗳哙喷吨当咛吓哜噜啮咽呖咙向喾严嘤啭嗫嚣冁呓罗苏嘱囱囵国围园圆图团垧垭执坚垩埚尧报场碱块茔垲埘涂坞埙尘堑垫墒坠堕坟墙垦坛埙压垒圹垆坏垄坜坝壮壶寿够梦伙夹奂奥奁夺奖奋妆你姗奸侄娱娄妇娅娲妫媪妈妪妩娴娆婵娇嫱袅嫒嬷嫔婴婶娘娈孙学孪宫寝实宁审写宽宠宝将专寻对导尴届尸屉扉屡层屦属冈迢峰岘岛峡崃岗仑岽峥嵛岚岩嵝崭岖崂峤峄嵘岭屿岳岿漓峦巅岩巯卺帅师帐带帧帏帼帻帜币帮帱干几仄库厕厢厩厦厨厮庙厂庑废广廪庐痈厅回弑吊弪张强别弹强弥弯汇彦雕佛后径从徕复旁征彻恒耻悦怅闷凄恶恼恽恻爱惬悫怆恺忾栗殷态愠惨惭恸惯怄怂虑悭庆戚欲忧惫怜凭愦惮愤悯怃宪忆恳应怿檩蒙怼懑恹惩懒怀悬忏惧慑恋戆钺戋戗戬战戏户仂叉扦抵拚擦殒曳抛局挟舍扪卷扫抡挣挂采拣扬换挥背构损摇捣擀抢掴掼搂挚抠抟掺捞撑挠捻挢掸掸拨抚扑揿挞挝捡拥掳择击挡担据挤抬捣拟获摈拧搁掷扩撷摆擞撸扰摅撵拢拦撄搀撺携摄攒挛摊搅揽考叙教败叙敌数敛毙斓斩断于旗升时晋昼曦晕晖阳畅暂昵了晔历昙晓暧旷晒书会望胧术圬东栀拐栅杆栀条枭弃枨枣栋栈栖桠杨枫桢业极干杩荣桤盘构枪杠椠椁桨桩乐枞梁楼标枢样朴树桦桡桥机椭横檩柽档桧检樯台槟柠槛柜橹榈栉椟橼栎橱槠栌枥榇栊榉棂樱栏权椤栾榄棂款钦叹欧欤欢岁历归殁残殒殇殚殓殡歼杀壳毁殴毋球毵毡氇气氢氩氲泛丸泛污污决没冲况泄汹里浃泾凉凄泪渌净沦渊涞浅涣减涡测浑凑浈涌汤沩准沟温湿沧灭涤荥汇沪滞渗卤浒滚满渔沤汉涟渍涨渐浆颍泼洁潜泻润浔溃滗涠涩浇涝涧渑泽泶浍淀浊浓湿泞蒙济涛滥潍滨溅泺滤滢渎泻渖浏濒泸沥潇潆泷濑弥潋澜沣滠洒漓滩灏湾滦灾为乌烃无炼炜烟茕焕烦炀荧炝热炽烨焰灯炖磷烧烫焖营灿毁烛烩烬焘烁炉烂争为爷尔床墙窗牍它瘪抵牵荦犁犊牺状狭狈狰犹狲狱狮奖独狯猃猕狞获猎犷兽獭献猕猡兹珏佩现珐珲玮琐瑶莹玛琅琏玑瑷环玺琼珑璎镶瓒瓯瓮产产苏亩毕略画畲异当畴叠痱痉酸麻麻痹疯疡痪瘗疮疟瘘疗痨痫瘅疠瘪痴痒疖症癞癣瘿瘾痈瘫癫发皑疱皲皱隳盗盏尽监盘卢荡真眦众困睁睐睾眯瞒了睑蒙胧瞩矫炮朱硖砗砚硕砀确码砖碜碛矶硗础碍矿砺砾矾砻他祆只佑秘你禄祸祯御禅礼你祷秃籼年税秆棱禀种称谷稣积颖穑秽稳获窝洼穷窑窭窥窜窍窦灶窃竞筇笔笋笕箅个笺筝节范筑箧筱笃筛筚箦篓蓑箪简篑箫檐签帘篮筹藤箨籁笼签龠笾簖篱箩吁粤粽糁粪馍粮团粝籴粜纠纪纣约红纡纥纨纫纹纳纽纾纯纰纱纸级纷纭纺细绂绁绅绍绀绋绐绌终弦组绊绗结绝绦绞络绚给绒统丝绦绝绢绑绡绠绨绥经综缍绿绸绻线绶维绾纲网缀彩纶绺绮绽绰绫绵绲缁紧绯绪缃缄缂线缉缎缔缗缘缌编缓缅纬缑缈练缏缇致萦缙缢缒绉缣绦缚缜缟缛县缝缡缩演纵缧缚纤缦絷缕缥总绩绷缫缪襁缯织缮缭绕绣缋绳绘系茧缰缳缲缴绎继缤缱缬纩续累缠缨才纤缵缆钵坛罂罚骂罢罗罴羁芈群羟羡义习翘端耧圣闻联聪声耸聩聂职聍听聋肃胁脉胫唇睃修脱胀肾脶脑肿脚肠腽肤胶腻胆脍脓脸脐膑腊胪脏脔卧临台与兴举旧船舱橹舣舰舻艰艳艹苄刍苎苟兹荆庄茎荚苋华庵烟苌莱万莴叶荭着苇药荤莳莅苍荪盖莲苁荜菱卜蒂蒌蒋葱茑荫荨蒇荞芸莸荛蒉荡芜萧蓣荟蓟芗姜蔷莶荐槁萨荠借蓝荩艺药薮苈薯蔼蔺蕲芦苏蕴苹蘖藓蔹茏兰蓠萝处呼虚虏号亏蛱蜕蚬蚀虾蜗蛳蚂萤蝼蛰蝈虮蝉蛲虫蛏蚁蝇虿蛴蝾蚝蜡蛎蛊蚕蛮众脉蔑术巷卫冲卫只衮袅里补装里制复裤裢褛亵褒袄裣裆褴袜摆衬袭核见规觅视觇觋觎睹亲觊觏觐觑觉览觌观筋觞觯触订讣计讯讧讨讦训讪讫托记讹讶讼欣诀讷访设许诉诃诊注证诂诋讵诈诒诏评诎诅词咏诩询诣试诗诧诟诡诠诘话该详诜诙诖诔诛诓夸志认诳诶诞诱诮语诚诫诬误诰诵诲说说谁课谇诽谊调谄谆谈诿请诤诹诼谅论谂谀谍谝诨谔谛谐谏谕谘讳谙谌讽诸谚谖诺谋谒谓誊诌谎谜谧谑谡谤谦谥讲谢谣谟谪谬讴谨谩证谲讥谮识谯谭谱噪谵毁译议谴护誉读赞变仇谗让谰谶赞谠谳岂竖丰艳猪豮狸猫贝贞负财贡贫货贩贪贯责贮贳赀贰贵贬买贷贶费贴贻贸贺贲赂赁贿赅资贾贼赈赊宾赇赉赐赏赔赓贤卖贱赋赕质账赌赖赚赙购赛赜贽赘赟赠赞赡赢赆赃赎赝赣赃赶赵趋趱迹局践蜷碰逾踊跄跸迹跖蹒踪跷趸踌跻跃踯跞踬蹰跹蹑蹿躜躏躯车轧轨军轵轩轫轭软轸轴轵轺轲轶轼较辂辁载轾辄挽辅轻辆辎辉辋辍辊辇辈轮辑辏输辐辗舆毂辖辕辘转辙轿辚轰辔轹轳办辞辫辩农迤屯回乃迳这连周进递游运过达违遥逊递远适迟迁选遗辽迈还迩边逻逦村合郎郏邮郓乡邹邬郧邓郑邻郸邺郐邝郦腌酝丑酝医酱酿衅酾酽释厘钆钇钌钊钉钋针钓钐扣钏钒钎钗钍钕钯钫钭钠钝钤钣钞钮钧钙钬钛钪铌铈钶铃钴钹铍钰布铀钿钾钜钻施铊铉刨铋铂钳铆铅钺钵钩钲钼钽铰铒铬铪银铳铜铣铨铁铢铭铫衔铑铷铱铟铵铥铕铯铐焊锐销锈锑锉铝锒锌钡铤铗锋锊锓锄锔锇铺铖锆锂铽锯钢锞录锖锩锥锕锟锤锱铮锛锬锭钱锦锚锡锢错录锰表铼钔锴链锅镀锷铡锻锸锲锹锾键锶锗钟镁镑熔锁枪镉钨蓥镏铠铩搜镐镇镒镍镓镞镟链镆镙镝铿锵镗镘镛铲镜镖镂錾铧镤镪锈铙铣铴镣铹镦镡铁钟镫镨镄镌镰镯镭铁铎铛钽镱铸镬镔监鉴铄镳刨镧钥镶镊锣钻銮凿长门闩闪闫闭开闶闳闰闲闲间闵闸闹阂阁合阀闺闽阃阆闾阅阅阊阉阎阏阍阈阌阒板闱阔阕阑阗阖阙闯关阚阐辟闼厄坑址陉陕陕阵阴陈陆阳堤陧队阶陨际随险隐陇隶只隽虽双雏杂鸡离难集云电沾溜雾霁雳霭灵靓静面腼靥鼗巩秋缰鞑千袜鞯韦韧韩韪韬韫袜韵响页顶顷颧项顺顸须顼颂颀颃预顽颁顿颇领颌伟颉颐颏头颊颔颈颓频颗题额颚颜颛愿颡颠类颟颢顾颤显颦颅颞颧风飐飑飒台刮飓扬飕飘飙飞饥饨饪饫饬饭饮饴饲饱饰饺饼饷养饵饽馁饿余肴馄饯馅啖馆饧喂饩馈馏馊馍馒馐馑馈馔膳饥饶飨餍馋馎马驭冯驮驰驯驳驻驽驹驵驾骀驸驶驼驷骂骈骇骆骏骋骓骒骑骐验骛骗骞骘骝腾驺骚骟骡蓦骜骖骠骢驱骅骁骣骄验惊驿骤驴骧骥骊肮髅脏体髌髋发松胡须鬓斗闹哄阋斗斗阄郁魉鬼魇鱼鲾鲁鲂鱿鲐鲍鲋鲒鲕鲔鲛鲑鲜鲧鲠鲩鲤鲨鲻鲭鲷鲱鲵鲲鲳鲸鲮鲰鲶鲫鲽鳇鳅鳅鳆鳃鲥鳏鳎鳐鳍鲢鳌鳓鲦鲣鳗鳔鳕鳖鳟鳝鳜鳞鲟鲎鳢鲚鳄鲈鲡鸟凫鸠凤鸣鸢鸩鸨鸦鸵鸳鸲鸱鸪鸯鸭鸸鸹鸿鸽鸺鹃鹆鹁鹈鹅鹄鹉鹌鹏鹎鹊鹓鸫鹑鹕鹗鹜莺骞鹤鹠鹘鹣鹚鹞鸡鹧鸥鸷鹨鸶鹪鹩鹫鹇鹇鹬鹰鹭鸬鹦鹳鹂鸾卤咸鹾碱盐丽麦麸面麦面么么黄黉点党黪霉黩黾鼋朝鳌鼍冬鼹齐斋齑齿龀龅龇龃龆龄出龈啮龊龉龋龌龙庞龚龛龟"
)
_T2S_TRANS = str.maketrans(_TRAD_CHARS, _SIMP_CHARS)

_T2S_PRE_PHRASES = (
    ("乾淨", "干净"),
    ("乾燥", "干燥"),
    ("乾渴", "干渴"),
    ("乾旱", "干旱"),
    ("乾巴", "干巴"),
    ("乾脆", "干脆"),
    ("乾糧", "干粮"),
    ("餅乾", "饼干"),
    ("乾枯", "干枯"),
    ("乾癟", "干瘪"),
    ("乾涸", "干涸"),
    ("外強中乾", "外强中干"),
)
_T2S_POST_RESTORE = (
    ("着名", "著名"),
    ("显着", "显著"),
    ("着作", "著作"),
    ("昭着", "昭著"),
    ("原着", "原著"),
    ("名着", "名著"),
    ("卓着", "卓著"),
    ("编着", "编著"),
    ("论着", "论著"),
    ("土着", "土著"),
    ("着称", "著称"),
    ("着者", "著者"),
    ("着述", "著述"),
    ("执着", "执著"),
    ("慰借", "慰藉"),
    ("狼借", "狼藉"),
    ("蕴借", "蕴藉"),
    ("了望", "瞭望"),
)


def t2s(text: str) -> str:
    """Convert Traditional Chinese to Simplified Chinese (preserving exact 1:1 character length)."""
    if not text:
        return ""
    s = text
    if "乾" in s:
        for old_p, new_p in _T2S_PRE_PHRASES:
            if old_p in s:
                s = s.replace(old_p, new_p)
    s = s.translate(_T2S_TRANS)
    if "着" in s or "借" in s or "了" in s:
        for old_p, new_p in _T2S_POST_RESTORE:
            if old_p in s:
                s = s.replace(old_p, new_p)
    return s

_FINAL_OUTPUT_NAME_RE = re.compile(
    r"_\((?:(?:UP|RV|PR)\s+\d+\s+words(?:,\s*(?:UP|RV|PR)\s+\d+\s+words)?|(?:up|rv|pr)\s*\d+(?:[\s,]+(?:up|rv|pr)\s*\d+)?)\)_",
    re.IGNORECASE,
)
_WS_RE = re.compile(r"[\s\u3000\u200b\u200c\ufeff]+")
_LOOSE_KEEP_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+")
_CN_SENT_SPLIT_RE = re.compile(r"(?<=[。？！!?；;\n])(?:[”’\"'」』）\)]*)")

_CACHE_LOCKS_GUARD = threading.Lock()
_CACHE_LOCKS: Dict[str, threading.Lock] = {}
_MEM_INDEX_CACHE: Dict[str, tuple] = {}  # norm_lib_dir -> (stat_sig_tuple, files_dict)


def _get_lock_for_key(key: str) -> threading.Lock:
    with _CACHE_LOCKS_GUARD:
        lk = _CACHE_LOCKS.get(key)
        if lk is None:
            lk = threading.Lock()
            _CACHE_LOCKS[key] = lk
        return lk


def normalize_cn(s: str) -> str:
    return _WS_RE.sub("", t2s(s or ""))


def normalize_cn_loose(s: str) -> str:
    """Keep only CJK ideographs and ASCII alphanumerics (T2S-unified) for punctuation-agnostic anchor/3-gram matching."""
    return "".join(_LOOSE_KEEP_RE.findall(t2s(s or ""))).lower()


def split_cn_sentences(text: str) -> List[str]:
    """Split Chinese paragraph into normalized non-empty sentence units."""
    if not text:
        return []
    raw_parts = _CN_SENT_SPLIT_RE.split(text.strip())
    sents = []
    for part in raw_parts:
        ns = normalize_cn(part)
        if ns:
            sents.append(ns)
    return sents


def build_row_anchors(cn_loose: str, max_anchors: int = 12) -> List[str]:
    """Sample evenly spaced 4-char (or 3-char) lookup anchors across normalized Chinese text."""
    n = len(cn_loose)
    if n < 3:
        return [cn_loose] if cn_loose else []
    k = 4 if n >= 6 else 3
    if n <= k:
        return [cn_loose]
    span = n - k
    count = min(max_anchors, span + 1)
    if count <= 1:
        return [cn_loose[:k]]
    anchors = []
    seen = set()
    for i in range(count):
        pos = round(i * span / (count - 1))
        gram = cn_loose[pos : pos + k]
        if gram not in seen:
            seen.add(gram)
            anchors.append(gram)
    return anchors


def _resolve_cache_path(resolved_lib_dir: Path) -> Path:
    norm_key = os.path.normcase(str(resolved_lib_dir))
    sha1_hex = hashlib.sha1(norm_key.encode("utf-8")).hexdigest()
    fname = f"lib_index_{sha1_hex}.json"

    candidates = []
    env_override = os.environ.get("SCATTERED_REV_CACHE_DIR", "").strip()
    if env_override:
        candidates.append(Path(env_override))
    if sys.platform == "darwin":
        candidates.append(Path.home() / "Library" / "Application Support" / "ScatteredRevisionTool")
    local_app = os.environ.get("LOCALAPPDATA", "").strip()
    if local_app:
        candidates.append(Path(local_app) / "ScatteredRevisionTool")
    candidates.append(Path(tempfile.gettempdir()) / "ScatteredRevisionTool")

    for base_dir in candidates:
        try:
            base_dir.mkdir(parents=True, exist_ok=True)
            return base_dir / fname
        except OSError:
            continue
    return Path(tempfile.gettempdir()) / fname


def is_excluded_library_file(rel_path: Path, exclude_dir_keywords: List[str]) -> bool:
    """
    Determine whether `rel_path` (relative to `lib_dir`) must be excluded from the library index:
      - `~$` Office lock/temp files or non-.docx files
      - Relative parent directories matching `exclude_library_dir_keywords`
      - Filenames starting with `初筛_`, containing `标记结果`, or matching `_(UP X words, RV Y words)_`
    """
    name = rel_path.name
    if not name.lower().endswith(".docx"):
        return True
    if name.startswith("~$") or name.startswith("."):
        return True
    if name.startswith("初筛_") or "标记结果" in name:
        return True
    if _FINAL_OUTPUT_NAME_RE.search(name):
        return True

    kw_lows = [kw.lower() for kw in exclude_dir_keywords if kw]
    for dir_part in rel_path.parent.parts:
        dp_low = dir_part.lower()
        if any(kw in dp_low for kw in kw_lows):
            return True
    return False


def _scan_library_docx_stats(resolved_lib_dir: Path, exclude_dir_keywords: List[str]) -> Dict[str, tuple]:
    """
    Recursive os.scandir walk returning {posix_rel_path: (abs_path_str, mtime_ns, size)}.
    Uses explicit `os.stat(entry.path)` (`st_mtime_ns` + `st_size`) instead of `entry.stat()`
    so Windows NTFS directory-entry caching never hides modified files!
    """
    kw_lows = [kw.lower() for kw in exclude_dir_keywords if kw]
    found: Dict[str, tuple] = {}
    root_str = str(resolved_lib_dir)

    def _walk(cur_dir: str, rel_prefix: str):
        try:
            with os.scandir(cur_dir) as it:
                entries = list(it)
        except OSError:
            return
        for entry in entries:
            ename = entry.name
            if entry.is_dir(follow_symlinks=False):
                dp_low = ename.lower()
                if ename.startswith(".") or any(kw in dp_low for kw in kw_lows):
                    continue
                next_rel = f"{rel_prefix}/{ename}" if rel_prefix else ename
                _walk(entry.path, next_rel)
            elif entry.is_file(follow_symlinks=False):
                if not ename.lower().endswith(".docx") or ename.startswith("~$") or ename.startswith("."):
                    continue
                if ename.startswith("初筛_") or "标记结果" in ename or _FINAL_OUTPUT_NAME_RE.search(ename):
                    continue
                rel_posix = f"{rel_prefix}/{ename}" if rel_prefix else ename
                try:
                    st = os.stat(entry.path)
                except OSError:
                    continue
                found[rel_posix] = (entry.path, st.st_mtime_ns, st.st_size)

    _walk(root_str, "")
    return found


def _cell_plain_text_fast(tc: ET.Element) -> str:
    t_tag = f"{W}t"
    p_tag = f"{W}p"
    return "\n".join(
        "".join(t.text or "" for t in p.iter(t_tag))
        for p in tc.findall(p_tag)
    )


def _parse_single_library_docx(task: tuple) -> tuple:
    """Worker function for ThreadPoolExecutor: parse one .docx into file index record."""
    rel_posix, abs_path_str, mtime_ns, size = task
    stem = Path(rel_posix).stem.strip()
    p_tag = f"{W}p"
    tbl_tag = f"{W}tbl"
    tr_tag = f"{W}tr"
    tc_tag = f"{W}tc"
    t_tag = f"{W}t"
    body_tag = f"{W}body"

    try:
        with zipfile.ZipFile(abs_path_str, "r") as zf:
            _validate_docx_zip(zf)
            if "word/document.xml" not in zf.namelist():
                return rel_posix, None, "missing word/document.xml"
            info = zf.getinfo("word/document.xml")
            with zf.open(info, "r") as fp:
                xml_bytes = fp.read(MAX_DOCX_MEMBER_BYTES + 1)
        _assert_safe_openxml_bytes(xml_bytes)
        root = ET.fromstring(xml_bytes)
    except Exception as ex:
        return rel_posix, {
            "rel_path": rel_posix,
            "mtime_ns": mtime_ns,
            "size": size,
            "titles": [stem] if stem else [],
            "rows": [],
            "error": str(ex).splitlines()[0][:160],
        }, str(ex)

    body = root.find(body_tag)
    file_titles = []
    if stem:
        file_titles.append(stem)

    tr_to_header: Dict[int, List[str]] = {}
    if body is not None:
        pending_headers: List[str] = []
        for ch in body:
            if ch.tag == p_tag:
                ptxt = "".join(t.text or "" for t in ch.iter(t_tag)).strip()
                if ptxt and len(ptxt) <= 240:
                    pending_headers.append(ptxt)
                    if ptxt not in file_titles and len(file_titles) < 12:
                        file_titles.append(ptxt)
            elif ch.tag == tbl_tag:
                hdr_snapshot = pending_headers[-3:] if pending_headers else []
                for tr in ch.findall(tr_tag):
                    tr_to_header[id(tr)] = hdr_snapshot
                pending_headers = []

    all_trs = root.findall(f".//{tbl_tag}/{tr_tag}")
    rows_out = []
    for r_idx, tr in enumerate(all_trs):
        tcs = tr.findall(tc_tag)
        if len(tcs) < 2:
            continue
        col_count = 3 if len(tcs) >= 3 else 2
        col3_txt = _cell_plain_text_fast(tcs[2] if col_count == 3 else tcs[1])
        has_col3 = bool(col3_txt.strip())
        cn_raw = _cell_plain_text_fast(tcs[0])
        cn_norm = normalize_cn(cn_raw)
        if not cn_norm:
            continue
        en_raw = _cell_plain_text_fast(tcs[1]) if col_count == 3 else ""
        if col_count == 3 and not has_col3 and not en_raw.strip():
            continue
        sents = split_cn_sentences(cn_raw)
        open_sents = sents[:3] if sents else [cn_norm[:80]]
        close_sents = sents[-3:] if sents else [cn_norm[-80:]]
        cn_loose = normalize_cn_loose(cn_raw)
        anchors = build_row_anchors(cn_loose)

        row_titles = [stem] if stem else []
        for hp in tr_to_header.get(id(tr), ()):
            if hp not in row_titles:
                row_titles.append(hp)

        rows_out.append({
            "rel_path": rel_posix,
            "title_candidates": row_titles,
            "row_idx": r_idx,
            "col_count": col_count,
            "cn_norm": cn_norm,
            "opening_sentences": open_sents,
            "closing_sentences": close_sents,
            "anchors": anchors,
            "en_plain": en_raw,
            "col3_preview": col3_txt[:120] if has_col3 else "",
            "has_col3": has_col3,
        })

    return rel_posix, {
        "rel_path": rel_posix,
        "mtime_ns": mtime_ns,
        "size": size,
        "titles": file_titles,
        "rows": rows_out,
    }, None


class LibraryIndex(dict):
    """
    Rich in-memory view over the persistent incremental library index.
    Supports both dict-style access (`idx["total_rows"]`, `idx["rows"]`, `idx["files"]`)
    and fast lazy lookup structures for 5-stage cascading search.
    """

    @staticmethod
    def _static_file_priority_key(rel_path: str, files_map: Dict[str, dict]) -> tuple:
        norm_rel = (rel_path or "").replace("\\", "/")
        fname = norm_rel.rsplit("/", 1)[-1]
        not_scattered = 0 if "零散" in fname else 1
        depth = norm_rel.count("/")
        in_subfolder = 1 if depth > 0 else 0
        mtime_ns = int(files_map.get(rel_path, {}).get("mtime_ns", 0) or 0)
        return (not_scattered, in_subfolder, depth, mtime_ns)

    def __init__(self, lib_dir: Path, cache_path: Path, files_map: Dict[str, dict], rebuilt_files: int, elapsed_sec: float):
        all_rows: List[dict] = []
        rows_by_rel: Dict[str, List[dict]] = {}
        # Order files preferring volume subfolders (non-`零散`, deeper relative path) and newer mtime_ns
        ordered_rels = sorted(
            files_map.keys(),
            key=lambda rp: (self._static_file_priority_key(rp, files_map), rp),
            reverse=True,
        )
        for rel_p in ordered_rels:
            f_entry = files_map[rel_p]
            f_rows = f_entry.get("rows", [])
            rows_by_rel[rel_p] = f_rows
            all_rows.extend(f_rows)

        super().__init__(
            version=INDEX_SCHEMA_VERSION,
            lib_dir=str(lib_dir),
            cache_path=str(cache_path),
            total_files=len(files_map),
            total_rows=len(all_rows),
            rebuilt_files=rebuilt_files,
            elapsed_sec=round(elapsed_sec, 4),
            files=files_map,
            rows=all_rows,
        )
        self.lib_dir = lib_dir
        self.cache_path = cache_path
        self.files_map = files_map
        self.rows: List[dict] = all_rows
        self.rows_by_rel: Dict[str, List[dict]] = rows_by_rel

        self._exact_cn_map: Optional[Dict[str, List[dict]]] = None
        self._loose_list: Optional[List[str]] = None
        self._trigram_postings: Optional[Dict[str, List[int]]] = None

    def get_file_mtime_ns(self, rel_path: str) -> int:
        return int(self.files_map.get(rel_path, {}).get("mtime_ns", 0) or 0)

    def file_priority_key(self, rel_path: str) -> tuple:
        """
        Priority tuple (higher is preferred) when multiple library files match the same paragraph:
          (not_scattered_filename, is_inside_subfolder, subfolder_depth, mtime_ns)
        """
        return self._static_file_priority_key(rel_path, self.files_map)

    @property
    def exact_cn_map(self) -> Dict[str, List[dict]]:
        if self._exact_cn_map is None:
            mp: Dict[str, List[dict]] = {}
            for r in self.rows:
                mp.setdefault(r["cn_norm"], []).append(r)
            self._exact_cn_map = mp
        return self._exact_cn_map

    @property
    def loose_cn_list(self) -> List[str]:
        if self._loose_list is None:
            self._loose_list = [normalize_cn_loose(r["cn_norm"]) for r in self.rows]
        return self._loose_list

    @property
    def trigram_postings(self) -> Dict[str, List[int]]:
        """Lazily constructed stride-2 3-gram inverted index over all library rows."""
        if self._trigram_postings is None:
            postings: Dict[str, List[int]] = {}
            loose_all = self.loose_cn_list
            for idx, s in enumerate(loose_all):
                n = len(s)
                if n < 3:
                    continue
                seen_local = set()
                positions = list(range(0, n - 2, 2))
                if (n - 3) not in positions:
                    positions.append(n - 3)
                for p in positions:
                    gram = s[p : p + 3]
                    if gram not in seen_local:
                        seen_local.add(gram)
                        postings.setdefault(gram, []).append(idx)
            self._trigram_postings = postings
        return self._trigram_postings

    def resolve_file_path(self, rel_path: str) -> Path:
        return self.lib_dir / Path(rel_path)

    def retrieve_trigram_candidates(self, query_cn: str, top_k: int = 25, allowed_rels: Optional[set] = None) -> List[dict]:
        """Retrieve top candidate rows sharing 3-grams with `query_cn`."""
        q_loose = normalize_cn_loose(query_cn)
        if len(q_loose) < 3:
            return []
        q_grams = {q_loose[i : i + 3] for i in range(len(q_loose) - 2)}
        if not q_grams:
            return []

        if allowed_rels is not None:
            scored = []
            for rel_p in allowed_rels:
                pkey = self.file_priority_key(rel_p)
                for r in self.rows_by_rel.get(rel_p, ()):
                    rl = normalize_cn_loose(r["cn_norm"])
                    hits = sum(1 for g in q_grams if g in rl)
                    if hits > 0:
                        scored.append((hits, pkey, r))
            scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
            return [r for _, _, r in scored[:top_k]]

        postings = self.trigram_postings
        counts: Dict[int, int] = {}
        for g in q_grams:
            plist = postings.get(g)
            if plist:
                for r_i in plist:
                    counts[r_i] = counts.get(r_i, 0) + 1
        if not counts:
            return []
        # Note: lower r_i already has higher file_priority_key because self.rows is ordered by file_priority_key desc
        ranked = sorted(counts.items(), key=lambda kv: (kv[1], -kv[0]), reverse=True)[:top_k]
        return [self.rows[r_i] for r_i, _ in ranked]


def _try_fast_header_check(cache_path: Path, disk_stats: Dict[str, tuple]) -> Optional[dict]:
    """
    Read only the compact manifest header at the start of `cache_path` (~60 KB for 650 files)
    to verify 100% cache freshness in ~10ms without parsing multi-megabyte row payloads.
    """
    if not cache_path.exists():
        return None
    max_hdr_bytes = max(65536, len(disk_stats) * 320 + 4096)
    try:
        with open(cache_path, "rb") as fp:
            chunk = fp.read(max_hdr_bytes).decode("utf-8", errors="ignore")
        marker_pos = chunk.find(_FILES_KEY_MARKER)
        if marker_pos == -1:
            return None
        hdr_obj = json.loads(chunk[:marker_pos] + "}")
        if hdr_obj.get("version") != INDEX_SCHEMA_VERSION:
            return None
        manifest = hdr_obj.get("manifest")
        if not isinstance(manifest, dict) or len(manifest) != len(disk_stats):
            return None
        for rel_p, (_, mt, sz) in disk_stats.items():
            m_entry = manifest.get(rel_p)
            if not m_entry or m_entry[0] != mt or m_entry[1] != sz:
                return None
        return {
            "total_files": int(hdr_obj.get("total_files", len(disk_stats))),
            "total_rows": int(hdr_obj.get("total_rows", 0)),
            "rebuilt_files": 0,
            "cache_path": str(cache_path),
        }
    except Exception:
        return None


def _build_or_load_index(
    lib_dir,
    log_fn: Optional[Callable[[str], None]] = None,
    max_workers: int = 8,
    force_rebuild: bool = False,
) -> LibraryIndex:
    t0 = time.perf_counter()
    resolved_lib = Path(lib_dir).resolve()
    if not resolved_lib.exists() or not resolved_lib.is_dir():
        raise FileNotFoundError(f"找不到语种总库文件夹：{resolved_lib}")

    norm_lib_key = os.path.normcase(str(resolved_lib))
    lock = _get_lock_for_key(norm_lib_key)

    with lock:
        if force_rebuild:
            _MEM_INDEX_CACHE.pop(norm_lib_key, None)

        cfg = load_config()
        exclude_kws = cfg.get("exclude_library_dir_keywords", ["标记结果", "初筛", "答案", "output", "temp"])
        cache_path = _resolve_cache_path(resolved_lib)

        disk_stats = _scan_library_docx_stats(resolved_lib, exclude_kws)
        stat_sig = tuple((rel_p, mt, sz) for rel_p, (_, mt, sz) in sorted(disk_stats.items()))

        # Fast path 1: In-process memory cache when disk stats & cache file existence match
        if not force_rebuild:
            mem_hit = _MEM_INDEX_CACHE.get(norm_lib_key)
            if mem_hit is not None and mem_hit[0] == stat_sig and cache_path.exists():
                elapsed = time.perf_counter() - t0
                return LibraryIndex(resolved_lib, cache_path, mem_hit[1], rebuilt_files=0, elapsed_sec=elapsed)

        # Load persistent JSON cache if present (skipped when force_rebuild=True)
        cached_files: Dict[str, dict] = {}
        cache_loaded_ok = False
        if not force_rebuild and cache_path.exists():
            try:
                with open(cache_path, "r", encoding="utf-8") as f:
                    raw_cache = json.load(f)
                if (
                    isinstance(raw_cache, dict)
                    and raw_cache.get("version") == INDEX_SCHEMA_VERSION
                    and isinstance(raw_cache.get("files"), dict)
                ):
                    cached_files = raw_cache["files"]
                    cache_loaded_ok = True
            except Exception:
                cached_files = {}
                cache_loaded_ok = False

        next_files: Dict[str, dict] = {}
        to_parse = []
        for rel_p, (abs_p, mt, sz) in disk_stats.items():
            prev = None if force_rebuild else cached_files.get(rel_p)
            if (
                prev is not None
                and prev.get("mtime_ns") == mt
                and prev.get("size") == sz
                and isinstance(prev.get("rows"), list)
            ):
                next_files[rel_p] = prev
            else:
                to_parse.append((rel_p, abs_p, mt, sz))

        deleted_count = sum(1 for old_k in cached_files if old_k not in disk_stats)
        rebuilt_count = len(to_parse)

        if to_parse:
            workers = max(1, min(int(max_workers or 8), len(to_parse)))
            if log_fn and (force_rebuild or len(to_parse) >= 5):
                mode_lbl = "强制全量重建总库索引" if force_rebuild else "多线程建立/更新总库索引"
                log_fn(f"📚 正在{mode_lbl}（需解析 {len(to_parse)}/{len(disk_stats)} 个文档，线程数={workers}）...")
            if workers == 1:
                results = [_parse_single_library_docx(t) for t in to_parse]
            else:
                with ThreadPoolExecutor(max_workers=workers) as ex:
                    results = list(ex.map(_parse_single_library_docx, to_parse))

            for rel_p, record, err_msg in results:
                if record is not None:
                    next_files[rel_p] = record
                if err_msg and log_fn:
                    log_fn(f"  ⚠️ 跳过无法读取的总库文件 {rel_p}: {err_msg.splitlines()[0][:100]}")

        need_save = force_rebuild or (not cache_loaded_ok) or (rebuilt_count > 0) or (deleted_count > 0)
        if need_save:
            total_rows = sum(len(v.get("rows", ())) for v in next_files.values())
            manifest_hdr = {
                rel_p: [v.get("mtime_ns", 0), v.get("size", 0), len(v.get("rows", ()))]
                for rel_p, v in next_files.items()
            }
            payload = {
                "version": INDEX_SCHEMA_VERSION,
                "lib_dir": str(resolved_lib),
                "updated_at": time.time(),
                "total_files": len(next_files),
                "total_rows": total_rows,
                "manifest": manifest_hdr,
                "files": next_files,
            }
            try:
                cache_path.parent.mkdir(parents=True, exist_ok=True)
                tmp_path = cache_path.with_name(f"{cache_path.name}.tmp_{os.getpid()}_{threading.get_ident()}")
                with open(tmp_path, "w", encoding="utf-8") as f:
                    json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
                os.replace(tmp_path, cache_path)
            except OSError as ex:
                if log_fn:
                    log_fn(f"  ⚠️ 总库索引缓存写入失败（不影响本次运行）: {ex}")

        _MEM_INDEX_CACHE[norm_lib_key] = (stat_sig, next_files)
        elapsed = time.perf_counter() - t0
        return LibraryIndex(
            resolved_lib,
            cache_path,
            next_files,
            rebuilt_files=rebuilt_count,
            elapsed_sec=elapsed,
        )


def get_library_index(
    lib_dir,
    log_fn: Optional[Callable[[str], None]] = None,
    max_workers: int = 8,
    force_rebuild: bool = False,
) -> LibraryIndex:
    """Load or incrementally update (or force-rebuild) the persistent library index and return a `LibraryIndex`."""
    return _build_or_load_index(lib_dir, log_fn=log_fn, max_workers=max_workers, force_rebuild=force_rebuild)


def ensure_library_index(
    lib_dir,
    log_fn: Optional[Callable[[str], None]] = None,
    max_workers: int = 8,
    force_rebuild: bool = False,
) -> dict:
    """
    Ensure the persistent incremental library index for `lib_dir` is up-to-date.
    When `force_rebuild=True`, clears in-memory cache and re-parses all `.docx` files in `lib_dir`.
    Returns summary dict:
      {"total_files": int, "total_rows": int, "rebuilt_files": int, "cache_path": str, "elapsed_sec": float}
    """
    t0 = time.perf_counter()
    resolved_lib = Path(lib_dir).resolve()
    if not resolved_lib.exists() or not resolved_lib.is_dir():
        raise FileNotFoundError(f"找不到语种总库文件夹：{resolved_lib}")

    if not force_rebuild:
        norm_lib_key = os.path.normcase(str(resolved_lib))
        lock = _get_lock_for_key(norm_lib_key)
        with lock:
            cfg = load_config()
            exclude_kws = cfg.get("exclude_library_dir_keywords", ["标记结果", "初筛", "答案", "output", "temp"])
            cache_path = _resolve_cache_path(resolved_lib)
            disk_stats = _scan_library_docx_stats(resolved_lib, exclude_kws)
            stat_sig = tuple((rel_p, mt, sz) for rel_p, (_, mt, sz) in sorted(disk_stats.items()))

            mem_hit = _MEM_INDEX_CACHE.get(norm_lib_key)
            if mem_hit is not None and mem_hit[0] == stat_sig and cache_path.exists():
                tot_rows = sum(len(v.get("rows", ())) for v in mem_hit[1].values())
                return {
                    "total_files": len(mem_hit[1]),
                    "total_rows": tot_rows,
                    "rebuilt_files": 0,
                    "cache_path": str(cache_path),
                    "elapsed_sec": round(time.perf_counter() - t0, 4),
                }

            fast_res = _try_fast_header_check(cache_path, disk_stats)
            if fast_res is not None:
                fast_res["elapsed_sec"] = round(time.perf_counter() - t0, 4)
                return fast_res

    idx = _build_or_load_index(lib_dir, log_fn=log_fn, max_workers=max_workers, force_rebuild=force_rebuild)
    return {
        "total_files": int(idx["total_files"]),
        "total_rows": int(idx["total_rows"]),
        "rebuilt_files": int(idx["rebuilt_files"]),
        "cache_path": str(idx["cache_path"]),
        "elapsed_sec": round(time.perf_counter() - t0, 4),
    }
