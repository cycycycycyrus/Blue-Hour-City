# Blue Hour City — 90-day Instagram Content Master Board, Version 3
# Derived from build_v2.py. Changes: see "Changelog v2→v3" sheet (v1→v2 kept).
import datetime as dt, csv, re
from collections import Counter
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

OUT="/workspace/bluehour/90day_calendar_v3.xlsx"; OUTCSV="/workspace/bluehour/90day_calendar_v3.csv"
V2X="/workspace/bluehour/90day_calendar_v2.xlsx"
WHY="【Why Motion > Static】"
C,B,L="Deadpan Comedy","Bittersweet Case","Lore Artifact"
S,K,M,ST="Static","Carousel (static)","Motion","Story"
start=dt.date(2026,10,26)  # Mon
def D(m,d): return dt.date(2026 if m>=10 else 2027,m,d)
# feed dates: launch week Mon/Wed/Fri, then Tue/Thu/Sat
feed_dates=[start,start+dt.timedelta(2),start+dt.timedelta(4)]
for w in range(1,13):
    ws_=start+dt.timedelta(7*w); feed_dates+=[ws_+dt.timedelta(1),ws_+dt.timedelta(3),ws_+dt.timedelta(5)]
def phase(d):
    if d<=dt.date(2026,11,22): return "M1 Meet Red Panther"
    if d<=dt.date(2026,12,27): return "M2 The Things He Finds"
    return "M3 Something He Never Found"

STYLE=("STYLE LOCK: bold black outlines, rough oil pastel / wax crayon texture, limited palette of cobalt blue + red-orange "
       "(off-white paper highlights only), 90s indie editorial comic, flat graphic composition, grainy paper, 4:5 portrait.")
CHAR=("CHARACTER LOCK — Red Panther: anthropomorphic red panther, black sunglasses (always on), leopard-print jacket, gold chain, "
      "white tank top, black baggy pants, hands in pockets (default pose unless the action says otherwise), deadpan expression.")
NOTXT=" Leave signs/labels blank for hand-lettering in post."
def P_(scene,red=True,txt=False): return scene.strip()+(NOTXT if txt else "")+" | "+STYLE+(" | "+CHAR if red else "")
NA="— (static, no motion)"; NT="N/A (static illustration)"

# Each post: dict(f=format, n=frame count, new=new frames to draw, p=pillar, t=title, sc=scene, cap=caption,
#                 sm=smoke, pin, ip=image prompt, hk=motion hook, tool, ast=asset ref, nt=notes)
#                 v3: tier=Motion Tier (Hero/Simple), snd=Sound design
def post(f,n,new,p,t,sc,cap,ip,ast,nt,sm="N",pin="",hk=NA,tool=NT,date=None,sid=None,tier="—",snd="—"):
    return dict(f=f,n=n,new=new,p=p,t=t,sc=sc,cap=cap,sm=sm,pin=pin,ip=ip,hk=hk,tool=tool,ast=ast,nt=nt,date=date,sid=sid,tier=tier,snd=snd)

FEED=[
# ---------------- M1 ----------------
post(S,1,1,C,"Midnight Returns — Open-ish",
 "偵探式開場 detective intro：Midnight Returns 舖面 wide shot，藍色夜景 Blue City。Red Panther 企喺 counter 後面，hands in pockets，身後一面牆掛滿 labelled lost items（遮、鎖匙、單隻手套）。門口手寫 sign「OPEN (ISH)」。背景角落有個上咗鎖嘅 drawer（唔 highlight，自然擺喺度）。",
 "Midnight Returns. I find things. I return things. Not feelings.",
 P_("Wide shot of a tiny late-night lost-and-found shop 'Midnight Returns' in a blue city at night. Red Panther stands behind the counter, hands in pockets; wall behind him covered with tagged lost items (umbrellas, keys, a single glove). Hand-written door sign 'OPEN (ISH)'. A small locked drawer sits in the background corner, not emphasised.",txt=True),
 "character_fullbody, diner_exterior（街景 / 舖面構圖參考）",
 "LAUNCH 26/10（Mon）。Pin #1 = Detective。Bio 同步：unofficial night finding service。Drawer 第一次出現喺 background，唔解釋。建議 21:30 HKT 發佈。",pin="Pin 1 — Detective"),
post(M,3,3,C,"Where Are My Sunglasses",
 "Motion 7–9s：Red Panther 喺舖頭翻箱倒櫃搵 sunglasses（拉開 cabinet → 揭 cushion → 望 lost-items 牆），最後鏡頭 pan 到牆上塊鏡：佢一直戴住。Freeze frame 1 拍。Drawer 喺背景。",
 "Case closed. Don't ask.",
 P_("Keyframe sequence (3 poses, same room): K1 Red Panther pulling open a cabinet, searching, deadpan; K2 Red flipping a sofa cushion; K3 camera on a wall mirror: Red's reflection clearly WEARING the black sunglasses, he freezes.",),
 "character_fullbody, closeup（鏡中反射用 closeup）",
 "由 v1 #12 調前到 launch week，Pin #2 = Comedy。【Why Motion > Static】(1) 呢個 gag 嘅笑位係「搵咗好耐」→「原來一直戴住」，需要時間累積先有 payoff，Static 要靠 2 格先講到，冇咁爽；(2) Launch week 需要一條 Reel 去 reach non-followers，pin grid 三格之中有一格會郁更吸睛；(3) 只需 3 張 pose keyframe + hard cut + camera shake，唔使 AI video，製作成本低。Loop：freeze 後 cut 返第一格，鼓勵重睇。\nv3 HERO：launch week 第一條 Reel + Pin #2，係 non-followers 第一印象，定全季 motion 質素標準；值得 polish（pose 清晰、cut timing、鏡中反射）。",
 pin="Pin 2 — Comedy",tier="Hero",
 snd="Cabinet「砰」、cushion「噗」，每個 hard cut 配一下低頻 thud + camera shake；鏡中 reveal 一刻全靜，只有鏡片「叮」一聲反光；freeze 1 拍 silence 再 loop。冇音樂（deadpan）。",hk="0–1s：extreme close-up 佢對手猛咁拉開 cabinet，砰一聲，字幕「Lost: sunglasses.」",
 tool="After Effects（3 pose cuts + camera shake + SFX）；Kling 可選用於 cushion 飛起 2s。唔需要長 AI video"),
post(K,4,4,B,"Ep01 Blue Umbrella",
 "Carousel 4張：1) Bus Stop 17 落雨夜，小女孩望住空 bench，「LOST」；2) Red Panther 喺 Route 17 巴士 lost-property 箱搵到一把普通 blue umbrella；3) 遮打開，傘面內側寫滿佢已故爸爸嘅手寫 notes（「記得帶遮」「考試加油」）；4) Red Panther 遞把遮俾佢，自己企喺雨度冇遮，hands in pockets。",
 "Next time, lose something cheaper.",
 P_("Carousel, 4 frames, consistent rainy night palette. F1: little girl at 'Bus Stop 17' staring at an empty bench in heavy rain. F2: Red Panther digging a plain blue umbrella out of a bus lost-property box. F3: the umbrella opened from below, its inner canopy covered in a late father's handwritten notes. F4: Red hands the umbrella to the girl and stands in the rain without one, hands in pockets.",txt=True),
 "streetlamp, character_fullbody, closeup",
 "LAUNCH 30/10（Fri）。Pin #3 = Emotion。由 Static 改做 Carousel：第3張「傘內手寫字」做 reveal swipe，帶 saves。Bittersweet 定調：嘴硬心軟。",pin="Pin 3 — Emotion"),
post(K,3,3,C,"Bread Panther",
 "Carousel 3張：1) Blue Diner 櫃位落 order；2) 杯咖啡寫住「BREAD PANTHER」；3) 佢照飲，hands in pockets 行出門，sunglasses 反光。",
 "Not correcting it. It's 2 a.m.",
 P_("Carousel, 3 frames. F1: Red Panther ordering at a late-night diner counter. F2: close-up of a paper coffee cup with a misspelled name. F3: Red walking out sipping the coffee, hands in pocket (one holding cup), sunglasses reflecting neon.",txt=True),
 "diner, closeup","v1 4張 → 3張（刪重複嘅「望住杯」格）。Daily life gag。"),
post(S,1,1,C,"Leopard Rumor",
 "洗衣舖 laundromat：Red Panther 拎住啱啱洗完嘅 leopard-print jacket，豹紋褪晒色變到好淡。佢依然戴 sunglasses，表情零變化。",
 "It was leopard print. Now it's a leopard rumor.",
 P_("Laundromat at night, washing machines glowing cobalt. Red Panther in white tank holds up his leopard-print jacket, now washed out to a ghost of a pattern. Zero expression."),
 "character_fullbody","Comedy，容易 share。Stories 做「cold wash or hot wash?」poll。之後 Backstage Pass 會 callback 呢件 jacket。"),
post(K,4,4,B,"Ep02 Wrong Key",
 "Carousel 4張：1) 老伯喺 Midnight Returns 遞出一條舊 key；2) Red Panther 喺 Old Star Mall 一道舊門試匙；3) 打開一間荒廢 piano room，老伯坐低彈琴，塵埃喺燈光入面飄；4) Red Panther 喺門口背影，hands in pockets。",
 "Key still works. Memory doesn't have to.",
 P_("Carousel, 4 frames. F1: an old man hands an old brass key across the Midnight Returns counter. F2: Red Panther tries the key in a forgotten door inside an empty 1980s shopping mall. F3: abandoned piano room, dust floating in a shaft of light, the old man sits and plays. F4: Red seen from behind in the doorway, hands in pockets."),
 "character_fullbody, closeup","v1 5張 → 4張（合併「開門」同「彈琴」）。Bittersweet 主力，目標 saves。Old Star Mall 第一次出場。"),
post(S,1,1,C,"The Machine Took the Chain",
 "Blue Diner 門口 vending machine：Red Panther 條 gold chain 夾咗喺出貨口，佢半跪、一隻手仲插袋，另一隻手拉條鏈。",
 "The machine took the chain. I took it personally.",
 P_("Outside a late-night diner, a glowing vending machine. Red Panther half-kneeling, his gold chain caught in the dispenser flap, one hand still in pocket, the other tugging the chain."),
 "diner_exterior, character_fullbody","Daily life gag。Hands in pockets running joke。"),
post(S,1,1,B,"Thrown, Not Lost",
 "【拒絕接 case】西裝男人衝入 Midnight Returns：「我琴晚喺碼頭掟咗隻求婚戒指落海，幫我搵返，我想賣咗佢。」Red Panther 冇郁，只係用下巴指一指 counter 上嘅 sign「LOST ITEMS ONLY」。",
 "Thrown is not lost. Different department.",
 P_("Inside Midnight Returns. A frantic man in a wet suit leans over the counter gesturing toward the harbour. Red Panther doesn't move, hands in pockets, nodding at a small counter sign.",txt=True),
 "character_fullbody","新 case（取代 v1 One Glove 修補手套）。第一個「佢唔幫」嘅 case：顯示佢有原則，唔係乜都 fix。留言區會討論 → comments。"),
post(S,1,1,C,"Lost: Patience",
 "Bus Stop 17 柱上貼咗張 Red Panther 自己寫嘅 lost poster：「LOST: PATIENCE. LAST SEEN 11:58 PM. NO REWARD.」佢企喺隔離等巴士，hands in pockets，巴士遲到嘅時間表。",
 "Still looking. Not very hard.",
 P_("Bus stop at night under a streetlamp. A hand-made 'LOST' poster taped to the pole. Red Panther waits next to it, hands in pockets, a delayed bus timetable glowing.",txt=True),
 "streetlamp, character_fullbody","新 Red-centric gag（取代 v1 貓 post 'Promoted. Still Unpaid.'）。"),
post(M,1,1,C,"Prices Subject to Mood",
 "Motion 10–12s：Midnight Returns 手寫 price board，字一行行 flicker 轉：「Rude: x2」「Bad day: free」「Kids: free」「Cats: negotiable」。最後 Red Panther 隻手入鏡用粉筆加一行「Me: closed」。",
 "Prices subject to mood.",
 P_("Single background plate: a hand-written chalk price board on the shop wall, empty lines for text, Red Panther's hand with chalk entering frame bottom right.",txt=True),
 "closeup, character_fullbody",
 "Text-heavy motion：After Effects post-production, not AI video（AI video 會整爛啲字）。只畫 1 張 board 底圖，所有字喺 AE 逐行 animate。Charges by mood 設定。\n【Why Motion > Static】笑位靠逐行出現嘅節奏，最後一行「Me: closed」要等一拍先有 punchline；Static 一次過讀晒 = 冇 timing。",tier="Simple",
 snd="每行一下粉筆「嚓嚓」+ 輕微電流 flicker「滋」；最後一行前停一拍無聲，再粉筆重重一下。冇音樂。",
 hk="0–1s：board 第一行「Rude: x2」用力 flicker 出現 + 粉筆聲",tool="After Effects post-production, not AI video"),
post(M,2,2,C,"Door Says Pull",
 "Motion 5–6s（Low Motion）：Blue Diner 門口，玻璃門寫住「PULL」。Red Panther hands in pockets 企喺門前一動不動，等。一拍、兩拍——neon sign 閃一下，佢都冇郁。終於有客由入面推門出嚟，佢唔使拎手出嚟就行咗入去。",
 "Door says pull. Hands say no.",
 P_("Two keyframes, same locked-off camera. K1: late-night diner entrance, Red Panther stands perfectly still before a glass door marked for pulling, hands firmly in pockets, waiting. K2: same frame, a customer inside pushes the door open from within; Red steps through without taking his hands out.",txt=True),
 "diner_exterior, character_fullbody",
 "v2 Static → v3 Motion（Cyrus #11）。"+WHY+"笑位喺「等」嘅節奏：Static 只見到佢企喺度，Motion 可以 hold 住 2–3 拍尷尬沉默，再俾門由入面自己開——timing 本身就係 gag。Low Motion：鎖死鏡頭 + 1 個動作，成本低。Hands-in-pockets running joke 正式成形。M1 第 3 條 motion。",
 hk="0–1s：門上「PULL」大特寫 → cut wide，佢已經企喺度、零動作 + neon hum",
 tool="Kling（Low Motion：neon flicker + 客人推門 2s）或 After Effects（2 keyframes + 輕微 camera breathe + hold timing）",tier="Simple",
 snd="Neon hum 底噪 + 遠處 diner 杯碟聲；等嘅兩拍完全靜（silence = 笑位）；門被推開「叮」門鈴 + 佢一下腳步。冇音樂。"),
post(S,1,1,B,"Ep03 Toy Panther (Part 1)",
 "Blue Diner 卡位：小朋友舉起一隻殘舊 red panther 毛公仔，比住 Red Panther 塊面：「好似你。」公仔左耳爆咗線。之後小朋友走咗，公仔留咗喺卡位（變成 lost item）。",
 "\"It looks like you.\" It doesn't.",
 P_("Diner booth. A small child holds up a worn plush red panther toy next to Red Panther's face for comparison; the toy's left ear is torn open at the seam. Red stares, deadpan."),
 "diner, closeup","Ep03 Part 1，M1 收尾。要畫清楚：爆線嘅係「左耳」，同埋公仔被遺留喺卡位 → 下一 post 先 make sense。"),
# ---------------- M2 ----------------
post(S,1,1,B,"Inventory: 2. Returns: 1.",
 "Midnight Returns counter，一眼睇晒佢做咗咩：左邊係小朋友嗰隻舊公仔，左耳用紅線縫返好（針步明顯），掛住 return tag「Bus Stop 17 / kid」；右邊係一隻全新 red panther 公仔，價錢牌未剪，旁邊張 receipt。Sewing kit 未收好。Red Panther 背影走開。",
 "Inventory: 2. Returns: 1.",
 P_("Close tabletop shot on the Midnight Returns counter. LEFT: the old worn plush red panther with its left ear freshly stitched with visible red thread, a return tag tied on. RIGHT: an identical brand-new plush red panther with the price tag still attached, a receipt beside it. An open sewing kit. Red Panther walks away out of focus in the background, hands in pockets.",txt=True),
 "closeup, character_fullbody",
 "Ep03 Part 2 payoff（邏輯修正）：同一格要見到「新買嗰隻」+「舊嗰隻已縫好隻耳」，一眼明白：佢幫小朋友修好要還嘅嗰隻，自己偷偷買多隻。Caption 嘅「Returns: 1」= 舊嗰隻會還。全 Season 唯一一個「偷偷修補」case。"),
post(S,1,0,C,"The Position Has Been Filled",
 "用現有 artwork：stray cat 霸咗 Red Panther 張 stool，佢企喺隔離 hands in pockets 望住隻貓，面無表情。",
 "The position has been filled. Temporarily.",
 P_("(Existing artwork — no new generation.) Stray cat sitting on Red Panther's stool, Red standing beside it, hands in pockets, staring."),
 "existing artwork（stray cat stool 圖），character_fullbody",
 "由 launch day Pin #2 調後到 M2 做 minor comedy，唔 pin。貓只係偶爾客串（全季只有 2 個貓主題 post），唔做 second lead。v1 'Temporary Employee' carousel 已刪。"),
post(S,1,1,L,"Torn Band Photo",
 "Red Panther 執 cabinet 時跌出一張 torn three-person band photo：三個人影，其中一個戴 sunglasses，第三個人被撕走一半。佢用手指壓住張相。Drawer 喺背景。",
 "Not lost. Just misplaced on purpose.",
 P_("Close-up: Red Panther's finger pressing down on an old torn photograph of a three-person band on the floor; one member wears sunglasses, the third figure is half torn away. Open cabinet and a locked drawer blurred in the background."),
 "closeup","Lore artifact #1。唔解釋，留言區俾 fans 估第三個人。Finale Option B 會用。"),
post(S,1,1,B,"Stopped Watch",
 "Blue Diner：Red Panther 將一隻搵返嘅舊 wristwatch 推過枱面俾中年男人，錶停咗喺 2:14。男人拎起，冇叫佢整：「唔使郁佢，就係要停喺度。」Red Panther 收返隻手入袋。",
 "It doesn't run. He said that's the point.",
 P_("Diner table close-up. Red Panther slides a found vintage wristwatch, hands stopped at 2:14, across the table to a middle-aged man who holds it gently. Neon diner sign blurred behind."),
 "diner, closeup","v1 Motion（佢整好隻錶）→ v2 Static，唔再 fix：客人選擇保留停咗嘅時間。減少「偷偷修好」重複結構。"),
post(M,2,2,C,"Be More Specific",
 "Motion 6–8s（Low–Medium）：客人喺 counter 講「我唔見咗副 black sunglasses」。Red Panther 冇出聲，轉身慢慢拉開身後成個 tall cabinet；鏡頭跟住門慢慢 pan 過去揭開：入面幾十副一模一樣嘅 black sunglasses 排得整整齊齊。Cut 返客人塊面。",
 "Be more specific.",
 P_("Two keyframes. K1: shop counter, a customer leaning in asking; Red Panther behind the counter, deadpan, one hand on a tall closed cabinet door, other hand in pocket. K2: the cabinet fully open revealing dozens of identical black sunglasses in neat rows, composed wide for a slow lateral camera reveal; the customer stares."),
 "character_fullbody",
 "v2 Static → v3 Motion（Cyrus #17）。"+WHY+"Static 一眼見晒幾十副，冇咗期待；Motion 用 camera reveal 控制觀眾幾時見到數量，越開越多 = 笑位放大。Sunglasses running gag 第二彈（callback Pin #2），高 share 潛力。",
 hk="0–1s：客人字幕「Lost: black sunglasses.」+ cabinet 門鉸「吱——」開始響",
 tool="Kling（cabinet 門慢開 + camera reveal）或 2D animation（After Effects 將 K2 做 lateral pan / parallax）",tier="Simple",
 snd="Cabinet 門鉸一條長「吱——」跟 reveal 速度；門全開嗰下靜一拍；最後細細聲「叮」（兩副 sunglasses 互碰）。冇音樂。"),
post(K,4,4,L,"FOR RED",
 "Carousel 4張：1) 深夜 Midnight Returns，drawer 特寫；2) key 插入 lock，佢冇扭；3) 終於打開：cassette tape label 寫「FOR RED — PLAY WHEN YOU'RE READY」；4) 佢關返 drawer，靠牆，煙升起。佢舖頭冇 cassette player。",
 "Not ready. Next question.",
 P_("Carousel, 4 frames, very dark blue. F1: close-up of a small locked wooden drawer under lamp light. F2: Red Panther's hand turns a key halfway, hesitates. F3: drawer open, an old cassette tape with a hand-written label. F4: drawer closed, Red leaning on the wall, a thin line of cigarette smoke.",txt=True),
 "cassette, closeup","M2 重點：'FOR RED' label reveal。Smoke 2/3。埋伏：佢冇 player（之後 cassette player arc 嘅起因）。",sm="Y"),
post(M,3,3,B,"No Charge",
 "Motion 7–9s（Medium）：Bus Stop 17 柱上貼住小朋友手畫嘅 lost dog poster，風吹起一角。Red Panther 抱住隻小狗入鏡、放低；小狗衝向主人，小朋友跪低攬住。小朋友抬頭想講多謝——Red Panther 已經轉身 hands in pockets 行開，只剩 poster 喺風中拍。",
 "No charge. Don't tell anyone.",
 P_("Three keyframes, bus stop at night. K1: a child's crayon lost-dog poster on the pole flapping in the wind; Red Panther enters frame carrying a small dog. K2: the dog leaps into the kneeling child's arms. K3: the child looks up to say thanks, but Red is already walking away out of the lamp light, hands in pockets, poster corner lifting in the wind.",txt=True),
 "streetlamp, character_fullbody",
 "v2 Static → v3 Motion（Cyrus #19；推翻 v2「純溫馨唔值得做 motion」）。"+WHY+"Bittersweet 位喺時間差：小朋友抬頭嗰刻佢已經走咗。Static 要將重逢同背影擺埋同一格；Motion 先俾觀眾感受重逢，再發現佢冇留低等多謝 = 嘴硬心軟。Simple tier（唔做 Hero）：情緒靠 timing 唔靠 polish；multi-character 係 Seedance 強項但手/狗容易爛，regen 上限 2 次，唔得就退返 AE 2D（K2→K3 cut）。目標 shares。",
 hk="0–1s：poster 大特寫被風吹起一角 + 遠處一下狗吠",
 tool="Seedance（multi-character：狗衝向主人 + 小朋友攬住，3–4s）→ After Effects 接 K3 背影 + poster 飄動",tier="Simple",
 snd="風聲底；狗爪喺地面跑嘅 pitter-patter + 一下興奮狗吠；小朋友吸氣講「Thank—」被 cut；Red 腳步漸遠，最後只剩風同 poster 拍動。"),
post(S,1,1,C,"Back in Five",
 "Midnight Returns counter：「BACK IN 5 MIN」牌已經鋪滿塵同蜘蛛網。Red Panther 坐喺牌後面瞓著咗，sunglasses 照戴。",
 "Back in five. Didn't say which five.",
 P_("Shop counter at night: a 'BACK IN 5 MIN' sign covered in dust and a cobweb. Red Panther asleep upright behind it, arms crossed, sunglasses on.",txt=True),
 "character_fullbody","新 Red-centric gag（保持 comedy ≈40%）。"),
post(K,3,3,B,"Found the Photo",
 "Carousel 3張：1) 老太太拎住一張舊相，係一間舊茶樓；2) Red Panther 企喺原址，已經變咗 construction site 圍板；3) 佢喺 Blue Diner 遞返張相俾佢，枱上兩杯奶茶。",
 "Found the photo. The place is your problem.",
 P_("Carousel, 3 frames. F1: elderly woman holding an old photo of a traditional Hong Kong teahouse. F2: Red Panther standing before construction hoarding where the teahouse used to be. F3: diner table, Red slides the photo back to her, two cups of milk tea."),
 "diner, character_fullbody","Deadpan + bittersweet。Hong Kong 拆卸舊區共鳴，saves/shares。"),
post(M,2,2,L,"Taxi Receipt, 02:47",
 "Motion 8–10s：一張 10-year-old taxi receipt 由 jacket 內袋跌出，飄落地。Taxi headlights 由窗外掃過，照到 receipt：日期十年前、時間 02:47、目的地「Last Light Club」。",
 "Kept it. Don't remember why. That's a lie.",
 P_("Two keyframes. K1: dark shop floor, an old thermal taxi receipt falling from a leopard-print jacket's inner pocket. K2: taxi headlights sweep across the floor, lighting up the receipt (date, time and destination blank for lettering).",red=True,txt=True),
 "closeup, streetlamp","Lore artifact #2（真 reveal：第一次將 Last Light Club 同佢過去連埋）。【Why Motion > Static】headlight 由黑暗掃過、照亮收據嗰一刻 = reveal 時刻，Static 只能畫「已經照住」嘅結果，失去「被照出嚟」嘅懸念。Finale VO（Option C，已定）直接 payoff 呢張收據。",tier="Simple",
 snd="紙仔飄落嘅細微紙聲；窗外的士引擎由遠到近經過（doppler）+ 車頭燈掃過時低頻 whoosh；之後回復死寂。",
 hk="0–1s：黑畫面，一束車頭燈由左掃到右，紙仔飄落",tool="Kling（receipt 飄落 + headlight sweep）→ After Effects 加 receipt 字"),
post(S,1,1,B,"Wrong Address",
 "【morally grey】女人求 Red Panther 喺佢阿妹讀之前攞返封寄錯咗嘅信（兩姊妹多年冇講嘢）。Red Panther 喺阿妹大廈信箱搵到封信……然後冇攞走，親手塞入阿妹門縫。畫面：佢蹲喺門口，信半入門縫。",
 "Client wanted it back. The letter wanted to arrive.",
 P_("Narrow old Hong Kong apartment corridor at night. Red Panther crouches and slides an envelope under a door, one hand in pocket. Fluorescent tube light, cobalt shadows."),
 "character_fullbody","新 morally grey case：佢違反客人意願。唔交代結果（姊妹有冇和好）。留言區辯論「佢啱唔啱」→ comments + sends。"),
post(S,1,1,C,"Gifts Are Not Lost Items",
 "聖誕前：有人喺 Midnight Returns 門口留低一份 gift，tag 寫「for whoever finds it」。Red Panther 喺 gift 上蓋印「RETURN TO SENDER」，hands in pockets 企返埋一邊。",
 "Gifts are not lost items. Returned.",
 P_("Shop doorstep at night with a small wrapped gift and a tag. A big red-orange rubber-stamp mark on the wrapping. Red Panther stands beside it, hands in pockets, unimpressed.",txt=True),
 "character_fullbody","Christmas 前 comedy。v1 隻貓坐喺 gift 上 → 刪走貓，focus 返 Red。"),
post(S,1,1,B,"Longest Night",
 "【失敗 case】冬至 Winter Solstice：婆婆每年冬至用嚟裝湯圓寄俾海外個仔嘅舊 thermos 唔見咗。Red Panther 搵咗成晚都搵唔到。佢帶住 Blue Diner 借返嚟嘅 thermos 出現，婆婆一眼知唔係佢嗰個。最後兩個人對坐，兩碗湯圓。",
 "Didn't find it. Stayed for soup.",
 P_("Diner booth on winter solstice night. An elderly woman and Red Panther sit across from each other, two bowls of tangyuan; a generic diner thermos on the table that is clearly not hers. Warm red-orange lamp vs cobalt window."),
 "diner, character_fullbody","12月22日 冬至 hook（HK 本地共鳴）。改為失敗 case：佢搵唔到，但留低陪佢。唔再「搵返 + 換蓋」。"),
post(M,3,3,B,"Snows Anyway",
 "Motion 7–9s（Low–Medium）：Christmas Eve。Red Panther 將有裂痕嘅 snow globe 原封不動還俾小朋友（冇整，水都漏晒）。小朋友照樣搖——乜都冇。佢舉高對住窗，Blue City 嘅燈透過裂痕散開，短短一兩秒好似落緊雪。Red Panther 望開一邊。",
 "Still broken. Snows anyway.",
 P_("Three keyframes, Christmas Eve, shop window. K1: Red Panther sets a cracked, empty snow globe into a child's hands, unrepaired. K2: the child shakes it hard; nothing inside. K3: the child lifts it to the window; city lights refract through the cracks into drifting points like falling snow; Red beside them, hands in pockets, looking away."),
 "closeup, character_fullbody",
 "v2 Static → v3 Motion，HERO（Cyrus #26）。"+WHY+"「冇雪 → 有雪」係一個變化：Static 只見結果；Motion 先俾觀眾聽到乾搖嘅失望，再見光透過裂痕變雪 = 情緒反轉。仍然唔修 globe（保留 v2 減重複 fix 結構）。Hero 原因：Christmas Eve 季節高峰（sends/saves 潛力最大），光效本身就係 payoff，值得投放最多時間做 light/particles。",
 hk="0–1s：裂咗嘅 globe 大特寫，乾搖「咔啦咔啦」——冇雪",
 tool="Kling（搖 globe + 舉高 2–3s）+ After Effects（裂痕 light refraction、光點 particles 做「雪」、bloom）",tier="Hero",
 snd="乾搖 globe 嘅空洞「咔啦」聲；舉高嗰刻轉做好輕 music-box 單音 shimmer；遠處城市車聲；光點落嗰 2s 只有 shimmer，冇對白。"),
post(S,1,1,L,"Backstage Pass",
 "洗 leopard jacket（callback 褪色 gag）前翻口袋，跌出一張 Last Light Club backstage pass，寫「ALL ACCESS — RED +2」，十年前日期。背景 drawer 半開，cassette 喺入面。",
 "Washed the jacket. Found a decade.",
 P_("Laundromat at night. Red Panther holding a faded leopard jacket in one hand; a laminated vintage backstage pass falls from the pocket mid-air. Inset/background: half-open drawer with a cassette inside.",txt=True),
 "closeup, cassette","Lore artifact #3。v1 Carousel 3張 → Static 1張。'+2' 呼應 three-person band photo。M2 收尾。Finale Option A 會用。"),
# ---------------- M3 ----------------
post(S,1,1,C,"Year-End Inventory",
 "Midnight Returns 白板 year-end inventory list：「Umbrellas: 212」「Sunglasses: 61 (mine)」「Keys: 38」「Cats: 1 (temporary)」「Feelings returned: 0」。Red Panther 喺旁邊打 checkbox。",
 "Year-end inventory. Numbers don't lie. I do.",
 P_("Whiteboard inventory list on the shop wall with checkboxes (blank for lettering). Red Panther ticking a box with a marker, other hand in pocket.",txt=True),
 "character_fullbody","M3 開場 comedy 減壓。Stories quiz。"),
post(M,2,2,L,"Six Seconds",
 "Motion 12–15s：New Year's Eve 天台，煙花反射喺 sunglasses。佢部舊電話播一段 6-second voicemail（字幕）：「Red… it's me. If you're hearing—」斷咗。佢冇倒數，煙升起。",
 "Six seconds. Ten years. Happy New Year.",
 P_("Two keyframes. K1: rooftop at midnight, fireworks reflected in Red Panther's sunglasses, an old flip phone held to his ear. K2: wide back view on the rooftop edge, city fireworks, thin cigarette smoke rising."),
 "streetlamp, closeup","Lore artifact #4：voicemail 準確 6 秒，斷喺「If you're hearing—」→ Finale 會用同一句開頭接落去（setup → payoff）。Smoke 3/3。\n【Why Motion > Static】voicemail 係聲音：「準確 6 秒」同「斷喺 If you're hearing—」只可以用時間同聲音表達；Static 只得字幕，失去一刀切嘅衝擊。",tier="Simple",
 snd="遠處煙花悶響 + 風；舊電話「嗶」；6 秒 low-fi voicemail（帶 static）喺「If you're hearing—」一刀切；之後只剩煙花回音。",
 sm="Y",hk="0–1s：sunglasses 大特寫，第一粒煙花喺鏡片爆開 + 電話「嗶」一聲",tool="Seedance（煙花反射 / 煙）+ After Effects（voicemail 字幕 + waveform）；ffmpeg mux 音軌"),
post(S,1,1,B,"For the Finder",
 "Midnight Returns 門口有個信封，入面係 Ep02 老伯手抄嘅 sheet music，標題「For the Finder」。Red Panther 將佢夾入 receipt 文件夾。",
 "Didn't ask for a thank-you. Filed it anyway.",
 P_("Close-up: Red Panther's hand filing hand-copied sheet music into a thick folder of receipts on the counter.",txt=True),
 "closeup","v1 Carousel 3張 → Static 1張。Ep02 callback，獎勵長期 followers。"),
post(S,1,1,L,"Eleven Keys, Ten Doors",
 "Red Panther 條 keyring 攤喺枱面，11 條 key，每條都貼咗 label，只有一條冇 label、款式好舊——a key not his。",
 "Eleven keys. Ten doors.",
 P_("Top-down shot: a keyring with eleven keys spread on a wooden counter, ten with small paper labels, one old unlabelled key. Red's gold chain at frame edge.",txt=True),
 "closeup","Lore artifact #5。留俾 Season 2：條匙開邊度（唔喺 S1 解答）。"),
post(S,1,1,C,"Security Upgraded",
 "隻貓瞓喺 locked drawer 上面，Red Panther 伸手想開，貓尾一揮擋住。佢收返手插袋。",
 "Security has been upgraded.",
 P_("Stray cat sleeping on top of the small locked drawer; its tail blocks Red Panther's reaching hand. Red pulls the hand back toward his pocket."),
 "character_fullbody, existing cat artwork","v1 Motion → Static。貓第 2（亦係最後）個主題 post，minor comic relief，同時提醒 drawer。"),
post(S,1,1,L,"Scratched-Out Name",
 "Last Light Club backstage 走廊牆上寫住三個 band member 名，其中一個被刮花 scratched-out。Red Panther 隻手掂住刮痕，sunglasses 反映走廊燈。",
 "Someone tried hard to forget. Not hard enough.",
 P_("Dim backstage corridor of an abandoned music club. Three names scrawled on the wall, one violently scratched out. Red Panther touches the scratches, corridor bulb reflected in sunglasses.",txt=True),
 "closeup","Lore artifact #6。v1 Carousel → Static。三個名 = 三人 band photo。"),
post(S,1,1,B,"Last Shift",
 "Bus Stop 17：Route 17 夜更司機最後一更，Red Panther 遞返佢第一日返工嘅舊車飛 ticket，巴士燈照住兩個人。",
 "Last shift. Found the first one.",
 P_("Bus stop at night, a Route 17 bus with headlights on. Red Panther hands a tiny faded bus ticket to an old bus driver in uniform."),
 "streetlamp, character_fullbody","Bittersweet case，Bus Stop 17 recurring。"),
post(K,3,3,C,"Asked for a Cassette Player",
 "Carousel 3張：1) Old Star Mall 電器舖，佢問 cassette player；2) 店員遞部手機俾佢睇 app；3) 佢空手企喺扶手電梯落緊樓，hands in pockets，背景頂層有個 raincoat 陌生人望住佢。",
 "Asked for a cassette player. Got offered an app. Took it as a sign.",
 P_("Carousel, 3 frames. F1: Red Panther at an old electronics shop counter inside a dated mall. F2: young clerk holds up a phone showing a music app. F3: Red rides the escalator down empty-handed, hands in pockets; at the top of the frame a figure in a raincoat watches, face in shadow."),
 "character_fullbody","Cassette arc 1/4（cause）：佢有 tape 但冇 player，試過去買但空手走 = 佢其實未 ready。第3張陌生人 = 有人留意住佢。Comedy 包裝。"),
post(M,2,2,L,"Delivery, Wrong Way Round",
 "Motion 12–15s：雨夜收舖，門鈴響。Stranger（raincoat、面部陰影）將一個用布包住嘅物件放上 counter，布滑開露出 cassette player。字幕：「You kept the tape. I kept the player.」停一拍：「Play it, Red.」陌生人行出雨中。Red Panther 冇郁。",
 "Usually I'm the one who brings things back.",
 P_("Two keyframes. K1: rainy doorway, a stranger in a dripping raincoat (face fully shadowed) sets a cloth-wrapped object on the counter. K2: cloth slid off revealing an old portable cassette player; Red Panther behind the counter, hands in pockets, motionless; the stranger's silhouette leaving into the rain."),
 "cassette, character_fullbody","Cassette arc 2/4（重寫）：陌生人知道 Red 一直收住卷 tape，親自將 player 送上門、叫佢播。唔再係「委託佢搵 player 再拎嚟」。唔露面、唔揭身份。\n【Why Motion > Static】布慢慢滑開 = reveal；兩句對白之間嘅停頓（「Play it, Red.」）同陌生人行返入雨，全部係時間/動作；Static 要拆 2 格都冇咗壓迫感。",tier="Simple",
 snd="雨聲底；門鈴「叮」；濕布包「啪」放落 counter；布滑開摩擦聲；對白字幕（可選低沉 VO）；陌生人開門離開時雨聲突然變大再收細。",
 hk="0–1s：門鈴「叮」+ 濕透嘅布包「啪」一聲放落 counter",tool="Kling（布滑開 + 雨）→ After Effects 對白字幕"),
post(S,1,1,C,"Batteries Included",
 "第二朝：cassette player 擺喺 counter，頂部用膠紙黐住兩粒 AA 電芯同張字條「NO EXCUSES」。Red Panther 拎起電芯，面無表情。部機背面有張舊貼紙「PROPERTY OF LAST LIGHT CLUB — 」，後面個名被刮花（同 Scratched-Out Name 一樣嘅刮痕）。",
 "Batteries included. Excuses not.",
 P_("Counter close-up: an old portable cassette player with two AA batteries and a small note taped on top; Red Panther holds the batteries up, deadpan. The player's back shows an old property sticker with a scratched-out name.",txt=True),
 "cassette, closeup","Cassette arc 3/4（effect）：陌生人連電都預埋，佢再冇藉口。貼紙刮痕 = 部 player 屬於 band 第三個人 → 連到 finale。"),
post(S,1,1,B,"She Came Back",
 "Bus Stop 17 落雨：Ep01 小女孩撐住 blue umbrella，遮住坐喺 bench 嘅 Red Panther。佢膝頭放住部 cassette player。佢冇抬頭。",
 "Didn't lose anything. She came back anyway.",
 P_("Rainy bus stop. The little girl from episode one holds her blue umbrella over Red Panther, who sits on the bench with an old cassette player on his knee, not looking up."),
 "streetlamp, character_fullbody, cassette","Cassette arc 3.5：Ep01 callback，情緒推佢一把（佢幫過嘅人返嚟幫佢）。Finale 前鋪墊。"),
post(M,3,3,L,"If You're Hearing This (S1 Finale)",
 "Motion 15–20s：天台，blue hour 天開始光。Red Panther 拎出一枝煙，冇點，放低喺石壆。將「FOR RED」tape 放入 player，撳 PLAY。Tape hiss。Cut to black。黑畫面 VO（Option C，已定）：\"Red, if you're hearing this… that taxi at 02:47 was meant for me, not you.\"",
 "Played it.\nSeason 1 — End.",
 P_("Three keyframes. K1: rooftop at dawn blue hour, Red Panther takes a cigarette out but does not light it. K2: the unlit cigarette set down on the concrete ledge. K3: extreme close-up of his finger pressing PLAY on the old cassette player, the 'FOR RED' tape visible through the window."),
 "cassette, streetlamp, closeup",
 "S1 Finale（按 Cyrus 原本結局）：煙冇點 = 全季 smoke motif 收結（佢唔再逃避）。黑畫面 VO 字幕。\n✅ v3 定稿 = Option C：\"Red, if you're hearing this… that taxi at 02:47 was meant for me, not you.\"（payoff #22 Taxi Receipt「That's a lie.」+ #29 Six Seconds 斷句）\n"
 "【Why Motion > Static】結局 reveal 本身係一段聲音（tape hiss + VO），Static 做唔到；拎煙唔點、放低、撳 PLAY 三個動作 = smoke motif 收結，要見到過程。HERO：季尾 payoff + 換 pin，全季最高製作預算。\n"
 "Alternatives（保留做備用，唔用喺正式版）：\n"
 "A（RED +2 pass）：\"…you didn't miss the last show. We cancelled it so you'd leave.\" → 佢以為自己十年前缺席害散 band，原來係另外兩個故意趕走佢。S2 問題：佢哋要保護佢避開咩？\n"
 "B（torn band photo）：\"…I tore myself out of that photo. Stop looking for me.\" → 被撕走嘅第三個人仲在生，係自己消失；一個專門搵嘢嘅人被叫「唔好搵」。S2 問題：第三個人點解消失，送 player 嘅陌生人係咪佢？\n"
 "C（✅ 已選；Last Light Club / taxi 02:47）：\"…that taxi at 02:47 was meant for me, not you.\" → 佢一直收住張收據以為係自己逃走，原來係坐咗別人嘅離開位。S2 問題：嗰晚留低喺 Last Light Club 嘅人發生咩事？\n"
 "揀 C 原因：收據 \"That's a lie.\" 嘅伏筆最強，S2 問題最大；B 係後備。Pin 換成呢條。Smoke: N（煙冇點係 payoff）。",tier="Hero",
 snd="打火機「咔」冇火；煙放低石壆輕聲；cassette 入機「咔嗒」+ 撳 PLAY 機械聲；tape hiss 2s → 黑畫面 VO（輕微 tape 失真、近咪）；VO 完 hiss 再拖 1s 先 cut。",
 hk="0–1s：打火機「咔」一聲但冇火，sunglasses 映住天光",tool="Seedance / Kling（拎煙、放低、撳 PLAY 3 個 2–3s shots）→ After Effects（黑畫面 + VO 字幕）；ffmpeg mux VO + tape hiss"),
]
assert len(FEED)==39==len(feed_dates)
for p_,d in zip(FEED,feed_dates): p_["date"]=d

STORIES_POSTS=[
post(ST,1,0,C,"Night Shift Starts",
 "Story motion 6–8s：用 #01 launch artwork 做 slow push-in，desk lamp flicker 兩下，「OPEN (ISH)」sign 閃一閃。純氣氛。",
 "Open from midnight. Closed when I feel like it.",
 P_("(Reuse #01 artwork; no new image.) Midnight Returns wide shot, for push-in and lamp flicker."),
 "#01 artwork, character_fullbody","由 Feed Motion 搬去 Stories（純 atmosphere，冇 gag/reveal）。唔使新畫。",
 hk="0–1s：lamp flicker",tool="ffmpeg（zoompan push-in）/ After Effects（lamp flicker）",date=D(10,27),sid="S1"),
post(ST,1,0,B,"Returned, No Thank-You",
 "Story motion 6–8s：用 Ep01 第4張拆 layer 做雨景 parallax，Red Panther 背影離開。",
 "Returned. Didn't stay for the thank-you.",
 P_("(Reuse Ep01 frame 4; no new image.) Rain parallax layers."),
 "Ep01 F4 artwork, streetlamp","由 Feed Motion 搬去 Stories（Ep01 epilogue，純氣氛）。",
 hk="0–1s：前景雨絲劃過",tool="After Effects（parallax）/ ffmpeg",date=D(10,31),sid="S2"),
post(ST,1,0,L,"Closing Time",
 "Story motion 6–8s：Wrong Key case 之後收舖，用 #01 artwork slow push-in 去 background 嗰個 locked drawer，煙慢慢升起，佢冇望個 drawer。",
 "Closing time. Some cases close slower.",
 P_("(Reuse #01 artwork; no new image.) Slow push-in toward the locked drawer, smoke overlay."),
 "#01 artwork, closeup","由 Feed Motion 搬去 Stories。第一個 light mystery beat 仍保留（鏡頭停喺 drawer 多一秒）。Smoke 1/3（Stories 內）。",
 sm="Y",hk="0–1s：lamp 熄一熄",tool="ffmpeg（zoompan）+ After Effects 煙 overlay",date=D(11,8),sid="S3"),
]

hdr=["Week","Date (HKT)","Day","Post #","Month phase","Format","Frame count","New frames to draw","Content pillar","Title",
     "Scene description","Caption","Smoke?","Pin","Image Prompt","Motion Hook (first 1s)","Model/Tool (suggestion)","Motion Tier","Sound design","Asset Reference",
     "Production Status","Notes"]
rows=[]
allp=sorted([(p_["date"],0,i,p_) for i,p_ in enumerate(FEED)]+[(p_["date"],1,i,p_) for i,p_ in enumerate(STORIES_POSTS)],key=lambda x:(x[0],x[1]))
for d,_,i,p_ in allp:
    wk=(d-start).days//7+1
    num=p_["sid"] if p_["sid"] else FEED.index(p_)+1
    rows.append([wk,d.isoformat(),d.strftime("%a"),num,phase(d),p_["f"],p_["n"],p_["new"],p_["p"],p_["t"],p_["sc"],p_["cap"],
                 p_["sm"],p_["pin"],p_["ip"],p_["hk"],p_["tool"],p_["tier"],p_["snd"],p_["ast"],"Not started",p_["nt"]])

# ---- checks ----
fc=Counter(r[5] for r in rows); print(fc, Counter(r[8] for r in rows if r[5]!=ST))
for r in rows:
    if r[12]=="Y": assert r[8]!=C
    if r[5]==K: assert 2<=r[6]<=4, r[9]
    if r[5]==S: assert r[6]==1
    assert r[5] in (S,K,M,ST)
assert 5<=fc[K]<=6
pins=[r for r in rows if r[13]]; assert len(pins)==3 and all(r[1]<="2026-10-30" for r in pins)
assert not any("Position" in r[9] and (r[13] or r[0]==1) for r in rows)
assert any(r[1]=="2026-11-19" and r[8]==C and "Door" in r[9] for r in rows)
mots=[r for r in rows if r[5]==M]
assert len(mots)==10, len(mots)
assert {r[3] for r in mots}=={2,10,11,17,19,22,26,29,36,39}, [r[3] for r in mots]
assert [r[3] for r in mots if r[17]=="Hero"]==[2,26,39]
for r in rows:
    if r[5]==M: assert r[17] in ("Hero","Simple") and r[18]!="—" and "Why Motion > Static" in r[21] and r[15]!=NA and r[16]!=NT and r[6]>=1, r[9]
    else: assert r[17]=="—" and r[18]=="—"
assert sum(1 for r in mots if r[1]<="2026-11-22")==3
assert "meant for me, not you" in rows[-1][10] and "Option C" in rows[-1][21]
static_frames=sum(r[6] for r in rows if r[5] in (S,K)); motion_kf=sum(r[6] for r in rows if r[5]==M)
new_total=sum(r[7] for r in rows)
STATS=dict(feed=sum(1 for r in rows if r[5]!=ST),static=fc[S],carousel=fc[K],carousel_frames=sum(r[6] for r in rows if r[5]==K),
           static_frames=static_frames,motion=fc[M],motion_kf=motion_kf,story=fc[ST],new_total=new_total)
print(STATS)
for r in rows: print(r[0],r[1],r[2],r[3],r[5],r[6],r[8][:4],r[9])

# ---- v1 stats for changelog ----
v1=load_workbook("/workspace/bluehour/90day_calendar.xlsx")["Calendar"]
v1c=Counter(); v1f=0; v1cf=0
for r in v1.iter_rows(min_row=2,max_row=41,values_only=True):
    v1c[r[5]]+=1
    if r[5]==S: v1f+=1
    if r[5]==K: n_=int(re.search(r"(\d)張",r[8]).group(1)); v1f+=n_; v1cf+=n_

# ---- v2 stats (frozen, from v2 workbook) for changelogs ----
v2s=load_workbook(V2X)["Calendar"]; V2={}; v2rows=[r for r in v2s.iter_rows(min_row=2,max_row=43,values_only=True)]
V2c=Counter(r[5] for r in v2rows)
V2=dict(carousel=V2c[K],carousel_frames=sum(r[6] for r in v2rows if r[5]==K),static_frames=sum(r[6] for r in v2rows if r[5] in (S,K)),
        motion=V2c[M],motion_kf=sum(r[6] for r in v2rows if r[5]==M),new_total=sum(r[7] for r in v2rows),static=V2c[S],
        mp=Counter(r[8] for r in v2rows if r[5]==M))
print("V2",V2)
MP=Counter(r[8] for r in mots)

# ---- Calendar sheet ----
wb=Workbook(); ws=wb.active; ws.title="Calendar"
ws.append(hdr)
for r in rows: ws.append(r)
hfill=PatternFill("solid",fgColor="1F2A44"); thin=Side(style="thin",color="BFBFBF")
fills={C:"FFF2CC",B:"DDEBF7",L:"E4DFEC"}
widths=[6,12,6,7,22,16,8,9,16,26,60,38,8,16,70,34,34,11,44,28,14,60]
for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
for c in ws[1]:
    c.font=Font(bold=True,color="FFFFFF"); c.fill=hfill; c.alignment=Alignment(wrap_text=True,vertical="center",horizontal="center")
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment=Alignment(wrap_text=True,vertical="top"); c.border=Border(top=thin,bottom=thin,left=thin,right=thin)
    row[8].fill=PatternFill("solid",fgColor=fills[row[8].value])
    if row[5].value==M: row[5].font=Font(bold=True,color="C00000")
    if row[5].value==ST: row[5].font=Font(italic=True,color="7F7F7F")
    if row[13].value: row[13].font=Font(bold=True,color="C00000")
    if row[17].value=="Hero": row[17].font=Font(bold=True,color="C00000"); row[17].fill=PatternFill("solid",fgColor="FCE4D6")
ws.freeze_panes="F2"; ws.auto_filter.ref=ws.dimensions
n=len(rows)+1
for col,opts in [("F",'"Static,Carousel (static),Motion,Story"'),("I",f'"{C},{B},{L}"'),("M",'"Y,N"'),
                 ("R",'"Hero,Simple,—"'),("U",'"Not started,Sketch,Inking,Colour,Animating,Editing,Scheduled,Posted"')]:
    dv=DataValidation(type="list",formula1=opts,allow_blank=False); ws.add_data_validation(dv); dv.add(f"{col}2:{col}{n}")
sr=n+2
ws.cell(sr,10,"Summary (live formulas)").font=Font(bold=True)
F_,G_,H_,I_,M_=(f"{x}2:{x}{n}" for x in "FGHIM")
items=[("Feed posts (excl. Story)",f'=COUNTA(D2:D{n})-COUNTIF({F_},"Story")'),
       ("Static posts",f'=COUNTIF({F_},"Static")'),("Carousel (static) posts",f'=COUNTIF({F_},"Carousel (static)")'),
       ("Carousel frames",f'=SUMIF({F_},"Carousel (static)",{G_})'),
       ("TOTAL static frames (Static + Carousel frames)",f'=SUMIF({F_},"Static",{G_})+SUMIF({F_},"Carousel (static)",{G_})'),
       ("Motion posts",f'=COUNTIF({F_},"Motion")'),("Motion keyframes (stills for animation)",f'=SUMIF({F_},"Motion",{G_})'),
       ("Story posts (moved from feed, reuse art)",f'=COUNTIF({F_},"Story")'),
       ("New illustrations to draw (all formats)",f"=SUM({H_})"),
       (C+" (feed)",f'=COUNTIFS({I_},"{C}",{F_},"<>Story")'),(B+" (feed)",f'=COUNTIFS({I_},"{B}",{F_},"<>Story")'),
       (L+" (feed)",f'=COUNTIFS({I_},"{L}",{F_},"<>Story")'),("Smoke = Y",f'=COUNTIF({M_},"Y")'),
       ("Motion share of feed",f'=COUNTIF({F_},"Motion")/(COUNTA(D2:D{n})-COUNTIF({F_},"Story"))'),
       ("Motion Tier = Hero",f'=COUNTIF(R2:R{n},"Hero")'),("Motion Tier = Simple",f'=COUNTIF(R2:R{n},"Simple")'),
       ("Motions — "+C,f'=COUNTIFS({I_},"{C}",{F_},"Motion")'),("Motions — "+B,f'=COUNTIFS({I_},"{B}",{F_},"Motion")'),
       ("Motions — "+L,f'=COUNTIFS({I_},"{L}",{F_},"Motion")'),
       ("Motions in M1 (review gate)",f'=COUNTIFS({F_},"Motion",E2:E{n},"M1*")')]
for j,(a,b) in enumerate(items,1):
    ws.cell(sr+j,10,a); ws.cell(sr+j,11,b).alignment=Alignment(horizontal="left")
    if a=="Motion share of feed": ws.cell(sr+j,11).number_format="0.0%"
ws.cell(sr+len(items)+2,10,"Frame count 定義").font=Font(bold=True)
ws.cell(sr+len(items)+2,11,"Static = 1；Carousel = 張數（最多 4）；Motion = 需要畫嘅 keyframe stills（動畫喺 AE / AI video 做）；Story = 重用現有 art（New frames = 0）。'New frames to draw' 扣除重用現有 artwork 嘅 post。").alignment=Alignment(wrap_text=True)
ws.cell(sr+len(items)+3,10,"Motion Tier 定義").font=Font(bold=True)
ws.cell(sr+len(items)+3,11,"Hero = 高質素、最多製作時間（全季 3 條：#02 Sunglasses / #26 Snows Anyway / #39 Finale）；Simple = 簡單角色動作、camera move、sound design 帶動，控制成本。").alignment=Alignment(wrap_text=True)
ws.cell(sr+len(items)+4,10,"Review gates").font=Font(bold=True,color="C00000")
ws.cell(sr+len(items)+4,11,"Month 1 有 3 條 motion（#02 / #10 / #11）。26/11（Thu）review watch time、sends、saves、production cost，再決定 Months 2–3 維持全季 10 條定加到 12 條。詳情 + 2 個候選 post 見 'Review gates' sheet。").alignment=Alignment(wrap_text=True)

# ---- Stories sheet ----
st=wb.create_sheet("Stories")
st.append(["Week","Week of (HKT)","Month phase","Story idea 1","Story idea 2","Story idea 3","Sticker / interaction"])
S_=[
("Mon 26/10 後：Night Shift Starts（Story motion，見 Calendar S1）","Launch 3 個 pinned post 嘅 WIP sketch 對比 final","Ep01 Returned, No Thank-You（Story motion S2）","Question box：「Ask the detective」"),
("Poll：Cold wash or hot wash?（leopard jacket）","Bread Panther：你杯咖啡寫錯過咩名？","Closing Time（Story motion S3，Wrong Key 之後）","Poll + Question box"),
("Thrown, Not Lost：「你會唔會幫佢搵？」","Lost: Patience — 你最近唔見咗咩？","Old Star Mall location mood photo（真實 HK 商場參考）","Poll + Question box"),
("Quiz：Red Panther 有幾多副 sunglasses？","Prices Subject to Mood：你今日 mood 值幾錢？","Ep03 預告：一隻爆線嘅公仔耳仔","Quiz + Emoji slider"),
("Inventory 2/1 局部 zoom：「邊隻會還？」","隻貓客串：「Temporary」sticker（唔幫貓改名、唔做 recurring）","Torn band photo 局部：「第三個係邊個？」","Poll + Question box"),
("Stopped Watch：你有冇一樣嘢係唔想整好嘅？","Countdown：'FOR RED'（Sat 前一晚）","Carousel 第3張 label 模糊 teaser","Countdown + Question box"),
("FOR RED 後：Poll「如果係你，你會唔會播？」","Found the Photo：分享你記得但已經拆咗嘅地方","Fans 回覆 reshare（最多3個）","Poll + reshare"),
("Taxi receipt 02:47 細節圖","Wrong Address：「佢啱唔啱？」Poll","Christmas 收舖 notice（Closed when I feel like it）","Poll"),
("冬至：Red Panther 同婆婆兩碗湯圓 WIP","Snows Anyway 原畫 close-up","Backstage Pass「RED +2」局部","Emoji slider"),
("Year-end inventory quiz","NYE 前夜：「Six seconds」黑畫面 teaser + 字幕","—","Quiz"),
("Poll：條冇 label 嘅 key 開邊度？（4選項）","Ep02 老伯 sheet music 手稿 close-up","Scratched-out name 走廊 reference","Poll"),
("Old Star Mall 電器舖 reference","Question box：你屋企仲有冇 cassette player？","Raincoat 陌生人剪影 teaser（唔露面）","Question box"),
("Countdown：Sat Finale","Season 1 recap：6 個 lore artifacts 合集","Finale 後：Poll「Season 2 想知邊樣先？」","Countdown + Poll"),
]
for i,s in enumerate(S_):
    d=start+dt.timedelta(7*i); st.append([i+1,d.isoformat(),phase(d),*s])
for i,w in enumerate([6,13,26,45,45,45,22],1): st.column_dimensions[get_column_letter(i)].width=w
st.append([]); st.append(["","","","每星期 2–3 條；post 當晚 +1 條 reshare。Stories 只用現有 art / WIP，唔使新畫。3 條由 feed 搬過嚟嘅 atmosphere motion 已列入 Calendar（Format = Story）。"])

# ---- KPI sheet ----
kp=wb.create_sheet("KPI")
kp.append(["Signal","Definition / formula","Where to find (IG Insights)","Day 1–30","Day 31–90","Why it matters","Review"])
K_=[
("Average watch time（Motion / Reels）","Reel Insights 嘅 average watch time（秒）；同時記低 Reel 長度，計 watch time ÷ length 做內部比較","Reel → View insights → Average watch time","建立自己 baseline（唔設目標）","同自己 baseline 比；Comedy vs Emotional vs Lore 邊類 hold 得耐","決定邊類值得做 motion、做幾長","每條 Motion 發佈後 48h + 7 日"),
("Likes per reach","Likes ÷ Accounts reached","Post / Reel insights → Likes, Accounts reached","建立 baseline","按 pillar 比較中位數","即時好感度（尤其 comedy）","每星期日"),
("Sends per reach","Shares/sends ÷ Accounts reached","Post / Reel insights → Shares","建立 baseline","按 pillar 比較中位數","DM share = 帶新人入嚟嘅最強訊號；gag 擴散力","每星期日"),
("Saves per reach","Saves ÷ Accounts reached","Post / Reel insights → Saves","建立 baseline","按 pillar 比較中位數","Bittersweet / Lore 有冇「想再睇」價值","每星期日"),
("（背景數據）Non-follower reach share","Non-follower reach ÷ total reach","Insights → Reach → Followers vs Non-followers","只記錄，唔設目標","睇趨勢","了解內容有冇出到圈外","每星期日"),
]
for r in K_: kp.append(list(r))
kp.append([])
kp.append(["方法","首 30 日（26/10–24/11）唔設任何 % target：只係記錄，建立 Blue Hour City 自己嘅 baseline（每個 signal 用中位數）。之後 Day 31–90 用同一套 signal 比較三個 pillar：Comedy vs Emotional（Bittersweet）vs Lore，揀出邊類應該多做／做 motion。唔用外部 benchmark 數字。"])
kp.append(["Instagram Trial Reels","Motion post 可以用 Trial Reels 先俾 non-followers 測試（trial 期間唔會出現喺 grid 同 followers feed；可手動分享，或開自動分享——表現好嘅話約 72 小時後 Instagram 自動出俾 followers）。用途：同一條 gag 試 2 個唔同 Motion Hook / caption，揀表現好嗰個做正式 post。注意：需要 professional account，功能可能有 follower 門檻或者逐步開放，開 Reel 時睇下有冇 Trial toggle。"])
kp.append([])
kp.append(["Pillar comparison（自動計，由下面 Post log）","Avg watch time (s)","Likes / reach","Sends / reach","Saves / reach","Posts logged"]); cmp_r=kp.max_row
log_start=cmp_r+7; log_end=log_start+38
for j,pl in enumerate([C,B,L],1):
    rr=cmp_r+j
    rng=lambda col: f"{col}{log_start}:{col}{log_end}"
    kp.append([pl]+[f'=IFERROR(AVERAGEIFS({rng(c_)},{rng("C")},"{pl}"),"—")' for c_ in "JKLM"]+[f'=COUNTIFS({rng("C")},"{pl}",{rng("E")},">0")'])
kp.append([])
kp.append(["Post log（填數）"])
kp.append(["Post #","Title","Pillar","Format","Reach","Likes","Sends","Saves","Avg watch time (s)","Avg watch (s) copy","Likes/reach","Sends/reach","Saves/reach","Trial Reel? (Y/N)","Notes"])
assert kp.max_row==log_start-1
for i,p_ in enumerate(FEED,1):
    r_=kp.max_row+1
    kp.append([i,p_["t"],p_["p"],p_["f"],None,None,None,None,None,f'=IF(I{r_}="","",I{r_})',
               f'=IF(E{r_}>0,F{r_}/E{r_},"")',f'=IF(E{r_}>0,G{r_}/E{r_},"")',f'=IF(E{r_}>0,H{r_}/E{r_},"")',"N" if p_["f"]==M else "—",""])
    for c_ in "KLM": kp[f"{c_}{r_}"].number_format="0.0%"
for c_ in "CDE": pass
for i,w in enumerate([30,40,34,26,26,34,22,10,14,14,12,12,12,12,20],1): kp.column_dimensions[get_column_letter(i)].width=w
for rr in (cmp_r,log_start-1):
    for c in kp[rr]: c.font=Font(bold=True)
for rr in range(cmp_r+1,cmp_r+4):
    for c_ in "CDE": kp[f"{c_}{rr}"].number_format="0.0%"
    kp[f"B{rr}"].number_format="0.0"

# ---- Changelog ----
cl=wb.create_sheet("Changelog v1→v2")
cl.append(["#","Review point","Area","v1","v2","Why"])
CH=[
(1,"Launch week","Schedule","26/10 一日 3 連發（#01 Midnight Returns / #02 Position Has Been Filled / #03 Blue Umbrella）+ 29/10 Night Shift Starts","26/10 Mon #01 Midnight Returns（Static）／28/10 Wed #02 Where Are My Sunglasses（Motion）／30/10 Fri #03 Blue Umbrella（Carousel 4）","分開 3 日，每條有自己嘅 reach 窗口"),
(2,"Launch week","Pins","Pin = Midnight Returns / Position Has Been Filled（貓）/ Blue Umbrella","Pin 1 Detective = Midnight Returns；Pin 2 Comedy = Where Are My Sunglasses；Pin 3 Emotion = Blue Umbrella（Finale 後可換成 Finale）","主角先行，三個 pillar 一眼睇晒"),
(3,"Launch week","Sunglasses","#12 week 4 Motion","調前到 #02 launch week，保留 Motion（3 pose keyframes + AE）","時間性 gag，需要 duration 先有 payoff；launch 需要一條 Reel 去 non-followers；製作成本低"),
(4,"Launch week","Cat","Position Has Been Filled = launch Pin #2；另有 Temporary Employee carousel、Promoted. Still Unpaid.","Position Has Been Filled 移到 26/11（M2）minor comedy、唔 pin；刪 Temporary Employee 同 Promoted；全季貓主題只剩 2 個 post","貓唔可以似 second lead"),
(5,"Launch week","Week 4 slot","19/11 = Where Are My Sunglasses","19/11 = 新 gag 'Door Says Pull'（Red Panther-centric）","填返空位"),
(6,"Logic fix","Toy Panther","Inventory：新公仔 + sewing kit 暗示","'Inventory: 2. Returns: 1.'：同一格見到新買嘅公仔（價錢牌未剪）+ 舊公仔左耳縫好掛 return tag；Part 1 補畫公仔遺留喺卡位","一眼睇得明佢偷偷做咗咩"),
(7,"Logic fix","Cassette arc","#36 Stranger 委託搵 player → #37 去搵 → #39 Stranger 拎 player 嚟","#35 佢自己去買 player 空手走（陌生人背景出現）→ #36 陌生人知道佢收住 tape，親自送 player 上門叫佢播 → #37 電芯都預埋 + 刮花貼紙 → #38 小女孩撐遮 → #39 撳 PLAY","因果清晰：冇 player → 有人送上門 → 冇藉口 → 情緒推一把 → 播"),
(8,"Finale","Reveal","Ready Is a Strong Word：手停喺 PLAY 上面唔撳","天台、拎煙唔點、放低、撳 PLAY、黑畫面、VO「Red, if you're hearing this…」+ 一句 reframe（3 個選項喺 Notes）","Season 1 要有真 reveal，留更大 S2 問題"),
(9,"Finale","Six Seconds","Voicemail 廣東話斷句","Voicemail 改英文「Red… it's me. If you're hearing—」斷咗","Finale VO 用同一句接落去 = setup → payoff"),
(10,"Structure","Repeated 'secretly fixes'","Toy / One Glove / Stopped Watch / Longest Night / Snows Anyway 都係佢偷偷修好","只保留 Toy Panther 一個修補；新增 Thrown, Not Lost（拒絕）、Wrong Address（morally grey）、Longest Night（失敗）；Stopped Watch / Snows Anyway 改為唔修","角色更立體，唔再公式化"),
(11,"Production","Carousels",f"{v1c[K]} 個 carousel，共 {v1cf} 張（最多 5 張）",f"{V2['carousel']} 個 carousel，共 {V2['carousel_frames']} 張（最多 4 張）","減製作量"),
(12,"Production","Motion",f"{v1c[M]} 條 Motion",f"{V2['motion']} 條 Motion（全部有 gag 或 reveal）；Night Shift Starts / Closing Time / Returned, No Thank-You 搬去 Stories（Format = Story，重用 art）；Stopped Watch / No Charge / Snows Anyway / Security Upgraded 改 Static","Motion slot 留俾真 gag / reveal"),
(13,"Production","Static frames",f"{v1f} 張（Static + Carousel frames）",f"{V2['static_frames']} 張 + {V2['motion_kf']} motion keyframes；實際要新畫 {V2['new_total']} 張（扣除重用）","加 Frame count + New frames 欄，summary 自動計"),
(14,"Production","Text-heavy motion","Prices Subject to Mood 冇指明工具","標明 'After Effects post-production, not AI video'","AI video 會整爛文字"),
(15,"Master Board","Columns","13 欄","加 Frame count、New frames to draw、Pin、Image Prompt（style-locked）、Motion Hook、Model/Tool、Asset Reference、Production Status（default Not started）；舊 Status 欄由 Production Status 取代","一張表直接用嚟生產"),
(16,"KPI","Targets","硬 % target（例如 save rate ≥ 2%）","刪晒 target：首 30 日建立 baseline，之後比 Comedy vs Emotional vs Lore；signals = avg watch time、likes/reach、sends/reach、saves；加 Trial Reels；自動 pillar comparison table","唔用作出嚟嘅 benchmark"),
(17,"Copy","Minor","—","Midnight Returns caption 加 'I find things.'（detective intro）；Bread Panther 4→3 張；Wrong Key 5→4 張；Backstage Pass / For the Finder / Scratched-Out Name carousel → Static","收緊"),
]
for r in CH: cl.append(list(r))
for i,w in enumerate([4,14,18,50,70,40],1): cl.column_dimensions[get_column_letter(i)].width=w

# ---- Review gates (v3) ----
rg=wb.create_sheet("Review gates")
rg.append(["Gate","When (HKT)","Scope","Inputs to review","Decision rule","Outcome options","Owner / status"])
rg.append(["Gate 1 — Month 1 Motion review","Thu 26/11/2026（#11 Door Says Pull 發佈後 7 日；M2 第一條 motion #17 = 3/12）",
 "Month 1 嘅 3 條 motion：#02 Where Are My Sunglasses（Hero）、#10 Prices Subject to Mood（Simple）、#11 Door Says Pull（Simple）；對比 M1 Static/Carousel 中位數",
 "1) Average watch time（秒 + ÷ Reel 長度）\n2) Sends / reach\n3) Saves / reach\n4) Production cost：每條 motion 實際工時 + AI credits / HKD，vs 一張 Static 嘅工時\n（數據來自 KPI sheet Post log；唔用外部 benchmark）",
 "加到 12：M1 motion 嘅 sends/reach 或 saves/reach 中位數 ≥ M1 Static 中位數，而且 watch time ÷ 長度 唔低過自己 baseline，同時每條 Simple motion 工時喺可承受範圍。\n維持 10：數據同 Static 差唔多，或者製作成本太高。\n（唔郁 3 條 Hero；如果 motion 明顯輸 Static 兼成本高，可考慮將 1 條 Simple 降返 Static。）",
 "A) Months 2–3 維持 → 全季 10 motions（10/39 = 25.6%）\nB) 升級 2 個候選 → 全季 12 motions（12/39 = 30.8%）",
 "Cyrus；Status: Pending"])
rg.append([])
rg.append(["候選 upgrade","Post / date","Pillar","Motion concept","Why Motion > Static","Tier / frames / tool","Sound design"])
CAND=[
("Candidate → Motion #11","#20 Back in Five（Thu 10/12/2026）",C,
 "Motion 5–7s：「BACK IN 5 MIN」牌 time-lapse：灰塵越積越厚、蜘蛛網慢慢織成、窗外日夜交替幾次；Red Panther 坐喺牌後面瞓住，一動不動，sunglasses 照戴。最後佢郁一郁 = 醒咗，然後繼續瞓。",
 "笑位係「5 分鐘」vs 實際過咗幾耐：time-lapse 可以真係俾觀眾見到時間流走，Static 只能靠塵暗示；同 #02 一樣係 time-based gag，Comedy 已證實嘅格式。",
 "Simple；2 keyframes（乾淨牌 / 塵封牌）；After Effects（dissolve + 光線日夜 cycle + 蜘蛛網 grow），唔使 AI video",
 "時鐘「滴答」越嚟越快 + 遠處日夜環境聲交替（雀仔 / 車聲）；最後一下鼻鼾，靜。"),
("Candidate → Motion #12","#38 She Came Back（Thu 21/1/2027）",B,
 "Motion 6–8s：Bus Stop 17 落大雨，Red Panther 坐喺 bench，膝頭放住 cassette player，雨打落佢身上。雨聲突然變細——一把 blue umbrella 由畫面上方伸入嚟遮住佢。Tilt up：Ep01 小女孩。佢冇抬頭。",
 "Reveal 靠「雨停咗落喺佢身上」嘅變化同 tilt up 先知係邊個；Static 一眼見晒，冇咗 Ep01 callback 嘅驚喜。Finale 前一個情緒 beat，令 Bittersweet motion 由 2 → 3，pillar 更平均。",
 "Simple；2 keyframes（淋雨 / 遮住）；Kling（雨 + 遮伸入 2–3s）→ After Effects tilt up",
 "大雨打落 bench 同 player；遮打開「啪」，雨聲即刻變成打落傘面嘅悶聲；冇對白。"),
]
for c_ in CAND: rg.append(list(c_))
rg.append([])
rg.append(["Note","如果升到 12：Format 改 Motion、Frame count 1→2、加 Motion Tier = Simple、Sound design、Why Motion > Static，Summary 自動更新。兩條都係 Simple tier，唔加 Hero。"])
for i,w in enumerate([26,30,30,52,52,40,40],1): rg.column_dimensions[get_column_letter(i)].width=w
for c in rg[4]: c.font=Font(bold=True)

# ---- Changelog v2→v3 ----
cl3=wb.create_sheet("Changelog v2→v3")
cl3.append(["#","Area","Post","v2","v3","Why"])
mlist="、".join(f"#{r[3]:02d} {r[9]}（{r[17]}）" for r in mots)
CH3=[
(1,"Motion upgrade","#11 Door Says Pull","Static, 1 frame","Motion 5–6s, 2 keyframes, Low Motion, Kling / After Effects, Simple","笑位喺「等」嘅節奏，要時間先成立"),
(2,"Motion upgrade","#17 Be More Specific","Static, 1 frame","Motion 6–8s, 2 keyframes, Low–Medium, Kling / 2D animation, Simple","Camera reveal 越開越多 = 笑位放大"),
(3,"Motion upgrade","#19 No Charge","Static, 1 frame（v2 理由：純溫馨唔值得 motion）","Motion 7–9s, 3 keyframes, Medium, Seedance + AE, Simple（regen 上限 2 次）","時間差：佢喺多謝之前已經走咗"),
(4,"Motion upgrade","#26 Snows Anyway","Static, 1 frame","Motion 7–9s, 3 keyframes, Low–Medium, Kling + After Effects, HERO","「冇雪 → 有雪」光效反轉；Christmas Eve 季節高峰"),
(5,"Motion count","Feed",f"{V2['motion']}/39 motions（{V2['motion']/39:.1%}）",f"{STATS['motion']}/39 motions（{STATS['motion']/39:.1%}）：{mlist}","Cyrus 指定 4 條升級"),
(6,"Motion by pillar","Feed","、".join(f"{k}: {V2['mp'][k]}" for k in (C,B,L)),"、".join(f"{k}: {MP[k]}" for k in (C,B,L)),"Bittersweet 由 0 → 2 條 motion"),
(7,"New column","Motion Tier","—","Hero（3：#02 Sunglasses / #26 Snows Anyway / #39 Finale）vs Simple（7）","Hero = launch 第一印象 / 季節情緒高峰 / 季尾 payoff；No Charge 情緒靠 timing 唔靠 polish，而且 multi-character AI 風險高，做 Simple"),
(8,"New column","Sound design","—","每條 Motion 都有 sound design note（Static / Story = —）","Deadpan 笑位同 reveal 好多靠聲音同 silence"),
(9,"Why Motion","All 10 motions","部分有理由","每條 Motion 嘅 Notes 都有【Why Motion > Static】","避免為 motion 而 motion"),
(10,"Review gate","New sheet 'Review gates'","—","26/11 review M1 3 條 motion（watch time、sends、saves、production cost）→ 維持 10 或升 12；候選：#20 Back in Five、#38 She Came Back","用自己數據決定加唔加 motion"),
(11,"Finale","#39 If You're Hearing This","VO line 3 選 1（建議 C）","定稿 Option C：\"Red, if you're hearing this… that taxi at 02:47 was meant for me, not you.\"；A / B 保留喺 Notes 做 alternatives","Payoff #22 Taxi Receipt 同 #29 Six Seconds"),
(12,"Production","Static frames",f"{V2['static_frames']}（{V2['static']} Static + {V2['carousel_frames']} carousel frames）",f"{STATS['static_frames']}（{STATS['static']} Static + {STATS['carousel_frames']} carousel frames）","4 條 Static 轉 Motion，-4"),
(13,"Production","Motion keyframes",f"{V2['motion_kf']}",f"{STATS['motion_kf']}","+10 keyframes（2+2+3+3）"),
(14,"Production","New frames to draw",f"{V2['new_total']}",f"{STATS['new_total']}","淨增 +6（-4 static, +10 keyframes）"),
(15,"Summary","Calendar summary","—","加 Motion share、Hero / Simple 數、motions by pillar、M1 motion 數；KPI Post log Trial Reel 欄自動跟新 Motion","Live formulas"),
]
for r in CH3: cl3.append(list(r))
for i,w in enumerate([4,18,28,40,70,44],1): cl3.column_dimensions[get_column_letter(i)].width=w

for sh in (st,kp,cl,rg,cl3):
    for c in sh[1]:
        c.font=Font(bold=True,color="FFFFFF"); c.fill=hfill; c.alignment=Alignment(wrap_text=True,vertical="center")
    for row in sh.iter_rows(min_row=2):
        for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
    sh.freeze_panes="A2"
for rr in (cmp_r,log_start-1):
    for c in kp[rr]: c.font=Font(bold=True)
wb.save(OUT)
with open(OUTCSV,"w",newline="",encoding="utf-8-sig") as f:
    w=csv.writer(f); w.writerow(hdr); w.writerows(rows)
print("v1",v1c,v1f,v1cf); print("MP",MP)
