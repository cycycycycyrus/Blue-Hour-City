import datetime as dt, csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

C,B,L="Deadpan Comedy","Bittersweet Case","Lore Artifact"
S,K,M="Static","Carousel (static)","Motion"
start=dt.date(2026,10,26)
# post dates
dates=[start]*3+[start+dt.timedelta(3)]
for w in range(1,13):
    ws=start+dt.timedelta(7*w)
    dates+= [ws+dt.timedelta(1),ws+dt.timedelta(3),ws+dt.timedelta(5)]
def phase(d):
    if d<=dt.date(2026,11,22): return "M1 Meet Red Panther"
    if d<=dt.date(2026,12,27): return "M2 The Things He Finds"
    return "M3 Something He Never Found"

# (format, pillar, title, scene, caption, smoke, notes)
P=[
(S,C,"Midnight Returns — Open-ish",
 "Midnight Returns 舖面 wide shot，藍色夜景 Blue City。Red Panther 企喺 counter 後面，black sunglasses、leopard-print jacket、gold chain，hands in pockets。門口手寫 sign「OPEN (ISH)」。背景角落有個上咗鎖嘅 drawer（唔好 highlight，自然擺喺度）。",
 "Midnight Returns. I return things. Not feelings.","N",
 "LAUNCH DAY 3連發之一，Pin #1。Bio 同步：unofficial night finding service。Drawer 第一次出現喺 background，唔解釋。建議 21:30 HKT 發佈。"),
(S,C,"The Position Has Been Filled",
 "用現有 artwork：stray cat 霸咗 Red Panther 張 stool，佢企喺隔離 hands in pockets 望住隻貓，面無表情。",
 "The position has been filled.","N",
 "LAUNCH DAY，Pin #2。已有 artwork，直接用。Comedy hook，帶 share。"),
(S,B,"Ep01 Blue Umbrella",
 "Bus Stop 17 落雨夜。一把普通 blue umbrella 打開，傘面內側寫滿佢已故爸爸嘅手寫 notes（「記得帶遮」「考試加油」）。Red Panther 遞把遮俾小女孩，自己企喺雨度冇遮。",
 "Next time, lose something cheaper.","N",
 "LAUNCH DAY，Pin #3。Bittersweet 定調：佢嘴硬但心軟。Caption 下面可補一句 case note。"),
(M,C,"Night Shift Starts",
 "Motion 6–8s：animate launch artwork #1。Slow push-in 入 Midnight Returns，desk lamp flicker 兩下，門口「OPEN (ISH)」neon 閃一閃，貓條尾 loop 擺動。Drawer 喺 background 一閃而過。",
 "Open from midnight. Closed when I feel like it.","N",
 "M1 Motion 要簡單：只用現有 art 做 push-in / lamp flicker / parallax。Ambient 夜城 sound + 輕 lo-fi。"),
(K,C,"Bread Panther",
 "Carousel 4張：1) Blue Diner 櫃位落 order；2) 杯咖啡寫住「BREAD PANTHER」；3) Red Panther 望住個杯，sunglasses 反光；4) 佢照飲，hands in pockets 行走。",
 "Not correcting it. It's 2 a.m.","N",
 "Daily life gag。最後一張留白位俾 caption punchline。"),
(M,B,"Returned, No Thank-You",
 "Motion 7–9s：parallax 雨景 Bus Stop 17（前景雨絲 / 中景女孩撐住 blue umbrella 行遠 / 後景街燈）。Red Panther 背影轉身離開，雨滴喺 sunglasses 上流落。",
 "Returned. Didn't stay for the thank-you.","N",
 "Ep01 epilogue。簡單 parallax 分層，用返 Ep01 art 拆 layer。"),
(S,C,"Leopard Rumor",
 "洗衣舖 laundromat：Red Panther 拎住啱啱洗完嘅 leopard-print jacket，豹紋褪晒色變到好淡。佢依然戴 sunglasses，表情零變化。",
 "It was leopard print. Now it's a leopard rumor.","N",
 "Comedy，容易 share。可以喺 Stories 做「cold wash or hot wash?」poll。"),
(K,B,"Ep02 Wrong Key",
 "Carousel 5張：1) 老伯喺 Midnight Returns 遞出一條舊 key；2) Red Panther 喺 Old Star Mall 試匙；3) 打開一間荒廢 piano room，塵埃喺燈光入面飄；4) 老伯坐低彈琴；5) Red Panther 喺門口背影，hands in pockets。",
 "Key still works. Memory doesn't have to.","N",
 "Ep02。Bittersweet 主力 post，目標 saves。Old Star Mall 第一次出場。"),
(M,L,"Closing Time",
 "Motion 7–9s：收舖後 Midnight Returns，lamp flicker，slow push-in 去 background 嗰個 locked drawer，但 Red Panther 背住佢坐，煙慢慢升起（smoke 作 emotional punctuation：Wrong Key case 之後一個人坐）。佢冇望個 drawer。",
 "Closing time. Some cases close slower.","Y",
 "第一個 light mystery beat：只係鏡頭停喺 drawer 多一秒，唔解釋。Smoke 1/4。"),
(S,C,"The Machine Took the Chain",
 "Blue Diner 門口 vending machine：Red Panther 條 gold chain 夾咗喺出貨口，佢半跪、一隻手仲插袋，另一隻手拉條鏈。",
 "The machine took the chain. I took it personally.","N",
 "Daily life gag。Hands in pockets 盡量保留做 running joke。"),
(K,C,"Temporary Employee",
 "Carousel 3張：1) Midnight Returns 門口貼「NO PETS」sign；2) 便利店 receipt：cat food x3；3) stray cat 坐喺 counter 食緊嘢，Red Panther 扮睇報紙。",
 "No pets. Temporary employee.","N",
 "貓角色正式成為 recurring cast。Receipt 細節 = 佢 keeps every receipt 嘅伏筆。"),
(M,C,"Where Are My Sunglasses",
 "Motion 8–9s：Red Panther 喺舖頭翻箱倒櫃搵 sunglasses（拉開 cabinet、揭 cushion），最後鏡頭 pan 到牆上鏡，佢一直戴住。Freeze frame。Drawer 喺背景。",
 "Case closed. Don't ask.","N",
 "Sunglasses gag（唔放 week 1，依家 week 4 OK）。用 2–3 個 pose cut 做 simple motion 即可。"),
(S,B,"Ep03 Toy Panther",
 "Blue Diner 卡位：小朋友舉起一隻殘舊 red panther 毛公仔，比住 Red Panther 塊面。公仔隻耳爆咗線。",
 "\"It looks like you.\" It doesn't.","N",
 "Ep03 Part 1，M1 收尾。下一 post（M2 開頭）揭佢偷偷買咗一隻。"),
# M2
(S,C,"Inventory",
 "Midnight Returns desk：一隻全新 red panther 公仔坐喺 lamp 隔離，Red Panther 背影走開。旁邊有張 receipt，同埋細細個 sewing kit（佢幫小朋友嗰隻縫返隻耳）。",
 "Inventory.","N",
 "Ep03 Part 2 payoff：佢偷偷買咗一隻 + 暗示 fixes broken lost items。M2 開場。"),
(M,C,"Prices Subject to Mood",
 "Motion 10–12s：Midnight Returns 手寫 price board，字一行行 flicker 轉：「Rude: x2」「Bad day: free」「Kids: free」「Cats: negotiable」。最後 Red Panther 用粉筆加一行「Me: closed」。",
 "Prices subject to mood.","N",
 "Charges by mood 設定。M2 起 motion 可 8–15s。"),
(K,B,"One Glove",
 "Carousel 4張：1) 夜更護士喺 Bus Stop 17 搵唔到一隻 knitted glove；2) Red Panther 喺巴士座位底搵到；3) 佢喺舖頭偷偷補返爆咗嘅 thumb；4) 手套掛返喺站牌上，護士拎走。",
 "Found it. Fixed the thumb. Don't make it weird.","N",
 "Recurring object：Bus Stop 17。顯示佢 secretly fixes things。"),
(S,L,"Torn Band Photo",
 "Red Panther 執 cabinet 時跌出一張 torn three-person band photo：三個人影，其中一個戴 sunglasses，第三個人被撕走一半。佢用手指壓住張相。Drawer 喺背景。",
 "Not lost. Just misplaced on purpose.","N",
 "Lore artifact #1。唔解釋相中人係邊個，留言區可以俾 fans 估。"),
(M,B,"Stopped Watch",
 "Motion 10–12s：Blue Diner，一隻停咗喺 2:14 嘅舊 wristwatch 放喺枱面。Red Panther 用細螺絲批整，second hand 重新開始 tick，parallax 背景 diner neon。客人（中年男人）拎返隻錶。",
 "It runs now. Whether you do is your business.","N",
 "Bittersweet case。Sound design：tick tick 聲做 hook。"),
(S,C,"Be More Specific",
 "客人話「我唔見咗副 sunglasses」，Red Panther 拉開身後成個 cabinet，入面幾十副一模一樣嘅 black sunglasses。",
 "Be more specific.","N",
 "Sunglasses running gag 第二彈。高 share 潛力。"),
(K,L,"FOR RED",
 "Carousel 4張：1) 深夜 Midnight Returns，drawer 特寫；2) key 插入 lock，佢冇扭；3) 終於打開：cassette tape label 寫「FOR RED — PLAY WHEN YOU'RE READY」；4) 佢關返 drawer，靠牆，煙升起。",
 "Not ready. Next question.","Y",
 "M2 重點：'FOR RED' label reveal。Pin 換位考慮。Smoke 2/4（seeing something from his past）。"),
(M,B,"No Charge",
 "Motion 10–12s：Bus Stop 17 柱上貼住小朋友手畫嘅 lost dog poster。Red Panther 抱住隻小狗行過嚟，小狗衝去小朋友，佢轉身離開 hands in pockets，風吹起 poster 一角。",
 "No charge. Don't tell anyone.","N",
 "Weak for kids and stray animals。目標 shares。"),
(S,C,"Promoted. Still Unpaid.",
 "Stray cat 戴住一個細細嘅 name badge「MIDNIGHT RETURNS — STAFF」，坐喺 counter 正中。Red Panther 喺旁邊排 receipts。",
 "Promoted. Still unpaid.","N",
 "貓 running gag。"),
(K,B,"Found the Photo",
 "Carousel 3張：1) 老太太拎住一張舊相，係一間舊茶樓；2) Red Panther 企喺原址，已經變咗 construction site 圍板；3) 佢喺 Blue Diner 遞返張相俾佢，枱上兩杯奶茶。",
 "Found the photo. The place is your problem.","N",
 "Deadpan + bittersweet 混合。Hong Kong 拆卸舊區共鳴，預期 saves/shares 高。"),
(M,L,"Taxi Receipt, 02:47",
 "Motion 10–12s：一張 10-year-old taxi receipt 由 jacket 內袋跌出，飄落地。Taxi headlights 由窗外掃過，照到 receipt：日期十年前、時間 02:47、目的地「Last Light Club」。",
 "Kept it. Don't remember why. That's a lie.","N",
 "Lore artifact #2。第一次將 Last Light Club 同佢過去連埋。"),
(S,C,"Gifts Are Not Lost Items",
 "聖誕前：有人喺 Midnight Returns 門口留低一份 gift，tag 寫「for whoever finds it」。Red Panther 喺門口貼返張 return slip：「RETURN TO SENDER」。隻貓坐喺 gift 上面。",
 "Gifts are not lost items. Returned.","N",
 "Christmas 前 comedy。"),
(S,B,"Longest Night",
 "冬至 Winter Solstice，Blue Diner：婆婆每年冬至帶嘅 thermos（裝湯圓俾海外個仔）唔見咗。Red Panther 搵返，仲換咗個爛咗嘅蓋。畫面：婆婆對面空位擺咗碗湯圓，佢企喺門口。",
 "Longest night. Busy shift.","N",
 "12月22日 冬至 hook（HK 本地共鳴）。"),
(M,B,"Snows Anyway",
 "Motion 12–15s：Christmas Eve，Red Panther 手掌上一個用膠水黏返嘅 snow globe（有裂痕），push-in 入 globe，雪花喺入面飄，入面細細個 Blue City 街景。結尾交還俾小朋友。",
 "Still broken. Snows anyway.","N",
 "Christmas Eve。Reel watch time 目標：loop 結尾接返開頭。"),
(K,L,"Backstage Pass",
 "Carousel 3張：1) 洗 leopard jacket（callback 褪色 gag）前翻口袋；2) 跌出一張 Last Light Club backstage pass，寫「ALL ACCESS — RED +2」，十年前日期；3) 佢將 pass 放入 drawer，同 cassette 擺埋一齊。",
 "Washed the jacket. Found a decade.","N",
 "Lore artifact #3。'+2' 呼應 three-person band photo。M2 收尾。"),
# M3
(S,C,"Year-End Inventory",
 "Midnight Returns 白板 year-end inventory list：「Umbrellas: 212」「Sunglasses: 61 (mine)」「Keys: 38」「Cats: 1 (temporary)」「Feelings returned: 0」。Red Panther 喺旁邊打 checkbox。",
 "Year-end inventory. Numbers don't lie. I do.","N",
 "M3 開場用 comedy 減壓。可以做 Stories quiz。"),
(M,L,"Six Seconds",
 "Motion 12–15s：New Year's Eve 天台，煙花反射喺 sunglasses。佢部舊電話播一段 6-second voicemail（字幕顯示）：「Red… 係我。你聽到就——」斷咗。佢冇倒數，煙升起。",
 "Six seconds. Ten years. Happy New Year.","Y",
 "Lore artifact #4：6-second voicemail，準確 6 秒。Smoke 3/4（words left unsaid）。"),
(K,B,"For the Finder",
 "Carousel 3張：1) Midnight Returns 門口有個信封；2) 入面係 Ep02 老伯手抄嘅 sheet music，標題「For the Finder」；3) Red Panther 將佢夾入 receipt 文件夾。",
 "Didn't ask for a thank-you. Filed it anyway.","N",
 "Ep02 callback，獎勵長期 followers。"),
(S,L,"Eleven Keys, Ten Doors",
 "Red Panther 條 keyring 攤喺枱面，11 條 key，每條都貼咗 label，只有一條冇 label、款式好舊——a key not his。",
 "Eleven keys. Ten doors.","N",
 "Lore artifact #5。留言區鼓勵估呢條匙開邊度。"),
(M,C,"Security Upgraded",
 "Motion 8–10s：隻貓瞓喺 locked drawer 上面，Red Panther 伸手想開，貓尾一揮擋住。佢收返手插袋。Lamp flicker。",
 "Security has been upgraded.","N",
 "Mystery 期間嘅 comedy relief，同時提醒 drawer 存在。"),
(K,L,"Scratched-Out Name",
 "Carousel 3張：1) Last Light Club backstage 走廊；2) 牆上三個 band member 名，其中一個被刮花 scratched-out；3) Red Panther 隻手掂住刮痕，sunglasses 反映走廊燈。",
 "Someone tried hard to forget. Not hard enough.","N",
 "Lore artifact #6。三個名 = three-person band photo。全部 6 個 artifacts 已出場。"),
(S,B,"Last Shift",
 "Bus Stop 17：Route 17 夜更司機最後一更，搵返佢第一日返工嘅舊車飛 ticket。Red Panther 喺巴士站遞俾佢，巴士燈照住兩個人。",
 "Last shift. Found the first one.","N",
 "Bittersweet case，Bus Stop 17 recurring location。"),
(M,L,"New Client. Old Problem.",
 "Motion 12–15s：雨夜，一個陌生人 stranger（raincoat、面部陰影）入 Midnight Returns：「我想搵部 cassette player，唔見咗十年。」Close-up 佢遞出張舊相：部 player 嘅款式同 drawer 入面卷 tape 吻合。Push-in 落 Red Panther sunglasses。",
 "New client. Old problem.","N",
 "Season 1 mystery 主線：stranger 委託。唔好露面。"),
(K,C,"Ask for a Cassette Player",
 "Carousel 4張：Old Star Mall 電器舖 montage：1) 佢問 cassette player；2) 店員遞 Bluetooth speaker；3) 另一個遞 phone app；4) Red Panther 企喺扶手電梯上面，hands in pockets。",
 "Asked for a cassette player. Got offered an app.","N",
 "搜尋過程用 comedy 包裝，保持 40% comedy。"),
(S,B,"She Came Back",
 "Bus Stop 17 落雨：Ep01 小女孩撐住 blue umbrella，遮住坐喺 bench 嘅 Red Panther。佢冇抬頭。",
 "Didn't lose anything. She came back anyway.","N",
 "Ep01 callback。Season finale 前情緒鋪墊。"),
(M,L,"I Think This Belongs to You",
 "Motion 12–15s：Midnight Returns 收舖，門鈴響。Stranger 將一個用布包住嘅物件放上 counter，布滑開露出 cassette player 一角。對白字幕：「I think this belongs to you.」Lamp flicker，cut to black。",
 "I think this belongs to you.","N",
 "Cliffhanger！唔好揭 stranger 身份。Pin 換成呢個 post。"),
(S,L,"Ready Is a Strong Word",
 "Season 1 finale still：drawer 打開，cassette tape「FOR RED」同 cassette player 並排喺枱面。Red Panther 隻手停喺 PLAY 掣上方，冇撳。窗外 blue hour 天開始光，煙一縷。",
 "Ready is a strong word.","Y",
 "S1 收尾：唔播 tape。Caption 下加「Season 1 — End.」預告 S2。Smoke 4/4。"),
]
assert len(P)==40==len(dates)
hdr=["Week","Date (HKT)","Day","Post #","Month phase","Format","Content pillar","Title","Scene description","Caption","Smoke?","Status","Notes"]
rows=[]
for i,(p,d) in enumerate(zip(P,dates)):
    wk=(d-start).days//7+1
    rows.append([wk,d.isoformat(),d.strftime("%a"),i+1,phase(d),p[0],p[1],p[2],p[3],p[4],p[5],"Idea",p[6]])

# checks
from collections import Counter
print(Counter(r[5] for r in rows),Counter(r[6] for r in rows),Counter(r[10] for r in rows))
for r in rows:
    if r[10]=="Y": assert r[6]!=C
for r in rows: print(r[0],r[1],r[2],r[3],r[4][:2],r[5],r[6][:4],r[10])

wb=Workbook(); ws=wb.active; ws.title="Calendar"
ws.append(hdr)
for r in rows: ws.append(r)
hfill=PatternFill("solid",fgColor="1F2A44"); thin=Side(style="thin",color="BFBFBF")
fills={C:"FFF2CC",B:"DDEBF7",L:"E4DFEC"}
widths=[6,12,6,7,24,17,17,26,60,40,8,9,50]
for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
for c in ws[1]:
    c.font=Font(bold=True,color="FFFFFF"); c.fill=hfill; c.alignment=Alignment(wrap_text=True,vertical="center",horizontal="center")
for row in ws.iter_rows(min_row=2):
    f=PatternFill("solid",fgColor=fills[row[6].value])
    for c in row:
        c.alignment=Alignment(wrap_text=True,vertical="top"); c.border=Border(top=thin,bottom=thin,left=thin,right=thin)
    row[6].fill=f
    if row[5].value==M: row[5].font=Font(bold=True,color="C00000")
ws.freeze_panes="E2"; ws.auto_filter.ref=ws.dimensions
n=len(rows)+1
for col,opts in [("F",'"Static,Carousel (static),Motion"'),("G",f'"{C},{B},{L}"'),("K",'"Y,N"'),("L",'"Idea,Sketch,Inking,Colour,Animating,Scheduled,Posted"')]:
    dv=DataValidation(type="list",formula1=opts,allow_blank=False); ws.add_data_validation(dv); dv.add(f"{col}2:{col}{n}")
# summary block
sr=n+2
ws.cell(sr,8,"Summary").font=Font(bold=True)
items=[("Total posts",f"=COUNTA(D2:D{n})"),("Static",f'=COUNTIF(F2:F{n},"Static")'),("Carousel (static)",f'=COUNTIF(F2:F{n},"Carousel (static)")'),("Motion",f'=COUNTIF(F2:F{n},"Motion")'),
       (C,f'=COUNTIF(G2:G{n},"{C}")'),(B,f'=COUNTIF(G2:G{n},"{B}")'),(L,f'=COUNTIF(G2:G{n},"{L}")'),("Smoke = Y",f'=COUNTIF(K2:K{n},"Y")')]
for j,(a,b) in enumerate(items,1):
    ws.cell(sr+j,8,a); ws.cell(sr+j,9,b).alignment=Alignment(horizontal="left")

# Stories
st=wb.create_sheet("Stories")
st.append(["Week","Week of (HKT)","Month phase","Story idea 1","Story idea 2","Story idea 3","Sticker / interaction"])
S_=[
("Launch：3張 pinned post 嘅 WIP sketch 對比 final","「Midnight Returns 營業時間：00:00–?」text card","Red Panther 自我介紹 Q&A box：「Ask the detective」","Question box"),
("Bread Panther：你杯咖啡寫錯過咩名？","Blue Umbrella sketch process 15s timelapse","—","Question box + reshare 回覆"),
("Poll：Cold wash or hot wash?（leopard jacket）","Old Star Mall location mood photo（真實 HK 商場參考）","Wrong Key 老伯 character sheet","Poll"),
("Quiz：Red Panther 有幾多副 sunglasses？","隻貓應該叫咩名？（收集名）","Ep03 Toy Panther 預告：一隻公仔耳仔","Quiz + Question box"),
("「Prices subject to mood」：你今日 mood 值幾錢？","Ep03 偷偷買公仔 behind-the-scenes","—","Slider emoji"),
("Torn band photo 局部 zoom：「你覺得第三個係邊個？」","Bus Stop 17 夜景參考相","Stopped Watch 2:14 tick sound teaser","Question box"),
("Countdown：'FOR RED' reveal（Tue 前一晚）","Carousel 第3張 label 局部模糊 teaser","Poll：如果係你，你會唔會播？","Countdown + Poll"),
("Found the Photo：分享你記得但已經拆咗嘅地方","Fans 回覆 reshare（最多3個）","Taxi receipt 02:47 細節圖","Question box + reshare"),
("冬至 greeting：Red Panther 一個人食湯圓","Snow globe motion WIP","Christmas Eve 收舖 notice（Closed when I feel like it）","Emoji slider"),
("Year-end inventory quiz","NYE 前夜：「Six seconds」黑畫面 teaser + 字幕","—","Quiz"),
("Poll：條冇 label 嘅 key 開邊度？（4選項）","Ep02 老伯 sheet music 手稿 close-up","貓守 drawer outtake sketch","Poll"),
("Stranger 剪影 teaser：「New client」","Old Star Mall 電器舖 reference","Question box：你屋企仲有冇 cassette player？","Question box"),
("Countdown：Thu 'I think this belongs to you.'","Season 1 recap：全部 6 個 lore artifacts 合集","Poll：佢應唔應該撳 PLAY？／S2 投票","Countdown + Poll"),
]
for i,s in enumerate(S_):
    d=start+dt.timedelta(7*i); st.append([i+1,d.isoformat(),phase(d),*s])
for i,w in enumerate([6,13,26,45,45,45,22],1): st.column_dimensions[get_column_letter(i)].width=w
st.append([]); st.append(["","","","每星期 2–3 條，post 當晚 +1 條 reshare（新 post 提示）；Stories 用現有 art / WIP，唔使新畫。"])

# KPI
kp=wb.create_sheet("KPI")
kp.append(["KPI","Definition / formula","Where to find (IG Insights)","M1 target","M2 target","M3 target","Why it matters","Review"])
K_=[
("Non-follower reach %","Reach from non-followers ÷ total reach","Post/Reel Insights → Reach → Followers vs Non-followers","≥ 60%","≥ 55%","≥ 50%","新帳號增長靠 Explore/Reels 派俾陌生人","每星期日"),
("Save rate","Saves ÷ reach","Post Insights → Saves","≥ 2%","≥ 3%（bittersweet cases）","≥ 3%","Bittersweet / lore 內容價值指標，algorithm 重視","每星期日"),
("Share rate","Shares (sends) ÷ reach","Post Insights → Shares","≥ 1.5%","≥ 2%","≥ 2.5%（cliffhanger）","Comedy gag 擴散力；DM share 最強增長訊號","每星期日"),
("Profile visit → follow","Follows ÷ profile visits","Account Insights → Profile activity","≥ 10%","≥ 12%","≥ 15%","Pinned 3 posts + bio 有冇 convert 到","每兩星期"),
("Reel avg watch time","Average watch time ÷ Reel length；另睇 3-second hold","Reel Insights → Average watch time / Skip rate","≥ 70%（5–9s）","≥ 60%（8–15s）","≥ 60%","Motion 是否值得做更長版本","每條 Motion 後 48h"),
]
for r in K_: kp.append(list(r))
for i,w in enumerate([24,36,40,16,22,22,40,18],1): kp.column_dimensions[get_column_letter(i)].width=w
kp.append([]); kp.append(["Weekly log","Week","Posts","Reach","Non-follower %","Saves","Shares","Profile visits","New follows","Avg Reel watch (s)"])
for w in range(1,14): kp.append(["",w])
for sh in (st,kp):
    for c in sh[1]:
        c.font=Font(bold=True,color="FFFFFF"); c.fill=hfill; c.alignment=Alignment(wrap_text=True,vertical="center")
    for row in sh.iter_rows(min_row=2):
        for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
    sh.freeze_panes="A2"
for c in kp[8]: c.font=Font(bold=True)
wb.save("/workspace/bluehour/90day_calendar.xlsx")
with open("/workspace/bluehour/90day_calendar.csv","w",newline="",encoding="utf-8-sig") as f:
    w=csv.writer(f); w.writerow(hdr); w.writerows(rows)
