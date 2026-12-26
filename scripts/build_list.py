from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment

F="Arial"
B=Side(style="thin",color="BFBFBF")
bd=Border(left=B,right=B,top=B,bottom=B)
hdr_fill=PatternFill("solid",fgColor="1F3A5F")
in_fill=PatternFill("solid",fgColor="FFF2CC")

SRC={
"barber":"https://www.fresha.com/lp/en/bt/barbershops/in/us-charlotte",
"colonial":"https://business.google.com/v/colonial-barber-shop-charlotte-nc/06709794752105995290/d9ae/_",
"haircave":"https://haircut-service-charlotte.pages.dev",
"thecut":"https://www.axios.com/local/charlotte/2016/07/19/cut-charlottes-distinguished-young-black-professionals-get-groomed-58010",
"mighty":"https://mightysites.com/articles/website-builders-barbershops-2026",
"orange":"https://yellowpages.com/charlotte-nc/mip/orange-olive-hair-gallery-9924809",
"versa":"https://local.demandforce.com/b/versasalon",
"axsalon":"https://www.axios.com/local/charlotte/2016/06/15/newcomers-guide-charlottes-recommended-black-hair-salons-53815",
"poza":"https://startpage.mapquest.com/us/north-carolina/poza-salon-304539513",
"nails":"https://apresnail.com/tools/locations/locations/digits-and-spikes-nail-studio-llc-2",
"dyme":"https://gyms.revgear.com/north-carolina/charlotte/dyme-boxing-fitness",
"sweet":"https://gyms.revgear.com/north-carolina/charlotte/the-sweet-science-boxing-fitness",
"contenders":"https://mapquest.com/us/north-carolina/contenders-boxing-3316254",
"cfclt":"https://www.crossfit.com/gym/931/crossfit-charlotte",
"cfnl":"https://www.crossfit.com/gym/5124/crossfit-northlake",
"cfwreck":"https://www.crossfit.com/gym/34253/crossfit-wreckage",
"ultimate":"https://crossfit.com/gym/553/ultimate-crossfit",
"carfam":"https://www.mapquest.com/us/north-carolina/carolina-family-restaurant-3312515",
"mama":"https://cars.superpages.com/charlotte-nc/bpp/mama-ricottasitalian-restaurant-4055225",
"south21":"https://startpage.mapquest.com/us/north-carolina/south-21-family-resturant-423645217",
"mrcharles":"https://www.aol.com/news/mr-charles-chicken-fish-family-100000532.html",
"donsammy":"https://threebestrated.com/food-trucks-in-charlotte-nc",
"tacoverse":"https://www.theknot.com/marketplace/the-tacoverse-concord-nc-2078414",
"tacos4life":"https://www.theknot.com/marketplace/tacos-4-life-charlotte-nc-2081986",
"bcs":"https://www.wbtv.com/2024/04/01/bringing-texas-taco-culture-charlotte-with-better-call-salsa/?outputType=amp",
"bbq":"https://www.bestfoodtrucks.com/food-trucks/catering/charlotte/cuisine/barbecue",
}
P_SALON="Ads + clips (IG/TikTok before-and-afters)"
P_GYM="Ads + clips (member transformations, class clips)"
P_FOOD="Clips + local ads (food shots, new menu items)"
P_TRUCK="Clips + website (schedule/location page + booking for catering)"
rows=[
# name, category, area/address, phone, pitch, src, note
("Fade Factory","Barbershop","Charlotte","704-598-8080",P_SALON,"barber",""),
("V's Barbershop","Barbershop","Charlotte","704-246-6298",P_SALON,"barber",""),
("Modern Classics Barbershop","Barbershop","South End","980-209-9032",P_SALON,"mighty","4.9 stars, 306 reviews in the listing"),
("Freshen Up","Barbershop","SouthPark area","704-699-5189",P_SALON,"barber",""),
("the CUT Barbershop","Barbershop","Uptown","704-405-0800",P_SALON,"thecut",""),
("HairCave CLT","Barbershop","8155 Ardrey Kell Rd","704-443-7013",P_SALON,"haircave","Has a basic standalone site: pitch a better one"),
("M&M Barber Studio","Barbershop","Brookshire Blvd","704-526-6249",P_SALON,"barber",""),
("Victory Cutz Barber Lounge","Barbershop","West Blvd","704-449-0997",P_SALON,"barber",""),
("Trey's Barber Studio","Barbershop","N Davidson St","704-215-3481",P_SALON,"barber",""),
("Wilson's Square Barber Shop","Barbershop","W Trade St","704-332-0004",P_SALON,"barber",""),
("Colonial Barber Shop","Barbershop","Myers Park Shopping Center","704-333-2418",P_SALON,"colonial","Google showed 'Closed': check it's still open"),
("Orange Olive Hair Gallery","Hair salon","2824 N Davidson St","704-334-2207",P_SALON,"orange","Alt number 704-334-2229"),
("Versa Salon","Hair salon","220 N Pine St, Uptown","704-335-2277",P_SALON,"versa","Closed Mon & Wed"),
("Styles by Lisa of Beverly Hills","Hair salon","4208 South Blvd","704-202-8817",P_SALON,"axsalon",""),
("Salon Station","Hair salon","1332 Harding Pl","704-425-0107",P_SALON,"axsalon",""),
("Styles Unique Salon","Hair salon","1510 Beatties Ford Rd","704-763-1931",P_SALON,"axsalon",""),
("Poza Salon","Hair salon","2314 Crescent Ave, Myers Park","",P_SALON,"poza","No phone found: look up on Google Maps"),
("Digits And Spikes Nail Studio","Nail salon","14815 Ballantyne Village Way","704-480-3221",P_SALON,"nails",""),
("Lola's Nail Closet","Nail salon","7412 Wandering Creek Dr","704-759-6548",P_SALON,"nails",""),
("Signature Nail & Spa","Nail salon","9711 Northlake Centre Pkwy","704-596-3288",P_SALON,"nails",""),
("Poppy Nails Boutique","Nail salon","5231 Piper Station Dr","704-365-7771",P_SALON,"nails",""),
("Best Nails & Tan","Nail salon","6420 Rea Rd","704-544-0601",P_SALON,"nails",""),
("Dyme Boxing & Fitness","Gym (boxing)","4560 Old Pineville Rd","704-584-7731",P_GYM,"dyme",""),
("The Sweet Science Boxing Fitness","Gym (boxing)","5309 E Independence Blvd","",P_GYM,"sweet","No phone found; evening/Sat hours"),
("Contenders Boxing","Gym (boxing)","Charlotte","",P_GYM,"contenders","Open since 1998; no phone found"),
("CrossFit Charlotte","Gym (CrossFit)","Charlotte","",P_GYM,"cfclt","Phone on CrossFit.com profile"),
("CrossFit Northlake","Gym (CrossFit)","Northlake","",P_GYM,"cfnl","Phone on CrossFit.com profile"),
("CrossFit Wreckage","Gym (CrossFit)","Charlotte","",P_GYM,"cfwreck","Thin listing: may need a site"),
("Ultimate CrossFit","Gym (CrossFit)","Charlotte","",P_GYM,"ultimate","Thin listing: may need a site"),
("Carolina Family Restaurant","Restaurant","4600 Wilkinson Blvd","704-394-9249",P_FOOD,"carfam","Family-run diner, 45+ yrs"),
("Mama Ricotta's","Restaurant","601 S Kings Dr","704-343-0148",P_FOOD,"mama","Number from an old listing: verify"),
("South 21 Family Restaurant","Restaurant","6116 Brookshire Blvd","704-399-1679",P_FOOD,"south21","Dated listing: verify"),
("Mr. Charles Chicken & Fish","Restaurant","Charlotte","",P_FOOD,"mrcharles","Family-run; no phone found"),
("Tacos Don Sammy","Food truck","Charlotte","704-501-7521",P_TRUCK,"donsammy","Alt number 704-712-4040"),
("Better Call Salsa","Food truck","Moves around city","",P_TRUCK,"bcs","Find on Instagram; DM works too"),
("Tacoverse","Food truck","Concord / Charlotte area","",P_TRUCK,"tacoverse","Does weddings & events"),
("Tacos 4 Life","Food truck / catering","Greater Charlotte","",P_TRUCK,"tacos4life",""),
("Tickle My Ribs","Food truck (BBQ)","Charlotte","",P_TRUCK,"bbq",""),
("Smoke & Go","Food truck (BBQ)","Charlotte","",P_TRUCK,"bbq",""),
]

UPD={
"Colonial Barber Shop":("Likely open — 'Closed' was just Monday hours; listed in a July 2026 article","Check"),
"Mama Ricotta's":("Likely open — OpenTable/AAA show current hours; 704-343-0148 confirmed by 3 sources","Check"),
"South 21 Family Restaurant":("Unclear — MapQuest says closed; a 2025 review says open. Alt # 704-399-1678","Check"),
"Carolina Family Restaurant":("Unclear — no current hours found; breakfast & lunch spot","Check"),
"Wilson's Square Barber Shop":("Unclear — listed at 1423 W Trade St, no hours found","Check"),
"Trey's Barber Studio":("Unclear — may have moved: 2nd location 2814 W Sugar Creek Rd, 704-975-5962","Check"),
"Orange Olive Hair Gallery":("Unclear — newest review found is old; site orangeolivenoda.com","Has site — check quality"),
"Versa Salon":("Likely open — Aveda salon, still bookable online","Check"),
}
HERE=Path(__file__).resolve().parent
exec((HERE/'leads_batch2.py').read_text())
SRC.update(SRC2); rows+=ROWS2
wb=Workbook()
ws=wb.active; ws.title="Call List"
heads=["#","Business","Category","Area / Address","Phone","Open? (online check 12/21)","Website?","What to pitch","Called on","Outcome","Follow-up date","Notes from call","Lead notes","Source"]
widths=[5,30,18,28,15,34,14,44,12,18,14,36,38,14]
ws.append(heads)
for i,(h,w) in enumerate(zip(heads,widths),1):
    c=ws.cell(1,i); c.font=Font(name=F,bold=True,color="FFFFFF"); c.fill=hdr_fill
    c.alignment=Alignment(vertical="center",wrap_text=True); c.border=bd
    ws.column_dimensions[c.column_letter].width=w
ws.row_dimensions[1].height=30
for n,(name,cat,area,ph,pitch,src,note) in enumerate(rows,1):
    r=n+1
    st,site=UPD.get(name,("Not checked","Check"))
    vals=[n,name,cat,area,ph or "Look up",st,site,pitch,None,None,None,None,note,None]
    for col,v in enumerate(vals,1):
        c=ws.cell(r,col,v); c.font=Font(name=F,size=10); c.border=bd
        c.alignment=Alignment(vertical="top",wrap_text=col in (4,6,8,12,13))
    ws.cell(r,14).value="Link"; ws.cell(r,14).hyperlink=SRC[src]
    ws.cell(r,14).font=Font(name=F,size=10,color="0563C1",underline="single")
    if not ph: ws.cell(r,5).font=Font(name=F,size=10,italic=True,color="808080")
    sc=ws.cell(r,6); sc.font=Font(name=F,size=10,color="006100" if st.startswith("Likely") else ("9C5700" if st.startswith("Unclear") else "808080"))
    for col in (7,9,10,11,12): ws.cell(r,col).fill=in_fill
    ws.cell(r,9).number_format="mm/dd/yyyy"; ws.cell(r,11).number_format="mm/dd/yyyy"
last=len(rows)+1
dv=DataValidation(type="list",formula1='"No answer,Left voicemail,Gatekeeper,Not interested,Call back later,Interested - send info,Meeting booked,Closed - won,Wrong number"',allow_blank=True)
dv2=DataValidation(type="list",formula1='"Check,Has site — check quality,Has good site,Weak site,No site,Social only"',allow_blank=True)
ws.add_data_validation(dv); ws.add_data_validation(dv2)
dv.add(f"J2:J{last+60}"); dv2.add(f"G2:G{last+60}")
green=PatternFill("solid",fgColor="C6EFCE"); red=PatternFill("solid",fgColor="F4CCCC"); blue=PatternFill("solid",fgColor="DDEBF7")
ws.conditional_formatting.add(f"A2:N{last+60}",FormulaRule(formula=['OR($J2="Meeting booked",$J2="Closed - won",$J2="Interested - send info")'],fill=green))
ws.conditional_formatting.add(f"A2:N{last+60}",FormulaRule(formula=['OR($J2="Not interested",$J2="Wrong number")'],fill=red))
ws.conditional_formatting.add(f"A2:N{last+60}",FormulaRule(formula=['AND($K2<>"",$K2<=TODAY(),$J2<>"Closed - won",$J2<>"Not interested")'],fill=blue))
ws.freeze_panes="C2"; ws.auto_filter.ref=f"A1:N{last}"
ws["J1"].comment=Comment("Pick from the dropdown after each call. Green = hot lead, red = dead, blue = follow-up due today or earlier.","Claude")
ws["G1"].comment=Comment("Google the business before dialing. 'No site' or 'Weak site' = lead with the $300 website pitch.","Claude")

# Dashboard
d=wb.create_sheet("Progress")
d["A1"]="ClipCraft Studios — Charlotte cold call progress"; d["A1"].font=Font(name=F,bold=True,size=14)
d["A3"]="Total leads"; d["B3"]=f"=COUNTA('Call List'!B2:B{last+60})"
d["A4"]="Called so far"; d["B4"]=f"=COUNTA('Call List'!J2:J{last+60})"
d["A5"]="Left to call"; d["B5"]="=B3-B4"
outs=["No answer","Left voicemail","Gatekeeper","Call back later","Interested - send info","Meeting booked","Closed - won","Not interested","Wrong number"]
d["A7"]="Outcome"; d["B7"]="Count"
for i,o in enumerate(outs):
    d.cell(8+i,1,o); d.cell(8+i,2,f"=COUNTIF('Call List'!J2:J{last+60},A{8+i})")
r=8+len(outs)+1
d.cell(r,1,"Follow-ups due (today or overdue)")
d.cell(r,2,f"=COUNTIFS('Call List'!K2:K{last+60},\"<=\"&TODAY(),'Call List'!K2:K{last+60},\"<>\")")
d.cell(r+1,1,"Conversation rate (interested + booked + won ÷ called)")
d.cell(r+1,2,"=IF(B4=0,0,(B12+B13+B14)/B4)"); d.cell(r+1,2).number_format="0.0%"
for row in d.iter_rows(min_row=3,max_row=r+1,max_col=2):
    for c in row:
        if c.value is not None and c.font.size!=14: c.font=Font(name=F,bold=c.row==7)
d.column_dimensions["A"].width=52; d.column_dimensions["B"].width=12

# Script
s=wb.create_sheet("Script")
lines=[
("ClipCraft Studios — call script","t"),
("",""),
("OPENER","h"),
("Hey, is this the owner? ... My name's [You], I run ClipCraft Studios here in Charlotte. I'll keep it to 30 seconds, that alright?",""),
("",""),
("HOOK (pick one for the business)","h"),
("Salon / barber / nails: I was looking at [Business] on Instagram — your work looks great, but you're not running any ads or posting short clips. That's where people around here are finding their next barber/stylist.",""),
("Gym: Gyms that post member clips and run local ads on Instagram and TikTok are filling classes right now. I noticed [Gym] isn't really doing that yet.",""),
("Detailing / pressure washing / landscaping: Before-and-after videos are some of the most-watched local content on TikTok and Reels. You're doing the work already — I turn it into clips and ads that bring in jobs.",""),
("Boutique / tattoo / med spa / bakery: Your work is made for short videos — try-ons, process shots, before-and-afters. I cut them into clips and run them as local ads.",""),
("Restaurant / food truck: When I searched for you I couldn't find a site with your menu / where the truck will be. People check that before they come out.",""),
("No / weak website: I tried to find you online and couldn't find a website — people searching on their phone end up calling whoever does have one.",""),
("",""),
("WHAT YOU DO (one line)","h"),
("I handle ads, short clips for TikTok and Reels, and websites for local businesses, so you don't have to spend your nights on marketing.",""),
("",""),
("QUESTION","h"),
("Who's handling your social and ads right now? / Where do most of your new customers come from?",""),
("",""),
("CLOSE — book, don't sell","h"),
("I'd rather show you than pitch you. Can I put together a couple sample clips / a quick mockup and go over it for 10 minutes — would Thursday or Friday work better?",""),
("",""),
("PRICING (only if they ask — from your site)","h"),
("Ads: $300–$750/mo + $150–$300 setup (ad spend separate) · Clips: $5–$15 each or 20/mo for $150–$250 · Websites: from $300, live in 3–5 days",""),
("",""),
("OBJECTIONS","h"),
("\"We do it ourselves\" → Totally — how many hours a week does that take you? That's what I give back.",""),
("\"Too expensive\" → A basic site is $300, one time. One new regular customer pays for it.",""),
("\"Not right now\" → No problem — mind if I text you a sample so you have it when the timing's better?",""),
("\"Send me info\" → Sure, best email? I'll send my site, clipcraftstudios.net, plus a sample built for you.",""),
("",""),
("VOICEMAIL (under 20 sec)","h"),
("Hey, this is [You] with ClipCraft Studios here in Charlotte. I help local businesses with ads, short videos and websites. I've got an idea for [Business] — give me a call back at [your number]. Thanks!",""),
]
for i,(t,k) in enumerate(lines,1):
    c=s.cell(i,1,t); c.alignment=Alignment(wrap_text=True,vertical="top")
    c.font=Font(name=F,size=14 if k=="t" else 10,bold=k in("t","h"),color="1F3A5F" if k=="h" else "000000")
s.column_dimensions["A"].width=110

# Legend
g=wb.create_sheet("How to use")
leg=["How to use this list",
"• Yellow cells on 'Call List' are yours to fill in: Website?, Called on, Outcome, Follow-up date, Notes from call.",
"• Before dialing: Google the business and set 'Website?' — no site or a weak site means lead with the website pitch.",
"• After each call: pick an Outcome from the dropdown. Rows turn green (hot), red (dead) or blue (follow-up due).",
"• 'Progress' tab updates on its own.",
"• Phone numbers came from public directory listings (linked in the Source column) and may be out of date — confirm on Google Maps.",
"• Rows marked 'Look up' had no phone in the listings I found.",
"• 'Open?' column: what an online check on 12/21/2026 found. Directory listings are often undated, so a quick call is still the only sure check.",
"• Example: Called on 12/22/2026 · Outcome: Left voicemail · Follow-up 12/26/2026 · Notes: 'Owner is Mike, in after 2pm.'",
"• Calling tip: barbers/salons are slow Tue–Wed mornings; restaurants 2–4pm; gyms mid-morning."]
for i,t in enumerate(leg,1):
    c=g.cell(i,1,t); c.font=Font(name=F,size=13 if i==1 else 10,bold=i==1); c.alignment=Alignment(wrap_text=True)
g.column_dimensions["A"].width=110
wb.move_sheet("How to use",offset=-3)
wb.active=1
wb.save(HERE.parent/"ClipCraft_Charlotte_Cold_Call_List.xlsx")
print(len(rows))
