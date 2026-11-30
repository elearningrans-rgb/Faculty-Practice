from PIL import Image, ImageDraw, ImageFont
F='/home/claude/t/node_modules/@tabler/icons-webfont/dist/fonts/tabler-icons-outline.ttf'
def make(size, pad, path, round_=True):
    S=size*4; im=Image.new('RGBA',(S,S),(0,0,0,0)); g=Image.new('RGBA',(S,S))
    gd=ImageDraw.Draw(g)
    for y in range(S):
        t=y/S; c=(int(79+(124-79)*t),int(70+(58-70)*t),int(229+(237-229)*t),255); gd.line([(0,y),(S,y)],fill=c)
    m=Image.new('L',(S,S),0); md=ImageDraw.Draw(m)
    if round_: md.rounded_rectangle([0,0,S-1,S-1],radius=int(S*.23),fill=255)
    else: md.rectangle([0,0,S,S],fill=255)
    im.paste(g,(0,0),m)
    d=ImageDraw.Draw(im); f=ImageFont.truetype(F,int(S*(1-2*pad)))
    ch=''; bb=d.textbbox((0,0),ch,font=f); w,h=bb[2]-bb[0],bb[3]-bb[1]
    d.text(((S-w)/2-bb[0],(S-h)/2-bb[1]),ch,font=f,fill=(255,255,255,255))
    im.resize((size,size),Image.LANCZOS).save(path)
O='/home/claude/fp-app/icons/'
make(192,.2,O+'icon-192.png'); make(512,.2,O+'icon-512.png')
make(512,.28,O+'maskable-512.png',round_=False); make(180,.2,O+'apple-touch-icon.png',round_=False); make(32,.14,O+'favicon-32.png')
print('ok')
