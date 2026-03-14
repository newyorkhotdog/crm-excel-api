from flask import Flask, request, jsonify
from flask_cors import CORS
import json, base64, io
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage, ImageDraw
import urllib.request, urllib.error

app = Flask(__name__)
CORS(app)

def make_border():
    s = Side(border_style="thin", color="000000")
    return Border(left=s, right=s, top=s, bottom=s)

def fetch_image(url, size=(110,90)):
    try:
        req = urllib.request.Request(url, headers={'User-Agent':'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=8) as r:
            data = r.read()
        img = PILImage.open(io.BytesIO(data)).convert('RGB')
        img.thumbnail(size, PILImage.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, 'PNG')
        buf.seek(0)
        return buf
    except:
        return None

def make_placeholder(brand, sku):
    img = PILImage.new('RGB', (110,90), (245,245,245))
    draw = ImageDraw.Draw(img)
    draw.rectangle([0,0,109,89], outline=(180,180,180), width=2)
    draw.ellipse([15,10,95,65], fill=(200,200,200), outline=(160,160,160))
    draw.rectangle([10,50,100,70], fill=(180,180,180), outline=(140,140,140))
    draw.text((55,80), f"{brand[:6]} {sku[:6]}", fill=(100,100,100), anchor='mm')
    buf = io.BytesIO()
    img.save(buf, 'PNG')
    buf.seek(0)
    return buf

def create_excel(items, offer_name="הצעת מחיר"):
    items = sorted(items, key=lambda x: int(x.get('qty',0) or 0), reverse=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Offer"
    border = make_border()
    shekel = '#,##0 [$\u20aa-40D]'

    headers = ['PHOTO','BRAND','SKU','DESCRIPTION','QTY','RETAIL \u20aa','WHLS \u20aa','PRICE \u20aa']
    col_widths = [16,12,10,30,8,12,12,12]
    for i,w in enumerate(col_widths,1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.row_dimensions[1].height = 22
    for ci,h in enumerate(headers,1):
        c = ws.cell(row=1,column=ci,value=h)
        c.font = Font(bold=True,size=11,name='Arial',color='FFFFFF')
        c.fill = PatternFill('solid',fgColor='1a1a2e')
        c.alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)
        c.border = border

    for ri,item in enumerate(items,2):
        ws.row_dimensions[ri].height = 80
        vals = [
            None,
            (item.get('brand','') or '').upper(),
            item.get('sku','') or '',
            item.get('model','') or '',
            int(item.get('qty',0) or 0),
            float(item.get('retailPrice',0) or 0),
            float(item.get('wholesalePrice',0) or 0),
            float(item.get('sellPrice',0) or 0),
        ]
        for ci,val in enumerate(vals,1):
            c = ws.cell(row=ri,column=ci,value=val)
            c.alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)
            c.border = border
            c.font = Font(size=11,name='Arial',bold=(ci in [2,5]))
            if ci>=6 and val:
                c.number_format = shekel

        img_url = item.get('productImageUrl')
        buf = fetch_image(img_url) if img_url else None
        if not buf:
            buf = make_placeholder(item.get('brand','') or 'BRAND', item.get('sku','') or 'SKU')
        xl_img = XLImage(buf)
        xl_img.width = 108
        xl_img.height = 78
        ws.add_image(xl_img, f'A{ri}')

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return base64.b64encode(buf.read()).decode()

@app.route('/make-excel', methods=['POST','OPTIONS'])
def make_excel():
    if request.method == 'OPTIONS':
        return '', 200
    data = request.get_json()
    items = data.get('items', [])
    offer_name = data.get('offerName', 'הצעת מחיר')
    b64 = create_excel(items, offer_name)
    return jsonify({'excel': b64})

@app.route('/')
def health():
    return 'OK'

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)
