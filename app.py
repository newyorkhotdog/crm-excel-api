from flask import Flask, request, jsonify
from flask_cors import CORS
import json, base64, io
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage, ImageDraw
import urllib.request, urllib.parse

app = Flask(__name__)
CORS(app)

def make_border():
    s = Side(border_style="thin", color="000000")
    return Border(left=s, right=s, top=s, bottom=s)

def fetch_image(url, size=(110,90)):
    try:
        req = urllib.request.Request(url, headers={
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Accept': 'image/webp,image/apng,image/*,*/*;q=0.8',
        })
        with urllib.request.urlopen(req, timeout=8) as r:
            data = r.read()
        img = PILImage.open(io.BytesIO(data)).convert('RGB')
        img.thumbnail(size, PILImage.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, 'PNG')
        buf.seek(0)
        return buf
    except Exception as e:
        print(f"fetch_image error: {e}")
        return None

def find_product_image(brand, sku, model=''):
    """Try multiple sources to find a product image"""
    brand_lower = brand.lower().strip()
    sku_upper = sku.upper().strip()
    
    urls_to_try = []
    
    # Adidas
    if 'adidas' in brand_lower:
        urls_to_try += [
            f"https://assets.adidas.com/images/h_840,f_auto,q_auto,fl_lossy,c_fill,g_auto/{sku_upper}_9191/{sku_upper}.jpg",
            f"https://assets.adidas.com/images/h_840,f_auto,q_auto,fl_lossy,c_fill,g_auto/{sku_upper}_01/{sku_upper}.jpg",
            f"https://assets.adidas.com/images/w_600,f_auto,q_auto/{sku_upper}/{sku_upper}.jpg",
        ]
    # Nike
    elif 'nike' in brand_lower:
        urls_to_try += [
            f"https://static.nike.com/a/images/t_PDP_1280_v1/f_auto/{sku_upper}/shoe.png",
        ]
    # Reebok
    elif 'reebok' in brand_lower:
        urls_to_try += [
            f"https://assets.reebok.com/images/h_840,f_auto,q_auto/{sku_upper}/{sku_upper}.jpg",
        ]
    # Puma
    elif 'puma' in brand_lower:
        urls_to_try += [
            f"https://images.puma.com/image/upload/f_auto,q_auto,b_rgb:fafafa,w_600,h_600/{sku_upper}.jpg",
        ]
    
    for url in urls_to_try:
        buf = fetch_image(url)
        if buf:
            print(f"Found image at: {url}")
            return buf
    
    return None

def make_placeholder(brand, sku):
    img = PILImage.new('RGB', (110,90), (245,245,245))
    draw = ImageDraw.Draw(img)
    draw.rectangle([0,0,109,89], outline=(160,160,160), width=2)
    # Simple shoe silhouette
    draw.ellipse([12,18,98,70], fill=(210,210,210), outline=(170,170,170), width=1)
    draw.rectangle([8,55,102,75], fill=(190,190,190), outline=(150,150,150), width=1)
    draw.ellipse([8,50,40,72], fill=(200,200,200))
    # Text
    b = (brand[:7]).upper()
    draw.rectangle([0,75,110,90], fill=(220,220,220))
    draw.text((55, 82), f"{b} · {sku[:8]}", fill=(80,80,80), anchor='mm')
    buf = io.BytesIO()
    img.save(buf, 'PNG')
    buf.seek(0)
    return buf

def create_excel(items, offer_name="הצעת מחיר"):
    items = sorted(items, key=lambda x: int(x.get('qty', 0) or 0), reverse=True)
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Offer"
    border = make_border()
    shekel = '#,##0 [\u20aa-40D]'

    headers = ['PHOTO', 'BRAND', 'SKU', 'DESCRIPTION', 'QTY', 'RETAIL \u20aa', 'WHLS \u20aa', 'PRICE \u20aa']
    col_widths = [16, 12, 10, 30, 8, 12, 12, 12]
    
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.row_dimensions[1].height = 22
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = Font(bold=True, size=11, name='Arial', color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='1a1a2e')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = border

    for ri, item in enumerate(items, 2):
        ws.row_dimensions[ri].height = 80
        vals = [
            None,
            (item.get('brand', '') or '').upper(),
            item.get('sku', '') or '',
            item.get('model', '') or '',
            int(item.get('qty', 0) or 0),
            float(item.get('retailPrice', 0) or 0),
            float(item.get('wholesalePrice', 0) or 0),
            float(item.get('sellPrice', 0) or 0),
        ]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border = border
            c.font = Font(size=11, name='Arial', bold=(ci in [2, 5]))
            if ci >= 6 and val:
                c.number_format = shekel

        # Try provided URL first, then brand-specific sources, then placeholder
        brand = item.get('brand', '') or ''
        sku = item.get('sku', '') or ''
        model = item.get('model', '') or ''
        
        img_url = item.get('productImageUrl')
        buf = fetch_image(img_url) if img_url else None
        
        if not buf:
            buf = find_product_image(brand, sku, model)
        
        if not buf:
            buf = make_placeholder(brand, sku)

        xl_img = XLImage(buf)
        xl_img.width = 108
        xl_img.height = 78
        ws.add_image(xl_img, f'A{ri}')

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return base64.b64encode(buf.read()).decode()

@app.route('/make-excel', methods=['POST', 'OPTIONS'])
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
    return 'CRM Excel API - OK'

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)
