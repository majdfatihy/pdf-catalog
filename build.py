from pathlib import Path
from html import escape
import csv,json,re,shutil,unicodedata
from openpyxl import load_workbook
ROOT=Path(__file__).parent
DIST=ROOT/'dist'
SITE='https://majdfatihy.github.io/pdf-catalog'
def v(row,key,default=''):
 x=row.get(key,default)
 return '' if x is None else str(x).strip()
def slugify(s):
 s=unicodedata.normalize('NFKD',s).encode('ascii','ignore').decode().lower()
 return re.sub(r'[^a-z0-9]+','-',s).strip('-') or 'catalog-item'
def read_rows():
 xlsx=ROOT/'catalogs.xlsx'
 if xlsx.exists():
  ws=load_workbook(xlsx,data_only=True,read_only=True).active
  headers=[c.value for c in ws[1]]
  for cells in ws.iter_rows(min_row=2,values_only=True):
   row={str(h):z for h,z in zip(headers,cells) if h}
   if row.get('Title') and str(row.get('Status','ON')).upper()!='OFF': yield row
 with (ROOT/'catalogs.csv').open(encoding='utf-8-sig',newline='') as f:
  for row in csv.DictReader(f):
   if row.get('Title') and str(row.get('Status','ON')).upper()!='OFF': yield row
def read_whatsapp():
 xlsx=ROOT/'catalogs.xlsx'
 if not xlsx.exists():return ''
 wb=load_workbook(xlsx,data_only=True,read_only=True)
 if 'Settings' not in wb.sheetnames:return ''
 for row in wb['Settings'].iter_rows(min_row=2,values_only=True):
  if row and str(row[0]).strip()=='WhatsApp_Number':return re.sub(r'\D','',str(row[1] or ''))
 return ''
def detail(x):
 d=DIST/'catalog'/x['slug'];d.mkdir(parents=True,exist_ok=True)
 title=escape(x['seoTitle']);desc=escape(x['seoDescription']);url=f"{SITE}/catalog/{x['slug']}/";img=escape(x['cover'] or SITE+'/assets/og-cover.svg')
 currency=x['currency'] or 'ج.م'
 price_text=(str(x['price'])+' '+currency) if x['price'] is not None else 'السعر عند الطلب'
 pages=''.join('<img loading="lazy" src="'+escape(p)+'" alt="'+escape(x['title'])+' - صفحة معاينة '+str(i+1)+'">' for i,p in enumerate(x['pages'][:max(0,min(5,x['previewPages']))]) if p)
 msg='طلب شراء / استفسار عن كتالوج ماكينة\\nاسم الكتالوج: '+x['title']+'\\nكود المنتج: '+x['id']+'\\nالسعر: '+price_text+'\\nرابط الكتالوج: '+url
 from urllib.parse import quote_plus
 wa='https://wa.me/'+(x.get('whatsapp') or '')+'?text='+quote_plus(msg)
 schema={'@context':'https://schema.org','@type':'Product','name':x['title'],'description':x['description'],'image':[x['cover']] if x['cover'] else [],'sku':x['id']}
 if x['price'] is not None:schema['offers']={'@type':'Offer','price':str(x['price']),'priceCurrency':'EGP','availability':'https://schema.org/InStock'}
 body=f'''<!doctype html><html lang="ar-EG" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{title} | كتالوجات الماكينات</title><meta name="description" content="{desc}"><meta name="keywords" content="{escape(x['keywords'])}"><meta name="robots" content="index,follow,max-image-preview:large"><link rel="canonical" href="{url}"><meta property="og:type" content="product"><meta property="og:title" content="{title}"><meta property="og:description" content="{desc}"><meta property="og:url" content="{url}"><meta property="og:image" content="{img}"><meta name="twitter:card" content="summary_large_image"><script type="application/ld+json">{json.dumps(schema,ensure_ascii=False)}</script><style>body{{margin:0;background:#f3f6fb;color:#15233b;font-family:Arial,Tahoma,sans-serif;line-height:1.8}}main{{max-width:950px;margin:30px auto;padding:20px;background:white;border-radius:16px}}h1{{font-size:28px}}.price{{color:#159b68;font-size:22px;font-weight:bold}}.cover{{width:100%;max-height:420px;object-fit:contain;background:#edf2f7;border-radius:12px}}.pages{{display:grid;grid-template-columns:repeat(2,1fr);gap:12px;margin:20px 0}}.pages img{{width:100%;height:auto;border:1px solid #ddd;border-radius:8px}}a.btn{{display:inline-block;background:#159b68;color:white;padding:10px 18px;border-radius:9px;text-decoration:none;font-weight:bold}}.cats span{{display:inline-block;background:#eaf0f7;border-radius:30px;padding:3px 10px;margin:3px;font-size:12px}}@media(max-width:600px){{main{{margin:10px;padding:14px}}.pages{{grid-template-columns:1fr}}}}</style></head><body><main><a href="{SITE}/">← كل الكتالوجات</a><h1>{title}</h1><p>{desc}</p><div class="cats">{''.join('<span>'+escape(c)+'</span>' for c in x['categories'])}</div><p class="price">{escape(price_text)}</p><img class="cover" src="{img}" alt="{escape(x['title'])}"><h2>صور معاينة الكتالوج</h2><div class="pages">{pages or '<p>لم تتم إضافة صور معاينة لهذا الكتالوج.</p>'}</div><a class="btn" href="{wa}" target="_blank" rel="noopener">طلب الشراء عبر واتساب</a></main></body></html>'''
 (d/'index.html').write_text(body,encoding='utf-8')
def main():
 wa_number=read_whatsapp()
 DIST.mkdir(exist_ok=True);records=[];seen=set()
 for row in read_rows():
  title=v(row,'Title')
  if not title:continue
  ident=v(row,'ID') or f'CAT-{len(records)+1:04d}'
  slug=v(row,'Slug') or slugify(title);base=slug;i=2
  while slug in seen:slug=f'{base}-{i}';i+=1
  seen.add(slug)
  cats=[z.strip() for z in re.split(r'[|،;,]',v(row,'Categories')) if z.strip()]
  pages=[v(row,f'Page{i}_URL') for i in range(1,6)]
  try:price=float(row.get('Price')) if row.get('Price') else None
  except:price=v(row,'Price') or None
  try:old=float(row.get('Old_Price')) if row.get('Old_Price') else None
  except:old=v(row,'Old_Price') or None
  try:order=int(row.get('Sort_Order') or len(records)+1)
  except:order=len(records)+1
  try:preview=int(row.get('Preview_Pages') or 5)
  except:preview=5
  x={'id':ident,'slug':slug,'title':title,'description':v(row,'Description'),'categories':cats,'price':price,'currency':v(row,'Currency','ج.م') or 'ج.م','oldPrice':old,'cover':v(row,'Cover_Image'),'pages':pages,'previewPages':preview,'telegram':v(row,'Telegram_URL'),'whatsapp':wa_number,'keywords':v(row,'Keywords'),'seoTitle':v(row,'SEO_Title') or title,'seoDescription':v(row,'SEO_Description') or v(row,'Description'),'order':order,'status':v(row,'Status','ON').upper() or 'ON'}
  records.append(x);detail(x)
 (DIST/'catalogs.json').write_text(json.dumps(records,ensure_ascii=False,indent=2),encoding='utf-8')
 shutil.copy(ROOT/'index.html',DIST/'index.html');shutil.copytree(ROOT/'assets',DIST/'assets',dirs_exist_ok=True)
 (DIST/'robots.txt').write_text('User-agent: *\\nAllow: /\\nSitemap: '+SITE+'/sitemap.xml\\n',encoding='utf-8')
 urls=[SITE+'/',*[SITE+'/catalog/'+x['slug']+'/' for x in records if x['status']!='OFF']]
 xml='<?xml version="1.0" encoding="UTF-8"?>\\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'+''.join('<url><loc>'+escape(u)+'</loc></url>' for u in urls)+'</urlset>'
 (DIST/'sitemap.xml').write_text(xml,encoding='utf-8');(DIST/'.nojekyll').write_text('',encoding='utf-8')
 print('Built',len(records),'catalogs and',len(urls)-1,'SEO pages')
if __name__=='__main__':main()
