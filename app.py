# -*- coding: utf-8 -*-
"""
دليل المدارس - نظام إدارة مدارس القاهرة
واجهة احترافية + CRUD + مراحل + تصدير Excel
"""
from flask import (Flask, render_template_string, request, redirect, url_for,
                   session, flash, g, send_file)
import sqlite3, hashlib, os, io
from functools import wraps
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
@app.after_request
def hide_lang_btn(response):
    try:
        if 'text/html' in response.content_type:
            from flask import request
            if request.path not in ['/', '/landing']:
                html = response.get_data(as_text=True)
                js = """<script>document.addEventListener('DOMContentLoaded',function(){document.querySelectorAll('*').forEach(function(el){if(el.children.length===0 && (el.textContent.trim()==='عربي | EN' || el.textContent.trim()==='EN | عربي')){el.style.display='none';if(el.parentElement) el.parentElement.style.display='none';}});});</script></body>"""
                html = html.replace('</body>', js)
                response.set_data(html)
    except:
        pass
    return response

@app.route("/viewer/school/<int:sid>")
def viewer_school_detail(sid):
    import sqlite3, html as h
    LABELS = {'license_renewal':'تجديد الترخيص','license_renewal_date':'تجديد الترخيص','renewal_date':'تجديد الترخيص','manager_name':'اسم المدير','principal_name':'اسم المدير','director_name':'اسم المدير','manager_phone':'تليفون المدير','principal_phone':'تليفون المدير','director_phone':'تليفون المدير','manager_tel':'تليفون المدير','owner_company':'الشركة المالكة','company_owner':'الشركة المالكة','legal_rep_name':'اسم الممثل القانوني','legal_representative_name':'اسم الممثل القانوني','legal_rep_phone':'تليفون الممثل القانوني','legal_representative_phone':'تليفون الممثل القانوني','legal_rep':'الممثل القانوني','internal_bylaw':'اللائحة الداخلية','internal_bylaws':'اللائحة الداخلية','education_fees':'رسوم التعليم','tuition_fees':'رسوم التعليم','fees_education':'رسوم التعليم','special_activity_fees':'رسوم النشاط المميز','special_activity_fee':'رسوم النشاط المميز','transport_fees':'رسوم السيارة','transport_fee':'رسوم السيارة','bus_fees':'رسوم السيارة','school_phone':'تليفون المدرسة','school_name':'اسم المدرسة','name':'اسم المدرسة','code':'كود المدرسة','education_type':'نوع التعليم','gender':'نوع الطلاب','affiliation':'التبعية','works_sunday':'تعمل يوم الاحد','phone':'التليفون','address':'العنوان','district':'الادارة التعليمية','area':'المنطقة','governorate':'المحافظة','email':'البريد الالكتروني','website':'الموقع','notes':'ملاحظات','principal':'مدير المدرسة','students_count':'عدد الطلاب','stage':'المرحلة','type':'النوع','status':'الحالة'}
    WORDS = {'owner':'المالك','company':'الشركة','legal':'القانوني','rep':'الممثل','internal':'الداخلية','bylaw':'اللائحة','license':'الترخيص','renewal':'التجديد','fees':'المصروفات','special':'الخاص','activity':'النشاط','transport':'النقل','school':'مدرسة','name':'الاسم','code':'الكود','education':'التعليم','type':'النوع','gender':'النوع','affiliation':'التبعية','works':'تعمل','sunday':'يوم الاحد','saturday':'يوم السبت','phone':'التليفون','address':'العنوان','district':'الادارة','area':'المنطقة','governorate':'المحافظة','email':'البريد الالكتروني','website':'الموقع','notes':'ملاحظات','principal':'المدير','manager':'المدير','students':'الطلاب','count':'العدد','teachers':'المدرسين','classes':'الفصول','stage':'المرحلة','stages':'المراحل','level':'المرحلة','status':'الحالة','active':'نشطة','is':'','has':'هل','private':'خاص','public':'حكومي','international':'دولي','languages':'لغات','boys':'بنين','girls':'بنات','mixed':'مشترك','admin':'الادارة','administration':'الادارة','edara':'الادارة','city':'المدينة','region':'المنطقة','location':'الموقع','contact':'التواصل','mobile':'الموبايل','tel':'التليفون','founded':'التأسيس','established':'التأسيس','year':'السنة','latitude':'خط العرض','longitude':'خط الطول','ownership':'الملكية','sector':'القطاع','category':'التصنيف','title':'الاسم','description':'الوصف','details':'التفاصيل','created':'انشاء','updated':'تحديث','at':'','id':'رقم','ministry':'الوزارة','directorate':'المديرية','neighborhood':'الحي','village':'القرية','grade':'الصف','kindergarten':'رياض اطفال','primary':'ابتدائي','preparatory':'اعدادي','secondary':'ثانوي'}
    def tr_label(c):
        if c in LABELS: return LABELS[c]
        parts = c.lower().replace('-','_').split('_')
        out = []
        for w in parts:
            aw = WORDS.get(w, w)
            if aw: out.append(aw)
        res = ' '.join(out).strip()
        return res if res else c
    try:
        db = sqlite3.connect('schools.db')
        db.row_factory = sqlite3.Row
        tables = [r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='table'")]
        table = 'schools' if 'schools' in tables else tables[0]
        cols = [r[1] for r in db.execute(f'PRAGMA table_info({table})')]
        row = db.execute(f'SELECT * FROM {table} WHERE {cols[0]}=?', (sid,)).fetchone()
        if not row:
            db.close()
            return 'المدرسة غير موجودة', 404
        d = dict(row)
        # اسم المدرسة من عمود name
        name_col = next((c for c in cols if c.lower()=='name'), cols[1])
        name = h.escape(str(d.get(name_col, f'مدرسة {sid}')))
        # اسم الادارة من جدول الادارات
        admin_name = None
        admin_table = next((c for c in ['admins','administrations','edara','districts','admin'] if c in tables), None)
        aid = d.get('admin_id')
        if admin_table and aid is not None:
            try:
                a_cols = [r[1] for r in db.execute(f'PRAGMA table_info({admin_table})')]
                a_name_col = next((c for c in a_cols if 'name' in c.lower()), a_cols[1] if len(a_cols)>1 else None)
                r2 = db.execute(f'SELECT {a_name_col} FROM {admin_table} WHERE {a_cols[0]}=?', (aid,)).fetchone()
                if r2: admin_name = list(dict(r2).values())[0]
            except Exception as e: print('admin err', e)
        if not admin_name:
            for k in d.keys():
                if k.lower() in ('admin','administration','edara','district','admin_name'): admin_name = d.get(k); break
        # المراحل
        stages_html = ''
        try:
            st_table = next((c for c in ['stages','school_stages','levels'] if c in tables), None)
            if st_table:
                st_cols = [r[1] for r in db.execute(f'PRAGMA table_info({st_table})')]
                fk = next((c for c in st_cols if 'school' in c.lower()), st_cols[1] if len(st_cols)>1 else None)
                srows = db.execute(f'SELECT * FROM {st_table} WHERE {fk}=?', (sid,)).fetchall()
                if srows:
                    stages_html = '<h3>المراحل الدراسية</h3><div style="display:flex;flex-wrap:wrap;gap:8px">'
                    for sr in srows:
                        sd = dict(sr)
                        txt = ' - '.join([str(v) for k,v in sd.items() if 'id' not in k.lower() and v not in (None,'')])
                        txt = txt.replace('primary','ابتدائي').replace('preparatory','اعدادي').replace('secondary','ثانوي').replace('kindergarten','رياض اطفال')
                        stages_html += f"<span style='background:#e0f2fe;padding:8px 14px;border-radius:999px;font-weight:700'>{h.escape(txt)}</span>"
                    stages_html += '</div>'
        except Exception as e: print('stages', e)
        db.close()
                # --- عرض ولي الأمر: 10 حقول فقط ---
        def clean_val(v):
            if v is None or str(v).strip() == '':
                return '-'
            vs = str(v).replace('boys','بنين').replace('girls','بنات').replace('mixed','مشترك').replace('private','خاص').replace('public','حكومي').replace('international','دولي').replace('languages','لغات')
            return vs

        def get_col(*names):
            for n in names:
                for c in cols:
                    if c.lower() == n.lower():
                        return d.get(c)
            return None

        rows_html = ''
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>اسم المدرسة</td><td>{h.escape(clean_val(d.get(name_col)))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>اسم الإدارة</td><td>{h.escape(clean_val(admin_name))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>رقم تليفون المدرسة</td><td>{h.escape(clean_val(get_col('school_phone','phone','tel','mobile')))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>عنوان المدرسة</td><td>{h.escape(clean_val(get_col('address','location')))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>جنس الطلاب</td><td>{h.escape(clean_val(get_col('gender')))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>نوعية التعليم</td><td>{h.escape(clean_val(get_col('education_type','type','category')))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>رسوم التعليم</td><td>{h.escape(clean_val(get_col('education_fees','tuition_fees')))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>رسوم النشاط</td><td>{h.escape(clean_val(get_col('special_activity_fees','special_activity_fee','activity_fees')))}</td></tr>"
        rows_html += f"<tr><td style='font-weight:800;background:#f8fafc;width:200px'>رسوم السيارة</td><td>{h.escape(clean_val(get_col('transport_fees','transport_fee','bus_fees')))}</td></tr>"
        html_out = '<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><title>' + name + '</title><style>body{font-family:Tahoma,sans-serif;background:#f1f5f9;margin:0;padding:16px} .top{background:#fff;padding:16px;border-radius:14px;display:flex;justify-content:space-between;align-items:center;gap:12px} .badge{background:#dcfce7;color:#166534;padding:6px 12px;border-radius:999px;font-weight:800;align-self:center;white-space:nowrap;height:fit-content;line-height:1.4} .banner{background:#166534;color:#fff;padding:12px;border-radius:12px;text-align:center;font-weight:800;margin:16px 0} .card{background:#fff;padding:20px;border-radius:14px} td{padding:12px;border-bottom:1px solid #eee;text-align:right} a.btn{display:inline-block;background:#0f172a;color:#fff;padding:10px 18px;border-radius:10px;text-decoration:none;font-weight:800}</style></head><body><div style="background:#fff;padding:12px;border-radius:14px;display:flex;align-items:center;gap:14px;justify-content:space-between;margin-bottom:12px"><div><b>امسح الكود للدخول لصفحة المشاهد</b><br><small>madarescairo.pythonanywhere.com/viewer</small></div><img src="https://api.qrserver.com/v1/create-qr-code/?size=200x200&margin=10&data=https%3A%2F%2Fmadarescairo.pythonanywhere.com%2Fviewer" style="width:110px;height:110px;border:2px solid #0f172a;border-radius:12px"></div>'
        html_out += '<div class="top"><div><h2 style="margin:0">' + name + '</h2><small>عرض فقط - الادارة: ' + h.escape(str(admin_name or '-')) + '</small></div><span class="badge">VIEWER</span></div>'
        html_out += '<div class="banner">انت في وضع المشاهد فقط - لا يمكنك التعديل او الحذف</div>'
                # --- تقييم أولياء الأمور ---
        ensure_reviews_table()
        db2 = sqlite3.connect('schools.db'); db2.row_factory = sqlite3.Row
        try:
            rating = db2.execute("SELECT COUNT(*) as cnt, AVG((rating_teaching+rating_admin+rating_clean+rating_activities+rating_value)/5.0) as avg_score FROM school_reviews WHERE school_id=? AND status='approved'", (sid,)).fetchone()
            reviews = db2.execute("SELECT * FROM school_reviews WHERE school_id=? AND status='approved' ORDER BY created_at DESC LIMIT 20", (sid,)).fetchall()
        except: rating=None; reviews=[]
        db2.close()
        avg = round(rating['avg_score'],1) if rating and rating['avg_score'] else 0
        cnt = rating['cnt'] if rating else 0
        stars = '⭐' * int(round(avg)) if avg else 'لا يوجد تقييم بعد'
        reviews_html = f'<div class="card" style="margin-top:16px"><h3>⭐ تقييم أولياء الأمور: {avg} / 5 ({cnt} رأي) - {stars}</h3><p style="color:#64748b;font-size:13px">هذا التقييم يعبر عن رأي أولياء الأمور وليس تقييماً رسمياً من الإدارة التعليمية</p>'
        for rv in reviews:
            reviews_html += f"<div style='border-top:1px solid #eee;padding:12px 0'><b>{h.escape(rv['parent_name'])}</b> <small> - {h.escape(rv['stage'] or '')}</small><br>{h.escape(rv['comment'] or '')}</div>"
        reviews_html += f'''
        <hr><h4>✍️ اكتب رأيك كولي أمر</h4>
        <form method="post" action="/school/{sid}/review" style="display:grid;gap:10px">
        <input name="parent_name" required placeholder="اسم ولي الأمر *" style="padding:10px;border:1px solid #ddd;border-radius:8px">
        <input name="parent_phone" placeholder="رقم التليفون (اختياري)" style="padding:10px;border:1px solid #ddd;border-radius:8px">
        <select name="stage" style="padding:10px;border:1px solid #ddd;border-radius:8px"><option>KG - رياض أطفال</option><option>ابتدائي</option><option>إعدادي</option><option>ثانوي</option></select>
        <label>التدريس: <select name="rating_teaching"><option>5</option><option>4</option><option>3</option><option>2</option><option>1</option></select></label>
        <label>الإدارة والتواصل: <select name="rating_admin"><option>5</option><option>4</option><option>3</option><option>2</option><option>1</option></select></label>
        <label>النظافة والأمان: <select name="rating_clean"><option>5</option><option>4</option><option>3</option><option>2</option><option>1</option></select></label>
        <label>الأنشطة: <select name="rating_activities"><option>5</option><option>4</option><option>3</option><option>2</option><option>1</option></select></label>
        <label>المصروفات مقابل الخدمة: <select name="rating_value"><option>5</option><option>4</option><option>3</option><option>2</option><option>1</option></select></label>
        <textarea name="comment" placeholder="اكتب رأيك في المدرسة..." rows="3" style="padding:10px;border:1px solid #ddd;border-radius:8px"></textarea>
        <button style="background:#166534;color:#fff;padding:12px;border:none;border-radius:10px;font-weight:800">إرسال التقييم للمراجعة</button>
        </form></div>
        '''
        html_out += '<div class="card"><table>' + rows_html + '</table><div>' + stages_html + '</div><a class="btn" href="/viewer" style="margin-top:20px">رجوع لقايمة المدارس</a></div> ' + '</body></html>'
        html_out += reviews_html
        return html_out
    except Exception as e:
        import traceback; traceback.print_exc()
        return f'Viewer Detail Error: {e}', 500

@app.route("/viewer")
def viewer_page():
    import sqlite3, html as h
    # اقرأ من نفس الداتابيز اللي الداشبورد بيقرأ منها
    try:
        db = sqlite3.connect("schools.db")
        db.row_factory = sqlite3.Row
        tables = [r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='table'")]
        # اختار الجدول اللي فيه مدارس
        table = "schools" if "schools" in tables else (tables[0] if tables else None)
        if not table:
            return "لا توجد جداول في schools.db", 500
        cols = [r[1] for r in db.execute(f"PRAGMA table_info({table})")]
        rows = db.execute(f"SELECT * FROM {table} LIMIT 2000").fetchall()
        admin_map = {r[0]: r[1] for r in db.execute("SELECT id, name FROM administrations")}
        db.close()
        # حدد أعمدة العرض بذكاء
        def pick(*names):
            for n in names:
                for c in cols:
                    if n.lower() in c.lower():
                        return c
            return None
        c_name = pick("name","school","اسم","title") or cols[1] if len(cols)>1 else cols[0]
        c_admin = "admin_id"
        c_type = pick("type","نوع","category")
        c_area = "address"
        c_id = cols[0]

        cards = ""
        # إحصائيات سريعة
        total = len(rows)
        trs = ""
        for r in rows:
            d = dict(r)
            name = h.escape(str(d.get(c_name,"-")))
            admin = h.escape(str(admin_map.get(d.get(c_admin), d.get(c_admin,"")))) if c_admin else "-"
            typ = h.escape(str(d.get(c_type,"-"))) if c_type else "-"
            area = h.escape(str(d.get(c_area,"-"))) if c_area else "-"
            # رابط تفاصيل المدرسة بس للعرض - من غير تعديل
            sid = d.get(c_id,"")
            link = f'<a href="/viewer/school/{sid}" style="color:#2563eb;font-weight:800;text-decoration:none">{name}</a>' if sid else name
            trs += f"<tr><td>{link}</td><td>{admin}</td><td>{typ}</td><td>{area}</td></tr>"
        return f"""<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>لوحة المشاهدة - المدارس</title>
<style>body{{font-family:'Segoe UI',Tahoma,sans-serif;background:#f1f5f9;margin:0;padding:16px}} .top{{background:#fff;padding:16px;border-radius:14px;display:flex;justify-content:space-between;align-items:center}} .badge{{background:#dcfce7;color:#166534;padding:6px 12px;border-radius:999px;font-weight:800}} .banner{{background:#166534;color:#fff;padding:12px;border-radius:12px;text-align:center;font-weight:800;margin:16px 0}} .search{{width:100%;padding:12px;border:1px solid #e2e8f0;border-radius:12px;font-size:16px;margin:12px 0}} .stat{{background:#fff;padding:16px;border-radius:14px;flex:1;min-width:140px;text-align:center}} .stat b{{font-size:28px;display:block}} table{{width:100%;border-collapse:collapse;background:#fff;border-radius:14px;overflow:hidden}} th,td{{padding:10px;border-bottom:1px solid #eee;text-align:right;font-size:14px}} th{{background:#0f172a;color:#fff}} .stats{{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:12px}}</style></head>
<body><div class="top"><div><h2 style="margin:0">👁️ لوحة المشاهدة - المدارس</h2><small>حساب مشاهد فقط - لا يمكن التعديل أو الحذف</small></div><span class="badge">👁️ VIEWER</span></div>
<div class="banner">👁️ أنت الآن في وضع المشاهد فقط - البحث والعرض مسموح، التعديل غير مسموح</div>
<div class="stats"><div class="stat"><b>{total}</b><span>إجمالي المدارس المعروضة</span></div><div class="stat"><b>👁️</b><span>وضع المشاهد</span></div></div>
<input class="search" id="q" placeholder="🔍 ابحث باسم المدرسة أو الإدارة أو المنطقة..." oninput="let q=this.value.toLowerCase(); document.querySelectorAll('tbody tr').forEach(tr=>{{tr.style.display = tr.textContent.toLowerCase().includes(q) ? '' : 'none'}})">
<table><thead><tr><th>المدرسة</th><th>الإدارة</th><th>النوع</th><th>المنطقة</th></tr></thead><tbody>{trs}</tbody></table>
<p style="text-align:center;color:#64748b">عرض {total} مدرسة - اضغط على اسم المدرسة لعرض التفاصيل فقط</p>
</body></html>"""
    except Exception as e:
        import traceback; traceback.print_exc()
        return f"Viewer DB Error: {e}", 500

@app.route("/api/news")
def api_news():
    import urllib.request, urllib.parse, html as html_lib, xml.etree.ElementTree as ET
    headlines = []
    for q in ["وزارة التربية والتعليم مصر", "التعليم في مصر", "مدارس مصر"]:
        if len(headlines) >= 10:
            break
        try:
            enc = urllib.parse.quote(q)
            url = "https://news.google.com/rss/search?q=" + enc + "&hl=ar&gl=EG&ceid=EG:ar"
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            raw = urllib.request.urlopen(req, timeout=8).read().decode("utf-8", errors="ignore")
            root = ET.fromstring(raw)
            for item in root.findall(".//item"):
                el = item.find("title")
                if el is None or not el.text:
                    continue
                title = html_lib.unescape(el.text).strip()
                if " - " in title:
                    title = title.rsplit(" - ", 1)[0].strip()
                if len(title) < 20 or len(title) > 250:
                    continue
                if title not in headlines:
                    headlines.append(title)
        except Exception as e:
            print("GOOGLE NEWS FAIL", e)
            continue
    if not headlines:
        headlines = ["وزارة التربية والتعليم تعلن آخر مستجدات العام الدراسي", "انتظام الدراسة في جميع مدارس القاهرة والمحافظات", "بنك المعرفة المصري يوفر محتوى تعليمي مجاني للطلاب"]
    from flask import jsonify
    return jsonify({"news": headlines[:10], "source": "Google News - اخبار التعليم مصر"})





@app.after_request
def inject_dashboard_style(response):
    try:
        if response.content_type and "text/html" in response.content_type:
            from flask import request
            if request.path in ("/dashboard", "/viewer", "/"):
                body = response.get_data(as_text=True)
                if "dashboard-modern-style" not in body:
                    css = """<style id="dashboard-modern-style">
body{background:#f1f5f9 !important;font-family:'Segoe UI',Tahoma,Arial,sans-serif !important;direction:rtl}
a{color:#2563eb;text-decoration:none}
a:hover{text-decoration:underline}
/* الكروت */
#stat-schools,#stat-students,#stat-classes,#stat-admins{font-size:32px !important;font-weight:800 !important;color:#0f172a !important;line-height:1}
/* اي كارت فيه رقم */
div:has(> #stat-schools),div:has(> #stat-students),div:has(> #stat-classes),div:has(> #stat-admins){background:#fff !important;border-radius:16px !important;padding:22px !important;box-shadow:0 4px 16px rgba(0,0,0,0.07) !important;border-top:4px solid #2563eb !important;text-align:center}
/* الجدول */
table{width:100% !important;background:#fff !important;border-radius:16px !important;overflow:hidden !important;box-shadow:0 4px 16px rgba(0,0,0,0.07) !important;border-collapse:collapse !important}
table th{background:#0f172a !important;color:#fff !important;padding:14px 12px !important;font-size:15px !important}
table td{padding:12px !important;border-bottom:1px solid #eef2f7 !important;font-size:14px !important}
table tr:hover td{background:#eff6ff !important}
table tr:last-child td{border-bottom:none}
/* عنوان الصفحة */
h1,h2{color:#0f172a !important;font-weight:800 !important}
/* زرار لو موجود */
button,.btn,input[type=submit]{border-radius:10px !important;padding:10px 18px !important;font-weight:700 !important}
/* الموبايل */
@media(max-width:700px){table{font-size:13px} #stat-schools,#stat-students,#stat-classes,#stat-admins{font-size:26px !important}}
</style>"""
                    if "</head>" in body:
                        body = body.replace("</head>", css + "</head>", 1)
                    elif "<body" in body:
                        body = body.replace("<body", css + "<body", 1)
                    else:
                        body = css + body
                    response.set_data(body)
    except Exception as e:
        print("STYLE ERROR", e)
    return response

@app.after_request
def inject_live_stats(response):
    try:
        if response.content_type and "text/html" in response.content_type:
            from flask import request
            if request.path in ("/dashboard", "/viewer", "/"):
                body = response.get_data(as_text=True)
                if "stat-schools" in body and "liveChart" not in body:
                    notify_html = """
<div id="school-toast" style="position:fixed;top:20px;right:20px;z-index:9999;background:#16a34a;color:#fff;padding:14px 18px;border-radius:12px;box-shadow:0 4px 20px rgba(0,0,0,0.25);font-family:sans-serif;font-size:15px;display:none;max-width:320px;direction:rtl"><span id="toast-text">تم اضافة مدرسة</span></div>
<div style="background:#fff;border-radius:12px;padding:20px;margin:20px 0;box-shadow:0 2px 10px rgba(0,0,0,0.08)">
<h3 style="margin:0 0 15px 0;font-family:sans-serif">📊 المدارس والطلاب - تحديث لحظي</h3>
<div style="position:relative;height:350px"><canvas id="liveChart"></canvas></div>
<p id="chart-time" style="font-size:12px;color:#888;text-align:center;margin-top:8px">آخر تحديث: -</p>
</div>
"""
                    js = """<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<script>
console.log("CHART JS LOADED", typeof Chart);
let prevSchools=null, prevStudents=null;
function showToast(msg){
  const toast=document.getElementById("school-toast");
  const txt=document.getElementById("toast-text");
  if(!toast) return;
  txt.textContent=msg;
  toast.style.display="block";
  setTimeout(()=>{toast.style.display="none"},4000);
}
async function refreshStats2(){
  try{
    const r=await fetch("/api/stats"); const d=await r.json(); if(d.error) return null;
    const s=(id,v)=>{const e=document.getElementById(id); if(e) e.textContent=Number(v).toLocaleString("en-US")};
    s("stat-schools",d.schools); s("stat-students",d.students); s("stat-classes",d.classes); s("stat-admins",d.admins);
    if(prevSchools!==null && d.schools>prevSchools){ showToast("🔔 تم إضافة "+(d.schools-prevSchools)+" مدرسة جديدة! العدد بقى "+d.schools.toLocaleString("en-US")); }
    prevSchools=d.schools; prevStudents=d.students;
    return d;
  }catch(e){ console.log("stats error",e); return null; }
}
let liveChart=null; let labels=[]; let schoolsData=[]; let studentsData=[];
async function updateChart(){
  const d=await refreshStats2(); if(!d) return;
  const now=new Date().toLocaleTimeString("ar-EG");
  labels.push(now); schoolsData.push(d.schools); studentsData.push(d.students);
  if(labels.length>20){labels.shift();schoolsData.shift();studentsData.shift();}
  const te=document.getElementById("chart-time"); if(te) te.textContent="آخر تحديث: "+now;
  if(!liveChart){
    const ctx=document.getElementById("liveChart"); if(!ctx) return;
    if(typeof Chart==="undefined"){ console.log("Chart not loaded yet"); return; }
    liveChart=new Chart(ctx,{
      type:"line",
      data:{
        labels: labels,
        datasets:[
          {label:"المدارس", data: schoolsData, borderColor:"#2563eb", backgroundColor:"rgba(37,99,235,0.15)", fill:true, tension:0.3, yAxisID:"y"},
          {label:"الطلاب", data: studentsData, borderColor:"#16a34a", backgroundColor:"rgba(22,163,74,0.1)", fill:true, tension:0.3, yAxisID:"y1"}
        ]
      },
      options:{
        responsive:true, maintainAspectRatio:false,
        interaction:{mode:"index", intersect:false},
        scales:{
          y:{type:"linear", position:"left", title:{display:true, text:"المدارس"}},
          y1:{type:"linear", position:"right", title:{display:true, text:"الطلاب"}, grid:{drawOnChartArea:false}}
        }
      }
    });
  } else { liveChart.update(); }
}
updateChart(); setInterval(updateChart,5000);
</script>"""
                    if "</body>" in body:
                        body = body.replace("</body>", notify_html + js + "</body>", 1)
                    else:
                        body = body + notify_html + js
                    response.set_data(body)
    except Exception as e:
        print("HOOK ERROR", e)
    return response



import os
app.secret_key = os.environ.get("SECRET_KEY", "school-dir-secret-key-change-in-production-2024")
DB_PATH = os.path.join(os.path.dirname(__file__), "schools.db")

def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db
# --- حقول إضافية مرنة ---
def ensure_extra_table():
    db = get_db()
    db.execute("""CREATE TABLE IF NOT EXISTS school_extra_fields (id INTEGER PRIMARY KEY AUTOINCREMENT, school_id INTEGER NOT NULL, field_name TEXT NOT NULL, field_value TEXT)""")
    db.commit()

def get_extra_fields(school_id):
    try:
        ensure_extra_table()
        db = get_db()
        return db.execute("SELECT * FROM school_extra_fields WHERE school_id=? ORDER BY id", (school_id,)).fetchall()
    except Exception:
        return []

def save_extra_fields(school_id):
    ensure_extra_table()
    db = get_db()
    db.execute("DELETE FROM school_extra_fields WHERE school_id=?", (school_id,))
    names = request.form.getlist("extra_name[]")
    values = request.form.getlist("extra_value[]")
    for n, v in zip(names, values):
        n = (n or "").strip()
        v = (v or "").strip()
        if n:
            db.execute("INSERT INTO school_extra_fields (school_id, field_name, field_value) VALUES (?,?,?)", (school_id, n, v))
    db.commit()

EXTRA_FORM_HTML = """<div class="card p-3 mb-3 bg-light"><h6 class="fw-bold">حقول إضافية</h6><div id="extra-box">{% for f in extra_fields|default([]) %}<div class="row g-2 mb-2 extra-row"><div class="col-5"><input name="extra_name[]" class="form-control" placeholder="اسم الحقل" value="{{ f.field_name }}"></div><div class="col-5"><input name="extra_value[]" class="form-control" placeholder="القيمة" value="{{ f.field_value }}"></div><div class="col-2"><button type="button" class="btn btn-outline-danger w-100" onclick="this.closest('.extra-row').remove()">X</button></div></div>{% endfor %}</div><button type="button" class="btn btn-sm btn-outline-primary" onclick="addExtra()">+ اضف حقل جديد</button></div><script>function addExtra(){document.getElementById('extra-box').insertAdjacentHTML('beforeend',`<div class="row g-2 mb-2 extra-row"><div class="col-5"><input name="extra_name[]" class="form-control" placeholder="اسم الحقل"></div><div class="col-5"><input name="extra_value[]" class="form-control" placeholder="القيمة"></div><div class="col-2"><button type="button" class="btn btn-outline-danger w-100" onclick="this.closest('.extra-row').remove()">X</button></div></div>`);}</script>"""
@app.teardown_appcontext
def close_db(e=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()

def hash_pw(pw):
    return hashlib.sha256(pw.encode()).hexdigest()

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("index"))
        return f(*args, **kwargs)
    return decorated

def role_required(*roles):
    def decorator(f):
        @wraps(f)
        def decorated(*args, **kwargs):
            if session.get("role") not in roles:
                flash("ليس لديك صلاحية لتنفيذ هذا الإجراء", "danger")
                return redirect(url_for("index"))
            return f(*args, **kwargs)
        return decorated
    return decorator
# ===== تقييم أولياء الأمور - جديد =====
def ensure_reviews_table():
    db = get_db()
    db.execute("""
    CREATE TABLE IF NOT EXISTS school_reviews (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        school_id INTEGER NOT NULL,
        parent_name TEXT NOT NULL,
        parent_phone TEXT,
        stage TEXT,
        rating_teaching INTEGER DEFAULT 5,
        rating_admin INTEGER DEFAULT 5,
        rating_clean INTEGER DEFAULT 5,
        rating_activities INTEGER DEFAULT 5,
        rating_value INTEGER DEFAULT 5,
        comment TEXT,
        status TEXT DEFAULT 'pending',
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
    """)
    db.commit()

def get_school_rating(school_id):
    try:
        db = sqlite3.connect(DB_PATH)
        db.row_factory = sqlite3.Row
        ensure_reviews_table()
        # لازم نستخدم نفس اتصال get_db لو احنا جوه request
        r = db.execute("""
            SELECT COUNT(*) as cnt,
            AVG((rating_teaching+rating_admin+rating_clean+rating_activities+rating_value)/5.0) as avg_score,
            AVG(rating_teaching) as t1, AVG(rating_admin) as t2,
            AVG(rating_clean) as t3, AVG(rating_activities) as t4, AVG(rating_value) as t5
            FROM school_reviews WHERE school_id=? AND status='approved'
        """, (school_id,)).fetchone()
        db.close()
        return r
    except Exception as e:
        print("rating err", e)
        return None

@app.route("/school/<int:sid>/review", methods=["POST"])
def add_review(sid):
    try:
        ensure_reviews_table()
        db = get_db()
        parent_name = request.form.get("parent_name","").strip()
        if not parent_name:
            flash("اكتب اسمك الأول", "danger")
            return redirect(url_for("viewer_school_detail", sid=sid))
        db.execute("""
            INSERT INTO school_reviews
            (school_id, parent_name, parent_phone, stage, rating_teaching, rating_admin, rating_clean, rating_activities, rating_value, comment, status)
            VALUES (?,?,?,?,?,?,?,?,?,?, 'pending')
        """, (
            sid, parent_name,
            request.form.get("parent_phone","").strip(),
            request.form.get("stage",""),
            int(request.form.get("rating_teaching",5)),
            int(request.form.get("rating_admin",5)),
            int(request.form.get("rating_clean",5)),
            int(request.form.get("rating_activities",5)),
            int(request.form.get("rating_value",5)),
            request.form.get("comment","").strip()
        ))
        db.commit()
        flash("شكراً! رأيك اتبعت للمراجعة وهيظهر بعد موافقة الإدارة", "success")
    except Exception as e:
        print(e)
        flash("حصل خطأ، حاول تاني", "danger")
    return redirect(url_for("viewer_school_detail", sid=sid))

@app.route("/admin/reviews")
@login_required
@role_required("admin", "editor")
def admin_reviews():
    ensure_reviews_table()
    db = get_db()
    rows = db.execute("""
        SELECT r.*, s.name as school_name FROM school_reviews r
        LEFT JOIN schools s ON s.id=r.school_id
        ORDER BY r.created_at DESC LIMIT 200
    """).fetchall()
    return render_template_string(BASE + """
<div class="page-header"><h2>مراجعة آراء أولياء الأمور</h2></div>
<div class="card-pro p-3">
<table class="table"><thead><tr><th>المدرسة</th><th>ولي الأمر</th><th>المرحلة</th><th>التقييم</th><th>التعليق</th><th>الحالة</th><th></th></tr></thead><tbody>
{% for r in rows %}
<tr>
<td>{{ r.school_name }}</td><td>{{ r.parent_name }}<br><small>{{ r.parent_phone or '' }}</small></td><td>{{ r.stage }}</td>
<td>{{ "%.1f"|format((r.rating_teaching+r.rating_admin+r.rating_clean+r.rating_activities+r.rating_value)/5) }} / 5 ⭐</td>
<td>{{ r.comment }}</td><td><span class="badge bg-warning" >{{ r.status }}</span></td>
<td class="text-nowrap">
{% if r.status != 'approved' %}<a href="/admin/review/{{ r.id }}/approve" class="btn btn-sm btn-success">موافقة</a>{% endif %}
<a href="/admin/review/{{ r.id }}/reject" class="btn btn-sm btn-danger">رفض</a>
</td></tr>
{% endfor %}
</tbody></table></div>
""", rows=rows)

@app.route("/admin/review/<int:rid>/approve")
@login_required
@role_required("admin", "editor")
def review_approve(rid):
    ensure_reviews_table()
    db = get_db()
    db.execute("UPDATE school_reviews SET status='approved' WHERE id=?", (rid,)); db.commit()
    flash("تم اعتماد التقييم", "success"); return redirect(url_for("admin_reviews"))

@app.route("/admin/review/<int:rid>/reject")
@login_required
@role_required("admin", "editor")
def review_reject(rid):
    ensure_reviews_table()
    db = get_db()
    db.execute("UPDATE school_reviews SET status='rejected' WHERE id=?", (rid,)); db.commit()
    flash("تم رفض التقييم", "danger"); return redirect(url_for("admin_reviews"))
# ═══════════════════ PROFESSIONAL BASE ═══════════════════
BASE = """
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{% block title %}دليل المدارس الخاصة بالقاهرة{% endblock %}</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.rtl.min.css" rel="stylesheet">
<link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
<style>
:root {
  --primary: #1e3a8a;
  --primary-light: #3b82f6;
  --primary-bg: #eff6ff;
  --surface: #ffffff;
  --bg: #f8fafc;
  --text: #0f172a;
  --muted: #64748b;
  --border: #e2e8f0;
  --success: #059669;
  --warning: #d97706;
  --danger: #dc2626;
  --radius: 12px;
  --shadow: 0 1px 3px rgba(15,23,42,.06), 0 4px 12px rgba(15,23,42,.04);
  --shadow-lg: 0 4px 20px rgba(15,23,42,.08);
}
* { box-sizing: border-box; }
body {
  background: var(--bg);
  font-family: "Segoe UI", Tahoma, Arial, sans-serif;
  color: var(--text);
  min-height: 100vh;
}
/* Navbar */
.navbar-pro {
  background: linear-gradient(135deg, #1e3a8a 0%, #1e40af 100%);
  box-shadow: 0 2px 12px rgba(30,58,138,.25);
  padding: .7rem 0;
}
.navbar-pro .navbar-brand {
  font-weight: 700;
  font-size: 1.2rem;
  letter-spacing: -.02em;
}
.nav-chip {
  background: rgba(255,255,255,.15);
  border-radius: 20px;
  padding: .35rem .9rem;
  font-size: .85rem;
  color: #fff;
  display: inline-flex;
  align-items: center;
  gap: .4rem;
}
.nav-chip .badge {
  font-size: .7rem;
  padding: .25em .55em;
}
.btn-nav {
  background: rgba(255,255,255,.12);
  border: 1px solid rgba(255,255,255,.25);
  color: #fff;
  border-radius: 8px;
  font-size: .85rem;
  padding: .35rem .75rem;
  transition: .15s;
}
.btn-nav:hover { background: rgba(255,255,255,.22); color: #fff; }

/* Cards */
.card-pro {
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  box-shadow: var(--shadow);
}
.stat-card {
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 1.25rem 1.4rem;
  box-shadow: var(--shadow);
  position: relative;
  overflow: hidden;
}
.stat-card::before {
  content: "";
  position: absolute;
  top: 0; right: 0;
  width: 4px; height: 100%;
  background: var(--primary-light);
  border-radius: 0 4px 4px 0;
}
.stat-card .stat-icon {
  width: 42px; height: 42px;
  border-radius: 10px;
  background: var(--primary-bg);
  color: var(--primary);
  display: flex; align-items: center; justify-content: center;
  font-size: 1.2rem;
}
.stat-card .stat-value { font-size: 1.75rem; font-weight: 700; line-height: 1.2; }
.stat-card .stat-label { color: var(--muted); font-size: .85rem; margin-top: .15rem; }

/* Filter */
.filter-bar {
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 1.1rem 1.25rem;
  box-shadow: var(--shadow);
  margin-bottom: 1.25rem;
}
.filter-bar .form-label { font-size: .8rem; color: var(--muted); margin-bottom: .3rem; font-weight: 600; }
.form-control, .form-select {
  border-radius: 8px;
  border-color: var(--border);
  font-size: .9rem;
}
.form-control:focus, .form-select:focus {
  border-color: var(--primary-light);
  box-shadow: 0 0 0 3px rgba(59,130,246,.15);
}

/* Table */
.table-pro {
  margin: 0;
  font-size: .9rem;
}
.table-pro thead th {
  background: var(--primary);
  color: #fff;
  font-weight: 600;
  border: none;
  padding: .75rem 1rem;
  white-space: nowrap;
}
.table-pro tbody td {
  padding: .7rem 1rem;
  vertical-align: middle;
  border-color: var(--border);
}
.table-pro tbody tr:hover { background: #f1f5f9; }
.table-pro a { color: var(--primary); text-decoration: none; font-weight: 500; }
.table-pro a:hover { text-decoration: underline; }

/* Buttons */
.btn { border-radius: 8px; font-weight: 500; font-size: .875rem; }
.btn-primary { background: var(--primary); border-color: var(--primary); }
.btn-primary:hover { background: #1e40af; border-color: #1e40af; }
.btn-success { background: var(--success); border-color: var(--success); }
.btn-outline-primary { color: var(--primary); border-color: var(--primary); }
.btn-outline-primary:hover { background: var(--primary); color: #fff; }
.btn-sm { padding: .3rem .6rem; font-size: .8rem; }

/* Badges */
.badge-role {
  font-size: .72rem;
  font-weight: 600;
  padding: .3em .65em;
  border-radius: 6px;
}
.badge-admin { background: #fef2f2; color: #dc2626; }
.badge-editor { background: #fffbeb; color: #d97706; }
.badge-viewer { background: #ecfdf5; color: #059669; }

/* Page header */
.page-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 1.5rem;
  flex-wrap: wrap;
  gap: .75rem;
}
.page-header h2 {
  font-size: 1.45rem;
  font-weight: 700;
  margin: 0;
  color: var(--text);
}

/* Detail cards */
.detail-card {
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  box-shadow: var(--shadow);
  padding: 1.25rem;
  height: 100%;
}
.detail-card h5 {
  font-size: 1rem;
  font-weight: 700;
  margin-bottom: 1rem;
  padding-bottom: .6rem;
  border-bottom: 2px solid var(--primary-bg);
  color: var(--primary);
}
.detail-card .table { font-size: .88rem; margin: 0; }
.detail-card .table th {
  background: transparent;
  color: var(--muted);
  font-weight: 600;
  width: 40%;
  border-color: var(--border);
  padding: .45rem 0;
}
.detail-card .table td {
  border-color: var(--border);
  padding: .45rem 0;
  color: var(--text);
}

/* Login */
.login-wrap {
  min-height: 100vh;
  display: flex;
  align-items: center;
  justify-content: center;
  background: linear-gradient(145deg, #1e3a8a 0%, #312e81 50%, #1e40af 100%);
}
.login-card {
  background: #fff;
  border-radius: 16px;
  padding: 2.5rem 2rem;
  width: 100%;
  max-width: 400px;
  box-shadow: var(--shadow-lg);
}
.login-card .logo-icon {
  width: 56px; height: 56px;
  background: var(--primary-bg);
  color: var(--primary);
  border-radius: 14px;
  display: flex; align-items: center; justify-content: center;
  font-size: 1.6rem;
  margin: 0 auto 1.25rem;
}
.login-accounts {
  background: #f8fafc;
  border-radius: 10px;
  padding: .9rem 1rem;
  font-size: .8rem;
  color: var(--muted);
  line-height: 1.7;
}

/* Alerts */
.alert { border-radius: 10px; border: none; font-size: .9rem; }

/* Empty state */
.empty-state {
  text-align: center;
  padding: 3rem 1rem;
  color: var(--muted);
}
.empty-state i { font-size: 2.5rem; opacity: .4; }

/* ── Animations ── */
@keyframes fadeInUp {
  from { opacity: 0; transform: translateY(16px); }
  to   { opacity: 1; transform: translateY(0); }
}
@keyframes fadeIn {
  from { opacity: 0; }
  to   { opacity: 1; }
}
@keyframes scaleIn {
  from { opacity: 0; transform: scale(.96); }
  to   { opacity: 1; transform: scale(1); }
}
@keyframes slideInRight {
  from { opacity: 0; transform: translateX(-12px); }
  to   { opacity: 1; transform: translateX(0); }
}

.anim-fade-up {
  animation: fadeInUp .45s ease-out both;
}
.anim-fade {
  animation: fadeIn .35s ease-out both;
}
.anim-scale {
  animation: scaleIn .4s ease-out both;
}

/* Stagger children */
.stagger > *:nth-child(1) { animation-delay: .05s; }
.stagger > *:nth-child(2) { animation-delay: .10s; }
.stagger > *:nth-child(3) { animation-delay: .15s; }
.stagger > *:nth-child(4) { animation-delay: .20s; }
.stagger > *:nth-child(5) { animation-delay: .25s; }
.stagger > *:nth-child(6) { animation-delay: .30s; }

.stat-card, .filter-bar, .card-pro, .detail-card, .page-header {
  animation: fadeInUp .45s ease-out both;
}
.stat-card:nth-child(1) { animation-delay: .05s; }
.stat-card:nth-child(2) { animation-delay: .10s; }
.stat-card:nth-child(3) { animation-delay: .15s; }
.stat-card:nth-child(4) { animation-delay: .20s; }

/* Smooth transitions */
.btn, .btn-nav, .nav-chip, .form-control, .form-select, .table-pro tbody tr {
  transition: all .2s ease;
}
.stat-card {
  transition: transform .2s ease, box-shadow .2s ease;
}
.stat-card:hover {
  transform: translateY(-3px);
  box-shadow: var(--shadow-lg);
}
.table-pro tbody tr {
  transition: background .15s ease;
}
.btn:active {
  transform: scale(.97);
}

/* Login animation */
.login-card {
  animation: scaleIn .5s ease-out both;
}
.login-wrap {
  animation: fadeIn .4s ease-out both;
}

/* Alert slide */
.alert {
  animation: slideInRight .35s ease-out both;
}

/* Navbar items */
.navbar-pro .btn-nav, .navbar-pro .nav-chip {
  transition: background .2s ease, transform .15s ease;
}
.navbar-pro .btn-nav:hover {
  transform: translateY(-1px);
}
</style>
</head>
<body>
{% if session.get('user_id') %}
<nav class="navbar navbar-dark navbar-pro navbar-expand-lg">
  <div class="container">
    <a class="navbar-brand d-flex align-items-center gap-2" href="{{ url_for('index') }}">
      <i class="bi bi-building"></i>
      <span>دليل المدارس الخاصة بالقاهرة</span>
    </a>
    <div class="d-flex align-items-center gap-2 flex-wrap">
      <a href="{{ url_for('export_excel', q=request.args.get('q',''), admin_id=request.args.get('admin_id',''), edu=request.args.get('edu','')) }}" class="btn btn-nav">
        <i class="bi bi-file-earmark-excel"></i> تصدير Excel
      </a>
      {% if session.role == 'admin' %}
      <a href="{{ url_for('users_list') }}" class="btn btn-nav">
      {% if session.role in ['admin','editor'] %}
<a href="/admin/reviews" class="btn btn-nav">⭐ مراجعة التقييمات</a>
{% endif %}
        <i class="bi bi-people"></i> المستخدمون
      </a>
      {% endif %}
      <div class="nav-chip">
        <i class="bi bi-person-circle"></i>
        {{ session.get('full_name') }}
        <span class="badge badge-role badge-{{ session.get('role') }}">
        </span>
      </div>
      {% if session.role in ['admin', 'editor'] %}
      <a href="/dashboard" class="btn btn-nav"><i class="bi bi-speedometer2"></i> لوحة القيادة</a>
      {% endif %}
<a href="{{ url_for('logout') }}" class="btn btn-nav">
        <i class="bi bi-box-arrow-left"></i> خروج
      </a>
    </div>
  </div>
 </nav>
{% endif %}

<div class="{% if session.get('user_id') %}container py-4{% endif %}">
  {% with messages = get_flashed_messages(with_categories=true) %}
    {% for cat, msg in messages %}
      <div class="alert alert-{{ cat }} alert-dismissible fade show d-flex align-items-center gap-2">
        <i class="bi bi-{% if cat=='success' %}check-circle{% elif cat=='danger' %}exclamation-triangle{% else %}info-circle{% endif %}"></i>
        {{ msg }}
        <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
      </div>
    {% endfor %}
  {% endwith %}
  {% block content %}{% endblock %}
</div>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
<script>
async function refreshStats(){
  try{
    const r = await fetch('/api/stats');
    const d = await r.json();
    if(d.error) return;
    const set = (id,val)=>{ const e=document.getElementById(id); if(e){ const nv=Number(val).toLocaleString('ar-EG'); if(e.textContent.trim()!==nv){ e.textContent=nv; e.style.transition='all .3s'; e.style.color='#16a34a'; setTimeout(()=>e.style.color='',400);} } };
    set('stat-schools', d.schools);
    set('stat-students', d.students);
    set('stat-classes', d.classes);
    set('stat-admins', d.admins);
  }catch(e){}
}
setInterval(refreshStats, 5000);
</script>
</body>
</html>
"""

# ───────────────── LOGIN ─────────────────
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        db = get_db()
        user = db.execute("SELECT * FROM users WHERE username=? AND is_active=1", (username,)).fetchone()
        if user and user["password_hash"] == hash_pw(password):
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session["full_name"] = user["full_name"]
            session["role"] = user["role"]
        session["administration_id"] = user["administration_id"] if "administration_id" in user.keys() else None
        flash(f"مرحباً {user['full_name']}", "success")
        return redirect(url_for("index"))
        flash("اسم المستخدم أو كلمة المرور غير صحيحة", "danger")
    return render_template_string(BASE + """
<div class="login-wrap">
  <div class="login-card">
    <div class="logo-icon"><i class="bi bi-building"></i></div>
    <h4 class="text-center fw-bold mb-1">دليل المدارس الخاصة بالقاهرة</h4><div style="text-align:center; font-size:14px; letter-spacing:3px; color:#FFE27A; font-weight:bold; margin-top:4px;">CAIRO PRIVATE SCHOOLS GUIDE</div>
    <p class="text-center text-muted mb-4" style="font-size:.9rem">نظام إدارة بيانات المدارس</p>
    <form method="post">
      <div class="mb-3">
        <label class="form-label fw-semibold">اسم المستخدم</label>
        <div class="input-group">
          <span class="input-group-text bg-white"><i class="bi bi-person"></i></span>
          <input type="text" name="username" class="form-control" required autofocus placeholder="username">
        </div>
      </div>
      <div class="mb-3">
        <label class="form-label fw-semibold">كلمة المرور</label>
        <div class="input-group">
          <span class="input-group-text bg-white"><i class="bi bi-lock"></i></span>
          <input type="password" name="password" class="form-control" required placeholder="••••••••">
        </div>
      </div>
      <button class="btn btn-primary w-100 py-2 mt-1">
        <i class="bi bi-box-arrow-in-left me-1"></i> دخول
      </button>
    </form>
    <div class="login-accounts mt-4">
    </div>
  </div>
</div>
""")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("index"))

@app.route("/enter-parent")
def enter_parent():
    session["user_id"] = "viewer"
    session["username"] = "ولي أمر"
    session["role"] = "viewer"
    return redirect(url_for("viewer_page"))

# ───────────────── DASHBOARD ─────────────────
@app.route("/")
def index():
    if "user_id" not in session:
           return """
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>دليل المدارس الخاصة بالقاهرة</title>
<style>
  *{box-sizing:border-box; margin:0; padding:0; font-family:'Segoe UI', Tahoma, Arial, sans-serif;}
  body{background:#F8F9FA; color:#0F2A44;}
  a{text-decoration:none;}
  .topbar{background:#0F2A44; color:#fff; padding:10px 0;}
  .topbar-inner{max-width:1100px; margin:auto; display:flex; justify-content:space-between; align-items:center; padding:0 20px;}
  .logo{font-weight:800; font-size:20px; display:flex; align-items:center; gap:10px;}
  .logo span{background:#F5B301; color:#0F2A44; width:38px; height:38px; border-radius:10px; display:flex; align-items:center; justify-content:center; font-size:20px;}
  .lang-btn{background:#fff; color:#0F2A44; border:none; padding:7px 14px; border-radius:20px; font-weight:700; cursor:pointer; font-size:14px;}
  .hero{background:linear-gradient(135deg,#0F6EB8,#0FA3A3); color:#fff; padding:40px 20px 55px; text-align:center;}
  .hero h1{font-size:38px; line-height:1.3; margin-bottom:8px;}
  .hero p{opacity:.9; font-size:17px; margin-bottom:22px;}
  .search-box{max-width:760px; margin:auto; background:#fff; border-radius:14px; padding:10px; display:flex; gap:8px; box-shadow:0 10px 30px rgba(0,0,0,.15);}
  .search-box input{flex:2; border:1px solid #ddd; border-radius:10px; padding:13px; font-size:15px; outline:none;}
  .search-box select{flex:1; border:1px solid #ddd; border-radius:10px; padding:13px; font-size:15px; outline:none; background:#fff;}
  .search-box button{background:#F5B301; color:#0F2A44; border:none; border-radius:10px; padding:13px 24px; font-weight:800; cursor:pointer; font-size:15px;}
  .no-login{margin-top:12px; font-size:13px; opacity:.85;}
  .container{max-width:1100px; margin:-20px auto 0; padding:0 20px 30px; position:relative; z-index:2;}
  .section-title{text-align:center; font-size:22px; margin:28px 0 16px;}
  .cards{display:grid; grid-template-columns:repeat(4,1fr); gap:18px;}
  .card{flex:1; background:#fff; border-radius:16px; padding:24px; border:1px solid #E9ECEF; box-shadow:0 4px 16px rgba(0,0,0,.05); display:flex; flex-direction:column; gap:10px;}
  .card.parent{border-top:5px solid #0FA3A3;}
  .card.admin{border-top:5px solid #0F6EB8;}
  .card.school{border-top:5px solid #F5B301;}
  .card.jobs{border-top:5px solid #0A7A52;}
  .card-icon{font-size:36px;}
  .card h2{font-size:22px;}
  .card p{color:#5A6B7C; font-size:15px; line-height:1.6;}
  .badge{display:inline-block; font-size:12px; font-weight:700; padding:5px 10px; border-radius:20px; width:fit-content;}
  .badge.green{background:#E6F7F0; color:#0A7A52;}
  .badge.blue{background:#E6F0FA; color:#0F6EB8;}
  .card-btn{margin-top:auto; text-align:center; padding:13px; border-radius:10px; font-weight:800; font-size:16px; display:block;}
  .btn-parent{background:#0FA3A3; color:#fff;}
  .btn-admin{background:#0F2A44; color:#fff;}
  .features{display:flex; gap:14px; margin-top:22px;}
  .feat{flex:1; background:#fff; border-radius:14px; padding:18px; text-align:center; border:1px solid #E9ECEF;}
  .feat div{font-size:26px; margin-bottom:8px;}
  .feat b{display:block; margin-bottom:4px;}
  .feat span{color:#5A6B7C; font-size:13px; line-height:1.5; display:block;}
  footer{margin-top:30px; background:#0F2A44; color:#fff; padding:22px 20px; text-align:center;}
  footer p{opacity:.8; font-size:13px; margin-top:8px;}
  footer a{color:#F5B301; margin:0 10px; font-size:14px;}
  @media(max-width:768px){ .hero h1{font-size:26px;} .search-box{flex-direction:column;} .cards, .features{flex-direction:column;} }
</style>
</head>
<body>

<div class="hero">
  <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;"><img src="/static/ministry.png" style="height:110px; width:auto; background:#fff; border-radius:10px; padding:4px;"><img src="/static/cairo.png" style="height:110px; width:auto; background:#fff; border-radius:10px; padding:4px;"></div>
  <h1>دليل المدارس الخاصة بالقاهرة</h1>
  <p>قارن، قيّم، واختار الأفضل لابنك</p>
 <form class="search-box" action="/search" method="GET">
    <input type="text" name="q" placeholder="🔍 اكتب اسم المدرسة...">
    <select name="edu"><option value="">كل الإدارات</option><option>مدينة نصر شرق</option><option>مدينة نصر غرب</option><option>المعادي</option><option>مصر الجديدة</option><option>الزيتون</option><option>حلوان</option><option>التجمع الخامس</option><option>النزهة</option></select>
    <button type="submit">بحث</button>
  </form>
  <div class="no-login">مش محتاج تسجيل عشان تتصفح المدارس</div>
<div style="text-align:center; margin-top:12px; color:#fff; font-size:15px; font-weight:800;">إعداد و تنفيذ إدارة التعليم الخاص بمديرية التربية و التعليم بالقاهرة</div>
</div>
<div class="container">
  <h2 class="section-title">اختر طريقة الدخول 👇</h2>
  <div class="cards">
    <div class="card parent"><div class="card-icon">👨‍👩‍👧</div><h2>دخول ولي الأمر</h2><p>تصفح المدارس، شوف التقييمات والآراء الحقيقية، وقارن بين مدرستين قبل ما تختار.</p><span class="badge green">● بدون باسورد - دخول فوري</span><a href="/enter-parent" class="card-btn btn-parent">دخول كولي أمر →</a></div>
    <div class="card admin"><div class="card-icon">🔐</div><h2>دخول الإدارة</h2><p>للمسؤولين فقط - إدارة بيانات المدرسة، والرد على التقييمات ومراجعة التعليقات.</p><span class="badge blue">● بالاسم والباسورد</span><a href="/login" class="card-btn btn-admin">دخول كإدارة →</a></div>
  <div class="card school"><div class="card-icon">🏫</div><h2>دخول أصحاب المدارس / مدير المدرسة</h2><p>فعّل حساب مدرستك وادخل لوحة التحكم، حدّث بيانات المدرسة وتابع التقييمات.</p><span class="badge orange">● بتليفون المدير والممثل القانوني</span><a href="/school-claim" style="display:block; background:#f59e0b; color:white; padding:12px; border-radius:10px; text-align:center; text-decoration:none; font-weight:bold; margin-top:12px;">تفعيل حساب المدرسة ←</a><a href="/school-login" style="display:block; background:#1e3a5f; color:white; padding:12px; border-radius:10px; text-align:center; text-decoration:none; font-weight:bold; margin-top:8px;">دخول كمدير مدرسة ←</a></div>
<div class="card jobs" >
<h3>💼 الباحثين عن عمل</h3>
<p>تصفح الوظائف المتاحة في المدارس وقدم عليها مباشرة</p>
<a href="/jobs" style="display:block; background:#1e3a5f; color:white; padding:12px; border-radius:10px; text-align:center; text-decoration:none; font-weight:bold; margin-top:8px;">تصفح الوظائف المتاحة ←</a>
</div>
</div>
  <div class="features"><div class="feat"><div>⚖️</div><b>مقارنة المصروفات</b><span>قارن مصروفات مدرستين جنب بعض</span></div><div class="feat"><div>📍</div><b>أقرب مدرسة ليك</b><span>دور حسب الإدارة اللي انت فيها</span></div><div class="feat"><div>⭐</div><b>تقييم أولياء الأمور</b><span>آراء حقيقية من ناس جربت المدرسة</span></div></div>
</div>
<footer><div><a href="/about">عن الموقع</a><a href="/contact">تواصل معنا</a><a href="/privacy">سياسة الخصوصية</a></div><p>🔒 بيانات ولي الأمر سرية ولا يتم مشاركتها مع المدرسة أو أي جهة أخرى</p><p>© 2026 دليل المدارس الخاصة بالقاهرة</p></footer>
</body>
</html>
    """
    db = get_db()
    q = request.args.get("q", "").strip()
    admin_id = request.args.get("admin_id", "")
    edu = request.args.get("edu", "")
    _is_ed = session.get("role") == "editor"
    _adm = session.get("administration_id")
    if _is_ed and _adm:
        admin_id = str(_adm)
        edu = ""

    sql = """
    SELECT s.*, a.name as admin_name,
           (SELECT COUNT(*) FROM school_stages st WHERE st.school_id=s.id) as stages_count,
           (SELECT COALESCE(SUM(students_count),0) FROM school_stages st WHERE st.school_id=s.id) as total_students
    FROM schools s
    JOIN administrations a ON a.id = s.admin_id
    WHERE 1=1
    """
    params = []
    if q:
        sql += " AND (s.name LIKE ? OR s.code LIKE ? OR s.principal_name LIKE ? OR s.school_phone LIKE ? OR s.principal_phone LIKE ? OR s.legal_rep_phone LIKE ?)"
        params += [f"%{q}%"] * 6
    if admin_id:
        sql += " AND s.admin_id = ?"
        params.append(admin_id)
    if edu:
        sql += " AND a.name = ?"
        params.append(edu)
    sql += " ORDER BY a.name, s.name LIMIT 300"

    schools = db.execute(sql, params).fetchall()
    admins = db.execute("SELECT id, name FROM administrations ORDER BY name").fetchall()
    edus = db.execute("SELECT DISTINCT education_type FROM schools WHERE education_type IS NOT NULL ORDER BY 1").fetchall()

    stats = {
        "schools": db.execute("SELECT COUNT(*) FROM schools").fetchone()[0],
        "stages": db.execute("SELECT COUNT(*) FROM school_stages").fetchone()[0],
        "students": db.execute("SELECT COALESCE(SUM(students_count),0) FROM school_stages").fetchone()[0],
        "admins": db.execute("SELECT COUNT(*) FROM administrations").fetchone()[0],
    }

    return render_template_string(BASE + """
<div class="page-header">
  <h2><i class="bi bi-speedometer2 me-2" style="color:var(--primary-light)"></i>لوحة التحكم</h2>
  <div class="d-flex gap-2">
    {% if session.role in ['admin','editor'] %}
    <a href="{{ url_for('school_add') }}" class="btn btn-success">
      <i class="bi bi-plus-lg"></i> إضافة مدرسة
    </a>
    {% endif %}
    <a href="{{ url_for('export_excel', q=request.args.get('q',''), admin_id=request.args.get('admin_id',''), edu=request.args.get('edu','')) }}" class="btn btn-outline-primary">
      <i class="bi bi-file-earmark-excel"></i> تصدير Excel
    </a>
  </div>
</div>

<div class="row g-3 mb-4">
  <div class="col-6 col-md-3">
    <div class="stat-card">
      <div class="d-flex justify-content-between align-items-start">
        <div>
          <div class="stat-value">{{ "{:,}".format(stats.schools) }}</div>
          <div class="stat-label">مدرسة</div>
        </div>
        <div class="stat-icon"><i class="bi bi-building"></i></div>
      </div>
    </div>
  </div>
  <div class="col-6 col-md-3">
    <div class="stat-card">
      <div class="d-flex justify-content-between align-items-start">
        <div>
          <div class="stat-value">{{ "{:,}".format(stats.stages) }}</div>
          <div class="stat-label">سجل مرحلة</div>
        </div>
        <div class="stat-icon"><i class="bi bi-layers"></i></div>
      </div>
    </div>
  </div>
  <div class="col-6 col-md-3">
    <div class="stat-card">
      <div class="d-flex justify-content-between align-items-start">
        <div>
          <div class="stat-value">{{ "{:,}".format(stats.students) }}</div>
          <div class="stat-label">طالب</div>
        </div>
        <div class="stat-icon"><i class="bi bi-people"></i></div>
      </div>
    </div>
  </div>
  <div class="col-6 col-md-3">
    <div class="stat-card">
      <div class="d-flex justify-content-between align-items-start">
        <div>
          <div class="stat-value">{{ stats.admins }}</div>
          <div class="stat-label">إدارة تعليمية</div>
        </div>
        <div class="stat-icon"><i class="bi bi-geo-alt"></i></div>
      </div>
    </div>
  </div>
</div>

<div class="filter-bar">
  <form method="get" class="row g-2 align-items-end">
    <div class="col-md-4">
      <label class="form-label">بحث</label>
      <div class="input-group">
        <span class="input-group-text bg-white"><i class="bi bi-search"></i></span>
        <input type="text" name="q" value="{{ request.args.get('q','') }}" class="form-control"
               placeholder="اسم مدرسة، كود، أو مدير...">
      </div>
    </div>
    <div class="col-md-3">
      <label class="form-label">الإدارة</label>
      <select name="admin_id" class="form-select">
        <option value="">كل الإدارات</option>
        {% for a in admins %}
        <option value="{{ a.id }}" {% if request.args.get('admin_id')==a.id|string %}selected{% endif %}>{{ a.name }}</option>
        {% endfor %}
      </select>
    </div>
    <div class="col-md-3">
      <label class="form-label">نوع التعليم</label>
      <select name="edu" class="form-select">
        <option value="">الكل</option>
        {% for e in edus %}
        <option value="{{ e.education_type }}" {% if request.args.get('edu')==e.education_type %}selected{% endif %}>{{ e.education_type }}</option>
        {% endfor %}
      </select>
    </div>
    <div class="col-md-2">
      <button class="btn btn-primary w-100"><i class="bi bi-funnel"></i> تصفية</button>
    </div>
  </form>
</div>

<div class="card-pro">
  <div class="table-responsive">
    <table class="table table-pro table-hover mb-0">
      <thead>
        <tr>
          <th style="width:50px">#</th>
          <th>الإدارة</th>
          <th>اسم المدرسة</th>
          <th>الكود</th>
          <th>نوع التعليم</th>
          <th class="text-center">المراحل</th>
          <th class="text-center">الطلاب</th>
          <th style="width:160px"></th>
        </tr>
      </thead>
      <tbody>
        {% for s in schools %}
        <tr>
          <td class="text-muted">{{ s.id }}</td>
          <td>{{ s.admin_name }}</td>
          <td><a href="{{ url_for('school_view', id=s.id) }}">{{ s.name }}</a></td>
          <td><code class="text-muted">{{ s.code or '—' }}</code></td>
          <td>{{ s.education_type or '—' }}</td>
          <td class="text-center"><span class="badge bg-light text-dark">{{ s.stages_count }}</span></td>
          <td class="text-center fw-semibold">{{ "{:,}".format(s.total_students or 0) }}</td>
          <td class="text-nowrap">
            <a href="{{ url_for('school_view', id=s.id) }}" class="btn btn-sm btn-outline-primary" title="عرض">
              <i class="bi bi-eye"></i>
            </a>
            {% if session.role in ['admin','editor'] %}
            <a href="{{ url_for('school_edit', id=s.id) }}" class="btn btn-sm btn-outline-secondary" title="تعديل">
              <i class="bi bi-pencil"></i>
            </a>
            {% endif %}
            {% if session.role == 'admin' %}
            <a href="{{ url_for('school_delete', id=s.id) }}" class="btn btn-sm btn-outline-danger" title="حذف"
               onclick="return confirm('هل أنت متأكد من حذف هذه المدرسة؟')">
              <i class="bi bi-trash"></i>
            </a>
            {% endif %}
          </td>
        </tr>
        {% else %}
        <tr>
          <td colspan="8">
            <div class="empty-state">
              <i class="bi bi-inbox"></i>
              <p class="mt-2 mb-0">لا توجد نتائج مطابقة</p>
            </div>
          </td>
        </tr>
        {% endfor %}
      </tbody>
    </table>
  </div>
</div>
""", schools=schools, admins=admins, edus=edus, stats=stats, request=request)

# ───────────────── VIEW ─────────────────
@app.route("/school/<int:id>")
@login_required
def school_view(id):
    db = get_db()
    s = db.execute("""
        SELECT s.*, a.name as admin_name FROM schools s
        JOIN administrations a ON a.id=s.admin_id WHERE s.id=?
    """, (id,)).fetchone()
    if not s:
        flash("المدرسة غير موجودة", "danger")
        return redirect(url_for("index"))
    stages = db.execute("SELECT * FROM school_stages WHERE school_id=? ORDER BY stage_name", (id,)).fetchall()
    extra_fields = get_extra_fields(id)
    ensure_reviews_table()
    reviews = db.execute("SELECT * FROM school_reviews WHERE school_id=? AND status='approved' ORDER BY created_at DESC LIMIT 20", (id,)).fetchall()
    avg_row = db.execute("SELECT COUNT(*) as cnt, AVG((rating_teaching+rating_admin+rating_clean+rating_activities+rating_value)/5.0) as avg_score FROM school_reviews WHERE school_id=? AND status='approved'", (id,)).fetchone()
    avg_score = round(avg_row['avg_score'],1) if avg_row and avg_row['avg_score'] else 0
    cnt_reviews = avg_row['cnt'] if avg_row else 0

    # --- REVIEWS for school_view ---
    try:
        reviews_list = db.execute("SELECT * FROM school_reviews WHERE school_id=? AND status='approved' ORDER BY id DESC", (id,)).fetchall()
    except Exception:
        reviews_list = []
    try:
        _vals = []
        for _r in reviews_list:
            try:
                _v = _r["rating_teaching"]
            except Exception:
                _v = None
            if _v is not None:
                _vals.append(float(_v))
        rev_avg = round(sum(_vals)/len(_vals), 1) if _vals else 0
    except Exception:
        rev_avg = 0
    rev_cnt = len(reviews_list)
    return render_template_string(BASE + """
<div class="page-header">
  <div>
    <a href="{{ url_for('index') }}" class="text-muted text-decoration-none small">
      <i class="bi bi-arrow-right"></i> العودة للقائمة
    </a>
    <h2 class="mt-1">{{ s.name }}</h2>
  </div>
  <div class="d-flex gap-2">
    {% if session.role in ['admin','editor'] %}
    <a href="{{ url_for('school_edit', id=s.id) }}" class="btn btn-primary">
      <i class="bi bi-pencil"></i> تعديل
    </a>
    <a href="{{ url_for('stage_add', school_id=s.id) }}" class="btn btn-success">
      <i class="bi bi-plus-lg"></i> إضافة مرحلة
    </a>
    {% endif %}
  </div>
</div>

<div class="row g-3 mb-3">
  <div class="col-md-6">
    <div class="detail-card">
      <h5><i class="bi bi-info-circle me-1"></i> بيانات أساسية</h5>
      <table class="table table-borderless">
        <tr><th>الإدارة</th><td>{{ s.admin_name }}</td></tr>
        <tr><th>الرقم التعريفي</th><td><code>{{ s.code or '—' }}</code></td></tr>
        <tr><th>نوع التعليم</th><td>{{ s.education_type or '—' }}</td></tr>
        <tr><th>جنس الطلاب</th><td>{{ s.gender or '—' }}</td></tr>
        <tr><th>التبعية</th><td>{{ s.affiliation or '—' }}</td></tr>
        <tr><th>العمل يوم الأحد</th><td>{{ s.works_sunday or '—' }}</td></tr>
        <tr><th>عنوان المدرسة</th><td dir="ltr" class="text-start">{{ s.address or '-' }}</td></tr>
                    <tr><th>هاتف المدرسة</th><td dir="ltr" class="text-start">{{ s.school_phone or '—' }}</td></tr>
      </table>
    </div>
  </div>
  <div class="col-md-6">
    <div class="detail-card">
      <h5><i class="bi bi-person-badge me-1"></i> الإدارة والملكية</h5>
      <table class="table table-borderless">
        <tr><th>مدير المدرسة</th><td>{{ s.principal_name or '—' }}</td></tr>
        <tr><th>هاتف المدير</th><td dir="ltr" class="text-start">{{ s.principal_phone or '—' }}</td></tr>
        <tr><th>الشركة المالكة</th><td>{{ s.owner_company or '—' }}</td></tr>
        <tr><th>الممثل القانوني</th><td>{{ s.legal_rep_name or '—' }}</td></tr>
        <tr><th>هاتف الممثل</th><td dir="ltr" class="text-start">{{ s.legal_rep_phone or '—' }}</td></tr>
        <tr><th>اللائحة الداخلية</th><td>{{ s.internal_bylaw or '—' }}</td></tr>
<tr><th>تجديد الترخيص</th><td>{{ (s.license_renewal|string)[:10] if s.license_renewal else '-' }}</td></tr>
                    <tr><th>رسوم التعليم</th><td dir="ltr" class="text-start">{{ s.education_fees or '-' }}</td></tr>
                    <tr><th>رسوم النشاط المميز</th><td dir="ltr" class="text-start">{{ s.special_activity_fees or '-' }}</td></tr>
                    <tr><th>رسوم السيارة</th><td dir="ltr" class="text-start">{{ s.transport_fees or '-' }}</td></tr>
      </table>
    </div>
  </div>
</div>
{% if extra_fields %}
<div class="card-pro p-3 mb-3"><h5>بيانات إضافية</h5><table class="table table-borderless mb-0">{% for f in extra_fields %}<tr><th style="width:35%">{{ f.field_name }}</th><td>{{ f.field_value or '—' }}</td></tr>{% endfor %}</table></div>
{% endif %}
<div class="card-pro p-3">
  <div class="d-flex justify-content-between align-items-center mb-3">
    <h5 class="mb-0 fw-bold" style="color:var(--primary)">
      <i class="bi bi-layers me-1"></i> المراحل الدراسية
    </h5>
    {% if session.role in ['admin','editor'] %}
    <a href="{{ url_for('stage_add', school_id=s.id) }}" class="btn btn-sm btn-success">
      <i class="bi bi-plus-lg"></i> إضافة
    </a>
    {% endif %}
  </div>
  <div class="table-responsive">
    <table class="table table-pro table-bordered mb-0">
      <thead>
        <tr>
          <th>المرحلة</th>
          <th>كود</th>
          <th class="text-center">فصول مرخصة</th>
          <th class="text-center">فصول مشغلة</th>
          <th class="text-center">عدد الطلاب</th>
          {% if session.role in ['admin','editor'] %}<th style="width:120px"></th>{% endif %}
        </tr>
      </thead>
      <tbody>

{% for st in stages %}
        <tr>
          <td class="fw-semibold">{{ st.stage_name or '—' }}</td>
          <td>{{ st.stage_code or '—' }}</td>
          <td class="text-center">{{ st.licensed_classes if st.licensed_classes is not none else '—' }}</td>
          <td class="text-center">{{ st.active_classes if st.active_classes is not none else '—' }}</td>
          <td class="text-center fw-semibold">{{ st.students_count if st.students_count is not none else '—' }}</td>
          {% if session.role in ['admin','editor'] %}
          <td class="text-nowrap">
            <a href="{{ url_for('stage_edit', id=st.id) }}" class="btn btn-sm btn-outline-secondary"><i class="bi bi-pencil"></i></a>
            {% if session.role == 'admin' %}
            <a href="{{ url_for('stage_delete', id=st.id) }}" class="btn btn-sm btn-outline-danger"
               onclick="return confirm('حذف هذه المرحلة؟')"><i class="bi bi-trash"></i></a>
            {% endif %}
          </td>
          {% endif %}
        </tr>
        {% else %}
        <tr><td colspan="6"><div class="empty-state py-4"><i class="bi bi-inbox"></i><p class="mt-2 mb-0">لا توجد مراحل مسجّلة</p></div></td></tr>
        {% endfor %}
</tbody>
</table>
</div>
</div>
<div class="card p-4 mb-3">
  <h5>⭐ تقييم أولياء الأمور: {{ rev_avg }} / 5 ({{ rev_cnt }} رأي)</h5>
  <p style="color:#64748b;font-size:13px">هذا التقييم يعبر عن رأي أولياء الأمور وليس تقييما رسميا من الإدارة التعليمية</small></p>
<p><small></p>
  {% for rv in reviews %}
  <div style="border-top:1px solid #eee;padding:10px 0">
    <b>{{ rv['parent_name'] }}</b> <small> - {{ rv['stage'] or '' }}</small><br>{{ rv['comment'] or '' }}
  </div>
  {% else %}
  <p>لا توجد تقييمات بعد. كن أول من يقيّم هذه المدرسة.</p>
  {% endfor %}
  <hr>
  <h6>أضف تقييمك</h6>
  <form method="post" action="/school/{{ s.id }}/review">
    <input class="form-control mb-2" name="parent_name" placeholder="اسم ولي الأمر" required>
    <input class="form-control mb-2" name="stage" placeholder="المرحلة (مثال: ابتدائية)">
    <select class="form-control mb-2" name="rating_teaching" required>
      <option value="">التدريس...</option>
      <option value="5">5 - ممتاز</option>
      <option value="4">4 - جيد جدا</option>
      <option value="3">3 - جيد</option>
      <option value="2">2 - ضعيف</option>
      <option value="1">1 - سيئ</option>
    </select>
    <textarea class="form-control mb-2" name="comment" placeholder="اكتب رأيك..."></textarea>
    <button class="btn btn-primary">إرسال التقييم</button>
  </form>
  <small class="text-muted">سيظهر تقييمك بعد موافقة الإدارة.</small>
</div>
""", s=s, stages=stages)

# ───────────────── STAGE MANAGEMENT ─────────────────
STAGE_OPTIONS = ["رياض أطفال", "الابتدائية", "الإعدادية", "الثانوية"]

@app.route("/school/<int:school_id>/stage/add", methods=["GET", "POST"])
@login_required
@role_required("admin", "editor")
def stage_add(school_id):
    db = get_db()
    school = db.execute("SELECT id, name FROM schools WHERE id=?", (school_id,)).fetchone()
    if not school:
        flash("المدرسة غير موجودة", "danger")
        return redirect(url_for("index"))
    if request.method == "POST":
        stage_name = request.form.get("stage_name") or None
        stage_code = request.form.get("stage_code") or None
        lic = request.form.get("licensed_classes")
        act = request.form.get("active_classes")
        stu = request.form.get("students_count")
        lic = int(lic) if lic and str(lic).isdigit() else None
        act = int(act) if act and str(act).isdigit() else None
        stu = int(stu) if stu and str(stu).isdigit() else None
        db.execute("""INSERT INTO school_stages
                    (school_id, stage_name, stage_code, licensed_classes, active_classes, students_count)
                    VALUES (?, ?, ?, ?, ?, ?) """, (school_id, stage_name, stage_code, lic, act, stu))
        db.commit()
        flash("تمت إضافة المرحلة", "success")
        return redirect(url_for("school_view", id=school_id))
    return render_template_string(BASE + """
<div class="page-header">
  <h2><i class="bi bi-plus-circle me-2"></i>إضافة مرحلة -{{ school.name }}</h2>
</div>
<div class="card-pro p-4" style="max-width:640px">
<form method="post">
  <div class="mb-3">
    <label class="form-label fw-semibold">المرحلة</label>
    <select name="stage_name" class="form-select">
      <option value="">-- اختر --</option>
      {% for o in options %}<option value="{{ o }}">{{ o }}</option>{% endfor %}
    </select>
  </div>
  <div class="mb-3">
    <label class="form-label fw-semibold">كود المرحلة</label>
    <input type="text" name="stage_code" class="form-control">
  </div>
  <div class="row g-3 mb-3">
    <div class="col-md-4">
      <label class="form-label fw-semibold">فصول مرخصة</label>
      <input type="number" name="licensed_classes" class="form-control" min="0">
    </div>
    <div class="col-md-4">
      <label class="form-label fw-semibold">فصول مشغلة</label>
      <input type="number" name="active_classes" class="form-control" min="0">
    </div>
    <div class="col-md-4">
      <label class="form-label fw-semibold">عدد الطلاب</label>
      <input type="number" name="students_count" class="form-control" min="0">
    </div>
  </div>
  <div class="d-flex gap-2">
    <button class="btn btn-success"><i class="bi bi-check-lg"></i> حفظ</button>
    <a href="{{ url_for('school_view', id=school.id) }}" class="btn btn-outline-secondary">إلغاء</a>
  </div>
</form>
</div>
""", school=school, options=STAGE_OPTIONS)

@app.route("/stage/<int:id>/edit", methods=["GET", "POST"])
@login_required
@role_required("admin", "editor")
def stage_edit(id):
    db = get_db()
    st = db.execute("SELECT * FROM school_stages WHERE id=?", (id,)).fetchone()
    if not st:
        flash("المرحلة غير موجودة", "danger")
        return redirect(url_for("index"))
    school = db.execute("SELECT id, name FROM schools WHERE id=?", (st["school_id"],)).fetchone()
    if request.method == "POST":
        stage_name = request.form.get("stage_name") or None
        stage_code = request.form.get("stage_code") or None
        lic = request.form.get("licensed_classes")
        act = request.form.get("active_classes")
        stu = request.form.get("students_count")
        lic = int(lic) if lic and str(lic).isdigit() else None
        act = int(act) if act and str(act).isdigit() else None
        stu = int(stu) if stu and str(stu).isdigit() else None
        db.execute("""UPDATE school_stages SET
            stage_name=?, stage_code=?, licensed_classes=?, active_classes=?, students_count=?
            WHERE id=?""", (stage_name, stage_code, lic, act, stu, id))
        db.commit()
        flash("تم تحديث المرحلة", "success")
        return redirect(url_for("school_view", id=st["school_id"]))
    return render_template_string(BASE + """
<div class="page-header">
  <h2><i class="bi bi-pencil me-2"></i>تعديل مرحلة — {{ school.name }}</h2>
</div>
<div class="card-pro p-4" style="max-width:640px">
<form method="post">
  <div class="mb-3">
    <label class="form-label fw-semibold">المرحلة</label>
    <select name="stage_name" class="form-select">
      <option value="">-- اختر --</option>
      {% for o in options %}
      <option value="{{ o }}" {% if st.stage_name==o %}selected{% endif %}>{{ o }}</option>
      {% endfor %}
    </select>
  </div>
  <div class="mb-3">
    <label class="form-label fw-semibold">كود المرحلة</label>
    <input type="text" name="stage_code" class="form-control" value="{{ st.stage_code or '' }}">
  </div>
  <div class="row g-3 mb-3">
    <div class="col-md-4">
      <label class="form-label fw-semibold">فصول مرخصة</label>
      <input type="number" name="licensed_classes" class="form-control" min="0"
             value="{{ st.licensed_classes if st.licensed_classes is not none else '' }}">
    </div>
    <div class="col-md-4">
      <label class="form-label fw-semibold">فصول مشغلة</label>
      <input type="number" name="active_classes" class="form-control" min="0"
             value="{{ st.active_classes if st.active_classes is not none else '' }}">
    </div>
    <div class="col-md-4">
      <label class="form-label fw-semibold">عدد الطلاب</label>
      <input type="number" name="students_count" class="form-control" min="0"
             value="{{ st.students_count if st.students_count is not none else '' }}">
    </div>
  </div>
  <div class="d-flex gap-2">
    <button class="btn btn-primary"><i class="bi bi-check-lg"></i> حفظ التعديلات</button>
    <a href="{{ url_for('school_view', id=school.id) }}" class="btn btn-outline-secondary">إلغاء</a>
  </div>
</form>
</div>
""", st=st, school=school, options=STAGE_OPTIONS)

@app.route("/stage/<int:id>/delete")
@login_required
@role_required("admin")
def stage_delete(id):
    db = get_db()
    st = db.execute("SELECT school_id FROM school_stages WHERE id=?", (id,)).fetchone()
    if not st:
        flash("المرحلة غير موجودة", "danger")
        return redirect(url_for("index"))
    school_id = st["school_id"]
    db.execute("DELETE FROM school_stages WHERE id=?", (id,))
    db.commit()
    flash("تم حذف المرحلة", "success")
    return redirect(url_for("school_view", id=school_id))

# ───────────────── EXCEL EXPORT ─────────────────
@app.route("/export")
@login_required
def export_excel():
    db = get_db()
    q = request.args.get("q", "").strip()
    admin_id = request.args.get("admin_id", "")
    edu = request.args.get("edu", "")
    where = "WHERE 1=1"
    params = []
    if q:
        where += " AND (s.name LIKE ? OR s.code LIKE ? OR s.principal_name LIKE ? OR s.school_phone LIKE ? OR s.principal_phone LIKE ? OR s.legal_rep_phone LIKE ?)"
        params += [f"%{q}%"] * 6
    if admin_id:
        where += " AND s.admin_id = ?"
        params.append(admin_id)
    if edu:
        where += " AND s.education_type = ?"
        params.append(edu)
    rows = db.execute(f"""
        SELECT a.name as admin_name, s.name as school_name, s.code, s.education_type,
               s.gender, s.affiliation, s.works_sunday,
               st.stage_name, st.stage_code, st.licensed_classes, st.active_classes, st.students_count,
               s.address, s.school_phone, s.principal_name, s.principal_phone, s.education_fees, s.special_activity_fees, s.transport_fees,
               s.owner_company, s.legal_rep_name, s.legal_rep_phone,
               s.internal_bylaw, s.license_renewal
        FROM schools s
        JOIN administrations a ON a.id = s.admin_id
        LEFT JOIN school_stages st ON st.school_id = s.id
        {where}
        ORDER BY a.name, s.name, st.stage_name
    """, params).fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = "دليل المدارس"
    ws.sheet_view.rightToLeft = True

    headers = [
        "اسم الإدارة", "اسم المدرسة", "الرقم التعريفي", "نوعية التعليم", "جنس الطلاب",
        "تبعية المدرسة", "العمل يوم الأحد", "المرحلة", "كود المرحلة",
        "عدد الفصول المرخصة", "عدد الفصول المشغلة", "عدد الطلاب",
        "رقم تليفون المدرسة", "اسم مدير المدرسة", "رقم تليفون المدير",
        "اسم الشركة المالكة", "اسم الممثل القانوني", "رقم تليفون الممثل",
        "اللائحة الداخلية", "الموقف من تجديد الترخيص"
    ]
    header_fill = PatternFill("solid", fgColor="1E3A8A")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin = Border(
        left=Side(style='thin', color='CBD5E1'), right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'), bottom=Side(style='thin', color='CBD5E1')
    )

    for col, h in enumerate(headers, 1):
        cell = ws.cell(1, col, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin
    ws.row_dimensions[1].height = 28

    for r_idx, row in enumerate(rows, 2):
        vals = [
            row["admin_name"], row["school_name"], row["code"], row["education_type"],
            row["gender"], row["affiliation"], row["works_sunday"],
            row["stage_name"], row["stage_code"], row["licensed_classes"],
            row["active_classes"], row["students_count"],
            row["address"], row["school_phone"], row["principal_name"], row["principal_phone"], row["education_fees"], row["special_activity_fees"], row["transport_fees"],
            row["owner_company"], row["legal_rep_name"], row["legal_rep_phone"],
            row["internal_bylaw"], row["license_renewal"]
        ]
        for c_idx, v in enumerate(vals, 1):
            cell = ws.cell(r_idx, c_idx, v if v is not None else "")
            cell.border = thin
            cell.alignment = Alignment(horizontal="right", vertical="center")

    widths = [18, 28, 14, 16, 12, 14, 14, 14, 12, 12, 12, 12, 16, 22, 16, 24, 20, 16, 14, 22]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"school_directory_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ───────────────── SCHOOL ADD / EDIT / DELETE ─────────────────
FORM_FIELDS = [
    ("name", "اسم المدرسة", True),
    ("code", "الرقم التعريفي", False),
    ("education_type", "نوع التعليم", False),
    ("gender", "جنس الطلاب", False),
    ("affiliation", "تبعية المدرسة", False),
    ("works_sunday", "العمل يوم الأحد", False),
    ("address", "عنوان المدرسة", False),
    ("school_phone", "هاتف المدرسة", False),
    ("principal_name", "اسم المدير", False),
    ("principal_phone", "هاتف المدير", False),
    ("owner_company", "الشركة المالكة", False),
    ("legal_rep_name", "الممثل القانوني", False),
    ("legal_rep_phone", "هاتف الممثل", False),
    ("internal_bylaw", "اللائحة الداخلية", False),
    ("license_renewal", "تجديد الترخيص", False),
    ("education_fees", "رسوم التعليم", False),
    ("special_activity_fees", "رسوم النشاط المميز", False),
    ("transport_fees", "رسوم السيارة", False),
]

@app.route("/school/add", methods=["GET", "POST"])
@login_required
@role_required("admin", "editor")
def school_add():
    db = get_db()
    admins = db.execute("SELECT id, name FROM administrations ORDER BY name").fetchall()
    if request.method == "POST":
        admin_id = request.form.get("admin_id")
        if not admin_id:
            flash("يجب اختيار الإدارة", "danger")
        else:
            fields = [request.form.get(f[0]) or None for f in FORM_FIELDS]
            c = db.execute("""
                INSERT INTO schools (admin_id, name, code, education_type, gender, affiliation, works_sunday, address, school_phone, principal_name, principal_phone, owner_company, legal_rep_name, legal_rep_phone, internal_bylaw, license_renewal, education_fees, special_activity_fees, transport_fees)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, [admin_id] + fields)
            db.commit()
            save_extra_fields(c.lastrowid)
            flash("تمت إضافة المدرسة بنجاح", "success")
            return redirect(url_for("school_view", id=c.lastrowid))
    return render_template_string(BASE + """
<div class="page-header"><h2><i class="bi bi-plus-circle me-2"></i>إضافة مدرسة جديدة</h2></div>
<div class="card-pro p-4" style="max-width:720px">
<form method="post">
  <div class="mb-3">
    <label class="form-label fw-semibold">الإدارة *</label>
    <select name="admin_id" class="form-select" required>
      <option value="">-- اختر الإدارة --</option>
      {% for a in admins %}<option value="{{ a.id }}">{{ a.name }}</option>{% endfor %}
    </select>
  </div>
  {% for key, label, req in fields %}
  <div class="mb-3">
    <label class="form-label fw-semibold">{{ label }}{% if req %} *{% endif %}</label>
    <input type="text" name="{{ key }}" class="form-control" {% if req %}required{% endif %}>
  </div>
  {% endfor %}
  """ + EXTRA_FORM_HTML + """
  <div class="d-flex gap-2 mt-2">
    <button class="btn btn-success"><i class="bi bi-check-lg"></i> حفظ</button>
    <a href="{{ url_for('index') }}" class="btn btn-outline-secondary">إلغاء</a>
  </div>
</form>
</div>
""", admins=admins, fields=FORM_FIELDS)

@app.route("/school/<int:id>/edit", methods=["GET", "POST"])
@login_required
@role_required("admin", "editor")
def school_edit(id):
    db = get_db()
    s = db.execute("SELECT * FROM schools WHERE id=?", (id,)).fetchone()
    if not s:
        flash("المدرسة غير موجودة", "danger")
        return redirect(url_for("index"))
    admins = db.execute("SELECT id, name FROM administrations ORDER BY name").fetchall()
    if request.method == "POST":
        admin_id = request.form.get("admin_id")
        fields = [request.form.get(f[0]) or None for f in FORM_FIELDS]
        db.execute("""
            UPDATE schools SET admin_id=?, name=?, code=?, education_type=?, gender=?, affiliation=?, works_sunday=?, address=?, school_phone=?, principal_name=?, principal_phone=?, owner_company=?, legal_rep_name=?, legal_rep_phone=?, internal_bylaw=?, license_renewal=?, education_fees=?, special_activity_fees=?, transport_fees=? WHERE id=?
        """, [admin_id] + fields + [id])
        db.commit()
        save_extra_fields(id)
        flash("تم تحديث البيانات", "success")
        return redirect(url_for("school_view", id=id))
    return render_template_string(BASE + """extra_fields=[]
<div class="page-header"><h2><i class="bi bi-pencil me-2"></i>تعديل: {{ s.name }}</h2></div>
<div class="card-pro p-4" style="max-width:720px">
<form method="post">
  <div class="mb-3">
    <label class="form-label fw-semibold">الإدارة *</label>
    <select name="admin_id" class="form-select" required>
      {% for a in admins %}
      <option value="{{ a.id }}" {% if a.id==s.admin_id %}selected{% endif %}>{{ a.name }}</option>
      {% endfor %}
    </select>
  </div>
  {% for key, label, req in fields %}
  <div class="mb-3">
    <label class="form-label fw-semibold">{{ label }}{% if req %} *{% endif %}</label>
    <input type="text" name="{{ key }}" class="form-control" value="{{ s[key] or '' }}" {% if req %}required{% endif %}>
  </div>
  {% endfor %}
  """ + EXTRA_FORM_HTML + """
  <div class="d-flex gap-2 mt-2">
    <button class="btn btn-primary"><i class="bi bi-check-lg"></i> حفظ التعديلات</button>
    <a href="{{ url_for('school_view', id=s.id) }}" class="btn btn-outline-secondary">إلغاء</a>
  </div>
</form>
</div>
""", s=s, admins=admins, fields=FORM_FIELDS)

@app.route("/school/<int:id>/delete")
@login_required
@role_required("admin")
def school_delete(id):
    db = get_db()
    db.execute("DELETE FROM school_stages WHERE school_id=?", (id,))
    db.execute("DELETE FROM schools WHERE id=?", (id,))
    db.commit()
    flash("تم حذف المدرسة", "success")
    return redirect(url_for("index"))

# ───────────────── USERS ─────────────────
@app.route("/users")
@login_required
@role_required("admin")
def users_list():
    db = get_db()
    users = db.execute("SELECT id, username, full_name, role, is_active, created_at FROM users ORDER BY id").fetchall()
    return render_template_string(BASE + """extra_fields=get_extra_fields(id)
<div class="page-header">
  <h2><i class="bi bi-people me-2"></i>إدارة المستخدمين</h2>
</div>
<div class="card-pro">
  <div class="table-responsive">
    <table class="table table-pro mb-0">
      <thead>
        <tr>
          <th>المستخدم</th>
          <th>الاسم الكامل</th>
          <th>الصلاحية</th>
          <th>الحالة</th>
          <th>تاريخ الإنشاء</th>
        </tr>
      </thead>
      <tbody>
        {% for u in users %}
        <tr>
          <td class="fw-semibold">{{ u.username }}</td>
          <td>{{ u.full_name }}</td>
          <td>
            {% if u.is_active %}
            <span class="text-success"><i class="bi bi-check-circle"></i> نشط</span>
            {% else %}
            <span class="text-muted"><i class="bi bi-x-circle"></i> معطل</span>
            {% endif %}
          </td>
          <td class="text-muted">{{ u.created_at }}</td>
        </tr>
        {% endfor %}
      </tbody>
    </table>
  </div>
</div>
""", users=users)
@app.route("/apply/<int:job_id>", methods=["POST"])
def apply_job(job_id):
    db = get_db()
    db.execute("INSERT INTO job_applications (job_id, name, phone) VALUES (?,?,?)",
               (job_id, request.form.get("name"), request.form.get("phone")))
    db.commit()
    return "<h2 style='text-align:center; font-family:Tahoma; margin-top:50px;'>تم استلام طلبك بنجاح ✅<br><br><a href='/jobs'>الرجوع للوظائف</a></h2>"
if __name__ == "__main__":
    print("=" * 50)
    print("  دليل المدارس الخاصة بالقاهرة — واجهة احترافية")
    print("  http://127.0.0.1:5000")
    print("=" * 50)
    app.run(host='0.0.0.0', port=5000)
# ================= DASHBOARD + ALERTS =================
import re as _re_dash
from datetime import date as _date_dash, timedelta as _timedelta_dash

def _parse_license_dash(s):
    if not s:
        return None
    s = str(s).strip()
    m = _re_dash.search(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", s)
    if m:
        try:
            return _date_dash(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except:
            return None
    m2 = _re_dash.search(r"(\d{4})", s)
    if m2:
        try:
            return _date_dash(int(m2.group(1)), 12, 31)
        except:
            return None
    return None
@app.route("/api/stats")
def api_stats():
    try:
        db = sqlite3.connect("schools.db")
        db.row_factory = sqlite3.Row
        cur = db.cursor()
        _is_ed = session.get("role") == "editor"
        _adm = session.get("administration_id")
        _w = f" WHERE admin_id={int(_adm)}" if (_is_ed and _adm) else ""
        _wj = f" WHERE s.admin_id={int(_adm)}" if (_is_ed and _adm) else ""
        schools = cur.execute(f"SELECT COUNT(*) FROM schools{_w}").fetchone()[0]
        students = cur.execute(f"SELECT COALESCE(SUM(st.students_count),0) FROM school_stages st JOIN schools s ON s.id=st.school_id{_wj}").fetchone()[0] or 0
        try:
            classes = cur.execute(f"SELECT COALESCE(SUM(st.classes_count),0) FROM school_stages st JOIN schools s ON s.id=st.school_id{_wj}").fetchone()[0] or 0
        except:
            classes = cur.execute("SELECT COUNT(*) FROM school_stages").fetchone()[0]
        admins = 1 if (_is_ed and _adm) else cur.execute("SELECT COUNT(*) FROM administrations").fetchone()[0]
        db.close()
        return {"schools": schools, "students": students, "classes": classes, "admins": admins}
    except Exception as e:
        return {"error": str(e)}, 500

@app.route("/dashboard")
@role_required("admin", "editor")

def dashboard():
    import sqlite3
    _is_editor = session.get("role")=="editor"
    _adm = session.get("administration_id")
    try:
        _adm = int(_adm) if _adm is not None else None
    except:
        _adm = None
    db = sqlite3.connect("schools.db")
    db.row_factory = sqlite3.Row


    cur = db.cursor()
    today = _date_dash.today()
    soon = today + _timedelta_dash(days=90)
    total_schools = cur.execute(f"SELECT COUNT(*) FROM schools WHERE admin_id={_adm}" if (_is_editor and _adm) else "SELECT COUNT(*) FROM schools").fetchone()[0]
    total_admins = 1 if (_is_ed and _adm) else cur.execute("SELECT COUNT(*) FROM administrations").fetchone()[0]
    try:
        total_students = cur.execute(f"SELECT COALESCE(SUM(st.students_count),0) FROM school_stages st JOIN schools s ON s.id=st.school_id WHERE s.admin_id={_adm}" if (_is_editor and _adm) else "SELECT COALESCE(SUM(students_count),0) FROM school_stages").fetchone()[0] or 0
    except:
        total_students = 0
    try:
        total_classes = cur.execute(f"SELECT COALESCE(SUM(st.active_classes),0) FROM school_stages st JOIN schools s ON s.id=st.school_id WHERE s.admin_id={_adm}" if (_is_editor and _adm) else "SELECT COALESCE(SUM(active_classes),0) FROM school_stages").fetchone()[0] or 0
    except:
        total_classes = 0
    by_admin = cur.execute(f"SELECT a.name as admin, COUNT(s.id) as c FROM administrations a LEFT JOIN schools s ON s.admin_id=a.id WHERE a.id={_adm} GROUP BY a.id ORDER BY c DESC" if (_is_editor and _adm) else "SELECT a.name as admin, COUNT(s.id) as c FROM administrations a LEFT JOIN schools s ON s.admin_id=a.id GROUP BY a.id ORDER BY c DESC").fetchall()
    by_type = cur.execute(f"SELECT COALESCE(NULLIF(TRIM(education_type),''),'غير محدد') as t, COUNT(*) as c FROM schools WHERE admin_id={_adm} GROUP BY t ORDER BY c DESC" if (_is_editor and _adm) else "SELECT COALESCE(NULLIF(TRIM(education_type),''),'غير محدد') as t, COUNT(*) as c FROM schools GROUP BY t ORDER BY c DESC").fetchall()
    by_stage = cur.execute(f"SELECT COALESCE(NULLIF(TRIM(st.stage_name),''),'غير محدد') as st, COUNT(*) as c, COALESCE(SUM(st.students_count),0) as stud FROM school_stages st JOIN schools s ON s.id=st.school_id WHERE s.admin_id={_adm} GROUP BY st ORDER BY c DESC" if (_is_editor and _adm) else "SELECT COALESCE(NULLIF(TRIM(stage_name),''),'غير محدد') as st, COUNT(*) as c, COALESCE(SUM(students_count),0) as stud FROM school_stages GROUP BY st ORDER BY c DESC").fetchall()
    latest = cur.execute(f"SELECT id, name, code, education_type FROM schools WHERE admin_id={_adm} ORDER BY id DESC LIMIT 5" if (_is_editor and _adm) else "SELECT id, name, code, education_type FROM schools ORDER BY id DESC LIMIT 5").fetchall()
    all_s = cur.execute(f"SELECT id, name, code, license_renewal, school_phone FROM schools WHERE admin_id={_adm}" if (_is_editor and _adm) else "SELECT id, name, code, license_renewal, school_phone FROM schools").fetchall()
    expired = []
    expiring = []
    no_phone = []
    for r in all_s:
        d = _parse_license_dash(r["license_renewal"])
        if d and d < today:
            expired.append((r, d))
        elif d and d <= soon:
            expiring.append((r, d))
        if not (r["school_phone"] and str(r["school_phone"]).strip()):
            no_phone.append(r)
    try:
        no_stage = cur.execute(f"SELECT s.id, s.name, s.code FROM schools s LEFT JOIN school_stages st ON st.school_id=s.id WHERE st.id IS NULL AND s.admin_id={_adm} LIMIT 20" if (_is_editor and _adm) else "SELECT s.id, s.name, s.code FROM schools s LEFT JOIN school_stages st ON st.school_id=s.id WHERE st.id IS NULL LIMIT 20").fetchall()
    except:
        no_stage = []
    db.close()
    h_admin = "".join([f"<tr><td>{r['admin']}</td><td><b>{r['c']}</b></td></tr>" for r in by_admin])
    h_type = "".join([f"<tr><td>{r['t']}</td><td><b>{r['c']}</b></td></tr>" for r in by_type])
    h_stage = "".join([f"<tr><td>{r['st']}</td><td>{r['c']}</td><td>{r['stud']}</td></tr>" for r in by_stage])
    h_exp = "".join([f"<tr><td><a href='/school/{r['id']}'>{r['name']}</a></td><td>{r['code'] or ''}</td><td>{r['license_renewal'] or ''}</td><td style='color:#c0392b'><b>منتهي - {d}</b></td></tr>" for r,d in expired[:20]])
    h_soon = "".join([f"<tr><td><a href='/school/{r['id']}'>{r['name']}</a></td><td>{r['code'] or ''}</td><td>{r['license_renewal'] or ''}</td><td style='color:#e67e22'><b>هينتهي قريب - {d}</b></td></tr>" for r,d in expiring[:20]])
    h_phone = "".join([f"<tr><td><a href='/school/{r['id']}'>{r['name']}</a></td><td>{r['code'] or ''}</td><td>مفيش تليفون</td></tr>" for r in no_phone[:20]])
    h_nostage = "".join([f"<tr><td><a href='/school/{r['id']}'>{r['name']}</a></td><td>{r['code'] or ''}</td><td>ملهاش مراحل</td></tr>" for r in no_stage])
    h_latest = "".join([f"<tr><td><a href='/school/{r['id']}'>{r['name']}</a></td><td>{r['code'] or ''}</td><td>{r['education_type'] or ''}</td></tr>" for r in latest])
    if not h_exp:
        h_exp = "<tr><td colspan=4>مفيش - الحمد لله</td></tr>"
    if not h_soon:
        h_soon = "<tr><td colspan=4>مفيش</td></tr>"
    if not h_phone:
        h_phone = "<tr><td colspan=3>كله تمام</td></tr>"
    if not h_nostage:
        h_nostage = "<tr><td colspan=3>كله تمام</td></tr>"
    html = "<!DOCTYPE html><html lang='ar' dir='rtl'><head><meta charset='UTF-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>لوحة القيادة</title><link href='https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css' rel='stylesheet'><style>body{background:#f4f6f9;padding:20px}.card{border-radius:14px}.num{font-size:32px;font-weight:800}</style></head><body><div class='container'>"
    html += f"<div class='d-flex justify-content-between mb-3'><h3>لوحة القيادة</h3><div><a href='/' class='btn btn-secondary'>البحث</a> <a href='/viewer' class='btn btn-primary'>تحديث</a></div></div>"
    html += f"<div class='row g-3 mb-3'><div class='col-md-3'><div class='card p-3 text-center'><div>اجمالي المدارس</div><div class='num' id='stat-schools'>{total_schools}</div></div></div><div class='col-md-3'><div class='card p-3 text-center'><div>اجمالي الطلاب</div><div class='num' id='stat-students'>{total_students}</div></div></div><div class='col-md-3'><div class='card p-3 text-center'><div>الفصول النشطة</div><div class='num' id='stat-classes'>{total_classes}</div></div></div><div class='col-md-3'><div class='card p-3 text-center'><div>عدد الادارات</div><div class='num' id='stat-admins'>{total_admins}</div></div></div></div>"
    html += f"<div class='alert alert-danger'><b>تنبيهات:</b> ترخيص منتهي: <b>{len(expired)}</b> | هينتهي خلال 90 يوم: <b>{len(expiring)}</b> | مفيش تليفون: <b>{len(no_phone)}</b> | ملهاش مراحل: <b>{len(no_stage)}</b></div>"
    html += f"<div class='row g-3'><div class='col-md-4'><div class='card p-3'><h5>حسب الادارة</h5><table class='table table-sm'><tr><th>الادارة</th><th>عدد</th></tr>{h_admin}</table></div></div><div class='col-md-4'><div class='card p-3'><h5>حسب نوع التعليم</h5><table class='table table-sm'><tr><th>النوع</th><th>عدد</th></tr>{h_type}</table></div></div><div class='col-md-4'><div class='card p-3'><h5>حسب المرحلة</h5><table class='table table-sm'><tr><th>المرحلة</th><th>مراحل</th><th>طلاب</th></tr>{h_stage}</table></div></div></div>"
    html += f"<div class='card p-3 mt-3'><h5>ترخيص منتهي ({len(expired)})</h5><table class='table table-sm'><tr><th>المدرسة</th><th>الكود</th><th>الترخيص</th><th>الحالة</th></tr>{h_exp}</table></div>"
    html += f"<div class='card p-3 mt-3'><h5>هينتهي خلال 90 يوم ({len(expiring)})</h5><table class='table table-sm'><tr><th>المدرسة</th><th>الكود</th><th>الترخيص</th><th>الحالة</th></tr>{h_soon}</table></div>"
    html += f"<div class='card p-3 mt-3'><h5>مفيش تليفون ({len(no_phone)})</h5><table class='table table-sm'><tr><th>المدرسة</th><th>الكود</th><th>ملاحظة</th></tr>{h_phone}</table></div>"
    html += f"<div class='card p-3 mt-3'><h5>ملهاش مراحل ({len(no_stage)})</h5><table class='table table-sm'><tr><th>المدرسة</th><th>الكود</th><th>ملاحظة</th></tr>{h_nostage}</table></div>"
    html += f"<div class='card p-3 mt-3'><h5>اخر 5 مدارس</h5><table class='table table-sm'><tr><th>المدرسة</th><th>الكود</th><th>النوع</th></tr>{h_latest}</table></div>"
    html += "</div></body></html>"
    return html
# ================= END DASHBOARD =================
# --- زر اللغة EN / عربي - يتحط لوحده في كل صفحة ---
LANG_BTN_HTML = ""

@app.after_request
def inject_lang_btn(response):
    try:
        if request.path != "/":
            return response
        if response.status_code != 200:
            return response
        if not response.content_type or "text/html" not in response.content_type:
            return response
        from flask import session
        if session.get("user_id") or session.get("user") or session.get("username") or session.get("role") or session.get("admin"):
            return response
        data = response.get_data(as_text=True)
        if "langToggleBtn" in data:
            return response
        if "خروج" in data:
            return response
        if "</body>" in data:
            data = data.replace("</body>", LANG_BTN_HTML + "</body>", 1)
        else:
            data = data + LANG_BTN_HTML
        response.set_data(data)
    except Exception:
        pass
    return response
@app.route("/search")
def search():
    db = get_db()
    q = request.args.get("q", "").strip()
    edu = request.args.get("edu", "")
    sql = """
    SELECT s.*, a.name as admin_name,
        (SELECT COUNT(*) FROM school_stages st WHERE st.school_id=s.id) as stages_count,
        (SELECT COALESCE(SUM(students_count),0) FROM school_stages st WHERE st.school_id=s.id) as total_students
    FROM schools s
    JOIN administrations a ON a.id = s.admin_id
    WHERE 1=1
    """
    params = []
    _is_ed = session.get("role") == "editor"
    _adm = session.get("administration_id")
    if _is_ed and _adm:
        sql += " AND s.admin_id = ?"
        params.append(int(_adm))
    if q:
        sql += " AND (s.name LIKE ? OR s.code LIKE ? OR s.principal_name LIKE ? OR s.school_phone LIKE ? OR s.principal_phone LIKE ? OR s.name LIKE ?)"
        params += [f"%{q}%"] * 6
    if edu:
        sql += " AND a.name = ?"
        params.append(edu)
    sql += " ORDER BY a.name, s.name LIMIT 300"
    rows = db.execute(sql, params).fetchall()
    admins = db.execute("SELECT name FROM administrations ORDER BY name").fetchall()
    if _is_ed and _adm:
        _my = db.execute("SELECT name FROM administrations WHERE id=?", (int(_adm),)).fetchone()
        if _my:
            admins = [_my]
    edu_all_opt = '' if _is_ed else '<option value="">كل الإدارات</option>'
    admin_opts = ""
    for a in admins:
        sel = "selected" if edu == a['name'] else ""
        admin_opts += '<option value="' + a['name'] + '" ' + sel + '>' + a['name'] + '</option>'
        cards = ""
        for r in rows:
            cards += f"""
        <div style="background:#fff;border:1px solid #e5e7eb;border-radius:16px;padding:18px;text-align:right">
          <div style="font-weight:800;font-size:18px;color:#1e3a8a">{r['name']}</div>
          <div style="color:#64748b;margin:6px 0">🏛️ {r['admin_name']} | 🎓 {r['education_type'] or ''}</div>
          <div style="color:#334155">👨‍🏫 المدير: {r['principal_name'] or '-'} | 📞 {r['school_phone'] or '-'}</div>
          <div style="color:#334155;margin-top:4px">👥 الطلاب: {r['total_students']} | 📚 المراحل: {r['stages_count']}</div>
        </div>
        """
        if not rows:
            cards = f"""<div style="background:#fff;padding:30px;border-radius:16px;text-align:center">مفيش نتايج لـ "<b>{q}</b>"، جرب اسم تاني أو امسح الفلتر.</div>"""
        return f"""
    <!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>نتايج البحث - {q}</title>
    <style>body{{font-family:Tahoma;background:#f1f5f9;margin:0}} .wrap{{max-width:1000px;margin:0 auto;padding:20px}} .top{{background:#1e3a8a;color:#fff;padding:16px 20px;display:flex;justify-content:space-between;align-items:center}} .top a{{color:#fff;text-decoration:none;font-weight:700}} .grid{{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-top:16px}} @media(max-width:700px){{.grid{{grid-template-columns:1fr}}}} input,select{{padding:12px;border-radius:10px;border:1px solid #cbd5e1;width:100%}} .btn{{background:#f59e0b;color:#1e3a8a;font-weight:800;border:0;padding:12px 20px;border-radius:10px;cursor:pointer}}</style>
    </head><body>
    <div class="wrap">
      <h2 style="margin:6px 0">نتايج البحث: {q or 'كل المدارس'}</h2>
      <form action="/search" method="GET" style="display:flex;gap:10px;flex-wrap:wrap;background:#fff;padding:14px;border-radius:14px">
        <input name="q" value="{q}" placeholder="ابحث باسم المدرسة، الكود، المدير..." style="flex:1;min-width:220px">
        <select name="edu" style="width:220px">{edu_all_opt}{admin_opts}</select>
        <button class="btn">بحث</button>
      </form>
      <div style="color:#64748b;margin-top:12px">لقينا {len(rows)} مدرسة</div>
      <div class="grid">{cards}</div>
    </div></body></html>
    """

# ===== تبويب الباحثين عن عمل + لوحة المدارس - جديد =====
import os
DB_PATH = "schools.db"  # لو اسم الداتا بيز عندك مختلف غيره هنا

def get_db2():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

# إنشاء الجداول الجديدة - هيتنفذ مرة واحدة
def init_jobs_tables():
    conn = get_db2()
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS job_seekers
        (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT, phone TEXT,
         email TEXT, qualification TEXT, specialization TEXT,
         experience INTEGER, management TEXT, job_type TEXT, about TEXT, created_at TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS school_users
        (id INTEGER PRIMARY KEY AUTOINCREMENT, school_name TEXT,
         email TEXT UNIQUE, password_hash TEXT, phone TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS vacancies
        (id INTEGER PRIMARY KEY AUTOINCREMENT, school_name TEXT, title TEXT,
         specialization TEXT, salary TEXT, requirements TEXT, deadline TEXT, created_at TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS school_comments
        (id INTEGER PRIMARY KEY AUTOINCREMENT, school_name TEXT,
         visitor_name TEXT, comment TEXT, reply TEXT, created_at TEXT)''')
    conn.commit(); conn.close()

init_jobs_tables()

@app.route("/jobs", methods=["GET", "POST"])
@app.route("/jobs", methods=["GET", "POST"])
def jobs():
    conn = get_db()
    if request.method == "POST":
        conn.execute("INSERT INTO job_seekers (name,phone,email,qualification,specialization,experience,management,job_type,about,created_at) VALUES (?,?,?,?,?,?,?,?,?,?)",
        (request.form.get("name"), request.form.get("phone"), request.form.get("email"),
        request.form.get("qualification"), request.form.get("specialization"),
        request.form.get("experience"), request.form.get("management"),
        request.form.get("job_type"), request.form.get("about"),
        datetime.now().strftime("%Y-%m-%d %H:%M")))
        conn.commit()
        return redirect("/jobs?ok=1")
    vacancies = conn.execute("SELECT * FROM vacancies ORDER BY id DESC").fetchall()
    conn.close()
    ok_msg = ""
    if request.args.get("ok"):
        ok_msg = "<h3 style='text-align:center;color:green'>تم تسجيل طلبك بنجاح ✅</h3>"
    jobs_html = ""
    for v in vacancies:
        try:
            d = dict(v)
        except:
            d = v
        def gv(k, i, default=""):
            try:
                return d[k] if k in d else v[i]
            except:
                return default
        title = gv("title", 1, "وظيفة")
        school = gv("school_name", 2, "")
        spec = gv("specialization", 3, "")
        salary = gv("salary", 4, "")
        jobs_html += f'<div class="job"><div><b>{title}</b><br><small>{school} - {spec}</small></div><b>{salary} ج</b></div>'
    if not jobs_html:
        jobs_html = "<p>لا توجد وظائف متاحة حاليا</p>"

    html = f"""
<!DOCTYPE html>
<html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>الباحثون عن عمل</title>
<style>
body{{font-family:'Segoe UI',Tahoma;background:#f1f5f9;margin:0;padding:20px}}
.box{{max-width:800px;margin:auto;background:#fff;padding:25px;border-radius:16px;box-shadow:0 4px 20px rgba(0,0,0,.08)}}
h2{{color:#0f3d5e;text-align:center;margin-top:0}}
label{{display:block;margin:12px 0 4px;font-weight:bold}}
input,select,textarea{{width:100%;padding:10px;border:1px solid #ddd;border-radius:10px;box-sizing:border-box}}
.row{{display:grid;grid-template-columns:1fr 1fr;gap:12px}}
.btn{{background:#0f7a4a;color:#fff;border:0;padding:12px;width:100%;border-radius:10px;font-size:17px;font-weight:bold;cursor:pointer;margin-top:15px}}
.job{{background:#f8fafc;border:1px solid #e2e8f0;padding:14px;border-radius:12px;margin:10px 0;display:flex;justify-content:space-between;align-items:center}}
.back{{display:block;text-align:center;margin-top:15px;color:#0f3d5e}}
</style></head>
<body><div class="box">
{ok_msg}
<h2>🎓 الباحثون عن عمل بالمدارس الخاصة</h2></h2>
<h3>سجل بياناتك</h3>
<form method="post">
<div class="row"><div><label>الاسم</label><input name="name" required></div><div><label>التليفون</label><input name="phone" required></div></div>
<div class="row"><div><label>الإيميل</label><input name="email" type="email"></div><div><label>المؤهل</label><input name="qualification"></div></div>
<div class="row"><div><label>التخصص</label><select name="specialization"><option>لغة عربية</option><option>لغة انجليزية</option><option>رياضيات</option><option>علوم</option><option>دراسات</option><option>أخرى</option></select></div><div><label>سنوات الخبرة</label><input name="experience" type="number"></div></div>
<div class="row"><div><label>الإدارة</label><input name="management"></div><div><label>نوع العمل</label><select name="job_type"><option>دوام كامل</option><option>دوام جزئي</option></select></div></div>
<label>نبذة عنك</label><textarea name="about" rows="3"></textarea>
<button class="btn">تسجيل ✅</button>
</form>
<hr><h3>📌 الوظائف الشاغرة</h3>
{jobs_html}
<a class="back" href="/">⬅ الرجوع للرئيسية</a>
</div></body></html>
"""
    return html

@app.route("/school-login", methods=["GET", "POST"])
def school_login():
    if request.method == "POST":
        conn = get_db2()
        u = conn.execute("SELECT * FROM school_users WHERE email=?", (request.form.get("email"),)).fetchone()
        conn.close()
        if u and u["password_hash"] == hashlib.sha256(request.form.get("password").encode()).hexdigest():
            session["school_name"] = u["school_name"]
            session["school_email"] = u["email"]
            return redirect(url_for("school_dashboard"))
        flash("بيانات دخول غير صحيحة")
    return render_template_string("""
    <h2>دخول أصحاب / مديري المدارس</h2>
    <form method="post">الإيميل: <input name="email"><br>كلمة السر: <input name="password" type="password"><br><button>دخول</button></form>
    """)

@app.route("/school-dashboard", methods=["GET", "POST"])
def school_dashboard():
    if "school_name" not in session:
        return redirect(url_for("school_login"))
    school = session["school_name"]
    conn = get_db2()
    if request.method == "POST":
        conn.execute("INSERT INTO vacancies (school_name,title,specialization,salary,requirements,deadline,created_at) VALUES (?,?,?,?,?,?,?)",
        (school, request.form.get("title"), request.form.get("specialization"),
         request.form.get("salary"), request.form.get("requirements"),
         request.form.get("deadline"), datetime.now().strftime("%Y-%m-%d")))
        conn.commit()
    seekers = conn.execute("SELECT * FROM job_seekers ORDER BY id DESC LIMIT 100").fetchall()
    my_vac = conn.execute("SELECT * FROM vacancies WHERE school_name=? ORDER BY id DESC", (school,)).fetchall()
    comments = conn.execute("SELECT * FROM school_comments WHERE school_name=? ORDER BY id DESC", (school,)).fetchall()
    conn.close()
    return render_template_string("""
    <h2>لوحة تحكم: {{school}}</h2>
    <h3>1- طلبات الباحثين عن عمل</h3>
    {% for s in seekers %}<div>{{s['name']}} - {{s['specialization']}} - {{s['management']}} - خبرة {{s['experience']}} سنة - {{s['phone']}}</div>{% endfor %}
    <h3>2- أضف وظيفة شاغرة</h3>
    <form method="post">المسمى: <input name="title"><br>التخصص: <input name="specialization"><br>المرتب: <input name="salary"><br>الشروط: <textarea name="requirements"></textarea><br>آخر ميعاد: <input name="deadline" type="date"><br><button>نشر الوظيفة</button></form>
    <h3>وظائفي</h3>{% for v in my_vac %}<div>{{v['title']}} - {{v['specialization']}}</div>{% endfor %}
    <h3>3- تعليقات الناس على مدرستي</h3>
    {% for c in comments %}<div><b>{{c['visitor_name']}}</b>: {{c['comment']}}<br>ردك: {{c['reply'] or 'لم يتم الرد'}}</div>{% endfor %}
    """, school=school, seekers=seekers, my_vac=my_vac, comments=comments)

@app.route('/school-claim', methods=['GET', 'POST'])
def school_claim():
    if request.method == 'POST':
        code = request.form.get('code')
        phone = request.form.get('phone')
        email = request.form.get('email')
        password = request.form.get('password')
        conn = sqlite3.connect("schools.db")
        school = conn.execute("SELECT * FROM schools WHERE principal_phone=? AND legal_rep_phone=?", (code, phone)).fetchone()
        if not school:
            return "تليفون مدير المدرسة او تليفون الممثل القانوني غلط، راجع بياناتك"
        exists = conn.execute("SELECT * FROM school_users WHERE school_id=?", (school[0],)).fetchone()
        if exists:
            return "المدرسة دي ليها حساب بالفعل، ادخل من صفحة الدخول"
        import hashlib
        conn.execute("INSERT INTO school_users (school_name, email, password_hash, phone, school_id) VALUES (?,?,?,?,?)",
                     (school[2], email, hashlib.sha256(password.encode()).hexdigest(), phone, school[0]))
        conn.commit()
        return "تم تفعيل حساب مدرستك بنجاح! <a href='/school-login'>ادخل دلوقتي</a>"
    return '''
    <h2>فعّل حساب مدرستك</h2>
    <form method="POST">
      تليفون مدير المدرسة: <input name="code" required><br><br>
      تليفون الممثل القانوني: <input name="phone" required><br><br>
      ايميل المدرسة الجديد: <input name="email" required><br><br>
      باسورد جديد: <input name="password" type="password" required><br><br>
      <button>فعّل الحساب</button>
    </form>
    '''
@app.route("/school/<int:sid>/comment", methods=["POST"])
def add_comment(sid):
    # هات اسم المدرسة من جدول المدارس بتاعك بنفس طريقتك
    conn = get_db2()
    # عدل اسم الجدول والعمود هنا حسب جدولك
    # school = conn.execute("SELECT name FROM schools WHERE id=?", (sid,)).fetchone()
    conn.execute("INSERT INTO school_comments (school_name, visitor_name, comment, created_at) VALUES (?,?,?,?)",
    (request.form.get("school_name"), request.form.get("visitor_name"), request.form.get("comment"), datetime.now().strftime("%Y-%m-%d %H:%M")))
    conn.commit(); conn.close()
    return redirect(url_for("viewer_school_detail", sid=sid))
