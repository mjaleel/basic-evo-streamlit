# -*- coding: utf-8 -*-

import streamlit as st
import pandas as pd
import re
from rapidfuzz import fuzz
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from io import BytesIO
import random
from collections import defaultdict

# ============================================================
st.set_page_config(page_title="نظام مطابقة الأسماء المتقدم", layout="wide")

# ============================================================
# دوال المساعدة المشتركة
# ============================================================
def generate_color():
    colors = [
        "FFB3BA", "BAFFC9", "BAE1FF", "FFFFBA", "FFDFBA", "E0BBE4",
        "957DAD", "D4A5A5", "A8E6CF", "DCEDC1", "FFD3B6", "FFAAA5",
        "FF8B94", "A8D8EA", "AA96DA", "FCBAD3", "C9CBA3", "FFE66D",
        "F38181", "95E1D3", "EAFFD0", "FCE38A", "F54748", "7FE7CC"
    ]
    return random.choice(colors)

def normalize_name(name):
    if pd.isnull(name): return ""
    name = str(name).strip()
    name = re.sub(r'[.,،؛:\(\)\[\]{}"\'«»ـ]', ' ', name)
    name = re.sub(r'^(د\.?\s*|دكتور\s*|الدكتور\s*|أ\.?\s*|م\.?\s*)', '', name)
    name = re.sub(r'(عبد)\s+([^\s]+)', r'\1\2', name)
    name = name.replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ى", "ي").replace("ئ", "ي").replace("ؤ", "و")
    name = " ".join(name.split())
    return name.lower()

def normalize_school(name):
    if pd.isnull(name): return ""
    name = str(name).strip()
    prefixes = ["ث.", "ع.", "م.", "ش.", "ث ", "ع ", "م ", "ش ",
                "متوسطة", "متوسطه", "اعدادية", "اعداديه",
                "ثانوية", "ثانويه", "ابتدائية", "ابتدائيه", "مدرسة", "مدرسه",
                "قسم", "شعبة", "شعبه", "ادارة", "إدارة", "مديرية", "مديريه"]
    for p in prefixes:
        if name.startswith(p): name = name[len(p):].strip()
    name = name.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ه", "ة").replace("ى", "ي")
    return " ".join(name.split()).lower()

def get_first_three_words(name):
    if pd.isnull(name) or name == "": return ""
    words = str(name).split()
    return " ".join(words[:3]) if len(words) >= 3 else " ".join(words)

def match_school_score(school1, school2):
    s1, s2 = normalize_school(school1), normalize_school(school2)
    if not s1 or not s2: return None
    return max(fuzz.ratio(s1, s2), fuzz.partial_ratio(s1, s2), fuzz.token_set_ratio(s1, s2))

# ============================================================
# 🟢 النظام 1: الصارم مع السماح للثلاثي + مدرسة (الأحدث)
# ============================================================
def strict_name_matching_v2(name1, name2):
    """نظام صارم مع استثناء للثلاثي"""
    parts1 = name1.split()
    parts2 = name2.split()
    
    if not parts1 or not parts2: return 0
    
    len1, len2 = len(parts1), len(parts2)
    min_len = min(len1, len2)
    mandatory_count = min(3, min_len)
    
    part_scores = []
    mandatory_pass = True
    
    for i in range(mandatory_count):
        sim = fuzz.ratio(parts1[i], parts2[i])
        part_scores.append(sim)
        if i == 0 and sim < 100: mandatory_pass = False; break
        elif i == 1 and sim < 90: mandatory_pass = False; break
        elif i == 2 and sim < 85: mandatory_pass = False; break
    
    if not mandatory_pass: return 0
    
    is_three_vs_longer = (len1 == 3 or len2 == 3) and (len1 >= 4 or len2 >= 4)
    
    if is_three_vs_longer:
        if all(fuzz.ratio(parts1[i], parts2[i]) >= 95 for i in range(3)):
            total = 85
        else:
            total = 0
    elif min_len <= 3:
        weights = [35, 35, 30]
        total = sum((part_scores[i] / 100) * weights[i] for i in range(min_len))
        len_diff = abs(len1 - len2)
        if len_diff > 0: total -= len_diff * 25
        for i in range(min_len):
            if part_scores[i] < 85: total = min(total, 70)
    elif min_len >= 4:
        weights_first3 = [30, 25, 22]
        total = sum((part_scores[i] / 100) * weights_first3[i] for i in range(3))
        extra_count = min_len - 3
        if extra_count > 0:
            extra_weight = 23 / extra_count
            for i in range(3, min_len):
                sim = fuzz.ratio(parts1[i], parts2[i])
                total += (sim / 100) * extra_weight
        len_diff = abs(len1 - len2)
        if len_diff > 0: total -= len_diff * 8
    else:
        total = 0
    
    if name1 == name2: total = 100
    return max(0, min(100, total))

# ============================================================
# 🟡 النظام 2: الصارم الأساسي (بدون استثناء الثلاثي)
# ============================================================
def strict_name_matching_v1(name1, name2):
    """نظام صارم أساسي"""
    parts1 = name1.split()
    parts2 = name2.split()
    
    if not parts1 or not parts2: return 0
    
    len1, len2 = len(parts1), len(parts2)
    min_len = min(len1, len2)
    mandatory_count = min(3, min_len)
    
    part_scores = []
    mandatory_pass = True
    
    for i in range(mandatory_count):
        sim = fuzz.ratio(parts1[i], parts2[i])
        part_scores.append(sim)
        if i == 0 and sim < 100: mandatory_pass = False; break
        elif i == 1 and sim < 90: mandatory_pass = False; break
        elif i == 2 and sim < 85: mandatory_pass = False; break
    
    if not mandatory_pass: return 0
    
    if min_len <= 3:
        weights = [35, 35, 30]
        total = sum((part_scores[i] / 100) * weights[i] for i in range(min_len))
        len_diff = abs(len1 - len2)
        if len_diff > 0: total -= len_diff * 25
        for i in range(min_len):
            if part_scores[i] < 85: total = min(total, 70)
    elif min_len >= 4:
        weights_first3 = [30, 25, 22]
        total = sum((part_scores[i] / 100) * weights_first3[i] for i in range(3))
        extra_count = min_len - 3
        if extra_count > 0:
            extra_weight = 23 / extra_count
            for i in range(3, min_len):
                sim = fuzz.ratio(parts1[i], parts2[i])
                total += (sim / 100) * extra_weight
        len_diff = abs(len1 - len2)
        if len_diff > 0: total -= len_diff * 8
    else:
        total = 0
    
    if name1 == name2: total = 100
    return max(0, min(100, total))

# ============================================================
# دالة المطابقة الرئيسية
# ============================================================
def match_names_engine(names_df, database_df, name_column_file, name_column_db,
                       school_col_file=None, school_col_db=None, school_mode="info",
                       selected_columns=None, min_score=85, 
                       match_version="v2", progress_callback=None):
    """
    match_version: "v1" = صارم أساسي | "v2" = صارم + استثناء الثلاثي
    """
    names_df = names_df.copy()
    database_df = database_df.copy()
    
    names_df["normalized_name"] = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)
    
    if school_col_file and school_col_db:
        names_df["normalized_school"] = names_df[school_col_file].apply(normalize_school)
        database_df["normalized_school"] = database_df[school_col_db].apply(normalize_school)
    
    names_df["parts_count"] = names_df["normalized_name"].apply(lambda x: len(x.split()))
    
    db_first_name_index = {}
    for idx, row in database_df.iterrows():
        parts = row["normalized_name"].split()
        if parts: db_first_name_index.setdefault(parts[0], []).append((idx, row.to_dict()))
    
    db_three_index = {}
    for idx, row in database_df.iterrows():
        three = get_first_three_words(row["normalized_name"])
        if three: db_three_index.setdefault(three, []).append((idx, row.to_dict()))
    
    columns_to_get = [name_column_db]
    if selected_columns:
        columns_to_get.extend([col for col in selected_columns if col != name_column_db])
    if school_col_db and school_col_db not in columns_to_get:
        columns_to_get.append(school_col_db)
    
    # اختيار دالة المطابقة
    matcher = strict_name_matching_v2 if match_version == "v2" else strict_name_matching_v1
    
    matched_results = []
    total = len(names_df)
    
    for idx, row in names_df.iterrows():
        original_name = row[name_column_file]
        normalized_name = row["normalized_name"]
        parts_count = row["parts_count"]
        
        original_school = ""; normalized_school = ""
        if school_col_file:
            original_school = str(row.get(school_col_file, ""))
            normalized_school = row.get("normalized_school", "")
        
        candidates = {}
        first_name = normalized_name.split()[0] if normalized_name.split() else ""
        
        if first_name in db_first_name_index:
            for db_idx, db_row in db_first_name_index[first_name]:
                candidates[db_idx] = db_row
        
        if len(candidates) < 5:
            three = get_first_three_words(normalized_name)
            if three in db_three_index:
                for db_idx, db_row in db_three_index[three]:
                    if db_idx not in candidates: candidates[db_idx] = db_row
        
        scored = []
        for db_idx, db_row in candidates.items():
            db_norm = db_row["normalized_name"]
            name_score = matcher(normalized_name, db_norm)
            if name_score < min_score: continue
            
            school_score = None
            if school_col_db and normalized_school and school_mode != "info":
                db_school = normalize_school(str(db_row.get(school_col_db, "")))
                if db_school:
                    school_score = match_school_score(normalized_school, db_school)
            
            if school_mode == "optional" and school_score is not None:
                combined = (name_score * 0.85) + (school_score * 0.15)
            else:
                combined = name_score
            
            scored.append({'row': db_row, 'name_score': name_score,
                          'school_score': school_score, 'combined': combined,
                          'db_norm': db_norm})
        
        scored.sort(key=lambda x: x['combined'], reverse=True)
        
        perfect_matches = [s for s in scored if s['name_score'] >= 99.5]
        three_with_longer = [s for s in scored if s['name_score'] == 85 and parts_count == 3]
        
        if not scored:
            result = {
                "الاسم الأصلي": original_name, "عدد الأجزاء": f"{parts_count}",
                "الاسم المطابق": "", "نسبة التطابق": "0%",
                "ملاحظة": "❌ غير موجود", "حالة التدقيق": "⚫ لا يوجد",
                "سبب التدقيق": "", "التطابقات المكررة": "",
                "المرشح الثاني": "", "نسبة المرشح الثاني": "", "مدرسة المرشح الثاني": "",
                "المرشح الثالث": "", "نسبة المرشح الثالث": "",
            }
            if school_col_file: result["المدرسة (الأصلية)"] = original_school
            if school_col_db: result["المدرسة (المطابقة)"] = ""
            if selected_columns:
                for col in selected_columns: result[col] = ""
            matched_results.append(result)
        else:
            best = scored[0]
            note = "✅ تطابق"; audit_status = "✅ لا يحتاج"; audit_reason = ""; duplicate_info = ""
            
            if match_version == "v2" and parts_count == 3 and best['name_score'] == 85:
                note = "⚠️ تطابق ثلاثي مع اسم أطول"
                audit_status = "🟠 يحتاج تدقيق"
                audit_reason = "الاسم ثلاثي وفي القاعدة أطول"
            
            if len(perfect_matches) > 1:
                audit_status = "🔴 يوجد تكرار"
                audit_reason = f"يوجد {len(perfect_matches)} تطابق تام"
                dup_names = [p['row'][name_column_db] for p in perfect_matches]
                duplicate_info = " | ".join(dup_names[:3])
                note = f"✅ تطابق (تكرار: {len(perfect_matches)})"
            
            if match_version == "v2" and len(three_with_longer) > 1:
                audit_status = "🔴 مرشحون متعددون"
                audit_reason = f"يوجد {len(three_with_longer)} اسم أطول بنفس الثلاثي"
                note = "⚠️ تطابق ثلاثي - مرشحون متعددون"
            
            if len(scored) > 1 and abs(best['combined'] - scored[1]['combined']) < 3:
                if "✅" in audit_status: audit_status = "🟠 مرشح قريب"
                audit_reason += " | مرشح ثاني قريب"
            
            best_school_score = best['school_score']
            if school_mode == "optional" and best_school_score is not None:
                if best_school_score >= 80: note = "✅ تطابق (اسم + مدرسة)"
                elif best_school_score < 50: note = "⚠️ تطابق مع اختلاف المدرسة"
            
            result = {
                "الاسم الأصلي": original_name, "عدد الأجزاء": f"{parts_count}",
                "الاسم المطابق": best['row'][name_column_db],
                "نسبة التطابق": f"{round(best['name_score'])}%",
                "ملاحظة": note, "حالة التدقيق": audit_status,
                "سبب التدقيق": audit_reason, "التطابقات المكررة": duplicate_info,
                "نسبة المدرسة": f"{round(best_school_score)}%" if best_school_score is not None else "",
                "المرشح الثاني": "", "نسبة المرشح الثاني": "", "مدرسة المرشح الثاني": "",
                "المرشح الثالث": "", "نسبة المرشح الثالث": "",
            }
            
            if school_col_file: result["المدرسة (الأصلية)"] = original_school
            if school_col_db: result["المدرسة (المطابقة)"] = best['row'].get(school_col_db, "")
            
            if len(scored) > 1:
                result["المرشح الثاني"] = scored[1]['row'][name_column_db]
                result["نسبة المرشح الثاني"] = f"{round(scored[1]['combined'])}%"
                if school_col_db:
                    result["مدرسة المرشح الثاني"] = scored[1]['row'].get(school_col_db, "")
            
            if len(scored) > 2:
                result["المرشح الثالث"] = scored[2]['row'][name_column_db]
                result["نسبة المرشح الثالث"] = f"{round(scored[2]['combined'])}%"
            
            if selected_columns:
                for col in selected_columns: result[col] = best['row'].get(col, "")
            
            matched_results.append(result)
        
        if progress_callback: progress_callback(idx + 1, total)
    
    return pd.DataFrame(matched_results)

# ============================================================
# إنشاء Excel
# ============================================================
def create_excel_file(df, audit_df=None):
    wb = Workbook(); ws = wb.active; ws.title = "نتائج المطابقة"
    hf = PatternFill(start_color="1A1D27", end_color="1A1D27", fill_type="solid")
    gf = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    rf = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
    of = PatternFill(start_color="FFE8CC", end_color="FFE8CC", fill_type="solid")
    grf = PatternFill(start_color="E2E3E5", end_color="E2E3E5", fill_type="solid")
    hfont = Font(bold=True, color="00D4AA", size=11)
    ca = Alignment(horizontal="center", vertical="center", wrap_text=True)
    tb = Border(left=Side(style="thin", color="CCCCCC"), right=Side(style="thin", color="CCCCCC"),
                top=Side(style="thin", color="CCCCCC"), bottom=Side(style="thin", color="CCCCCC"))
    
    ws.append(list(df.columns))
    for cell in ws[1]: cell.fill, cell.font, cell.alignment, cell.border = hf, hfont, ca, tb
    ws.row_dimensions[1].height = 30
    
    nci = aci = None
    for idx, col in enumerate(df.columns, 1):
        if col == "ملاحظة": nci = idx
        if col == "حالة التدقيق": aci = idx
    
    for r_idx, row in enumerate(df.itertuples(index=False), 2):
        ws.append(list(row)); ws.row_dimensions[r_idx].height = 22
        nv = str(ws.cell(row=r_idx, column=nci).value or "") if nci else ""
        av = str(ws.cell(row=r_idx, column=aci).value or "") if aci else ""
        fill = rf if "🔴" in av else of if "🟠" in av else gf if "✅" in nv else grf if "❌" in nv else None
        for cell in ws[r_idx]:
            cell.alignment, cell.border = ca, tb
            if fill: cell.fill = fill
    
    for col_cells in ws.columns:
        ml = max((len(str(c.value)) if c.value else 0) for c in col_cells)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(ml + 4, 50)
    ws.freeze_panes = "A2"
    
    if audit_df is not None and not audit_df.empty:
        ws2 = wb.create_sheet("تقرير التدقيق"); ws2.sheet_view.rightToLeft = True
        ws2.append(list(audit_df.columns))
        for cell in ws2[1]: cell.fill, cell.font, cell.alignment, cell.border = hf, hfont, ca, tb
        for r_idx, row in enumerate(audit_df.itertuples(index=False), 2):
            ws2.append(list(row))
            for cell in ws2[r_idx]: cell.alignment, cell.border = ca, tb
    
    output = BytesIO()
    wb.save(output)
    return output.getvalue()

def generate_audit_report(results_df):
    records = []
    for _, row in results_df.iterrows():
        audit = str(row.get("حالة التدقيق", ""))
        if "يحتاج" in audit or "تكرار" in audit or "مرشح" in audit:
            records.append({
                "الاسم الأصلي": row.get("الاسم الأصلي", ""),
                "الاسم المطابق": row.get("الاسم المطابق", ""),
                "نسبة التطابق": row.get("نسبة التطابق", ""),
                "عدد الأجزاء": row.get("عدد الأجزاء", ""),
                "حالة التدقيق": audit,
                "سبب التدقيق": row.get("سبب التدقيق", ""),
                "المدرسة (الأصلية)": row.get("المدرسة (الأصلية)", ""),
                "المدرسة (المطابقة)": row.get("المدرسة (المطابقة)", ""),
                "المرشح الثاني": row.get("المرشح الثاني", ""),
                "مدرسة المرشح الثاني": row.get("مدرسة المرشح الثاني", ""),
            })
    return pd.DataFrame(records) if records else pd.DataFrame()

# ============================================================
# واجهة Streamlit
# ============================================================
st.markdown("### 👨‍💻 برمجة: محمد عبدالجليل")
st.title("🔐 نظام مطابقة الأسماء المتقدم")

password = st.text_input("🔑 أدخل كلمة المرور:", type="password")

if password == "mjaleel":
    st.success("✅ تم التحقق من كلمة المرور.")
    
    # ============================================================
    # تبويبات
    # ============================================================
    tab1, tab2 = st.tabs([
        "🟢 النظام المتطور (صارم + استثناء الثلاثي + مدرسة)",
        "🟡 النظام الأساسي (صارم فقط)"
    ])
    
    # ============================================================
    # 🟢 تبويب النظام المتطور
    # ============================================================
    with tab1:
        st.subheader("🟢 النظام المتطور")
        st.info("""
        **المميزات:**
        - ✅ صارم: الاسم الأول 100%، الأب 90%، الجد 85%
        - ✅ يسمح للاسم الثلاثي بالتطابق مع الرباعي إذا تطابقت الأجزاء الثلاثة
        - ✅ يدعم مطابقة المدرسة (اختياري / معلومة)
        - ✅ كشف التطابقات المكررة والمرشحين المتعددين
        - ✅ تنبيهات تدقيق متعددة المستويات
        """)
        
        col1, col2 = st.columns(2)
        with col1:
            file1 = st.file_uploader("📄 ملف الأسماء", type=["xlsx", "xls"], key="v2_names")
        with col2:
            file2 = st.file_uploader("📊 ملف قاعدة البيانات", type=["xlsx", "xls"], key="v2_db")
        
        if file1 and file2:
            names_df = pd.read_excel(file1)
            db_df = pd.read_excel(file2)
            
            st.markdown("---")
            st.subheader("⚙️ إعدادات المطابقة")
            
            col1, col2 = st.columns(2)
            with col1:
                name_col_file = st.selectbox("🔹 عمود الاسم - ملف الأسماء:", names_df.columns.tolist(), key="v2_nc1")
            with col2:
                name_col_db = st.selectbox("🔹 عمود الاسم - قاعدة البيانات:", db_df.columns.tolist(), key="v2_nc2")
            
            # المدرسة
            st.subheader("🏫 إعدادات المدرسة")
            use_school = st.checkbox("تفعيل مطابقة المدرسة/القسم", value=True, key="v2_use_school")
            
            school_col_file = None; school_col_db = None; school_mode = "info"
            if use_school:
                col1, col2 = st.columns(2)
                with col1:
                    school_col_file = st.selectbox("🔹 عمود المدرسة - الملف:", 
                                                   [c for c in names_df.columns if c != name_col_file], key="v2_sc1")
                with col2:
                    school_col_db = st.selectbox("🔹 عمود المدرسة - القاعدة:", 
                                                 [c for c in db_df.columns if c != name_col_db], key="v2_sc2")
                school_mode = st.radio("وضع المدرسة:", ["optional", "info"], 
                                       format_func=lambda x: "اختياري (تساعد في التمييز)" if x == "optional" else "معلومة فقط",
                                       key="v2_sm")
            
            # أعمدة إضافية
            available_cols = [c for c in db_df.columns if c != name_col_db]
            if school_col_db and school_col_db in available_cols:
                available_cols.remove(school_col_db)
            selected_cols = st.multiselect("📌 أعمدة إضافية للجلب:", available_cols, key="v2_cols")
            
            # حد أدنى
            min_score = st.slider("🎯 الحد الأدنى للقبول:", 50, 100, 85, key="v2_ms")
            
            if st.button("🚀 بدء المطابقة (النظام المتطور)", key="v2_btn", type="primary"):
                with st.spinner("⏳ جاري المطابقة..."):
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    
                    def pc(cur, tot):
                        progress_bar.progress(cur / tot)
                        status_text.text(f"جاري المعالجة: {cur} / {tot}")
                    
                    results = match_names_engine(
                        names_df, db_df, name_col_file, name_col_db,
                        school_col_file, school_col_db, school_mode,
                        selected_cols, min_score, "v2", pc
                    )
                    
                    audit_df = generate_audit_report(results)
                    
                    progress_bar.empty(); status_text.empty()
                
                st.success("✅ اكتملت المطابقة!")
                
                # إحصائيات
                total = len(results)
                matched = len(results[results["ملاحظة"].str.contains("✅", na=False)])
                review = len(results[results["حالة التدقيق"].str.contains("🟠", na=False)])
                audit = len(results[results["حالة التدقيق"].str.contains("🔴", na=False)])
                notfound = len(results[results["ملاحظة"].str.contains("❌", na=False)])
                
                c1, c2, c3, c4, c5 = st.columns(5)
                c1.metric("📊 الإجمالي", total)
                c2.metric("✅ متطابق", matched)
                c3.metric("🟠 مراجعة", review)
                c4.metric("🔴 تدقيق", audit)
                c5.metric("❌ غير موجود", notfound)
                
                # تلوين الجدول
                def color_rows(row):
                    note = str(row.get("ملاحظة", ""))
                    audit_s = str(row.get("حالة التدقيق", ""))
                    if "🔴" in audit_s: return ['background-color: #F8D7DA'] * len(row)
                    if "🟠" in audit_s: return ['background-color: #FFE8CC'] * len(row)
                    if "✅" in note: return ['background-color: #D4EDDA'] * len(row)
                    if "❌" in note: return ['background-color: #E2E3E5'] * len(row)
                    return [''] * len(row)
                
                st.dataframe(results.style.apply(color_rows, axis=1), use_container_width=True, height=500)
                
                # تحميل Excel
                excel_data = create_excel_file(results, audit_df)
                st.download_button("💾 تحميل النتائج + تقرير التدقيق", excel_data,
                                   "نتائج_المطابقة_المتطور.xlsx", key="v2_dl")
    
    # ============================================================
    # 🟡 تبويب النظام الأساسي
    # ============================================================
    with tab2:
        st.subheader("🟡 النظام الأساسي")
        st.info("""
        **المميزات:**
        - ✅ صارم: الاسم الأول 100%، الأب 90%، الجد 85%
        - ✅ لا استثناءات للثلاثي
        - ✅ صارم مع الثلاثي، مرن مع الرباعي
        - ✅ كشف التطابقات المكررة
        """)
        
        col1, col2 = st.columns(2)
        with col1:
            file3 = st.file_uploader("📄 ملف الأسماء", type=["xlsx", "xls"], key="v1_names")
        with col2:
            file4 = st.file_uploader("📊 ملف قاعدة البيانات", type=["xlsx", "xls"], key="v1_db")
        
        if file3 and file4:
            names_df = pd.read_excel(file3)
            db_df = pd.read_excel(file4)
            
            st.markdown("---")
            st.subheader("⚙️ إعدادات المطابقة")
            
            col1, col2 = st.columns(2)
            with col1:
                name_col_file = st.selectbox("🔹 عمود الاسم - ملف الأسماء:", names_df.columns.tolist(), key="v1_nc1")
            with col2:
                name_col_db = st.selectbox("🔹 عمود الاسم - قاعدة البيانات:", db_df.columns.tolist(), key="v1_nc2")
            
            # أعمدة إضافية
            available_cols = [c for c in db_df.columns if c != name_col_db]
            selected_cols = st.multiselect("📌 أعمدة إضافية للجلب:", available_cols, key="v1_cols")
            
            # حد أدنى
            min_score = st.slider("🎯 الحد الأدنى للقبول:", 50, 100, 85, key="v1_ms")
            
            if st.button("🚀 بدء المطابقة (النظام الأساسي)", key="v1_btn", type="primary"):
                with st.spinner("⏳ جاري المطابقة..."):
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    
                    def pc(cur, tot):
                        progress_bar.progress(cur / tot)
                        status_text.text(f"جاري المعالجة: {cur} / {tot}")
                    
                    results = match_names_engine(
                        names_df, db_df, name_col_file, name_col_db,
                        None, None, "info", selected_cols, min_score, "v1", pc
                    )
                    
                    audit_df = generate_audit_report(results)
                    
                    progress_bar.empty(); status_text.empty()
                
                st.success("✅ اكتملت المطابقة!")
                
                total = len(results)
                matched = len(results[results["ملاحظة"].str.contains("✅", na=False)])
                audit = len(results[results["حالة التدقيق"].str.contains("🔴|🟠", na=False)])
                notfound = len(results[results["ملاحظة"].str.contains("❌", na=False)])
                
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("📊 الإجمالي", total)
                c2.metric("✅ متطابق", matched)
                c3.metric("🔍 تدقيق", audit)
                c4.metric("❌ غير موجود", notfound)
                
                def color_rows(row):
                    note = str(row.get("ملاحظة", ""))
                    audit_s = str(row.get("حالة التدقيق", ""))
                    if "🔴" in audit_s: return ['background-color: #F8D7DA'] * len(row)
                    if "🟠" in audit_s: return ['background-color: #FFE8CC'] * len(row)
                    if "✅" in note: return ['background-color: #D4EDDA'] * len(row)
                    if "❌" in note: return ['background-color: #E2E3E5'] * len(row)
                    return [''] * len(row)
                
                st.dataframe(results.style.apply(color_rows, axis=1), use_container_width=True, height=500)
                
                excel_data = create_excel_file(results, audit_df)
                st.download_button("💾 تحميل النتائج + تقرير التدقيق", excel_data,
                                   "نتائج_المطابقة_الاساسي.xlsx", key="v1_dl")

elif password:
    st.error("❌ كلمة المرور غير صحيحة.")