import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import io
import re

st.set_page_config(page_title="Maaltijden Converter", layout="centered")
st.title("🍽️ Flexibele Maaltijden Converter")
st.write("Upload het ruwe Excel-bestand en kies zelf welke maaltijden je op je lijsten wilt combineren.")

uploaded_file = st.file_uploader("Kies het ruwe Excel-bestand", type=['xlsx', 'xls'])

if uploaded_file is not None:
    try:
        # --- 1. DATUM UIT BESTANDSNAAM HALEN ---
        file_date = ""
        date_match = re.search(r'(\d{4})-(\d{2})-(\d{2})', uploaded_file.name)
        if date_match:
            file_date = f"{date_match.group(3)}-{date_match.group(2)}-{date_match.group(1)}"
        else:
            date_match_2 = re.search(r'(\d{2})-(\d{2})-(\d{4})', uploaded_file.name)
            if date_match_2:
                file_date = date_match_2.group(0)

        # --- 2. RUWE DATA INLEZEN ---
        df_raw = pd.read_excel(uploaded_file, sheet_name=0, header=None)
        
        mask = df_raw.apply(lambda row: row.astype(str).str.strip().eq('Kamer').any(), axis=1)
        if not mask.any():
            st.error("Fout: Kan de kolom 'Kamer' niet vinden in dit bestand.")
            st.stop()
        
        header_row_idx = mask.idxmax()
        header_row = df_raw.iloc[header_row_idx].fillna('').astype(str).str.strip()
        
        expected_cols = ['Kamer', 'Gast(en)', 'Boeker', 'Total guests', 'Posted meals', 'Kind 4 - 11', 'Notities (gast)', 'Prijscode', 'MP Code']
        col_indices = []
        
        for expected in expected_cols:
            matches = header_row[header_row == expected]
            if not matches.empty:
                col_indices.append(matches.index[0])
            else:
                partial = header_row[header_row.str.contains(expected, case=False, regex=False)]
                if not partial.empty:
                    col_indices.append(partial.index[0])
                else:
                    st.error(f"Let op: Kolom '{expected}' niet gevonden in het bestand!")
                    st.stop()

        df = df_raw.iloc[header_row_idx + 1:, col_indices].copy()
        df.columns = expected_cols
        df = df.dropna(how='all')
        
        df = df[df['Kamer'].astype(str).str.match(r'^\d+$')]
        df['Kamer'] = pd.to_numeric(df['Kamer'], errors='coerce')
        df = df.dropna(subset=['Kamer'])
        df['Kamer'] = df['Kamer'].astype(int)
        
        df['Total guests'] = pd.to_numeric(df['Total guests'], errors='coerce').fillna(0).astype(int)
        df['Posted meals'] = pd.to_numeric(df['Posted meals'], errors='coerce').fillna(0).astype(int)
        df['Kind 4 - 11'] = pd.to_numeric(df['Kind 4 - 11'], errors='coerce').fillna(0).astype(int)
        
        df = df[(df['Kamer'] < 6000) & (df['Kamer'] != 5810)]
        
        for col in ['Gast(en)', 'Boeker', 'Notities (gast)', 'Prijscode']:
            df[col] = df[col].fillna('')
            
        df['MP_Standaard'] = df['MP Code'].astype(str).str.lower().replace({
            'ontbijt': 'Ontbijt', 'breakfast': 'Ontbijt',
            'lunch': 'Lunch',
            'diner': 'Diner', 'dinner': 'Diner'
        })
        
        # --- PENSION TYPE AFLEZEN / BEREKENEN ---
        df_unfiltered = df.copy()
        
        def get_pension_string(mp_list, prijs_list):
            mp_codes = [str(i).strip() for i in mp_list if pd.notna(i) and str(i).strip() != '']
            prijs_codes = [str(i).strip() for i in prijs_list if pd.notna(i) and str(i).strip() != '']
            all_codes = set([c.lower() for c in mp_codes + prijs_codes])
            
            if any(' hp ' in f" {c} " or 'hp' == c or 'half pension' in c or 'halfpension' in c for c in all_codes):
                return 'Half Pension (HP)'
            if any(' vp ' in f" {c} " or 'vp' == c or 'vol pension' in c or 'volpension' in c for c in all_codes):
                return 'Vol Pension (VP)'
            
            has_ontbijt = any('ontbijt' in c or 'breakfast' in c for c in all_codes)
            has_lunch = any('lunch' in c for c in all_codes)
            has_diner = any('diner' in c or 'dinner' in c for c in all_codes)
            
            if has_ontbijt and has_lunch and has_diner:
                return 'Vol Pension (VP)'
            elif (has_ontbijt and has_diner) or (has_ontbijt and has_lunch):
                return 'Half Pension (HP)'
                
            if len(mp_codes) > 0:
                return ', '.join(sorted(set(mp_codes)))
            return ''
            
        boeker_pension = df_unfiltered.groupby('Boeker').apply(
            lambda g: get_pension_string(g['MP Code'].tolist(), g['Prijscode'].tolist())
        ).reset_index(name='Pension')

        # --- 3. DYNAMISCHE KEUZE VAN MAALTIJDEN ---
        st.markdown("---")
        beschikbare_maaltijden = ['Ontbijt', 'Lunch', 'Diner']
        selected_meals = st.multiselect(
            "📌 Welke maaltijden wil je op deze lijst combineren?",
            beschikbare_maaltijden,
            default=beschikbare_maaltijden
        )
        
        if not selected_meals:
            st.warning("Kies minstens één maaltijd om verder te gaan.")
            st.stop()
            
        combine_lists = st.checkbox("🔄 Voeg Het buffet en plad'O samen op één lijst", value=False)
            
        df = df[df['MP_Standaard'].isin(selected_meals)]
        
        if df.empty:
            st.error("Er is geen data gevonden voor de geselecteerde maaltijd(en).")
            st.stop()

        has_mp_code = len(selected_meals) == 1
        pivot_index = ['Kamer', 'Gast(en)', 'Boeker', 'Total guests', 'Kind 4 - 11', 'Notities (gast)', 'Prijscode']
        if has_mp_code:
            pivot_index.append('MP Code')

        df_pivot = pd.pivot_table(
            df,
            index=pivot_index,
            columns='MP_Standaard',
            values='Posted meals', 
            aggfunc='sum',
            fill_value=0
        ).reset_index()
        
        df_pivot.rename(columns={'Total guests': 'Guests', 'Kind 4 - 11': 'Kind -11'}, inplace=True)
        
        for meal in selected_meals:
            if meal not in df_pivot.columns:
                df_pivot[meal] = 0

        # --- AUTOMATISCHE GROEPSDETECTIE (> 18 PERSONEN ONDER DEZELFDE NAAM) ---
        boeker_clean_series = df_pivot['Boeker'].astype(str).str.strip().str.lower()
        boeker_totals = df_pivot[boeker_clean_series != ''].groupby(boeker_clean_series)['Guests'].sum()
        large_group_boekers = set(boeker_totals[boeker_totals > 18].index)
                
        # --- BEPAAL OF KINDER-KOLOM NODIG IS ---
        show_kind_11 = df_pivot['Kind -11'].sum() > 0
        
        kind_cols = []
        if show_kind_11:
            kind_cols.append('Kind -11')
            
        df_1300 = df_pivot[((df_pivot['Kamer'] >= 1000) & (df_pivot['Kamer'] < 2000)) | ((df_pivot['Kamer'] >= 3000) & (df_pivot['Kamer'] < 4000))]
        df_other = df_pivot[~(((df_pivot['Kamer'] >= 1000) & (df_pivot['Kamer'] < 2000)) | ((df_pivot['Kamer'] >= 3000) & (df_pivot['Kamer'] < 4000)))]
        
        # --- Live Overzicht Dashboard ---
        st.markdown("### 📊 Live Overzicht")
        cols = st.columns(len(selected_meals) + 1)
        cols[0].metric("👥 Totaal Gasten", df_pivot['Guests'].sum())
        for i, meal in enumerate(selected_meals):
            cols[i+1].metric(f"🍽️ {meal}", df_pivot[meal].sum())
        st.markdown("---")

        # --- 4. DYNAMISCHE EXCEL GENEREREN ---
        display_cols = ['Kamer', 'Gast(en)', 'Boeker', 'Guests'] + selected_meals + kind_cols + ['Notities (gast)', 'Prijscode']
        if has_mp_code:
            display_cols.append('MP Code')
            
        meal_indices = list(range(5, 5 + len(selected_meals)))
        current_idx = 5 + len(selected_meals)
            
        kind_idx = None
        if show_kind_11:
            kind_idx = current_idx
            current_idx += 1
            
        notities_idx = current_idx
        prijscode_idx = notities_idx + 1
        mp_code_idx = prijscode_idx + 1 if has_mp_code else None
        
        base_total = 145.77
        fixed_width = 6.20 + 30 + 7 + 30 
        meal_width = len(selected_meals) * 7
        kind_width = len(kind_cols) * 7
        mp_width = 7 if has_mp_code else 0
        notities_width = base_total - fixed_width - meal_width - kind_width - mp_width
        
        wb = Workbook()
        wb.remove(wb.active)
        
        # --- KLEUREN DEFINIËREN ---
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        zebra_fill_1 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        zebra_fill_2 = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")
        pink_fill = PatternFill(start_color="FFD2D2", end_color="FFD2D2", fill_type="solid")
        laborem_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")   # Lichtgroen
        katholiek_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid") # Lichtoranje
        darts_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")     # Geel voor Darts
        walkon_fill = PatternFill(start_color="D9C2F0", end_color="D9C2F0", fill_type="solid")    # Paars voor Walkon / Walk on Oostende
        allergy_fill = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid") 
        total_font = Font(bold=True)
        total_fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        
        allergy_keywords = ['allerg', 'gluten', 'lactose', 'vegan', 'vege', 'dieet', 'intoleran', 'halal', 'noten', 'pinda', 'zonder', 'vrij']
        walkon_pattern = r'walk[\s-]*on'
        plado_pattern = r"plad[\s'`’]?o"
        buffet_pattern = r"buffet"

        def format_sheet(ws, df_subset, sheet_title, is_first_sheet=False):
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0 
            
            ws.page_margins.left = 0.25
            ws.page_margins.right = 0.25
            ws.page_margins.top = 0.75
            ws.page_margins.bottom = 0.75
            ws.page_margins.header = 0.3
            ws.page_margins.footer = 0.3

            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=notities_idx)
            titel_tekst = f"Maaltijdlijsten - {', '.join(selected_meals).upper()}"
            if sheet_title == "Gecombineerde Lijst":
                titel_tekst = f"Gecombineerd - {', '.join(selected_meals).upper()}"
            
            title_cell = ws.cell(row=1, column=1, value=titel_tekst)
            title_cell.font = Font(bold=True, italic=True, underline="single", size=20)
            title_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            if has_mp_code:
                ws.merge_cells(start_row=1, start_column=prijscode_idx, end_row=1, end_column=mp_code_idx)
                
            date_cell = ws.cell(row=1, column=prijscode_idx, value=file_date)
            date_cell.font = Font(size=12)
            date_cell.alignment = Alignment(horizontal='right', vertical='center')
            
            ws.row_dimensions[1].height = 35 
            ws.append([])

            df_subset = df_subset.sort_values(by='Kamer')
            df_display = df_subset[display_cols].copy()
            
            rows = dataframe_to_rows(df_display, index=False, header=True)
            for r_idx, row in enumerate(rows, 1):
                ws.append(row)
                excel_row = ws.max_row
                
                prijscode_val = str(row[prijscode_idx - 1]).lower()
                boeker_val = str(row[2]).strip().lower()
                
                has_groep_in_prijscode = (r_idx > 1 and "groep" in prijscode_val)
                is_laborem = (r_idx > 1 and ("laborem" in boeker_val or "laborem" in prijscode_val))
                is_katholiek = (r_idx > 1 and ("katholiek onderwijs" in boeker_val or "katholiek onderwijs" in prijscode_val))
                is_darts = (r_idx > 1 and ("darts" in boeker_val or "darts" in prijscode_val))
                is_walkon = (r_idx > 1 and bool(re.search(walkon_pattern, prijscode_val)))
                is_majestic = (r_idx > 1 and ("majestic" in boeker_val or "majestic" in prijscode_val))
                is_large_group = (r_idx > 1 and boeker_val != '' and boeker_val in large_group_boekers)
                is_group = (r_idx > 1 and (has_groep_in_prijscode or is_majestic or is_large_group))
                
                if r_idx == 1:
                    current_fill = header_fill
                elif has_groep_in_prijscode:
                    current_fill = pink_fill
                elif is_laborem:
                    current_fill = laborem_fill
                elif is_katholiek:
                    current_fill = katholiek_fill
                elif is_darts:
                    current_fill = darts_fill
                elif is_walkon:
                    current_fill = walkon_fill
                elif is_group:
                    current_fill = pink_fill
                else:
                    current_fill = zebra_fill_1 if r_idx % 2 == 0 else zebra_fill_2
                
                for c_idx, cell in enumerate(ws[excel_row], 1):
                    cell.border = thin_border
                    cell.fill = current_fill
                    
                    if r_idx == 1:
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    else:
                        align_kwargs = {'vertical': 'center'}
                        if c_idx == 1: align_kwargs['horizontal'] = 'left'
                        elif c_idx == 4 or c_idx in meal_indices: align_kwargs['horizontal'] = 'center'
                        elif show_kind_11 and c_idx == kind_idx: align_kwargs['horizontal'] = 'center'
                        elif c_idx == notities_idx: 
                            align_kwargs['horizontal'] = 'center'
                            align_kwargs['wrap_text'] = True
                        elif has_mp_code and c_idx == mp_code_idx:
                            align_kwargs['horizontal'] = 'center'
                            
                        cell.alignment = Alignment(**align_kwargs)

                        if c_idx == notities_idx and pd.notna(row[notities_idx - 1]):
                            notitie_tekst = str(row[notities_idx - 1]).lower()
                            if any(keyword in notitie_tekst for keyword in allergy_keywords):
                                cell.fill = allergy_fill
                                cell.font = Font(bold=True)
            
            max_row = ws.max_row + 1
            max_col = mp_code_idx if has_mp_code else prijscode_idx
            
            ws.cell(row=max_row, column=1, value="TOTAAL").font = total_font
            ws.cell(row=max_row, column=4, value=df_subset['Guests'].sum()).font = total_font
            ws.cell(row=max_row, column=4).alignment = Alignment(horizontal='center', vertical='center')
            
            for m_idx in meal_indices:
                meal_name = selected_meals[m_idx - 5]
                meal_tot = df_subset[meal_name].sum()
                ws.cell(row=max_row, column=m_idx, value=meal_tot).font = total_font
                ws.cell(row=max_row, column=m_idx).alignment = Alignment(horizontal='center', vertical='center')
            
            if show_kind_11:
                ws.cell(row=max_row, column=kind_idx, value=df_subset['Kind -11'].sum()).font = total_font
                ws.cell(row=max_row, column=kind_idx).alignment = Alignment(horizontal='center', vertical='center')
            
            valid_totaal_cols = [1, 4] + meal_indices
            if show_kind_11: valid_totaal_cols.append(kind_idx)
            
            for c_idx in range(1, max_col + 1):
                cell = ws.cell(row=max_row, column=c_idx)
                if c_idx not in valid_totaal_cols: cell.value = ""
                cell.fill = total_fill
                cell.border = thin_border
            
            col_widths = {1: 6.20, 2: 30, 3: 30, 4: 7}
            for m_idx in meal_indices: col_widths[m_idx] = 7
            if show_kind_11: col_widths[kind_idx] = 7
                
            col_widths[notities_idx] = notities_width
            col_widths[prijscode_idx] = 30
            if has_mp_code: col_widths[mp_code_idx] = 7
            
            for col_idx, w in col_widths.items():
                ws.column_dimensions[get_column_letter(col_idx)].width = w
            ws.column_dimensions['B'].hidden = True

        if combine_lists:
            format_sheet(wb.create_sheet(title="Gecombineerde Lijst"), df_pivot, "Gecombineerde Lijst", is_first_sheet=True)
        else:
            format_sheet(wb.create_sheet(title="Het buffet"), df_1300, "Het buffet", is_first_sheet=True)
            format_sheet(wb.create_sheet(title="plad'O"), df_other, "plad'O", is_first_sheet=False)
        
        # --- DERDE TABBLAD: GROEPEN OVERZICHT MET PENSION ---
        ws_groepen = wb.create_sheet(title="Groepen Overzicht")
        ws_groepen.page_setup.orientation = ws_groepen.ORIENTATION_LANDSCAPE
        ws_groepen.page_setup.paperSize = ws_groepen.PAPERSIZE_A4
        ws_groepen.sheet_properties.pageSetUpPr.fitToPage = True
        ws_groepen.page_setup.fitToWidth = 1
        ws_groepen.page_setup.fitToHeight = 0
        ws_groepen.page_margins.left = 0.25
        ws_groepen.page_margins.right = 0.25
        ws_groepen.page_margins.top = 0.75
        ws_groepen.page_margins.bottom = 0.75
        ws_groepen.page_margins.header = 0.3
        ws_groepen.page_margins.footer = 0.3
        
        def add_group_summary_to_sheet(ws, title, df_subset, start_row):
            prijscode_lower = df_subset['Prijscode'].astype(str).str.lower()
            boeker_lower = df_subset['Boeker'].astype(str).str.strip().str.lower()
            
            df_groups = df_subset[
                prijscode_lower.str.contains('groep', na=False) | 
                boeker_lower.str.contains('laborem', na=False) |
                prijscode_lower.str.contains('laborem', na=False) |
                boeker_lower.str.contains('katholiek onderwijs', na=False) |
                prijscode_lower.str.contains('katholiek onderwijs', na=False) |
                boeker_lower.str.contains('darts', na=False) |
                prijscode_lower.str.contains('darts', na=False) |
                boeker_lower.str.contains('majestic', na=False) |
                prijscode_lower.str.contains('majestic', na=False) |
                prijscode_lower.str.contains(walkon_pattern, regex=True, na=False) |
                ((boeker_lower != '') & (boeker_lower.isin(large_group_boekers)))
            ].copy()
            
            if df_groups.empty:
                ws.cell(row=start_row, column=1, value=f"{title} - GEEN GROEPEN").font = Font(bold=True, size=12)
                return start_row + 2
            
            ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12)
            
            df_groups_prijs_lower = df_groups['Prijscode'].astype(str).str.lower()
            
            groep_boekers = set(df_groups[df_groups_prijs_lower.str.contains('groep', na=False)]['Boeker'].astype(str))
            laborem_boekers = set(df_groups[df_groups_prijs_lower.str.contains('laborem', na=False)]['Boeker'].astype(str))
            katholiek_boekers = set(df_groups[df_groups_prijs_lower.str.contains('katholiek onderwijs', na=False)]['Boeker'].astype(str))
            darts_boekers = set(df_groups[df_groups_prijs_lower.str.contains('darts', na=False)]['Boeker'].astype(str))
            walkon_boekers = set(df_groups[df_groups_prijs_lower.str.contains(walkon_pattern, regex=True, na=False)]['Boeker'].astype(str))
            
            headers = ["Boeker", "Pension", "Guests"] + selected_meals + kind_cols
            for col_num, header_title in enumerate(headers, 1):
                cell = ws.cell(row=start_row+1, column=col_num, value=header_title)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            group_summary = df_groups.groupby('Boeker', as_index=False)[['Guests'] + selected_meals + kind_cols].sum()
            
            group_summary = pd.merge(group_summary, boeker_pension, on='Boeker', how='left')
            group_summary['Pension'] = group_summary['Pension'].fillna('')
            
            r = start_row + 2
            for idx, grp_row in group_summary.iterrows():
                boeker_naam = str(grp_row['Boeker'])
                is_groep_grp = boeker_naam in groep_boekers
                is_laborem_grp = "laborem" in boeker_naam.lower() or boeker_naam in laborem_boekers
                is_katholiek_grp = "katholiek onderwijs" in boeker_naam.lower() or boeker_naam in katholiek_boekers
                is_darts_grp = "darts" in boeker_naam.lower() or boeker_naam in darts_boekers
                is_walkon_grp = boeker_naam in walkon_boekers
                
                if is_groep_grp:
                    row_fill = zebra_fill_1 if idx % 2 == 0 else zebra_fill_2
                elif is_laborem_grp:
                    row_fill = laborem_fill
                elif is_katholiek_grp:
                    row_fill = katholiek_fill
                elif is_darts_grp:
                    row_fill = darts_fill
                elif is_walkon_grp:
                    row_fill = walkon_fill
                else:
                    row_fill = zebra_fill_1 if idx % 2 == 0 else zebra_fill_2
                
                ws.cell(row=r, column=1, value=grp_row['Boeker']).border = thin_border
                ws.cell(row=r, column=1).fill = row_fill
                
                ws.cell(row=r, column=2, value=grp_row['Pension']).border = thin_border
                ws.cell(row=r, column=2).fill = row_fill
                ws.cell(row=r, column=2).alignment = Alignment(horizontal='center', vertical='center')
                
                for m_idx, col_name in enumerate(['Guests'] + selected_meals + kind_cols, 3):
                    c = ws.cell(row=r, column=m_idx, value=grp_row[col_name])
                    c.border = thin_border
                    c.fill = row_fill
                    c.alignment = Alignment(horizontal='center', vertical='center')
                r += 1
            
            ws.cell(row=r, column=1, value="TOTAAL").font = total_font
            ws.cell(row=r, column=1).fill = total_fill
            ws.cell(row=r, column=1).border = thin_border
            
            ws.cell(row=r, column=2, value="").fill = total_fill
            ws.cell(row=r, column=2).border = thin_border
            
            for m_idx, col_name in enumerate(['Guests'] + selected_meals + kind_cols, 3):
                c = ws.cell(row=r, column=m_idx, value=group_summary[col_name].sum())
                c.font = total_font
                c.fill = total_fill
                c.border = thin_border
                c.alignment = Alignment(horizontal='center', vertical='center')
            
            return r + 3

        next_row = 1
        titel_toevoeging = " + ".join(selected_meals).upper()
        
        if combine_lists:
            next_row = add_group_summary_to_sheet(ws_groepen, f"ALLE GROEPEN ({titel_toevoeging})", df_pivot, next_row)
        else:
            next_row = add_group_summary_to_sheet(ws_groepen, f"GROEPEN: HET BUFFET ({titel_toevoeging})", df_1300, next_row)
            add_group_summary_to_sheet(ws_groepen, f"GROEPEN: PLAD'O ({titel_toevoeging})", df_other, next_row)

        # --- APARTE KOLOMMEN VOOR ZAALWISSELS OP BASIS VAN NOTITIES ---
        last_group_col = 3 + len(selected_meals) + len(kind_cols)
        spacer_col = last_group_col + 1
        naar_plado_col = last_group_col + 2
        naar_buffet_col = last_group_col + 3

        df_naar_plado = df_1300[
            df_1300['Notities (gast)'].astype(str).str.lower().str.contains(plado_pattern, regex=True, na=False)
        ].groupby('Kamer', as_index=False)['Guests'].sum().sort_values('Kamer')

        df_naar_buffet = df_other[
            df_other['Notities (gast)'].astype(str).str.lower().str.contains(buffet_pattern, regex=True, na=False)
        ].groupby('Kamer', as_index=False)['Guests'].sum().sort_values('Kamer')

        kamers_naar_plado = [(int(row['Kamer']), int(row['Guests'])) for _, row in df_naar_plado.iterrows()]
        kamers_naar_buffet = [(int(row['Kamer']), int(row['Guests'])) for _, row in df_naar_buffet.iterrows()]

        wissel_title = ws_groepen.cell(row=1, column=naar_plado_col, value="ZAALWISSELS (NOTITIES)")
        ws_groepen.merge_cells(start_row=1, start_column=naar_plado_col, end_row=1, end_column=naar_buffet_col)
        wissel_title.font = Font(bold=True, size=12)
        wissel_title.alignment = Alignment(horizontal='center', vertical='center')

        for col_num, col_header in [(naar_plado_col, "Naar plad'O (uit Buffet)"), (naar_buffet_col, "Naar Het buffet (uit plad'O)")]:
            c = ws_groepen.cell(row=2, column=col_num, value=col_header)
            c.font = header_font
            c.fill = header_fill
            c.border = thin_border
            c.alignment = Alignment(horizontal='center', vertical='center')

        max_wissel_rows = max(len(kamers_naar_plado), len(kamers_naar_buffet), 1)
        for i in range(max_wissel_rows):
            row_num = 3 + i
            row_fill = zebra_fill_1 if i % 2 == 0 else zebra_fill_2

            if i < len(kamers_naar_plado):
                kamer, pers = kamers_naar_plado[i]
                val_plado = f"{kamer} ({pers} pers.)"
            else:
                val_plado = "Geen" if i == 0 and not kamers_naar_plado else ""
            c_plado = ws_groepen.cell(row=row_num, column=naar_plado_col, value=val_plado)
            c_plado.fill = row_fill
            c_plado.border = thin_border
            c_plado.alignment = Alignment(horizontal='center', vertical='center')

            if i < len(kamers_naar_buffet):
                kamer, pers = kamers_naar_buffet[i]
                val_buffet = f"{kamer} ({pers} pers.)"
            else:
                val_buffet = "Geen" if i == 0 and not kamers_naar_buffet else ""
            c_buffet = ws_groepen.cell(row=row_num, column=naar_buffet_col, value=val_buffet)
            c_buffet.fill = row_fill
            c_buffet.border = thin_border
            c_buffet.alignment = Alignment(horizontal='center', vertical='center')

        wissel_total_row = 3 + max_wissel_rows
        for col_num, items in [(naar_plado_col, kamers_naar_plado), (naar_buffet_col, kamers_naar_buffet)]:
            aantal_kamers = len(items)
            totaal_pers = sum(pers for _, pers in items)
            kamer_label = "kamer" if aantal_kamers == 1 else "kamers"
            c_tot = ws_groepen.cell(row=wissel_total_row, column=col_num, value=f"Totaal: {aantal_kamers} {kamer_label} ({totaal_pers} pers.)")
            c_tot.font = total_font
            c_tot.fill = total_fill
            c_tot.border = thin_border
            c_tot.alignment = Alignment(horizontal='center', vertical='center')
        
        ws_groepen.column_dimensions['A'].width = 35
        ws_groepen.column_dimensions['B'].width = 20
        for i in range(1 + len(selected_meals) + len(kind_cols)):
            ws_groepen.column_dimensions[get_column_letter(3 + i)].width = 12
        ws_groepen.column_dimensions[get_column_letter(spacer_col)].width = 4
        ws_groepen.column_dimensions[get_column_letter(naar_plado_col)].width = 30
        ws_groepen.column_dimensions[get_column_letter(naar_buffet_col)].width = 30

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        st.download_button(
            label="📥 DOWNLOAD LIJSTEN",
            data=output,
            file_name=f"Lijsten_{uploaded_file.name}",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        
    except Exception as e:
        st.error(f"Er ging iets mis tijdens het verwerken: {e}")
