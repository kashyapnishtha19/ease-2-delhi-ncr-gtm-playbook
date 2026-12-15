import urllib.parse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


def gmaps_url(query: str) -> str:
    return "https://www.google.com/maps/search/?api=1&query=" + urllib.parse.quote_plus(query)


CLINICS = [
    # Tier 1 (10 clinics: 5 Gurgaon, 5 South Delhi)
    (
        "NCR-01",
        "Fortis Memorial Research Institute (FMRI) — Dept. of Mental Health (Sector 44)",
        "Gurgaon",
        "Psychiatry",
        "Tier 1",
        "Treatment-Resistant Depression & Severe OCD",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        "https://www.fortishealthcare.com/india/fortis-memorial-research-institute-in-gurgaon",
    ),
    (
        "NCR-02",
        "Medanta – The Medicity — Dept. of Psychiatry & Sleep Sciences (Sector 38)",
        "Gurgaon",
        "Psychiatry",
        "Tier 1",
        "Drug–Device Synergy (SSRI Adjunct & Sleep)",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        "https://www.medanta.org/hospitals-near-me/gurugram-hospital",
    ),
    (
        "NCR-03",
        "Artemis Hospital — Mental Health & Behavioral Sciences (Sector 51)",
        "Gurgaon",
        "Psychiatry",
        "Tier 1",
        "Severe Anxiety & Mood Disorders",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        gmaps_url("Artemis Hospital Sector 51 Gurgaon"),
    ),
    (
        "NCR-04",
        "Sukoon Health — Psychiatric & De-addiction Hospital (Sector 56)",
        "Gurgaon",
        "Psychiatry",
        "Tier 1",
        "Clinician-Supervised At-Home Step-Down Care",
        "In-Person Drop-in",
        "High: 150+",
        "Not Contacted",
        "https://www.sukoonhealth.com/",
    ),
    (
        "NCR-05",
        "HCAH Neuro Rehab Center (Sector 51)",
        "Gurgaon",
        "Neurology",
        "Tier 1",
        "Post-Stroke Cognitive & Motor Rehab (AIIMS RCT)",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        "https://www.hcah.in/",
    ),
    (
        "NCR-06",
        "Max Super Speciality Hospital — Behavioral Sciences (Saket)",
        "South Delhi",
        "Psychiatry",
        "Tier 1",
        "Geriatric Psychiatry & Complex Mood Disorders",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        "https://www.maxhealthcare.in/hospital-network/max-super-speciality-hospital-saket",
    ),
    (
        "NCR-07",
        "MindfulTMS Neurocare (Greater Kailash Part I)",
        "South Delhi",
        "Psychiatry",
        "Tier 1",
        "At-Home tDCS Maintenance Post-rTMS",
        "In-Person Drop-in",
        "High: 150+",
        "Not Contacted",
        "https://www.mindfultms.in/",
    ),
    (
        "NCR-08",
        "VIMHANS — Vidyasagar Institute of Mental Health & Neuro Sciences (Nehru Nagar)",
        "South Delhi",
        "Neurology",
        "Tier 1",
        "Post-Stroke & Neuro-Psychiatric Rehab",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        "https://www.vimhans.com/",
    ),
    (
        "NCR-09",
        "IBS Hospital — Institute of Brain & Spine (Lajpat Nagar III)",
        "South Delhi",
        "Neurology",
        "Tier 1",
        "Non-Invasive Post-Stroke & Neuro Recovery",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        "https://www.ibshospitals.com/",
    ),
    (
        "NCR-10",
        "Indraprastha Apollo Hospitals — Dept. of Psychiatry (Sarita Vihar)",
        "South Delhi",
        "Psychiatry",
        "Tier 1",
        "Treatment-Resistant Depression & Severe OCD",
        "LinkedIn + Email",
        "High: 150+",
        "Not Contacted",
        "https://www.apollohospitals.com/delhi/",
    ),
    # Tier 2 (12 clinics: 6 Gurgaon, 6 South Delhi)
    (
        "NCR-11",
        "Aumya Mental Health — Dr. Shambhavi Jaiman (DLF Phase I)",
        "Gurgaon",
        "Psychiatry",
        "Tier 2",
        "Drug-Free Anxiety & Mood Care",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Aumya Mental Health Dr Shambhavi Jaiman DLF Phase 1 Gurgaon"),
    ),
    (
        "NCR-12",
        "Amaha Mental Health Centre — Dr. Shivam Gupta (Sector 28 / DLF)",
        "Gurgaon",
        "Psychiatry",
        "Tier 2",
        "At-Home tDCS + Pre/Post EEG Tracking",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Amaha Mental Health Centre Sector 28 Gurgaon"),
    ),
    (
        "NCR-13",
        "Mansthali / Dr. Jyoti Kapoor Clinic (Sector 45)",
        "Gurgaon",
        "Psychiatry",
        "Tier 2",
        "Postpartum & Perinatal Depression",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Dr Jyoti Kapoor Mansthali Sector 45 Gurgaon"),
    ),
    (
        "NCR-14",
        "ARS Holistic Wellness — Dr. Ragashree M.R. (Sushant Lok I / Sector 43)",
        "Gurgaon",
        "Psychiatry",
        "Tier 2",
        "Severe OCD & Geriatric Care",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("ARS Holistic Wellness Sushant Lok 1 Gurgaon"),
    ),
    (
        "NCR-15",
        "Mind Does Not Matter — Dr. Vikas Khanna (Sushant Lok I)",
        "Gurgaon",
        "Psychiatry",
        "Tier 2",
        "SSRI-Adjunct Depression Care",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Dr Vikas Khanna Mind Does Not Matter Sushant Lok 1 Gurgaon"),
    ),
    (
        "NCR-16",
        "Athena Behavioral Health (Sector 47)",
        "Gurgaon",
        "De-addiction / Rehab",
        "Tier 2",
        "Addiction Craving & Relapse Prevention",
        "In-Person Drop-in",
        "Med: 60–150",
        "Not Contacted",
        "https://www.athenabhs.com/",
    ),
    (
        "NCR-17",
        "Mindful Centre for Mental Health — Dr. Priyanka Gautam (Saket)",
        "South Delhi",
        "Psychiatry",
        "Tier 2",
        "Depression & De-addiction Adjunct",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Mindful Centre for Mental Health Dr Priyanka Gautam Saket Delhi"),
    ),
    (
        "NCR-18",
        "Emoneeds Mental Health Clinic — Dr. Aanchal Miglani (Greater Kailash I)",
        "South Delhi",
        "Psychiatry",
        "Tier 2",
        "At-Home Anxiety & Stress Protocol",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Emoneeds Greater Kailash 1 New Delhi"),
    ),
    (
        "NCR-19",
        "Physicians Oasis Health — Dr. Vikrant Mittal (Greater Kailash II)",
        "South Delhi",
        "Psychiatry",
        "Tier 2",
        "Geriatric Psychiatry & Deep TMS Step-Down",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Physicians Oasis Health Dr Vikrant Mittal Greater Kailash 2 Delhi"),
    ),
    (
        "NCR-20",
        "Tulasi Psychiatrist Clinic — Dr. Gorav Gupta (Hauz Khas)",
        "South Delhi",
        "De-addiction / Rehab",
        "Tier 2",
        "Alcohol & Substance Craving Reduction",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        "https://www.tulasihealthcare.com/",
    ),
    (
        "NCR-21",
        "Rejuvenate Mind Neuro-Psychiatry — Dr. Pankaj Kumar Verma (Green Park)",
        "South Delhi",
        "Psychiatry",
        "Tier 2",
        "Severe OCD & Neuro-Psychiatric Care",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Rejuvenate Mind Dr Pankaj Kumar Verma Green Park Delhi"),
    ),
    (
        "NCR-22",
        "Centre for Behavioural Sciences (CBS) — Dr. Kushal Jain (Lajpat Nagar IV)",
        "South Delhi",
        "Psychiatry",
        "Tier 2",
        "OCD, Depression & Addiction Craving",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        gmaps_url("Centre for Behavioural Sciences Dr Kushal Jain Lajpat Nagar 4 Delhi"),
    ),
    # Tier 3 (8 clinics: 4 Gurgaon, 4 South Delhi — OB-GYN & Geriatric Care)
    (
        "NCR-23",
        "CK Birla Hospital — Women's Health & Dr. Astha Dayal (DLF Phase I / Sec 51)",
        "Gurgaon",
        "Women's Health / OB-GYNE",
        "Tier 3",
        "Drug-free Pregnancy & Postpartum Anxiety",
        "In-Person Drop-in",
        "Med: 60–150",
        "Not Contacted",
        "https://www.ckbhospital.com/",
    ),
    (
        "NCR-24",
        "Nestlings Gynaecology & Fertility — Dr. Manju Dagar (Sector 31 / 55)",
        "Gurgaon",
        "Women's Health / OB-GYNE",
        "Tier 3",
        "Drug-free Early Pregnancy Anxiety",
        "WhatsApp + Call",
        "Low: <60",
        "Not Contacted",
        gmaps_url("Nestlings Gynaecology Dr Manju Dagar Sector 31 Gurgaon"),
    ),
    (
        "NCR-25",
        "Samvedna Senior Care (Sushant Lok / Sector 57)",
        "Gurgaon",
        "Geriatric Care",
        "Tier 3",
        "Geriatric Insomnia & Cognitive Decline",
        "LinkedIn + Email",
        "Low: <60",
        "Not Contacted",
        "https://www.samvednacare.com/",
    ),
    (
        "NCR-26",
        "Epoch Elder Care (Sector 40 / DLF Phase)",
        "Gurgaon",
        "Geriatric Care",
        "Tier 3",
        "Drug-Free Geriatric Anxiety & Dementia Care",
        "LinkedIn + Email",
        "Low: <60",
        "Not Contacted",
        "https://www.epocheldercare.com/",
    ),
    (
        "NCR-27",
        "Cloudnine Hospital — Dr. Neha Khandelwal (Kailash Colony)",
        "South Delhi",
        "Women's Health / OB-GYNE",
        "Tier 3",
        "Drug-free Postpartum & Perinatal Care",
        "WhatsApp + Call",
        "Med: 60–150",
        "Not Contacted",
        "https://www.drnehakhandelwal.com/",
    ),
    (
        "NCR-28",
        "The Rosewalk Hospital & Risaa IVF — Dr. Rita Bakshi (Panchsheel Park / Green Park)",
        "South Delhi",
        "Women's Health / OB-GYNE",
        "Tier 3",
        "Fertility & Pregnancy Stress (SSRI-Free)",
        "In-Person Drop-in",
        "Med: 60–150",
        "Not Contacted",
        "https://www.cloudninecare.com/",  # Wait: let's replace with exact Rosewalk/IFC or Google Maps!
    ),
    (
        "NCR-29",
        "Vardaan Senior Citizen Care (Malviya Nagar)",
        "South Delhi",
        "Geriatric Care",
        "Tier 3",
        "Geriatric Insomnia & Mild Cognitive Decline",
        "LinkedIn + Email",
        "Low: <60",
        "Not Contacted",
        "https://www.vardaanseniorliving.com/",
    ),
    (
        "NCR-30",
        "Kriti Elder Care (South Delhi)",
        "South Delhi",
        "Geriatric Care",
        "Tier 3",
        "Home-Based Geriatric Anxiety & Dementia Support",
        "WhatsApp + Call",
        "Low: <60",
        "Not Contacted",
        "https://www.kritieldercare.com/",
    ),
]

# Fix NCR-28 link to exact Dr. Rita Bakshi / Rosewalk search or official IFC link
CLINICS[27] = (
    "NCR-28",
    "The Rosewalk Hospital & Risaa IVF — Dr. Rita Bakshi (Panchsheel Park / Green Park)",
    "South Delhi",
    "Women's Health / OB-GYNE",
    "Tier 3",
    "Fertility & Pregnancy Stress (SSRI-Free)",
    "In-Person Drop-in",
    "Med: 60–150",
    "Not Contacted",
    "https://www.internationalfertilitycentre.com/",
)


def build_workbook(output_path: str) -> None:
    wb = Workbook()

    # Fonts & Colors
    font_family = "Calibri"
    navy_fill = PatternFill("solid", fgColor="1B365D")
    subhdr_fill = PatternFill("solid", fgColor="2C5282")
    zebra_fill = PatternFill("solid", fgColor="F7FAFC")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    total_fill = PatternFill("solid", fgColor="EDF2F7")
    accent_fill = PatternFill("solid", fgColor="EBF8FF")

    tier_fills = {
        "Tier 1": PatternFill("solid", fgColor="FED7D7"),
        "Tier 2": PatternFill("solid", fgColor="FEFCBF"),
        "Tier 3": PatternFill("solid", fgColor="C6F6D5"),
    }
    tier_fonts = {
        "Tier 1": Font(name=font_family, size=10, bold=True, color="9B2C2C"),
        "Tier 2": Font(name=font_family, size=10, bold=True, color="975A16"),
        "Tier 3": Font(name=font_family, size=10, bold=True, color="22543D"),
    }

    thin_side = Side(border_style="thin", color="CBD5E0")
    med_bottom = Side(border_style="medium", color="2C5282")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(top=thin_side, bottom=med_bottom, left=thin_side, right=thin_side)

    header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    title_font = Font(name=font_family, size=15, bold=True, color="1B365D")
    section_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    body_font = Font(name=font_family, size=10, color="1A202C")
    bold_font = Font(name=font_family, size=10, bold=True, color="1A202C")
    link_font = Font(name=font_family, size=10, color="2B6CB0", underline="single")
    note_font = Font(name=font_family, size=9, italic=True, color="4A5568")

    # =========================================================
    # TAB 1: Clinic_Database
    # =========================================================
    ws1 = wb.active
    ws1.title = "Clinic_Database"
    ws1.views.sheetView[0].showGridLines = True

    headers = [
        "Clinic_ID",
        "Doctor / Clinic Name",
        "City / Micro-Market",
        "Specialty Focus",
        "Priority Tier",
        "Clinical Wedge",
        "Outreach Channel",
        "Est. Monthly Patient Volume",
        "Funnel Stage",
        "Source / Contact Link",
    ]

    ws1.append(headers)
    ws1.row_dimensions[1].height = 28
    for col_idx in range(1, len(headers) + 1):
        c = ws1.cell(row=1, column=col_idx)
        c.font = header_font
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = cell_border

    for row_offset, row_data in enumerate(CLINICS, start=2):
        ws1.append(list(row_data))
        ws1.row_dimensions[row_offset].height = 24
        row_fill = zebra_fill if row_offset % 2 == 0 else white_fill

        for col_idx in range(1, len(headers) + 1):
            cell = ws1.cell(row=row_offset, column=col_idx)
            cell.font = bold_font if col_idx == 1 else body_font
            cell.fill = row_fill
            cell.border = cell_border
            if col_idx in (1, 3, 5, 8, 9):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            # Tier badge styling
            if col_idx == 5:
                tier_val = row_data[4]
                cell.fill = tier_fills[tier_val]
                cell.font = tier_fonts[tier_val]

            # Clickable URL in Col J
            if col_idx == 10:
                url = row_data[9]
                cell.hyperlink = url
                cell.font = link_font

    # Data Validation for Funnel Stage (Col I)
    dv_stage = DataValidation(
        type="list",
        formula1='"Not Contacted,Message Sent,Replied,Demo Booked,Pilot Live"',
        allow_blank=False,
    )
    ws1.add_data_validation(dv_stage)
    dv_stage.add("I2:I31")

    # Data Validation for Priority Tier (Col E)
    dv_tier = DataValidation(type="list", formula1='"Tier 1,Tier 2,Tier 3"', allow_blank=False)
    ws1.add_data_validation(dv_tier)
    dv_tier.add("E2:E31")

    # Freeze top row and add AutoFilter
    ws1.freeze_panes = "A2"
    ws1.auto_filter.ref = "A1:J31"

    col_widths_1 = {
        1: 12,
        2: 52,
        3: 18,
        4: 24,
        5: 14,
        6: 38,
        7: 20,
        8: 22,
        9: 18,
        10: 46,
    }
    for col_idx, width in col_widths_1.items():
        ws1.column_dimensions[get_column_letter(col_idx)].width = width

    # =========================================================
    # TAB 2: Funnel_Summary
    # =========================================================
    ws2 = wb.create_sheet(title="Funnel_Summary")
    ws2.views.sheetView[0].showGridLines = True

    ws2["A1"] = "EASE 2.0 Delhi-NCR GTM — Funnel & Territory Summary Dashboard"
    ws2["A1"].font = title_font
    ws2.row_dimensions[1].height = 28

    ws2["A2"] = "Live rollup linked to Clinic_Database!A2:J31 (All 30 clinics staged as Day-1 Ready)"
    ws2["A2"].font = note_font
    ws2.row_dimensions[2].height = 18

    def style_table_header(ws, row_num, headers_list, start_col=1):
        ws.row_dimensions[row_num].height = 24
        for idx, h in enumerate(headers_list):
            c = ws.cell(row=row_num, column=start_col + idx, value=h)
            c.font = section_font
            c.fill = subhdr_fill
            c.alignment = Alignment(horizontal="center" if idx > 0 else "left", vertical="center", wrap_text=True)
            c.border = cell_border

    # --- Section 1: Count Clinics per Tier ---
    ws2["A4"] = "1. Priority Tier Distribution (Formula: COUNTIF)"
    ws2["A4"].font = Font(name=font_family, size=12, bold=True, color="1B365D")
    style_table_header(ws2, 5, ["Priority Tier", "Clinic Count", "% of Pipeline", "Targeting Logic / Wedge"])

    tier_rows = [
        ("Tier 1", '=COUNTIF(Clinic_Database!E2:E31, "Tier 1")', "=B6/$B$9", "High-volume multi-specialty hospitals, psychiatry chains & neuro-rehab"),
        ("Tier 2", '=COUNTIF(Clinic_Database!E2:E31, "Tier 2")', "=B7/$B$9", "Established independent psychiatrists & de-addiction clinics"),
        ("Tier 3", '=COUNTIF(Clinic_Database!E2:E31, "Tier 3")', "=B8/$B$9", "Niche wedges: OB-GYN (pregnancy/postpartum) & geriatric care"),
    ]
    for i, (t_name, f_cnt, f_pct, desc) in enumerate(tier_rows, start=6):
        ws2.row_dimensions[i].height = 22
        c1 = ws2.cell(row=i, column=1, value=t_name)
        c2 = ws2.cell(row=i, column=2, value=f_cnt)
        c3 = ws2.cell(row=i, column=3, value=f_pct)
        c4 = ws2.cell(row=i, column=4, value=desc)
        c1.fill = tier_fills[t_name]
        c1.font = tier_fonts[t_name]
        c2.font = bold_font
        c3.font = body_font
        c4.font = body_font
        c2.number_format = "#,##0"
        c3.number_format = "0.0%"
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        for col in (c1, c2, c3, c4):
            col.border = cell_border

    ws2.row_dimensions[9].height = 22
    for col_idx, val in enumerate(["Total Pipeline", "=SUM(B6:B8)", "=SUM(C6:C8)", "30 Verified Delhi-NCR Clinics"], start=1):
        c = ws2.cell(row=9, column=col_idx, value=val)
        c.font = bold_font
        c.fill = total_fill
        c.border = total_border
        c.alignment = Alignment(horizontal="center" if col_idx in (2, 3) else "left", vertical="center")
        if col_idx == 2:
            c.number_format = "#,##0"
        if col_idx == 3:
            c.number_format = "0.0%"

    # --- Section 2: City x Priority Tier Breakdown (COUNTIFS) ---
    ws2["A11"] = "2. City × Priority Tier Matrix (Formula: COUNTIFS)"
    ws2["A11"].font = Font(name=font_family, size=12, bold=True, color="1B365D")
    style_table_header(ws2, 12, ["City / Micro-Market", "Tier 1", "Tier 2", "Tier 3", "City Total"])

    cities = ["Gurgaon", "South Delhi"]
    for idx, city in enumerate(cities, start=13):
        ws2.row_dimensions[idx].height = 22
        c_city = ws2.cell(row=idx, column=1, value=city)
        c_t1 = ws2.cell(row=idx, column=2, value=f'=COUNTIFS(Clinic_Database!C2:C31, "{city}", Clinic_Database!E2:E31, "Tier 1")')
        c_t2 = ws2.cell(row=idx, column=3, value=f'=COUNTIFS(Clinic_Database!C2:C31, "{city}", Clinic_Database!E2:E31, "Tier 2")')
        c_t3 = ws2.cell(row=idx, column=4, value=f'=COUNTIFS(Clinic_Database!C2:C31, "{city}", Clinic_Database!E2:E31, "Tier 3")')
        c_tot = ws2.cell(row=idx, column=5, value=f"=SUM(B{idx}:D{idx})")
        c_city.font = bold_font
        c_city.alignment = Alignment(horizontal="left", vertical="center")
        c_city.border = cell_border
        for col in (c_t1, c_t2, c_t3, c_tot):
            col.font = bold_font if col == c_tot else body_font
            col.number_format = "#,##0"
            col.alignment = Alignment(horizontal="center", vertical="center")
            col.border = cell_border

    ws2.row_dimensions[15].height = 22
    city_totals = ["Total", "=SUM(B13:B14)", "=SUM(C13:C14)", "=SUM(D13:D14)", "=SUM(E13:E14)"]
    for col_idx, val in enumerate(city_totals, start=1):
        c = ws2.cell(row=15, column=col_idx, value=val)
        c.font = bold_font
        c.fill = total_fill
        c.border = total_border
        c.alignment = Alignment(horizontal="center" if col_idx > 1 else "left", vertical="center")
        if col_idx > 1:
            c.number_format = "#,##0"

    # --- Section 3: Specialty Breakdown (COUNTIF) ---
    ws2["A17"] = "3. Specialty Focus Breakdown (Formula: COUNTIF)"
    ws2["A17"].font = Font(name=font_family, size=12, bold=True, color="1B365D")
    style_table_header(ws2, 18, ["Specialty Focus", "Clinic Count", "% Share", "Primary EASE 2.0 Clinical Wedge"])

    specialties = [
        ("Psychiatry", "Severe OCD, Treatment-Resistant Depression, SSRI Adjunct"),
        ("Neurology", "Post-Stroke Cognitive & Motor Rehab (AIIMS Delhi RCT)"),
        ("De-addiction / Rehab", "Alcohol & Substance Craving Reduction, Relapse Prevention"),
        ("Women's Health / OB-GYNE", "Drug-free Early Pregnancy & Postpartum Anxiety (75% Remission)"),
        ("Geriatric Care", "Geriatric Insomnia & Mild Cognitive Decline (SSRI-Intolerant)"),
    ]
    for offset, (spec, wedge) in enumerate(specialties, start=19):
        ws2.row_dimensions[offset].height = 22
        c1 = ws2.cell(row=offset, column=1, value=spec)
        c2 = ws2.cell(row=offset, column=2, value=f'=COUNTIF(Clinic_Database!D2:D31, "{spec}")')
        c3 = ws2.cell(row=offset, column=3, value=f"=B{offset}/$B$24")
        c4 = ws2.cell(row=offset, column=4, value=wedge)
        c1.font = bold_font
        c2.font = body_font
        c3.font = body_font
        c4.font = body_font
        c2.number_format = "#,##0"
        c3.number_format = "0.0%"
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        for col in (c1, c2, c3, c4):
            col.border = cell_border

    ws2.row_dimensions[24].height = 22
    for col_idx, val in enumerate(["Total", "=SUM(B19:B23)", "=SUM(C19:C23)", "5 Specialty Verticals Mapped"], start=1):
        c = ws2.cell(row=24, column=col_idx, value=val)
        c.font = bold_font
        c.fill = total_fill
        c.border = total_border
        c.alignment = Alignment(horizontal="center" if col_idx in (2, 3) else "left", vertical="center")
        if col_idx == 2:
            c.number_format = "#,##0"
        if col_idx == 3:
            c.number_format = "0.0%"

    # --- Section 4: Live Funnel Stage Tracker ---
    ws2["A26"] = "4. Live Outreach Funnel Tracker (Updates Automatically from Tab 1)"
    ws2["A26"].font = Font(name=font_family, size=12, bold=True, color="1B365D")
    style_table_header(ws2, 27, ["Funnel Stage", "Clinic Count", "% of Total", "Action Trigger"])

    stages = [
        ("Not Contacted", "Launch Day-1 WhatsApp Touch 1 / In-Person Drop-in"),
        ("Message Sent", "Execute Day-3 Follow-Up (Drug-Free Wedge) or Day-6 Breakup"),
        ("Replied", "Send 1-Page Specialty Case Study + Lock 10-Min Demo Slot"),
        ("Demo Booked", "Run Live 10-Min EASE 2.0 Demo + Pre/Post EEG Walkthrough"),
        ("Pilot Live", "Onboard First 15 At-Home / Clinic Patients (20-Session Protocol)"),
    ]
    for offset, (stg, action) in enumerate(stages, start=28):
        ws2.row_dimensions[offset].height = 22
        c1 = ws2.cell(row=offset, column=1, value=stg)
        c2 = ws2.cell(row=offset, column=2, value=f'=COUNTIF(Clinic_Database!I2:I31, "{stg}")')
        c3 = ws2.cell(row=offset, column=3, value=f"=B{offset}/$B$33")
        c4 = ws2.cell(row=offset, column=4, value=action)
        c1.font = bold_font
        c2.font = body_font
        c3.font = body_font
        c4.font = body_font
        c2.number_format = "#,##0"
        c3.number_format = "0.0%"
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        for col in (c1, c2, c3, c4):
            col.border = cell_border

    ws2.row_dimensions[33].height = 22
    for col_idx, val in enumerate(["Total Clinics Tracked", "=SUM(B28:B32)", "=SUM(C28:C32)", "Day-1 Ready Pipeline"], start=1):
        c = ws2.cell(row=33, column=col_idx, value=val)
        c.font = bold_font
        c.fill = total_fill
        c.border = total_border
        c.alignment = Alignment(horizontal="center" if col_idx in (2, 3) else "left", vertical="center")
        if col_idx == 2:
            c.number_format = "#,##0"
        if col_idx == 3:
            c.number_format = "0.0%"

    # --- Section 5: Projected 30-Day Conversion Funnel (Example Math) ---
    ws2["A35"] = "5. Projected 30-Day Conversion Funnel & Session Volume Model"
    ws2["A35"].font = Font(name=font_family, size=12, bold=True, color="1B365D")
    style_table_header(ws2, 36, ["Funnel Metric", "Projected Value", "Unit", "Formula / Assumption"])

    funnel_rows = [
        ("Target Clinics Outreach Pool", "=COUNTA(Clinic_Database!A2:A31)", "Clinics", "All 30 mapped Gurgaon & South Delhi clinics", "#,##0"),
        ("Target Positive Reply Rate", 0.25, "%", "Assumed 25% reply rate via Niche-Wedge WhatsApp + Tele-call", "0.0%"),
        ("Projected Clinic Replies / Demos", "=B37*B38", "Clinics", "=30 * 0.25 (7.5 clinics engaged)", "0.0"),
        ("Demo-to-Pilot Conversion Rate", 0.30, "%", "Assumed 30% of engaged clinics launch a pilot", "0.0%"),
        ("Projected New Clinics Onboarded (Exact)", "=B39*B40", "Clinics", "=Replies * 30% (2.25 clinics; ~2–3 pilots live in 30 days)", "0.00"),
        ("Conservative Integer Clinics Onboarded", "=ROUNDDOWN(B41, 0)", "Clinics", "Conservative whole-clinic count (2 clinics)", "#,##0"),
        ("Avg. Patients per Onboarded Clinic / Month", 15, "Patients", "15 active EASE 2.0 patients per clinic", "#,##0"),
        ("Standard Protocol Sessions per Patient", 20, "Sessions", "20-session clinician-supervised protocol", "#,##0"),
        ("Projected Monthly Sessions (Exact Model)", "=B41*B43*B44", "Sessions / Mo", "=Clinics * 15 patients * 20 sessions (675 sessions)", "#,##0"),
        ("Projected Monthly Sessions (Conservative)", "=B42*B43*B44", "Sessions / Mo", "=2 clinics * 15 patients * 20 sessions (600 sessions)", "#,##0"),
    ]

    for offset, (label, val, unit, note, num_fmt) in enumerate(funnel_rows, start=37):
        ws2.row_dimensions[offset].height = 22
        is_highlight = offset in (41, 45, 46)
        c1 = ws2.cell(row=offset, column=1, value=label)
        c2 = ws2.cell(row=offset, column=2, value=val)
        c3 = ws2.cell(row=offset, column=3, value=unit)
        c4 = ws2.cell(row=offset, column=4, value=note)
        for col in (c1, c2, c3, c4):
            col.fill = accent_fill if is_highlight else white_fill
            col.border = cell_border
        c1.font = bold_font if is_highlight else body_font
        c2.font = bold_font
        c3.font = body_font
        c4.font = note_font
        c2.number_format = num_fmt
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c4.alignment = Alignment(horizontal="left", vertical="center")

    col_widths_2 = {
        1: 42,
        2: 18,
        3: 16,
        4: 62,
        5: 16,
    }
    for col_idx, width in col_widths_2.items():
        ws2.column_dimensions[get_column_letter(col_idx)].width = width

    # =========================================================
    # TAB 3: 30_Day_Sprint_Plan (Territory Routing & Execution)
    # =========================================================
    ws3 = wb.create_sheet(title="30_Day_Sprint_Plan")
    ws3.views.sheetView[0].showGridLines = True

    ws3["A1"] = "EASE 2.0 Delhi-NCR — 30-Day Field Execution & Territory Sprint Plan"
    ws3["A1"].font = title_font
    ws3.row_dimensions[1].height = 28

    ws3["A2"] = "Clustered by geography from Marbles Health HQ (Udyog Vihar, Gurgaon) to minimize travel and maximize live 10-min demos"
    ws3["A2"].font = note_font
    ws3.row_dimensions[2].height = 18

    sprint_headers = [
        "Week",
        "Territory Cluster",
        "Target Clinic IDs",
        "Primary Action & Cadence",
        "Weekly Target KPI",
        "Experiment Tied",
    ]
    style_table_header(ws3, 4, sprint_headers)

    sprint_rows = [
        (
            "Week 1 (Days 1–7)",
            "Gurgaon Core (DLF Phase I, Sec 28, Sushant Lok, Sec 44/45/47)",
            "NCR-01 to NCR-03, NCR-11 to NCR-16",
            "Launch WhatsApp Touch 1 (Day 1) + Touch 2 (Day 3) + Touch 3 (Day 6) for Tier 2; LinkedIn + Receptionist calls for Tier 1; Drop-in at Athena & Sukoon.",
            "15 clinics contacted; 4+ replies; 3 demos booked",
            "Exp 1: Niche Wedge A/B Test (Cohort Wave 1)",
        ),
        (
            "Week 2 (Days 8–14)",
            "South Delhi Cluster A (Saket, Hauz Khas, Green Park, Panchsheel)",
            "NCR-06, NCR-17, NCR-20, NCR-21, NCR-28 to NCR-30",
            "Run South Delhi Tue/Thu field route: 10-min live demos with booked psychiatrists + in-person drop-in at Rosewalk & Saket clinics with 1-page clinical brief.",
            "30 total clinics contacted; 6+ demos completed; 1st pilot live",
            "Exp 1 Readout (Day 7+) & Exp 3 Prep",
        ),
        (
            "Week 3 (Days 15–21)",
            "South Delhi Cluster B (GK-I, GK-II, Lajpat Nagar, Nehru Nagar, Sarita Vihar) + Gurgaon Sec 51/56",
            "NCR-04, NCR-05, NCR-07 to NCR-10, NCR-18, NCR-19, NCR-22",
            "Onboard first 2–3 pilot clinics; launch OB-GYN Referral Card drop-ins (CK Birla, Nestlings, Dr. Neha Khandelwal); trigger Day 3/7/12 adherence nudges.",
            "2–3 Pilot Clinics Live; 15 OB-GYN referral cards placed",
            "Exp 2: Session 5–12 Adherence + Exp 3: OB-GYN Pilot",
        ),
        (
            "Week 4 (Days 22–30)",
            "Full Delhi-NCR Optimization & Founder Readout",
            "NCR-23 to NCR-27 + All Active Pilots",
            "Audit Session 10 EEG progress snapshots; interview any drop-off patients; synthesize Scale/Kill scorecard for Founders (Ramya & Lakshay).",
            "30+ active patients; 600–675 projected monthly sessions; Playbook v2",
            "Exp 2 & Exp 3 30-Day Readout & Scale Decision",
        ),
    ]

    for idx, row_vals in enumerate(sprint_rows, start=5):
        ws3.row_dimensions[idx].height = 48
        fill = zebra_fill if idx % 2 == 0 else white_fill
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws3.cell(row=idx, column=col_idx, value=val)
            c.font = bold_font if col_idx == 1 else body_font
            c.fill = fill
            c.border = cell_border
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws3.freeze_panes = "A5"
    for col_idx, width in {1: 20, 2: 34, 3: 24, 4: 48, 5: 30, 6: 30}.items():
        ws3.column_dimensions[get_column_letter(col_idx)].width = width

    # =========================================================
    # TAB 4: Experiment_Tracker (A/B & Cohort Scorecard)
    # =========================================================
    ws4 = wb.create_sheet(title="Experiment_Tracker")
    ws4.views.sheetView[0].showGridLines = True

    ws4["A1"] = "EASE 2.0 Growth Experiments — Live Scorecard & Scale/Kill Decision Engine"
    ws4["A1"].font = title_font
    ws4.row_dimensions[1].height = 28

    ws4["A2"] = "Pre-populated with baseline assumptions; overwrite Control / Variant actuals during execution to trigger automated Scale/Kill rules"
    ws4["A2"].font = note_font
    ws4.row_dimensions[2].height = 18

    exp_headers = [
        "Experiment",
        "Arm / Group",
        "Sample Size (N)",
        "Conversions / Outcomes",
        "Conversion Rate",
        "Relative Lift / Delta",
        "Scale / Kill Threshold",
        "Automated Decision",
    ]
    style_table_header(ws4, 4, exp_headers)

    # Experiment 1 rows (Rows 5-6)
    exp_data = [
        ("Exp 1: Niche Wedge WhatsApp A/B", "Group A (Control - Generic)", 20, 2, "=D5/C5", "-", "Baseline", "-", "0.0%"),
        ("Exp 1: Niche Wedge WhatsApp A/B", "Group B (Variant - Niche Case Study)", 20, 5, "=D6/C6", "=E6/E5", "Beat Control >= 1.5x & >= 10%", '=IF(AND(E6>=0.1, F6>=1.5), "SCALE: Lock Niche Playbook", "PIVOT: In-Person Drop-ins")', "0.00x"),
        ("Exp 2: Session 5-12 Adherence Loop", "Control (Standard Care)", 15, 8, "=D7/C7", "-", "Baseline >=15/20 sessions", "-", "0.0%"),
        ("Exp 2: Session 5-12 Adherence Loop", "Variant (Day 3/7/12 Nudges + Day 10 EEG)", 15, 11, "=D8/C8", "=E8-E7", "Lift >= +12.0% pts", '=IF(F8>=0.12, "SCALE: Roll Out Metro-Wide", "DIAGNOSE: Hardware vs Schedule")', "+0.0%;-0.0%;0.0%"),
        ("Exp 3: OB-GYN Co-Referral Pilot", "Gurgaon OB-GYN Clinics (15 Outreach)", 15, 4, "=D9/C9", 12, ">=3 Clinics & >=10 Leads in 30d", '=IF(AND(D9>=3, F9>=10), "SCALE: Tier-1 OB-GYN Playbook", "ITERATE: Referral Card Offer")', "0"),
    ]

    for row_idx, (exp_name, arm, n_val, conv, rate_f, lift_f, thresh, dec_f, lift_fmt) in enumerate(exp_data, start=5):
        ws4.row_dimensions[row_idx].height = 28
        is_variant = row_idx in (6, 8, 9)
        vals = [exp_name, arm, n_val, conv, rate_f, lift_f, thresh, dec_f]
        for col_idx, val in enumerate(vals, start=1):
            c = ws4.cell(row=row_idx, column=col_idx, value=val)
            c.fill = accent_fill if is_variant else white_fill
            c.border = cell_border
            c.font = bold_font if col_idx in (1, 8) else body_font
            c.alignment = Alignment(horizontal="center" if col_idx in (3, 4, 5, 6) else "left", vertical="center", wrap_text=True)
            if col_idx in (3, 4):
                c.number_format = "#,##0"
            if col_idx == 5:
                c.number_format = "0.0%"
            if col_idx == 6 and lift_f != "-":
                c.number_format = lift_fmt

    ws4["A11"] = "Note: Rows 5–9 currently show illustrative target scenarios; update Columns C, D, and F9 with live field data."
    ws4["A11"].font = note_font

    ws4.freeze_panes = "A5"
    for col_idx, width in {1: 30, 2: 34, 3: 15, 4: 20, 5: 16, 6: 18, 7: 28, 8: 32}.items():
        ws4.column_dimensions[get_column_letter(col_idx)].width = width

    wb.save(output_path)
    print(f"Saved workbook to {output_path}")


if __name__ == "__main__":
    build_workbook(r"C:\Users\nisht\.gemini\antigravity\scratch\marbles-health-gtm-playbook\EASE_2_0_Delhi_NCR_CRM.xlsx")
