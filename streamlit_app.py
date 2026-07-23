import io
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st

st.set_page_config(
    page_title="ระบบบันทึกและสรุปยอดสินเชื่อ", page_icon="📊", layout="wide"
)

st.title("📊 ระบบบันทึกและสรุปยอดสินเชื่อประจำเดือน")
st.write(
    "กรอกข้อมูลการอนุมัติสินเชื่อรายวัน ดูผลสรุปแบบเรียลไทม์"
    " และดาวน์โหลดไฟล์ Excel รายงานผลฉบับมืออาชีพได้ทันที"
)

if "data" not in st.session_state:
    st.session_state.data = pd.DataFrame({
        "วันที่": [i for i in range(1, 32)],
        "ผ่าน": [0] * 31,
        "ไม่ผ่าน": [0] * 31,
        "รอผล": [0] * 31,
        "หมายเหตุ": [""] * 31,
    })

col_target, _ = st.columns([1, 2])
with col_target:
    target_pass = st.number_input(
        "🎯 เป้าหมายยอดผ่าน (รายการ):", min_value=1, value=100, step=10
    )

st.divider()
st.subheader("📝 ตารางบันทึกข้อมูลรายวัน")
edited_df = st.data_editor(
    st.session_state.data,
    num_rows="fixed",
    use_container_width=True,
    column_config={
        "วันที่": st.column_config.NumberColumn(disabled=True),
        "ผ่าน": st.column_config.NumberColumn(
            "ผ่าน (เคส)", min_value=0, step=1
        ),
        "ไม่ผ่าน": st.column_config.NumberColumn(
            "ไม่ผ่าน (เคส)", min_value=0, step=1
        ),
        "รอผล": st.column_config.NumberColumn(
            "รอผล (เคส)", min_value=0, step=1
        ),
        "หมายเหตุ": st.column_config.TextColumn("หมายเหตุ"),
    },
)

pass_cnt = int(edited_df["ผ่าน"].sum())
fail_cnt = int(edited_df["ไม่ผ่าน"].sum())
wait_cnt = int(edited_df["รอผล"].sum())
total_cnt = pass_cnt + fail_cnt + wait_cnt

st.divider()
st.subheader("📈 สรุปภาพรวมประจำเดือน")
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("ลูกค้ารวม", f"{total_cnt:,} ราย")
c2.metric(
    "ผ่าน",
    f"{pass_cnt:,} ราย",
    f"{(pass_cnt/total_cnt*100 if total_cnt>0 else 0):.1f}%",
)
c3.metric(
    "ไม่ผ่าน",
    f"{fail_cnt:,} ราย",
    f"{(fail_cnt/total_cnt*100 if total_cnt>0 else 0):.1f}%",
)
c4.metric(
    "รอผล",
    f"{wait_cnt:,} ราย",
    f"{(wait_cnt/total_cnt*100 if total_cnt>0 else 0):.1f}%",
)
c5.metric(
    "ทำได้จริง vs เป้าหมาย",
    f"{(pass_cnt/target_pass*100):.1f}%",
    f"{pass_cnt}/{target_pass}",
)


def generate_excel(df, target):
    wb = Workbook()
    ws = wb.active
    ws.title = "รายวัน"
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=11)
    bold_font = Font(name="Calibri", size=11, bold=True)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    headers = ["วันที่", "จำนวนลูกค้ารวม", "ผ่าน", "ไม่ผ่าน", "รอผล", "หมายเหตุ"]
    for i, h in enumerate(headers, 1):
        c = ws.cell(1, i, h)
        c.font, c.fill, c.border = header_font, header_fill, thin_border
        c.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

    for r_idx, row in df.iterrows():
        r = r_idx + 2
        ws.cell(r, 1, row["วันที่"]).alignment = Alignment(horizontal="center")
        ws.cell(r, 2, f"=SUM(C{r}:E{r})").alignment = Alignment(
            horizontal="center"
        )
        ws.cell(r, 3, row["ผ่าน"]).alignment = Alignment(horizontal="center")
        ws.cell(r, 4, row["ไม่ผ่าน"]).alignment = Alignment(horizontal="center")
        ws.cell(r, 5, row["รอผล"]).alignment = Alignment(horizontal="center")
        ws.cell(r, 6, row["หมายเหตุ"])
        for c in range(1, 7):
            ws.cell(r, c).border = thin_border
            ws.cell(r, c).font = data_font

    sumws = wb.create_sheet("สรุปรายเดือน")
    items = [
        ("ลูกค้ารวม", "=SUM(รายวัน!B2:B32)", "#,##0"),
        ("ผ่าน", "=SUM(รายวัน!C2:C32)", "#,##0"),
        ("ไม่ผ่าน", "=SUM(รายวัน!D2:D32)", "#,##0"),
        ("รอผล", "=SUM(รายวัน!E2:E32)", "#,##0"),
        ("% ผ่าน", "=IF(B2=0,0,B3/B2)", "0.00%"),
        ("% ไม่ผ่าน", "=IF(B2=0,0,B4/B2)", "0.00%"),
        ("% รอผล", "=IF(B2=0,0,B5/B2)", "0.00%"),
        ("เป้าหมายยอดผ่าน", target, "#,##0"),
        ("ทำได้จริง", "=B3", "#,##0"),
        ("% เทียบเป้า", "=IF(B9=0,0,B10/B9)", "0.00%"),
    ]

    for idx, (label, val, num_fmt) in enumerate(items, 1):
        c1, c2 = sumws.cell(idx, 1, label), sumws.cell(idx, 2, val)
        c1.font, c1.border = bold_font, thin_border
        c2.font, c2.border = data_font, thin_border
        c2.number_format = num_fmt

    for sheet in [ws, sumws]:
        sheet.views.sheetView[0].showGridLines = True
        for col in sheet.columns:
            max_len = max(
                sum(1.8 if ord(ch) > 127 else 1 for ch in str(cell.value or ""))
                for cell in col
            )
            sheet.column_dimensions[
                get_column_letter(col[0].column)
            ].width = max(max_len + 5, 14)

    chart = BarChart()
    chart.type, chart.style = "col", 10
    chart.title = "ภาพรวมผลการอนุมัติสินเชื่อ"
    data = Reference(sumws, min_col=2, min_row=3, max_row=5)
    cats = Reference(sumws, min_col=1, min_row=3, max_row=5)
    chart.add_data(data)
    chart.set_categories(cats)
    chart.legend = None
    if chart.series:
        chart.series[0].graphicalProperties.solidFill = "2E75B6"
    sumws.add_chart(chart, "D2")

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


excel_bytes = generate_excel(edited_df, target_pass)
st.divider()
st.download_button(
    label="📥 ดาวน์โหลดรายงานสรุปสินเชื่อ (Excel)",
    data=excel_bytes,
    file_name="แบบฟอร์มสรุปยอดสินเชื่อ_Professional.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)
