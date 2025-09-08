import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill

def create_combined_short_circuit_excel(filename):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "短路电流计算"

    headers = [
        ("参数名称", 25),
        ("数值", 15),
        ("单位", 10),
        ("说明", 50),
    ]

    data = [
        ("额定线电压 U_n", None, "V", "输入，例如 380"),
        ("变压器容量 S_tr", None, "kVA", "输入，变压器额定容量"),
        ("变压器阻抗百分比 %Z", None, "%", "输入，变压器铭牌阻抗"),
        ("线路长度 L", None, "m", "输入（可选）"),
        ("线路单位电阻 R_per_km", None, "Ω/km", "输入（可选）"),
        ("线路单位电抗 X_per_km", None, "Ω/km", "输入（可选）"),
        ("线路阻抗 Z_line", None, "Ω", "自动计算：=L/1000*SQRT(R_per_km^2+X_per_km^2)"),
        ("三相变压器阻抗 Z_tr_3φ", None, "Ω", "自动计算：=U_n^2/(S_tr*1000)*%Z/100"),
        ("相电压 U_ph", None, "V", "自动计算：=U_n/SQRT(3)"),
        ("单相变压器阻抗 Z_tr_1φ", None, "Ω", "自动计算：=U_ph^2/(S_tr*1000)*%Z/100"),
        ("总阻抗 Z_total_3φ", None, "Ω", "Z_line + Z_tr_3φ"),
        ("总阻抗 Z_total_1φ", None, "Ω", "Z_line + Z_tr_1φ"),
        ("三相短路电流 I_sc_3φ", None, "A", "计算：=U_n/(SQRT(3)*Z_total_3φ)"),
        ("单相短路电流 I_sc_1φ", None, "A", "计算：=U_ph/Z_total_1φ"),
    ]

    # 写入表头
    for col_num, (header, width) in enumerate(headers, start=1):
        col_letter = get_column_letter(col_num)
        ws.column_dimensions[col_letter].width = width
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # 写入参数、单位和说明
    for row_num, (param, val, unit, desc) in enumerate(data, start=2):
        ws.cell(row=row_num, column=1, value=param)
        ws.cell(row=row_num, column=3, value=unit)
        ws.cell(row=row_num, column=4, value=desc)

    # 写入公式
    ws["B8"]  = "=B5/1000*SQRT(POWER(B6,2)+POWER(B7,2))"   # Z_line
    ws["B9"]  = "=POWER(B2,2)/(B3*1000)*B4/100"             # Z_tr_3φ
    ws["B10"] = "=B2/SQRT(3)"                               # U_ph
    ws["B11"] = "=POWER(B10,2)/(B3*1000)*B4/100"            # Z_tr_1φ
    ws["B12"] = "=B8+B9"                                    # Z_total_3φ
    ws["B13"] = "=B8+B11"                                   # Z_total_1φ
    ws["B14"] = "=B2/(SQRT(3)*B12)"                          # I_sc_3φ
    ws["B15"] = "=B10/B13"                                   # I_sc_1φ

    # 公式单元格右对齐
    for cell in ["B8","B9","B10","B11","B12","B13","B14","B15"]:
        ws[cell].alignment = Alignment(horizontal="right")

    # 输入单元格浅黄色
    input_cells = ["B2","B3","B4","B5","B6","B7"]
    fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    for cell in input_cells:
        ws[cell].fill = fill

    wb.save(filename)
    print(f"Excel 模板已生成：{filename}")


if __name__ == "__main__":
    create_combined_short_circuit_excel("HVAC_短路电流计算_三相+单相.xlsx")
