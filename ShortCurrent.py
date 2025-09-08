import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill

def create_short_circuit_excel(filename):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "短路电流计算"

    headers = [
        ("参数名称", 20),
        ("数值", 15),
        ("单位", 10),
        ("说明", 40),
    ]
    data = [
        ("额定线电压 U_n", None, "V", "输入，例如 380"),
        ("变压器容量 S_tr", None, "kVA", "输入，变压器额定容量"),
        ("变压器阻抗百分比 %Z", None, "%", "输入，变压器铭牌阻抗"),
        ("线路长度 L", None, "m", "从变压器到故障点的电缆长度，输入（可选）"),
        ("线路单位电阻 R_per_km", None, "Ω/km", "电缆电阻，输入（可选）"),
        ("线路单位电抗 X_per_km", None, "Ω/km", "电缆电抗，输入（可选）"),
        ("线路阻抗 Z_line", None, "Ω", "自动计算：=L/1000*sqrt(R_per_km^2+X_per_km^2)"),
        ("变压器阻抗 Z_tr", None, "Ω", "自动计算：=U_n^2/(S_tr*1000)*%Z/100"),
        ("总阻抗 Z_total", None, "Ω", "线路阻抗 + 变压器阻抗"),
        ("短路电流 I_sc", None, "A", "计算：=U_n/(sqrt(3)*Z_total)"),
    ]

    # 写入表头
    for col_num, (header, width) in enumerate(headers, start=1):
        col_letter = get_column_letter(col_num)
        ws.column_dimensions[col_letter].width = width
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # 写入参数名称、单位和说明
    for row_num, (param, val, unit, desc) in enumerate(data, start=2):
        ws.cell(row=row_num, column=1, value=param)
        ws.cell(row=row_num, column=3, value=unit)
        ws.cell(row=row_num, column=4, value=desc)

    # 写入公式
    ws["B8"] = "=B5/1000*SQRT(POWER(B6,2)+POWER(B7,2))"  # 线路阻抗 Z_line
    ws["B9"] = "=POWER(B2,2)/(B3*1000)*B4/100"             # 变压器阻抗 Z_tr
    ws["B10"] = "=B8+B9"                                   # 总阻抗 Z_total
    ws["B11"] = "=B2/(SQRT(3)*B10)"                        # 短路电流 I_sc

    # 设置公式单元格右对齐
    for cell in ["B8", "B9", "B10", "B11"]:
        ws[cell].alignment = Alignment(horizontal="right")

    # 给输入单元格设置浅黄色背景方便区分
    input_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    input_cells = ["B2", "B3", "B4", "B5", "B6", "B7"]
    for cell in input_cells:
        ws[cell].fill = input_fill

    wb.save(filename)
    print(f"Excel 模板已生成：{filename}")

if __name__ == "__main__":
    create_short_circuit_excel("HVAC_短路电流计算模板.xlsx")
