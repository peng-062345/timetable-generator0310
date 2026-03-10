import datetime
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side


def create_timetable(output_path: str = "timetable.xlsx"):
    # simpler schedule data provided by the user
    data = [
        ("09:00~09:30","報到","無"),
        ("09:30~09:40","開場致詞","王教授"),
        ("09:40~10:05","邁向6G 的AI-RAN及O-RAN 趨勢介紹","劉教授"),
        ("10:05~10:30","下世代B5G/6G專網應用與未來趨勢","陳教授"),
        ("10:30~10:50","Break","無"),
        ("10:50~11:20","從O-RAN到AI-RAN 智慧通訊的節能應用","教學團隊"),
        ("11:20~12:00","O-RAN環境和各模組化功能介紹","教學團隊"),
        ("12:00~13:30","Lunch","無"),
        ("13:30~14:00","O-RAN 的市場應用案例","教學團隊"),
        ("14:00~14:30","O-RAN OSC環境建置教學","教學團隊"),
        ("14:30~14:50","Break","無"),
        ("14:50~15:50","O-RAN OSC第三方應用程式 xApps建置教學","教學團隊"),
        ("15:50~16:30","現場討論時間","教學團隊"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "Schedule"

    # 样式
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # 標題
    ws["A1"] = "時間"
    ws["B1"] = "內容"
    ws["C1"] = "講者"

    # 欄寬
    ws.column_dimensions["A"].width = 15
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 20

    # 寫入資料並合併教學團隊
    i = 2
    while i <= len(data) + 1:
        time, content, speaker = data[i - 2]
        # 如果講者是 "無" → 合併內容+講者欄
        if speaker == "無" or speaker == "":
            ws.cell(row=i, column=1, value=time)
            ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
            ws.cell(row=i, column=2, value=content)
            i += 1
            continue

        # 如果講者是教學團隊 → 找連續教學團隊範圍
        if speaker == "教學團隊":
            start_row = i
            ws.cell(row=i, column=1, value=time)
            ws.cell(row=i, column=2, value=content)
            i += 1
            while i <= len(data) and data[i - 2][2] == "教學團隊":
                ws.cell(row=i, column=1, value=data[i - 2][0])
                ws.cell(row=i, column=2, value=data[i - 2][1])
                i += 1
            end_row = i - 1
            ws.merge_cells(start_row=start_row, start_column=3, end_row=end_row, end_column=3)
            ws.cell(row=start_row, column=3, value="教學團隊")
            continue

        # 一般課程
        ws.cell(row=i, column=1, value=time)
        ws.cell(row=i, column=2, value=content)
        ws.cell(row=i, column=3, value=speaker)
        i += 1

    # 套用格式
    for row in ws.iter_rows(min_row=1, max_row=len(data) + 1, min_col=1, max_col=3):
        for cell in row:
            cell.alignment = center
            cell.border = border

    # 儲存 Excel
    wb.save(output_path)
    print(f"Done! {output_path} 已生成")


if __name__ == "__main__":
    create_timetable()
