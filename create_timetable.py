from openpyxl import Workbook

# Data for the schedule
schedule = [
    ("09:00~09:30", "報到", "無"),
    ("09:30~09:40", "開場致詞", "王教授"),
    ("09:40~10:05", "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "劉教授"),
    ("10:05~10:30", "下世代B5G/6G專網應用與未來趨勢", "陳教授"),
    ("10:30~10:50", "Break", "無"),
    ("10:50~11:20", "從O-RAN到AI-RAN 智慧通訊的節能應用", "教學團隊"),
    ("11:20~12:00", "O-RAN環境和各模組化功能介紹", "教學團隊"),
    ("12:00~13:30", "Lunch", "無"),
    ("13:30~14:00", "O-RAN 的市場應用案例", "教學團隊"),
    ("14:00~14:30", "O-RAN OSC環境建置教學", "教學團隊"),
    ("14:30~14:50", "Break", "無"),
    ("14:50~15:50", "O-RAN OSC第三方應用程式 xApps建置教學", "教學團隊"),
    ("15:50~16:30", "現場討論時間", "教學團隊"),
]

# Create a workbook and select the active worksheet
wb = Workbook()
ws = wb.active
ws.title = "Schedule"

# Write header
ts = ["時間", "內容", "講者"]
ws.append(ts)

# Write schedule data
for row in schedule:
    ws.append(row)

# Save the workbook
wb.save("timetable.xlsx")

print("Excel file 'timetable.xlsx' has been created.")
