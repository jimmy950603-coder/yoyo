import openpyxl
from openpyxl.styles import Alignment, Border, Side


def create_timetable(filename="timetable.xlsx"):
    # define time slots and weekdays
    times = [
        "09:00~10:00",
        "10:00~11:00",
        "11:00~12:00",
        "12:00~13:00",
        "13:00~14:00",
        "14:00~15:00",
        "15:00~16:00",
        "16:00~17:00",
    ]
    days = ["週一", "週二", "週三", "週四", "週五"]

    # build a workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # header row
    ws.cell(row=1, column=1, value="時間")
    for col, day in enumerate(days, start=2):
        ws.cell(row=1, column=col, value=day)

    # fill time column
    for row, t in enumerate(times, start=2):
        ws.cell(row=row, column=1, value=t)

    # schedule entries: (day_index, start_row, end_row, text)
    # day_index: monday=0
    schedule = [
        (1, 2, 4, "工程數學\n郭慶祥教授"),  # Tue 09-12 spans rows 2-4
        (1, 5, 7, "雲端化無線存取網路實務\n劉恩成教授"),  # Tue 13-16
        (2, 2, 4, "電子學\n吳長洲教授"),  # Wed 09-12
        (3, 5, 7, "資料結構\n邱機平教授"),  # Thu 13-16
    ]

    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for day_idx, start, end, text in schedule:
        col = day_idx + 2
        if start == end:
            ws.cell(row=start, column=col, value=text)
        else:
            ws.merge_cells(start_row=start, start_column=col, end_row=end, end_column=col)
            ws.cell(row=start, column=col, value=text)
        # apply styles to all involved cells
        for r in range(start, end + 1):
            cell = ws.cell(row=r, column=col)
            cell.alignment = align
            cell.border = border

    # style headers and time column
    for col in range(1, len(days) + 2):
        cell = ws.cell(row=1, column=col)
        cell.alignment = align
        cell.border = border
    for row in range(2, len(times) + 2):
        cell = ws.cell(row=row, column=1)
        cell.alignment = align
        cell.border = border

    # set column widths moderately
    ws.column_dimensions['A'].width = 15
    for i in range(2, len(days) + 2):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 25

    wb.save(filename)


if __name__ == "__main__":
    create_timetable()
