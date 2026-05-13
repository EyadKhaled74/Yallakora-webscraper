import requests
from bs4 import BeautifulSoup

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.styles import Alignment
from openpyxl.styles import PatternFill

import os


# ask user for the date
date = input("Enter date (YYYY-MM-DD): ")

url = f"https://www.yallakora.com/matches?date={date}"

headers = {
    "User-Agent": "Mozilla/5.0"
}

response = requests.get(url, headers=headers)

soup = BeautifulSoup(response.text, "html.parser")

matches_data = []


# get first 3 tournaments
championships = soup.find_all(
    "div",
    class_="matchCard"
)[:3]


for championship in championships:

    try:

        league_name = championship.find(
            "h2"
        ).text.strip()

        matches = championship.find_all(
            "div",
            class_="item"
        )

        for match in matches:

            team_a = match.find(
                "div",
                class_="teamA"
            ).text.strip()

            team_b = match.find(
                "div",
                class_="teamB"
            ).text.strip()

            result_section = match.find(
                "div",
                class_="MResult"
            )

            match_time = "---"
            result = "---"

            if result_section:

                score_spans = result_section.find_all(
                    "span",
                    class_="score"
                )

                time_span = result_section.find(
                    "span",
                    class_="time"
                )

                if len(score_spans) >= 2:

                    home_score = score_spans[0].text.strip()
                    away_score = score_spans[1].text.strip()

                    result = f"{home_score} - {away_score}"

                if time_span:

                    match_time = time_span.text.strip()

            matches_data.append({
                "Tournament": league_name,
                "Team A": team_a,
                "Team B": team_b,
                "Match Time": match_time,
                "Result": result
            })

    except:
        pass


wb = Workbook()

ws = wb.active

ws.title = "Matches"


# page title
ws.merge_cells("A1:E1")

ws["A1"] = "matches"

ws["A1"].font = Font(
    size=20,
    bold=True
)

ws["A1"].alignment = Alignment(
    horizontal="center"
)


headers = [
    "نوع البطولة",
    "الفريق الاول",
    "الفريق الثاني",
    "ميعاد المباراة",
    "النتيجة"
]


for col_num, header in enumerate(headers, 1):

    cell = ws.cell(
        row=2,
        column=col_num
    )

    cell.value = header

    cell.font = Font(
        bold=True,
        size=14
    )

    cell.fill = PatternFill(
        start_color="D9D9D9",
        end_color="D9D9D9",
        fill_type="solid"
    )

    cell.alignment = Alignment(
        horizontal="center"
    )


for row_num, match in enumerate(matches_data, 3):

    ws.cell(
        row=row_num,
        column=1,
        value=match["Tournament"]
    )

    ws.cell(
        row=row_num,
        column=2,
        value=match["Team A"]
    )

    ws.cell(
        row=row_num,
        column=3,
        value=match["Team B"]
    )

    ws.cell(
        row=row_num,
        column=4,
        value=match["Match Time"]
    )

    ws.cell(
        row=row_num,
        column=5,
        value=match["Result"]
    )


# adjust column width
column_widths = {
    "A": 30,
    "B": 25,
    "C": 25,
    "D": 20,
    "E": 15
}

for col, width in column_widths.items():
    ws.column_dimensions[col].width = width


excel_file = "yallakora_matches.xlsx"

wb.save(excel_file)

print("Excel file created successfully!")

os.startfile(excel_file)