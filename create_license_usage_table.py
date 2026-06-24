from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ============================================================
# 83 variables d'exemple a remplacer par tes vraies variables.
# Les pourcentages doivent etre ecrits en decimal:
# 0.80 sera affiche 80% dans Excel.
# ============================================================

# Tableau 1 - External users (free)
external_users_active_account = 32
external_users_with_recent_connexion = 20
external_users_no_recent_connexion = 4
external_users_new_account_never_connected = 3
external_users_old_account_never_connected = 5
external_users_inactive_account = 8
external_users_total = 40
external_users_pct_account_active_inactive = 0.80
external_users_pct_really_used_account = 0.625

# Tableau 1 - ArianeGroup users (licence)
arianegroup_users_active_account = 175
arianegroup_users_with_recent_connexion = 139
arianegroup_users_no_recent_connexion = 18
arianegroup_users_new_account_never_connected = 7
arianegroup_users_old_account_never_connected = 11
arianegroup_users_inactive_account = 26
arianegroup_users_total = 201
arianegroup_users_pct_account_active_inactive = 0.8706
arianegroup_users_pct_really_used_account = 0.7943

# Tableau 1 - User
user_active_account = 124
user_with_recent_connexion = 96
user_no_recent_connexion = 14
user_new_account_never_connected = 6
user_old_account_never_connected = 8
user_inactive_account = 18
user_total = 142
user_pct_account_active_inactive = 0.8732
user_pct_really_used_account = 0.7742

# Tableau 1 - Manager
manager_active_account = 33
manager_with_recent_connexion = 28
manager_no_recent_connexion = 2
manager_new_account_never_connected = 1
manager_old_account_never_connected = 2
manager_inactive_account = 5
manager_total = 38
manager_pct_account_active_inactive = 0.8684
manager_pct_really_used_account = 0.8485

# Tableau 1 - Admin
admin_active_account = 13
admin_with_recent_connexion = 11
admin_no_recent_connexion = 1
admin_new_account_never_connected = 0
admin_old_account_never_connected = 1
admin_inactive_account = 2
admin_total = 15
admin_pct_account_active_inactive = 0.8667
admin_pct_really_used_account = 0.8462

# Tableau 1 - Owner
owner_active_account = 5
owner_with_recent_connexion = 4
owner_no_recent_connexion = 1
owner_new_account_never_connected = 0
owner_old_account_never_connected = 0
owner_inactive_account = 1
owner_total = 6
owner_pct_account_active_inactive = 0.8333
owner_pct_really_used_account = 0.80

# Tableau 1 - Total
total_active_account = 207
total_with_recent_connexion = 159
total_no_recent_connexion = 22
total_new_account_never_connected = 10
total_old_account_never_connected = 16
total_inactive_account = 34
total_total = 241
total_pct_account_active_inactive = 0.8589
total_pct_really_used_account = 0.7681

# Tableau 2 - Distribution of workspaces by active users
workspace_counter_1 = 1
workspace_counter_2 = 2
workspace_counter_3 = 3
workspace_counter_4 = 4
workspace_counter_5 = 5
workspace_counter_6 = 6

workspace_arianegroup_users_1 = 76
workspace_arianegroup_users_2 = 48
workspace_arianegroup_users_3 = 26
workspace_arianegroup_users_4 = 15
workspace_arianegroup_users_5 = 7
workspace_arianegroup_users_6 = 3

workspace_external_users_1 = 17
workspace_external_users_2 = 8
workspace_external_users_3 = 4
workspace_external_users_4 = 2
workspace_external_users_5 = 1
workspace_external_users_6 = 0

# Tableau 3 - Moyennes
average_workspace_per_arianegroup_users = 2.3
average_workspace_per_external_users = 1.8


OUTPUT_PATH = (
    Path(__file__).resolve().parent
    / "outputs"
    / f"{datetime.now().strftime('%y%m%d')}_stats.xlsx"
)


VALUES_BY_CELL = {
    # Tableau 1
    "C6": external_users_active_account,
    "D6": external_users_with_recent_connexion,
    "E6": external_users_no_recent_connexion,
    "F6": external_users_new_account_never_connected,
    "G6": external_users_old_account_never_connected,
    "H6": external_users_inactive_account,
    "I6": external_users_total,
    "J6": external_users_pct_account_active_inactive,
    "K6": external_users_pct_really_used_account,
    "C7": arianegroup_users_active_account,
    "D7": arianegroup_users_with_recent_connexion,
    "E7": arianegroup_users_no_recent_connexion,
    "F7": arianegroup_users_new_account_never_connected,
    "G7": arianegroup_users_old_account_never_connected,
    "H7": arianegroup_users_inactive_account,
    "I7": arianegroup_users_total,
    "J7": arianegroup_users_pct_account_active_inactive,
    "K7": arianegroup_users_pct_really_used_account,
    "C8": user_active_account,
    "D8": user_with_recent_connexion,
    "E8": user_no_recent_connexion,
    "F8": user_new_account_never_connected,
    "G8": user_old_account_never_connected,
    "H8": user_inactive_account,
    "I8": user_total,
    "J8": user_pct_account_active_inactive,
    "K8": user_pct_really_used_account,
    "C9": manager_active_account,
    "D9": manager_with_recent_connexion,
    "E9": manager_no_recent_connexion,
    "F9": manager_new_account_never_connected,
    "G9": manager_old_account_never_connected,
    "H9": manager_inactive_account,
    "I9": manager_total,
    "J9": manager_pct_account_active_inactive,
    "K9": manager_pct_really_used_account,
    "C10": admin_active_account,
    "D10": admin_with_recent_connexion,
    "E10": admin_no_recent_connexion,
    "F10": admin_new_account_never_connected,
    "G10": admin_old_account_never_connected,
    "H10": admin_inactive_account,
    "I10": admin_total,
    "J10": admin_pct_account_active_inactive,
    "K10": admin_pct_really_used_account,
    "C11": owner_active_account,
    "D11": owner_with_recent_connexion,
    "E11": owner_no_recent_connexion,
    "F11": owner_new_account_never_connected,
    "G11": owner_old_account_never_connected,
    "H11": owner_inactive_account,
    "I11": owner_total,
    "J11": owner_pct_account_active_inactive,
    "K11": owner_pct_really_used_account,
    "C12": total_active_account,
    "D12": total_with_recent_connexion,
    "E12": total_no_recent_connexion,
    "F12": total_new_account_never_connected,
    "G12": total_old_account_never_connected,
    "H12": total_inactive_account,
    "I12": total_total,
    "J12": total_pct_account_active_inactive,
    "K12": total_pct_really_used_account,
    # Tableau 2
    "C16": workspace_counter_1,
    "D16": workspace_counter_2,
    "E16": workspace_counter_3,
    "F16": workspace_counter_4,
    "G16": workspace_counter_5,
    "H16": workspace_counter_6,
    "C17": workspace_arianegroup_users_1,
    "D17": workspace_arianegroup_users_2,
    "E17": workspace_arianegroup_users_3,
    "F17": workspace_arianegroup_users_4,
    "G17": workspace_arianegroup_users_5,
    "H17": workspace_arianegroup_users_6,
    "C18": workspace_external_users_1,
    "D18": workspace_external_users_2,
    "E18": workspace_external_users_3,
    "F18": workspace_external_users_4,
    "G18": workspace_external_users_5,
    "H18": workspace_external_users_6,
    # Tableau 3
    "E21": average_workspace_per_arianegroup_users,
    "E22": average_workspace_per_external_users,
}

PERCENT_CELLS = {
    "J6",
    "K6",
    "J7",
    "K7",
    "J8",
    "K8",
    "J9",
    "K9",
    "J10",
    "K10",
    "J11",
    "K11",
    "J12",
    "K12",
}


def apply_outer_border(ws, cell_range, side):
    rows = list(ws[cell_range])
    for row_index, row in enumerate(rows):
        for column_index, cell in enumerate(row):
            border = cell.border
            cell.border = Border(
                left=side if column_index == 0 else border.left,
                right=side if column_index == len(row) - 1 else border.right,
                top=side if row_index == 0 else border.top,
                bottom=side if row_index == len(rows) - 1 else border.bottom,
            )


def apply_style(ws):
    thin = Side(style="hair", color="8A8A8A")
    outline = Side(style="thin", color="000000")
    light_fill = PatternFill("solid", fgColor="F1F6FA")
    white_fill = PatternFill("solid", fgColor="FFFFFF")

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B4"

    column_widths = {
        "A": 4,
        "B": 35,
        "C": 10.5,
        "D": 16,
        "E": 16,
        "F": 18,
        "G": 18,
        "H": 12,
        "I": 10,
        "J": 19,
        "K": 19,
    }
    for column, width in column_widths.items():
        ws.column_dimensions[column].width = width

    row_heights = {
        1: 40,
        4: 22,
        5: 34,
        6: 21,
        7: 21,
        8: 20,
        9: 20,
        10: 20,
        11: 20,
        12: 21,
        14: 36,
        16: 20,
        17: 20,
        18: 20,
        21: 20,
        22: 20,
    }
    for row, height in row_heights.items():
        ws.row_dimensions[row].height = height

    ws.merge_cells("B1:K1")
    ws["B1"] = "Use of licences by internal and external users"
    ws["B1"].font = Font(name="Calibri", size=18)
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("B4:B5")
    ws.merge_cells("C4:G4")
    ws.merge_cells("H4:H5")
    ws.merge_cells("I4:I5")
    ws.merge_cells("J4:J5")
    ws.merge_cells("K4:K5")

    ws["B4"] = "Role"
    ws["C4"] = "Active account"
    ws["H4"] = "Inactive account"
    ws["I4"] = "Total"
    ws["J4"] = "% account active / inactive"
    ws["K4"] = "% really used account\n(based on active one)"

    sub_headers = {
        "C5": "Active account",
        "D5": "With recent connexion (< 2\nmonth)",
        "E5": "No recent connexion\n(> 2 month)",
        "F5": "New account never connected\n(< 2 months)",
        "G5": "Old account never connected\n(> 2 months)",
    }
    for cell_ref, value in sub_headers.items():
        ws[cell_ref] = value

    role_labels = {
        "B6": "External users (free)",
        "B7": "ArianeGroup users (licence)",
        "B8": "    User",
        "B9": "    Manager",
        "B10": "    Admin",
        "B11": "    Owner",
        "B12": "Total",
    }
    for cell_ref, value in role_labels.items():
        ws[cell_ref] = value

    ws.merge_cells("B14:H14")
    ws["B14"] = "Distribution of workspaces by active users"
    ws["B14"].font = Font(name="Calibri", size=18)
    ws["B14"].alignment = Alignment(horizontal="center", vertical="center")

    workspace_labels = {
        "B16": "Workspace counter",
        "B17": "ArianeGroup users",
        "B18": "External users",
    }
    for cell_ref, value in workspace_labels.items():
        ws[cell_ref] = value

    ws.merge_cells("B21:D21")
    ws.merge_cells("B22:D22")

    average_labels = {
        "B21": "Average number of workspace per ArianeGroup users",
        "B22": "Average number of workspace per External users",
    }
    for cell_ref, value in average_labels.items():
        ws[cell_ref] = value

    for cell_ref, value in VALUES_BY_CELL.items():
        ws[cell_ref] = value

    for row in ws.iter_rows(min_row=1, max_row=22, min_col=1, max_col=11):
        for cell in row:
            cell.font = Font(name="Calibri", size=10)
            cell.fill = white_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws["B1"].font = Font(name="Calibri", size=18)
    ws["B14"].font = Font(name="Calibri", size=18)

    for row in ws["B4:K5"]:
        for cell in row:
            cell.font = Font(name="Calibri", size=9, bold=True)
            cell.fill = light_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["A4"].fill = white_fill
    ws["A5"].fill = white_fill

    for cell_ref in ["D5", "E5", "F5", "G5"]:
        ws[cell_ref].font = Font(name="Calibri", size=8, bold=True, italic=True)

    for cell_ref in ["J4", "K4"]:
        ws[cell_ref].font = Font(name="Calibri", size=8, bold=True)
    ws["J4"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    ws["K4"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    bold_cells = [
        "B4",
        "C4",
        "C5",
        "D5",
        "E5",
        "F5",
        "G5",
        "H4",
        "I4",
        "J4",
        "K4",
        "B6",
        "C6",
        "H6",
        "I6",
        "J6",
        "K6",
        "B7",
        "C7",
        "H7",
        "I7",
        "J7",
        "K7",
        "B12",
        "C12",
        "H12",
        "I12",
        "J12",
        "K12",
        "B16",
        "C16",
        "D16",
        "E16",
        "F16",
        "G16",
        "H16",
        "B17",
        "B18",
        "B21",
        "B22",
    ]
    for cell_ref in bold_cells:
        ws[cell_ref].font = Font(name="Calibri", size=10, bold=True)

    ws["I4"].font = Font(name="Calibri", size=12, bold=True)

    large_value_cells = [
        "C6",
        "C7",
        "C12",
        "H6",
        "H7",
        "H12",
        "I6",
        "I7",
        "I12",
        "J6",
        "J7",
        "J12",
        "K6",
        "K7",
        "K12",
    ]
    for cell_ref in large_value_cells:
        ws[cell_ref].font = Font(name="Calibri", size=12, bold=True)

    for cell_ref in ["B6", "B7", "B12"]:
        ws[cell_ref].font = Font(name="Calibri", size=12, bold=True)

    for cell_ref in ["D5", "E5", "F5", "G5"]:
        ws[cell_ref].font = Font(name="Calibri", size=8, bold=True, italic=True)
    for cell_ref in ["J4", "K4"]:
        ws[cell_ref].font = Font(name="Calibri", size=8, bold=True)

    for cell_ref in ["B6", "B7", "B12"]:
        ws[cell_ref].alignment = Alignment(horizontal="left", vertical="center")

    for cell_ref in ["B8", "B9", "B10", "B11"]:
        ws[cell_ref].alignment = Alignment(horizontal="left", vertical="center", indent=4)

    for cell_ref in ["B21", "B22"]:
        ws[cell_ref].font = Font(name="Calibri", size=10, bold=True)
        ws[cell_ref].alignment = Alignment(horizontal="left", vertical="center")

    for row in ws["B16:B18"]:
        for cell in row:
            cell.fill = light_fill
    for row in ws["C16:H16"]:
        for cell in row:
            cell.fill = light_fill
    ws["B21"].fill = light_fill
    ws["B22"].fill = light_fill

    for cell_ref in VALUES_BY_CELL:
        ws[cell_ref].alignment = Alignment(horizontal="center", vertical="center")
        if cell_ref in PERCENT_CELLS:
            ws[cell_ref].number_format = "0%"
        else:
            ws[cell_ref].number_format = "#,##0.0" if cell_ref in {"E21", "E22"} else "#,##0"

    for cell_range in ["B4:K12", "B16:H18", "B21:E22"]:
        for row in ws[cell_range]:
            for cell in row:
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                cell.alignment = Alignment(
                    horizontal=cell.alignment.horizontal or "center",
                    vertical="center",
                    wrap_text=cell.alignment.wrap_text,
                    indent=cell.alignment.indent,
                )
        apply_outer_border(ws, cell_range, outline)

    for cell_ref in ["B6", "B7", "B12"]:
        ws[cell_ref].alignment = Alignment(horizontal="left", vertical="center")
    for cell_ref in ["B8", "B9", "B10", "B11"]:
        ws[cell_ref].alignment = Alignment(horizontal="left", vertical="center", indent=4)
    for cell_ref in ["B21", "B22"]:
        ws[cell_ref].alignment = Alignment(horizontal="left", vertical="center")

    for col in range(1, 12):
        ws.cell(row=1, column=col).fill = white_fill

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.15
    ws.page_margins.right = 0.15
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25
    ws.print_area = "B1:K22"


def create_workbook(output_path=OUTPUT_PATH):
    if len(VALUES_BY_CELL) != 83:
        raise ValueError(f"Le mapping doit contenir 83 valeurs, pas {len(VALUES_BY_CELL)}.")

    wb = Workbook()
    ws = wb.active
    ws.title = "Licence usage"

    apply_style(ws)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


if __name__ == "__main__":
    generated_file = create_workbook()
    print(f"Fichier Excel cree: {generated_file}")
