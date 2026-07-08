# =====================================================
# IMPORT
# =====================================================

import os
import re
import pyodbc
import pandas as pd
import tkinter as tk

from tkinter import (
    filedialog,
    ttk,
    messagebox
)

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# =====================================================
# GOOGLE SHEET
# =====================================================

GOOGLE_SHEET_CSV = (
    "https://docs.google.com/spreadsheets/d/"
    "1SnkSQ9WMS53AiFnximuGDKykIK-VYiFK8A78qyRLaA0"
    "/export?format=csv&gid=538975050"
)

# =====================================================
# LOAD GOOGLE SHEET
# =====================================================

print("LOADING GOOGLE SHEET...")

df = pd.read_csv(
    GOOGLE_SHEET_CSV,
    low_memory=False
)

# =====================================================
# COLUMN
# =====================================================

device_col = df.columns[1]
run_col = df.columns[12]
date_col = df.columns[16]

# =====================================================
# DEVICE LIST
# =====================================================

device_list = sorted(

    df[device_col]
    .dropna()
    .astype(str)
    .str.strip()
    .unique()

)

# =====================================================
# TKINTER
# =====================================================

root = tk.Tk()

root.title(
    "SURVEY QC CHECKER"
)

root.geometry(
    "750x450"
)

selected_folder = tk.StringVar()

check_size_var = tk.BooleanVar(
    value=False
)

# =====================================================
# BROWSE
# =====================================================

def browse_folder():

    folder = filedialog.askdirectory(
        title="SELECT SURVEY DATE FOLDER"
    )

    if folder:

        selected_folder.set(
            folder
        )

# =====================================================
# POPUP
# =====================================================

def show_result_popup(
    result_text
):

    popup = tk.Toplevel(root)

    popup.title(
        "CHECK RESULT"
    )

    popup.geometry(
        "1200x850"
    )

    text_widget = tk.Text(

        popup,
        wrap="word",
        font=("Consolas", 10)

    )

    text_widget.pack(

        expand=True,
        fill="both"

    )

    text_widget.insert(
        "1.0",
        result_text
    )

    text_widget.config(
        state="disabled"
    )

# =====================================================
# GET FOLDER SIZE
# =====================================================

def get_folder_size(
    folder_path
):

    total_size = 0

    for dirpath, dirnames, filenames in os.walk(
        folder_path
    ):

        for f in filenames:

            fp = os.path.join(
                dirpath,
                f
            )

            if os.path.exists(fp):

                total_size += os.path.getsize(fp)

    gb_size = total_size / (1024**3)

    return round(gb_size, 2)


# =====================================================
# GET ROOT FOLDER SIZE
# =====================================================

def get_folder_size_gb(folder_path):

    total_size = 0

    try:

        for dirpath, _, filenames in os.walk(folder_path):

            for filename in filenames:

                try:

                    filepath = os.path.join(
                        dirpath,
                        filename
                    )

                    total_size += os.path.getsize(
                        filepath
                    )

                except:
                    pass

    except:
        pass

    return round(
        total_size / (1024**3),
        2
    )

# =====================================================
# MAIN CHECK
# =====================================================

def run_check():

    folder_path = selected_folder.get()

    if not folder_path:

        messagebox.showerror(
            "ERROR",
            "PLEASE SELECT FOLDER"
        )

        return

    device_name = device_combo.get()

    if not device_name:

        messagebox.showerror(
            "ERROR",
            "PLEASE SELECT DEVICE"
        )

        return

    check_file_size = (
        check_size_var.get()
    )

    device_lower = device_name.lower()

    is_lcms = (
        "lcms" in device_lower
    )

    is_tpl = (
        "tpl" in device_lower
    )

    fis_root = ""

    if is_lcms:

        fis_root = filedialog.askdirectory(
            title="SELECT LCMS ROOT FOLDER"
        )

        if not fis_root:
            return

    survey_date = os.path.basename(
        folder_path
    )

    target_folders = [
        "Data",
        "Photo",
        "Video",
        "ROW",
        "LCMS",
        "FIS"
    ]

    result_folder_summary = (
        "\n============================\n"
        "FOLDER SIZE SUMMARY\n"
        "============================\n"
    )

    folder_size_rows = []

    for folder_name in target_folders:

        folder_full_path = os.path.join(
            folder_path,
            folder_name
        )

        if os.path.exists(folder_full_path):

            size_gb = get_folder_size_gb(
                folder_full_path
            )

            folder_size_rows.append({
                "DATE": os.path.basename(folder_path),
                "FOLDER": folder_name,
                "SIZE_GB": size_gb
            })

            result_folder_summary += (
                f"{folder_name:<10}{size_gb} GB\n"
            )


    clean_date = (

        df[date_col]
        .astype(str)
        .str.replace("-", "")
        .str.replace("/", "")

    )

    df_filter = df[

        (
            df[device_col]
            .astype(str)
            .str.strip()
            == device_name
        )

        &

        (
            clean_date
            .str.contains(
                survey_date,
                na=False
            )
        )

    ]

    gg_runs = []

    for val in df_filter[
        run_col
    ].dropna():

        val = str(val)

        match = re.search(
            r"\d{8}_\d+",
            val
        )

        if match:

            gg_runs.append(
                match.group()
            )

    gg_runs = sorted(
        list(set(gg_runs))
    )

    # =================================================
    # FIND MDB
    # =================================================

    mdb_files = []

    for root_dir, dirs, files in os.walk(
        folder_path
    ):

        for file in files:

            if file.lower().endswith(
                ".mdb"
            ):

                full_path = os.path.join(
                    root_dir,
                    file
                )

                mdb_files.append(
                    full_path
                )

    mdb_run_map = {}

    for mdb_path in mdb_files:

        file_name = os.path.basename(
            mdb_path
        )

        match = re.search(
            r"\d{8}_\d+",
            file_name
        )

        if match:

            run_name = match.group()

            mdb_run_map[
                run_name
            ] = mdb_path

    # =================================================
    # RESULT
    # =================================================

    result_text = ""

    result_text += (
        "====================================\n"
    )

    result_text += (
        "SURVEY QC CHECKER\n"
    )

    result_text += (
        "====================================\n\n"
    )

    result_text += (
        f"DATE   : {survey_date}\n"
    )

    result_text += (
        f"DEVICE : {device_name}\n"
    )

    result_text += result_folder_summary

    # =================================================
    # REPORT ROW
    # =================================================

    report_rows = []

    speed_detail_rows = []

    iri_detail_rows = []

    # =================================================
    # RUN LOOP
    # =================================================

    for run_name in gg_runs:

        result_text += (
            f"\n====================================\n"
        )

        result_text += (
            f"RUN : {run_name}\n"
        )

        result_text += (
            f"====================================\n"
        )

        if run_name not in mdb_run_map:

            result_text += (
                "❌ MDB NOT FOUND\n"
            )

            report_rows.append({

                "DEVICE": device_name,
                "RUN": run_name,
                "CHECK": "MDB",
                "STATUS": "ERROR",
                "DETAIL": "MDB NOT FOUND"

            })

            continue

        mdb_path = mdb_run_map[
            run_name
        ]

        try:

            conn_str = (
                r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                rf"DBQ={mdb_path};"
            )

            conn = pyodbc.connect(
                conn_str
            )

            cursor = conn.cursor()

            tables = []

            for row in cursor.tables(
                tableType='TABLE'
            ):

                tables.append(
                    row.table_name
                )
                print("\n===== ALL TABLES =====")

                for t in tables:
                    print(t)

                print("======================\n")

            # =========================================
            # LINK_ID
            # =========================================

            result_text += (
                "\n[ LINK_ID CHECK ]\n"
            )

            keycode_table = (
                f"KeyCode_Raw_{run_name}"
            )

            if keycode_table in tables:

                query = (
                    f"SELECT link_id "
                    f"FROM [{keycode_table}] "
                    f"WHERE link_id IS NOT NULL"
                )

                df_link = pd.read_sql(
                    query,
                    conn
                )

                duplicate_link = (

                    df_link[
                        df_link["link_id"]
                        .duplicated()
                    ]

                )

                duplicate_count = len(
                    duplicate_link
                )

                if duplicate_count > 0:

                    result_text += (
                        f"⚠ DUPLICATE : "
                        f"{duplicate_count}\n"
                    )

                    report_rows.append({

                        "DEVICE": device_name,
                        "RUN": run_name,
                        "CHECK": "LINK_ID",
                        "STATUS": "WARNING",
                        "DETAIL": f"DUPLICATE {duplicate_count}"

                    })

                else:

                    result_text += (
                        "✔ LINK_ID OK\n"
                    )

            # =========================================
            # VIDEO TABLE
            # =========================================

            video_table = (
                f"Video_Processed_{run_name}_1_1"
            )

            if video_table not in tables:

                video_table = (
                    f"Video_Processed_{run_name}_1"
                )

            if video_table not in tables:

                result_text += (
                    "❌ VIDEO TABLE NOT FOUND\n"
                )

                report_rows.append({

                    "DEVICE": device_name,
                    "RUN": run_name,
                    "CHECK": "VIDEO TABLE",
                    "STATUS": "ERROR",
                    "DETAIL": "TABLE NOT FOUND"

                })

                continue

            query = (
                f"SELECT COUNT(*) "
                f"FROM [{video_table}]"
            )

            mdb_count = (

                pd.read_sql(
                    query,
                    conn
                )

                .iloc[0, 0]

            )

            # =========================================
            # TPL
            # =========================================

            if is_tpl:

                row_folder = os.path.join(

                    folder_path,
                    "ROW",
                    run_name,
                    "ROW-0"

                )

                if os.path.exists(
                    row_folder
                ):

                    jpg_files = [

                        f for f in os.listdir(
                            row_folder
                        )

                        if f.lower().endswith(
                            ".jpg"
                        )

                    ]

                    jpg_count = len(
                        jpg_files
                    )

                    diff = abs(
                        mdb_count - jpg_count
                    )

                    result_text += (
                        "\n[ IMAGE COUNT CHECK ]\n"
                    )

                    result_text += (
                        f"MDB ROW   : "
                        f"{mdb_count}\n"
                    )

                    result_text += (
                        f"JPG COUNT : "
                        f"{jpg_count}\n"
                    )

                    result_text += (
                        f"DIFF      : "
                        f"{diff}\n"
                    )

                    if diff == 0:

                        result_text += (
                            "✔ IMAGE MATCH\n"
                        )

                    else:

                        result_text += (
                            "❌ IMAGE NOT MATCH\n"
                        )

                        report_rows.append({

                            "DEVICE": device_name,
                            "RUN": run_name,
                            "CHECK": "TPL IMAGE",
                            "STATUS": "ERROR",
                            "DETAIL": f"DIFF {diff}"

                        })

            # =========================================
            # LCMS
            # =========================================

            elif is_lcms:

                video_folder = os.path.join(

                    folder_path,
                    "Video",
                    run_name,
                    "ROW-0"

                )

                if os.path.exists(
                    video_folder
                ):

                    jpg_files = [

                        f for f in os.listdir(
                            video_folder
                        )

                        if f.lower().endswith(
                            ".jpg"
                        )

                    ]

                    jpg_count = len(
                        jpg_files
                    )

                    diff = abs(
                        mdb_count - jpg_count
                    )

                    result_text += (
                        "\n[ VIDEO COUNT CHECK ]\n"
                    )

                    result_text += (
                        f"MDB ROW     : "
                        f"{mdb_count}\n"
                    )

                    result_text += (
                        f"JPG COUNT   : "
                        f"{jpg_count}\n"
                    )

                    result_text += (
                        f"DIFF        : "
                        f"{diff}\n"
                    )

                    if diff <= 3:

                        result_text += (
                            "✔ VIDEO MATCH\n"
                        )

                    else:

                        result_text += (
                            "❌ VIDEO NOT MATCH\n"
                        )

                        report_rows.append({

                            "DEVICE": device_name,
                            "RUN": run_name,
                            "CHECK": "VIDEO",
                            "STATUS": "ERROR",
                            "DETAIL": f"DIFF {diff}"

                        })

                gps_table = (
                    f"GPS_Processed_{run_name}"
                )

                if gps_table in tables:

                    query = (
                        f"SELECT COUNT(*) "
                        f"FROM [{gps_table}]"
                    )

                    gps_count = (

                        pd.read_sql(
                            query,
                            conn
                        )

                        .iloc[0, 0]

                    )

                    fis_folder = os.path.join(

                        fis_root,
                        f"LCMS_{run_name}"

                    )

                    if os.path.exists(
                        fis_folder
                    ):

                        fis_files = [

                            f for f in os.listdir(
                                fis_folder
                            )

                            if f.lower().endswith(
                                ".fis"
                            )

                        ]

                        fis_count = len(
                            fis_files
                        )

                        diff = abs(
                            gps_count - fis_count
                        )

                        result_text += (
                            "\n[ FIS COUNT CHECK ]\n"
                        )

                        result_text += (
                            f"GPS ROW     : "
                            f"{gps_count}\n"
                        )

                        result_text += (
                            f"FIS COUNT   : "
                            f"{fis_count}\n"
                        )

                        result_text += (
                            f"DIFF        : "
                            f"{diff}\n"
                        )

                        if diff <= 3:

                            result_text += (
                                "✔ FIS MATCH\n"
                            )

                        else:

                            result_text += (
                                "❌ FIS NOT MATCH\n"
                            )

                            report_rows.append({

                                "DEVICE": device_name,
                                "RUN": run_name,
                                "CHECK": "FIS",
                                "STATUS": "ERROR",
                                "DETAIL": f"DIFF {diff}"

                            })

                        # =============================
                        # FILE SIZE
                        # =============================

                        if check_file_size:

                            video_size = (
                                get_folder_size(
                                    video_folder
                                )
                            )

                            fis_size = (
                                get_folder_size(
                                    fis_folder
                                )
                            )

                            result_text += (
                                "\n[ FILE SIZE ]\n"
                            )

                            result_text += (
                                f"VIDEO SIZE : "
                                f"{video_size} GB\n"
                            )

                            result_text += (
                                f"FIS SIZE   : "
                                f"{fis_size} GB\n"
                            )
            # =========================================
            # SPEED CHECK
            # =========================================

            if gps_table in tables:

                result_text += (
                    "\n[ SPEED CHECK ]\n"
                )

                try:

                    speed_df = pd.read_sql(

                        f"""
                        SELECT
                            CHAINAGE,
                            SPEED
                        FROM [{gps_table}]
                        WHERE SPEED = 0
                        """,

                        conn

                    )

                    if len(speed_df) == 0:

                        result_text += (
                            "✔ SPEED NORMAL\n"
                        )

                    else:

                        chainage_list = (
                            speed_df["CHAINAGE"]
                            .astype(int)
                            .astype(str)
                            .tolist()
                        )
                        for _, row in speed_df.iterrows():
                            speed_detail_rows.append({

                                "RUN": run_name,
                                "CHAINAGE": row["CHAINAGE"],
                                "SPEED": row["SPEED"]

                            })

                        result_text += (
                            f"⚠ SPEED = 0 FOUND : "
                            f"{len(chainage_list)} POINT(S)\n"
                        )

                        result_text += (
                            f"CHAINAGE : "
                            f"{', '.join(chainage_list)}\n"
                        )

                        report_rows.append({

                            "DEVICE": device_name,
                            "RUN": run_name,
                            "CHECK": "SPEED",
                            "STATUS": "WARNING",
                            "DETAIL":
                                f"SPEED=0 "
                                f"{len(chainage_list)}"

                        })

                except Exception as e:

                    result_text += (
                        f"SPEED CHECK ERROR : "
                        f"{str(e)}\n"
                    )

            # =========================================
            # IRI DIFF CHECK
            # =========================================

            rough_table = (
                f"LCMS_Rough_Processed_{run_name}"
            )
            print("\n===================")
            print("RUN =", run_name)
            print("ROUGH TABLE =", rough_table)
            print("TABLE EXISTS =", rough_table in tables)
            print("===================\n")

            if rough_table in tables:

                print("FOUND ROUGH TABLE")

                result_text += (
                    "\n[ IRI DIFF CHECK ]\n"
                )

                try:

                    iri_df = pd.read_sql(

                        f"""
                        SELECT
                            CHAINAGE,
                            LWP_IRI,
                            RWP_IRI
                        FROM [{rough_table}]
                        """,

                        conn

                    )
                    print(iri_df.dtypes)
                    print(iri_df.head())

                    iri_df["IRI_DIFF"] = (
                            iri_df["LWP_IRI"]
                            - iri_df["RWP_IRI"]
                    ).abs()

                    bad_df = iri_df[
                        iri_df["IRI_DIFF"] >= 3
                        ]
                    for _, row in bad_df.iterrows():
                        iri_detail_rows.append({

                            "RUN": run_name,

                            "CHAINAGE": row["CHAINAGE"],

                            "LWP_IRI": row["LWP_IRI"],

                            "RWP_IRI": row["RWP_IRI"],

                            "DIFF": row["IRI_DIFF"]

                        })

                    if len(bad_df) == 0:

                        result_text += (
                            "✔ IRI DIFF NORMAL\n"
                        )

                    else:

                        chainage_list = (
                            bad_df["CHAINAGE"]
                            .astype(int)
                            .astype(str)
                            .tolist()
                        )

                        result_text += (
                            f"⚠ IRI DIFF > 3 FOUND : "
                            f"{len(chainage_list)} POINT(S)\n"
                        )

                        if len(chainage_list) <= 50:

                            result_text += (
                                    "CHAINAGE : "
                                    + ", ".join(chainage_list)
                                    + "\n"
                            )

                        else:

                            result_text += (
                                    "FIRST 50 CHAINAGE : "
                                    + ", ".join(
                                chainage_list[:50]
                            )
                                    + "\n...\n"
                            )

                        report_rows.append({

                            "DEVICE": device_name,
                            "RUN": run_name,
                            "CHECK": "IRI_DIFF",
                            "STATUS": "WARNING",
                            "DETAIL":
                                f"IRI_DIFF>3 "
                                f"{len(chainage_list)}"

                        })

                except Exception as e:

                    result_text += (
                        f"IRI DIFF CHECK ERROR : "
                        f"{str(e)}\n"
                    )

            conn.close()

        except Exception as e:

            result_text += (
                f"❌ SYSTEM ERROR : "
                f"{str(e)}\n"
            )

            report_rows.append({

                "DEVICE": device_name,
                "RUN": run_name,
                "CHECK": "SYSTEM",
                "STATUS": "ERROR",
                "DETAIL": str(e)

            })

    # =================================================
    # EXPORT REPORT
    # =================================================

    if len(report_rows) > 0:

        report_df = pd.DataFrame(
            report_rows
        )

        desktop_path = os.path.join(
            os.path.expanduser("~/Desktop")
        )

        report_path = os.path.join(

            desktop_path,
            f"{survey_date}_checkdata.xlsx"

        )

        with pd.ExcelWriter(
                report_path,
                engine="openpyxl"
        ) as writer:

            report_df.to_excel(
                writer,
                sheet_name="QC_REPORT",
                index=False
            )

            if len(folder_size_rows) > 0:
                pd.DataFrame(
                    folder_size_rows
                ).to_excel(
                    writer,
                    sheet_name="FOLDER_SIZE",
                    index=False
                )

            if len(speed_detail_rows) > 0:
                pd.DataFrame(
                    speed_detail_rows
                ).to_excel(
                    writer,
                    sheet_name="SPEED_DETAIL",
                    index=False
                )

            if len(iri_detail_rows) > 0:
                pd.DataFrame(
                    iri_detail_rows
                ).to_excel(
                    writer,
                    sheet_name="IRI_DETAIL",
                    index=False
                )

        wb = load_workbook(
            report_path
        )
        for sheet_name in wb.sheetnames:

            ws_auto = wb[sheet_name]

            for column in ws_auto.columns:

                max_length = 0

                column_letter = column[0].column_letter

                for cell in column:

                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass

                ws_auto.column_dimensions[column_letter].width = (
                        max_length + 3
                )

        ws = wb["QC_REPORT"]

        red_fill = PatternFill(

            start_color="FFC7CE",
            end_color="FFC7CE",
            fill_type="solid"

        )

        yellow_fill = PatternFill(

            start_color="FFF3CD",
            end_color="FFF3CD",
            fill_type="solid"

        )

        for row in ws.iter_rows(
            min_row=2
        ):

            status_cell = row[3]

            if status_cell.value == "ERROR":

                for cell in row:
                    cell.fill = red_fill

            elif status_cell.value == "WARNING":

                for cell in row:
                    cell.fill = yellow_fill

        wb.save(
            report_path
        )

        result_text += (
            f"\nREPORT SAVED :\n"
            f"{report_path}\n"
        )

    else:

        result_text += (
            "\nNO ERROR REPORT\n"
        )

    # =================================================
    # SHOW RESULT
    # =================================================

    show_result_popup(
        result_text
    )

# =====================================================
# UI
# =====================================================

title_label = tk.Label(

    root,
    text="SURVEY QC CHECKER",
    font=("Arial", 18, "bold")

)

title_label.pack(
    pady=15
)

folder_frame = tk.Frame(
    root
)

folder_frame.pack(
    pady=10
)

folder_entry = tk.Entry(

    folder_frame,
    textvariable=selected_folder,
    width=60

)

folder_entry.pack(

    side=tk.LEFT,
    padx=5

)

browse_btn = tk.Button(

    folder_frame,
    text="Browse",
    command=browse_folder

)

browse_btn.pack(
    side=tk.LEFT
)

device_label = tk.Label(

    root,
    text="SELECT DEVICE"

)

device_label.pack()

device_combo = ttk.Combobox(

    root,
    values=device_list,
    width=35,
    state="readonly"

)

device_combo.pack(
    pady=10
)

size_checkbox = tk.Checkbutton(

    root,
    text="GENERATE FOLDER SIZE REPORT",
    variable=check_size_var,
    font=("Arial", 10)

)

size_checkbox.pack(
    pady=5
)

check_btn = tk.Button(

    root,
    text="CHECK",
    font=("Arial", 12, "bold"),
    bg="green",
    fg="white",
    width=20,
    height=2,
    command=run_check

)

check_btn.pack(
    pady=20
)

# =====================================================
# RUN
# =====================================================

root.mainloop()
