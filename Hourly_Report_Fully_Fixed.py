import win32com.client
import pandas as pd
from bs4 import BeautifulSoup
import os
from datetime import datetime
from xlsxwriter.utility import xl_rowcol_to_cell

OUTPUT_DIR = r"E:\Python\Hourly Outage\Outage Report"
SITE_DETAILS_PATH = r"E:\Python\Hourly Outage\Site Details.xlsx"
ACCOUNT_EMAIL = "hussain.ahmed@hnl.com.pk"
REGION_NAME = "South-II (Hyderabad)"

site_df = pd.read_excel(SITE_DETAILS_PATH, sheet_name="Sheet1")

def get_belt(site_id):
    match = site_df.loc[
        site_df["SiteName"].astype(str).str.contains(str(site_id)[-6:], na=False),
        "Belt"
    ]
    return match.values[0] if not match.empty else ""

def get_stations(site_id):
    match = site_df.loc[
        site_df["SiteName"].astype(str).str.contains(str(site_id)[-6:], na=False),
        "Stations"
    ]
    return match.values[0] if not match.empty else ""

def get_emails():
    outlook = win32com.client.Dispatch("Outlook.Application")
    mapi = outlook.GetNamespace("MAPI")
    for i in range(mapi.Folders.Count):
        account_folder = mapi.Folders.Item(i + 1)
        if account_folder.Name.lower() == ACCOUNT_EMAIL.lower():
            try:
                inbox = account_folder.Folders["Inbox"]
                hourly_outage_folder = inbox.Folders["Hourly Outage"]
                break
            except Exception:
                return []
    else:
        return []

    messages = hourly_outage_folder.Items
    messages.Sort("[ReceivedTime]", True)
    for message in messages:
        try:
            if ("south circle nu" in message.Subject.lower() and
                    message.Attachments.Count == 0):
                return [{
                    "Subject": message.Subject,
                    "HTMLBody": message.HTMLBody,
                    "Received": message.ReceivedTime
                }]
        except Exception:
            continue
    return []

def classify_bin(td):
    if pd.isnull(td):
        return ""
    hours = td.total_seconds() / 3600
    if hours > 24:
        return ">24hrs"
    elif hours > 12:
        return ">12hrs"
    elif hours > 8:
        return ">8hrs"
    elif hours > 4:
        return ">4hrs"
    else:
        return "<4hrs"

def autofit_and_style(ws, df, writer):
    font9 = writer.book.add_format({'font_size': 9})
    header_fmt = writer.book.add_format({
        'bold': True,
        'font_size': 9,
        'bg_color': '#BDD7EE',
        'border': 1,
    })
    for i, col in enumerate(df.columns):
        max_len = max([
            len(str(val)) if pd.notnull(val) else 0 for val in df[col]
        ] + [len(str(col))])
        ws.set_column(i, i, max_len + 2, font9)
        ws.write(0, i, col, header_fmt)

def write_colored_table(ws, title, df, start_row, title_format,
                        bold_header, alt_row, normal_cell, total_format, start_col=0):
    df = df.fillna("")  # Fix: Replace NaN with empty string
    ws.write(start_row, start_col, title, title_format)
    for j, col in enumerate(df.columns):
        ws.write(start_row + 1, start_col + j, col, bold_header)
    for i, row in enumerate(df.itertuples(index=False), start=start_row + 2):
        fmt = (total_format if "Total" in str(row) else
               (alt_row if (i - (start_row + 2)) % 2 == 0 else normal_cell))
        for j, val in enumerate(row):
            ws.write(i, start_col + j, val, fmt)
    # Adjust column widths
    for j, col_name in enumerate(df.columns):
        max_len = max([len(str(val)) for val in df[col_name]] + [len(col_name)])
        ws.set_column(start_col + j, start_col + j, max_len + 2)
    return start_row + 2 + len(df)  # Return the next available row

def generate_report(html_body, filename, region, email_subject):
    import re
    from io import StringIO
    match = re.search(r'@ (\d{1,2}h\d{2} \d{1,2}[a-z]{2} [A-Za-z]+ \d{4})', email_subject)
    email_time_str = match.group(1) if match else "Time N/A"

    soup = BeautifulSoup(html_body, "html5lib")
    tables = soup.find_all("table")
    if not tables:
        return

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    full_path = os.path.join(OUTPUT_DIR, filename)

    with pd.ExcelWriter(full_path, engine="xlsxwriter") as writer:
        hourly_df = None
        sheet_map = [
            "Outage Summary",
            "Sector Outage Summary",
            "Hourly Outages",
            "Sector Outages",
            "3G_4G_Only Outage"  # Fix: valid Excel sheet name
        ]

        for i, table in enumerate(tables):
            if i == 6:
                continue
            try:
                # Fix: Wrap HTML in StringIO for future pandas compatibility
                df = pd.read_html(StringIO(str(table)), flavor="bs4")[0]
                df.columns = df.iloc[0]
                df = df.iloc[1:].reset_index(drop=True)
                sheet_name = sheet_map[i]

                if (region and sheet_name != "Outage Summary" and
                        "Region" in df.columns):
                    df = df[df["Region"].astype(str).str.strip().str.lower() == region.lower()]

                df = df.fillna("")  # Fix: Replace NaN with empty string
                df.to_excel(writer, sheet_name=sheet_name, index=False)
                ws = writer.sheets[sheet_name]
                autofit_and_style(ws, df, writer)

                if sheet_name == "Hourly Outages":
                    df["Down Time"] = pd.to_datetime(df["Down Time"], errors="coerce")
                    now = pd.Timestamp.now()
                    df["Outage Duration"] = now - df["Down Time"]
                    df["Prolong Bin"] = df["Outage Duration"].apply(classify_bin)
                    df["Outage Duration"] = df["Outage Duration"].apply(
                        lambda x: f"{int(x.total_seconds() // 3600)}:{int((x.total_seconds() % 3600) // 60):02d}"
                        if pd.notnull(x) else ""
                    )
                    site_ids_cleaned = (
                        df["Site ID"].astype(str).str.replace("^e", "", regex=True).tolist()
                    )
                    df["FAR END"] = df["Site ID"].apply(
                        lambda x: site_df.loc[
                            site_df["SiteName"].astype(str).str.contains(str(x)[-6:], na=False),
                            "Far End"
                        ].values[0]
                        if not site_df.loc[
                            site_df["SiteName"].astype(str).str.contains(str(x)[-6:], na=False)
                        ].empty else ""
                    )
                    df["Power Status"] = df["Site ID"].apply(
                        lambda x: site_df.loc[
                            site_df["SiteName"].astype(str).str.contains(str(x)[-6:], na=False),
                            "Power Status"
                        ].values[0]
                        if not site_df.loc[
                            site_df["SiteName"].astype(str).str.contains(str(x)[-6:], na=False)
                        ].empty else ""
                    )
                    df["Link Outage"] = df["FAR END"].astype(str).apply(
                        lambda far: "Yes" if far in site_ids_cleaned else ""
                    )
                    df["Belt"] = df["Site ID"].apply(get_belt)
                    df["Stations"] = df["Site ID"].apply(get_stations)
                    hourly_df = df

                    if "Prolong Bin" in df.columns:
                        bin_col_index = df.columns.get_loc("Prolong Bin")
                        bin_col_letter = chr(65 + bin_col_index)
                        last_row = len(df) + 1
                        ws = writer.sheets[sheet_name]
                        format_map = {
                            ">24hrs": writer.book.add_format(
                                {'bg_color': '#C00000', 'font_color': 'white', 'font_size': 9}
                            ),
                            ">12hrs": writer.book.add_format(
                                {'bg_color': '#FF6600', 'font_size': 9}
                            ),
                            ">8hrs": writer.book.add_format(
                                {'bg_color': '#FFD966', 'font_size': 9}
                            ),
                            ">4hrs": writer.book.add_format(
                                {'bg_color': '#92D050', 'font_size': 9}
                            ),
                            "<4hrs": writer.book.add_format(
                                {'bg_color': '#9DC3E6', 'font_size': 9}
                            ),
                        }
                        for label, fmt in format_map.items():
                            ws.conditional_format(
                                f"{bin_col_letter}2:{bin_col_letter}{last_row}",
                                {
                                    'type': 'cell',
                                    'criteria': 'equal to',
                                    'value': f'"{label}"',
                                    'format': fmt
                                }
                            )

                df = df.fillna("")  # Fix: Replace NaN with empty string
                df.to_excel(writer, sheet_name=sheet_name, index=False)
                ws = writer.sheets[sheet_name]
                autofit_and_style(ws, df, writer)

            except Exception as e:
                print(f"Error processing table {i}: {e}")

        # --- Link Outages + Summary Sheet ---
        if hourly_df is not None:
            link_df = hourly_df[hourly_df["Link Outage"] == "Yes"]["FAR END"]
            link_df = link_df.drop_duplicates().to_frame(name="Site ID")
            link_df["Dependency"] = link_df["Site ID"].apply(
                lambda sid: (hourly_df["FAR END"] == sid).sum()
            )
            link_df["Single DT"] = link_df["Site ID"].apply(
                lambda sid: hourly_df.loc[hourly_df["FAR END"] == sid, "Down Time"].iloc[0]
                if not hourly_df.loc[hourly_df["FAR END"] == sid].empty else pd.NaT
            )
            link_df["Single DT"] = link_df["Single DT"].apply(
                lambda dt: dt.strftime("%Y-%m-%d %H:%M:%S") if pd.notnull(dt) else ""
            )
            link_df["Power Status"] = link_df["Site ID"].apply(
                lambda sid: site_df.loc[
                    site_df["SiteName"].astype(str).str.contains(sid[-6:], na=False),
                    "Power Status"
                ].values[0]
                if not site_df.loc[
                    site_df["SiteName"].astype(str).str.contains(sid[-6:], na=False)
                ].empty else ""
            )

            link_summary = link_df.groupby("Power Status")["Dependency"].agg(["count", "sum"]).reset_index()
            link_summary.columns = ["Power Status", "Sites", "Total Dependency"]
            link_summary.loc[len(link_summary.index)] = [
                "Total",
                link_summary["Sites"].sum(),
                link_summary["Total Dependency"].sum(),
            ]

            ws = writer.book.add_worksheet("Link Outages")
            writer.sheets["Link Outages"] = ws

            bold_header = writer.book.add_format({'bold': True, 'font_size': 9, 'bg_color': '#BDD7EE', 'border': 1})
            normal_cell = writer.book.add_format({'font_size': 9, 'border': 1})
            total_format = writer.book.add_format({'font_size': 9, 'border': 1, 'bg_color': '#D9E1F2', 'bold': True, 'align': 'right'})
            title_format = writer.book.add_format({'bold': True, 'font_size': 10, 'bottom': 1})
            alt_row = writer.book.add_format({'bg_color': '#F2F2F2', 'font_size': 9, 'border': 1})

            link_summary = link_summary.fillna("")  # Fix: Replace NaN with empty string
            write_colored_table(
                ws,
                f"🔗 Link Outages Summary [Time: {email_time_str}]",
                link_summary,
                0,
                title_format,
                bold_header,
                alt_row,
                normal_cell,
                total_format,
            )

            header_row = 8
            data_start_row = header_row + 1
            link_df = link_df.fillna("")  # Fix: Replace NaN with empty string
            for j, col_name in enumerate(link_df.columns):
                ws.write(header_row, j, col_name, bold_header)
            for i, row in enumerate(link_df.itertuples(index=False), start=data_start_row):
                for j, val in enumerate(row):
                    ws.write(i, j, val, normal_cell)

            for col_idx in range(len(link_df.columns)):
                max_width = 0
                if col_idx < len(link_summary.columns):
                    sum_col = link_summary.columns[col_idx]
                    width_sum = max(
                        len(str(val)) for val in link_summary[sum_col] if pd.notnull(val)
                    )
                    width_sum = max(width_sum, len(sum_col))
                    max_width = max(max_width, width_sum)
                detail_col = link_df.columns[col_idx]
                width_link = max(
                    len(str(val)) if pd.notnull(val) else 0 for val in link_df[detail_col]
                )
                width_link = max(width_link, len(detail_col))
                max_width = max(max_width, width_link)
                ws.set_column(col_idx, col_idx, max_width + 2)

        # --- Power & Prolong Summary Sheet ---
        if hourly_df is not None:
            power_summary = hourly_df["Power Status"].value_counts().reset_index()
            power_summary.columns = ["Power Status", "Count"]
            power_summary.loc[len(power_summary.index)] = [
                "Total", power_summary["Count"].sum()
            ]

            prolong_order = [">24hrs", ">12hrs", ">8hrs", ">4hrs", "<4hrs"]
            prolong_summary = (
                hourly_df["Prolong Bin"].value_counts()
                .reindex(prolong_order, fill_value=0)
                .reset_index()
            )
            prolong_summary.columns = ["Prolong Bin", "Count"]
            prolong_summary.loc[len(prolong_summary.index)] = [
                "Total", prolong_summary["Count"].sum()
            ]

            # --- FIX: Always show Sites with >12hrs & >24hrs table ---
            filtered_bins = hourly_df[hourly_df["Prolong Bin"].isin([">24hrs", ">12hrs"])].copy()
            total_sites = len(filtered_bins)
            filtered_bins["Belt"] = filtered_bins["Site ID"].apply(get_belt)
            filtered_bins = filtered_bins[["Site ID", "Belt", "Power Status", "Prolong Bin"]]

            if filtered_bins.empty:
                filtered_bins = pd.DataFrame([["No sites", "-", "-", "-"]], columns=["Site ID", "Belt", "Power Status", "Prolong Bin"])
            filtered_bins.loc[len(filtered_bins.index)] = [f"Total: {total_sites}", "", "", ""]

            usf_df = hourly_df[hourly_df.get("Shared info", "") == "USF"].copy()
            usf_df["Stations"] = usf_df["Site ID"].apply(get_stations)
            usf_df = usf_df[["Site ID", "Down Time", "Power Status", "Stations"]]
            usf_total = len(usf_df)
            usf_df.loc[len(usf_df.index)] = [f"Total: {usf_total}", "", "", ""]

           # DG sites are identified by Regular or Emergency Pouring statuses
            dg_df = hourly_df[
                hourly_df["Power Status"].astype(str).str.contains(
                    "Regular Pouring|Emergency Pouring", case=False, na=False
                )
            ].copy()
            dg_df["Stations"] = dg_df["Site ID"].apply(get_stations)
            dg_df = dg_df[["Site ID", "Down Time", "Stations", "Prolong Bin"]]
            dg_total = len(dg_df)
            dg_df.loc[len(dg_df.index)] = [f"Total: {dg_total}", "", "", ""]

            # Format Down Time in USF Outages
            if not usf_df.empty and "Down Time" in usf_df.columns:
                usf_df["Down Time"] = pd.to_datetime(usf_df["Down Time"], errors="coerce").dt.strftime("%-m/%-d/%y %-I:%M %p")
                usf_df["Down Time"] = usf_df["Down Time"].replace("NaT", "")
            
            if not dg_df.empty and "Down Time" in dg_df.columns:
                dg_df["Down Time"] = pd.to_datetime(dg_df["Down Time"], errors="coerce").dt.strftime("%-m/%-d/%y %-I:%M %p")
                dg_df["Down Time"] = dg_df["Down Time"].replace("NaT", "")

            ws = writer.book.add_worksheet("Power & Prolong Summary")
            writer.sheets["Power & Prolong Summary"] = ws

            bold_header = writer.book.add_format({'bold': True, 'font_size': 9, 'bg_color': '#BDD7EE', 'border': 1})
            normal_cell = writer.book.add_format({'font_size': 9, 'border': 1})
            total_format = writer.book.add_format({'font_size': 9, 'border': 1, 'bg_color': '#D9E1F2', 'bold': True, 'align': 'left'})
            title_format = writer.book.add_format({'bold': True, 'font_size': 10, 'bottom': 1})
            alt_row = writer.book.add_format({'bg_color': '#F2F2F2', 'font_size': 9, 'border': 1})

            row = 0
            # 1. Power Summary
            row = write_colored_table(
                ws,
                f"📊 Summary w.r.t Power [Time: {email_time_str}]",
                power_summary,
                row,
                title_format,
                bold_header,
                alt_row,
                normal_cell,
                total_format,
            )
            row += 2  # 2 empty rows

            # 2. Prolong Summary
            row = write_colored_table(
                ws,
                f"⏱️ Prolong Summary [Time: {email_time_str}]",
                prolong_summary,
                row,
                title_format,
                bold_header,
                alt_row,
                normal_cell,
                total_format,
            )
            row += 2

            # 3. Sites with >12hrs & >24hrs
            row = write_colored_table(
                ws,
                f"⚠️ Sites with >12hrs & >24hrs [Time: {email_time_str}]",
                filtered_bins,
                row,
                title_format,
                bold_header,
                alt_row,
                normal_cell,
                total_format,
            )
            row += 2

            # 4. USF Outages
            row_usf = row
            row = write_colored_table(
                ws,
                f"🟦 USF Outages [Time: {email_time_str}]",
                usf_df,
                row,
                title_format,
                bold_header,
                alt_row,
                normal_cell,
                total_format,
            )
            
          # 5. DG Sites Outages (starts at column G)
            write_colored_table(
                ws,
                f"⚡DG Sites Outages⚡[Time: {email_time_str}]",
                dg_df,
                0,
                title_format,
                bold_header,
                alt_row,
                normal_cell,
                total_format,
                start_col=6,
            )
    print(f"✅ Report saved: {full_path}")

def main():
    emails = get_emails()
    if not emails:
        print("❌ No matching emails.")
        return
    email = emails[0]
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    filename = f"Outage_Report_Latest_South-II_HYD_{ts}.xlsx"
    print(f"📩 Processing: {email['Subject']}")
    generate_report(email["HTMLBody"], filename, REGION_NAME, email["Subject"])

if __name__ == "__main__":
    main()