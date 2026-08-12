import pandas as pd
import numpy as np
import datetime
import os
import matplotlib
# Use the 'Agg' backend to ensure Matplotlib runs silently in the background without needing a GUI
matplotlib.use("Agg") 
import matplotlib.pyplot as plt
import win32com.client as win32

# ==========================================
# BRAND / DASHBOARD COLORS
# ==========================================
COLOR_NAVY = "#003366"          
COLOR_STEEL_BLUE = "#4A7FB5"
COLOR_GOLD_ACCENT = "#C4A254"
COLOR_ALERT_RED = "#D9534F"
COLOR_SUCCESS_GREEN = "#2E7D32"
COLOR_LIGHT_GREY = "#EAEAEA"
COLOR_TEXT_GREY = "#555555"
 
# ==========================================
# CONFIGURATION
# ==========================================
FILE_PATH = r"excel_source_path.xlsx"
SHEET_NAME = "master"

LCL_STAKEHOLDERS = ["email1@email.com", "email2@email.com"] # placeholders
QCL_STAKEHOLDERS = ["email3@email.com", "email4@email.com"] # placeholders

# --- STAKEHOLDER LIST FOR NCP ---
NCP_STAKEHOLDERS = ["email1@email.com", "email2@email.com"] # placeholders

# --- CC STAKEHOLDER LISTS ---
CC_STAKEHOLDERS = ["email1@email.com", "email2@email.com"] # placeholders
LCL_CC_STAKEHOLDERS = ["email3@email.com", "email4@email.com"] # placeholders
 
# ==========================================
# HELPER FUNCTIONS
# ==========================================
def extract_insights(df, dataset_name):
    """Extracts the required insights from the dataframe."""
    if df.empty:
        return None

    total_tags = df['tag numeric'].nunique()
    oldest_date = df['Approval Date'].min().strftime('%d-%b-%Y')
    newest_date = df['Approval Date'].max().strftime('%d-%b-%Y')
    
    # 1. Model Summary (For Chart)
    model_summary = df.groupby('Different models').size().reset_index(name='Count')
    
    # 2. Ageing Buckets Logic (For Chart)
    bins = [-np.inf, 2, 5, 10, np.inf]
    labels = ['0-2', '3-5', '6-10', '> 10']
    df['Ageing_Bucket'] = pd.cut(df['Ageing'], bins=bins, labels=labels)
    ageing_summary = df.groupby('Ageing_Bucket', observed=False).size().reset_index(name='Tag_Count')
    
    # 3. Top 5 Parts Logic (For Email HTML Table)
    df['Approver Qty'] = pd.to_numeric(df['Approver Qty'], errors='coerce').fillna(0).astype(int)
    top_5_parts = df.groupby('Material').agg(
        Total_Qty=('Approver Qty', 'sum'),
        Tags=('tag numeric', lambda x: ', '.join(x.dropna().astype(str).unique()))
    ).nlargest(5, 'Total_Qty').reset_index()
 
    return {
        "name": dataset_name,
        "total_tags": total_tags,
        "oldest_date": oldest_date,
        "newest_date": newest_date,
        "model_summary": model_summary,
        "ageing_summary": ageing_summary,
        "top_5": top_5_parts
    }
 
def create_dashboard_image(insights, filename):
    """Creates a Matplotlib visual dashboard in Dark Mode and saves it as an image."""
    plt.style.use('dark_background')
    fig = plt.figure(figsize=(12, 7))
    
    # Dark Mode Background Colors
    bg_color = '#1E1E1E'
    axes_color = '#252526'
    fig.patch.set_facecolor(bg_color)
    
    fig.suptitle(f"{insights['name']} Dashboard", fontsize=20, fontweight='bold', color='white')
 
    # Subplot 1: Model Wise Summary
    ax1 = fig.add_subplot(121)
    ax1.set_facecolor(axes_color)
    models = insights['model_summary']['Different models'].astype(str)
    counts = insights['model_summary']['Count']
    
    bars1 = ax1.bar(models, counts, color='#569CD6', edgecolor='white')
    ax1.set_title('Model Wise Summary', fontsize=14, color='white')
    ax1.set_ylabel('Count', color='white')
    ax1.set_xlabel('Models', color='white')
    ax1.tick_params(axis='x', rotation=45, colors='white')
    ax1.tick_params(axis='y', colors='white')
    for spine in ax1.spines.values():
        spine.set_color('#555555')
        
    # Add number labels on top of the model bars for clarity
    for bar in bars1:
        yval = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width()/2, yval + (yval * 0.02), int(yval), ha='center', va='bottom', fontsize=11, color='white')

    # Subplot 2: Ageing Buckets
    ax2 = fig.add_subplot(122)
    ax2.set_facecolor(axes_color)
    buckets = insights['ageing_summary']['Ageing_Bucket'].astype(str)
    tag_counts = insights['ageing_summary']['Tag_Count']
    
    bars2 = ax2.bar(buckets, tag_counts, color='#D16969', edgecolor='white')
    ax2.set_title('Tags Open by Ageing (Days)', fontsize=14, color='white')
    ax2.set_ylabel('Number of Tags', color='white')
    ax2.set_xlabel('Ageing (Days)', color='white')
    ax2.tick_params(axis='x', colors='white')
    ax2.tick_params(axis='y', colors='white')
    for spine in ax2.spines.values():
        spine.set_color('#555555')
    
    # Add number labels on top of the ageing bars for clarity
    for bar in bars2:
        yval = bar.get_height()
        ax2.text(bar.get_x() + bar.get_width()/2, yval + (yval * 0.02), int(yval), ha='center', va='bottom', fontsize=11, color='white')
 
    plt.tight_layout(rect=[0, 0, 1, 0.92])
    
    # Save the image silently and close the figure to free memory
    plt.savefig(filename, dpi=150, facecolor=fig.get_facecolor(), edgecolor='none')
    plt.close(fig)
    plt.style.use('default') # Reset style to prevent affecting anything else
 
def send_outlook_email(subject, to_emails, excel_path, image_path, insights, cc_emails=None):
    """Sends an email via the local Outlook application using an advanced HTML dashboard layout."""
    
    # 1. Prepare HTML Table for Top 5 Parts
    rows_html = ""
    for _, row in insights['top_5'].iterrows():
        part = row['Material']
        qty = int(row['Total_Qty'])
        tags = row['Tags']
        rows_html += f"""
        <tr>
            <td style="padding:10px 14px; border-bottom:1px solid {COLOR_LIGHT_GREY}; font-size:13px; color:#333333;">{part}</td>
            <td style="padding:10px 14px; border-bottom:1px solid {COLOR_LIGHT_GREY}; font-size:13px; color:#333333; text-align:center;">{qty}</td>
            <td style="padding:10px 14px; border-bottom:1px solid {COLOR_LIGHT_GREY}; font-size:13px; color:#333333; text-align:center;">{tags}</td>
        </tr>
        """

    # 2. Prepare KPI Cards
    def kpi_card(value, label, accent_color):
        return f"""
        <td width="33%" valign="top" style="padding:0 6px;">
            <table cellpadding="0" cellspacing="0" width="100%" style="background-color:#FFFFFF; border:1px solid {COLOR_LIGHT_GREY}; border-top:4px solid {accent_color}; border-radius:4px;">
                <tr>
                    <td style="padding:16px 10px; text-align:center;">
                        <div style="font-size:26px; font-weight:bold; color:#1a1a1a; line-height:1.1;">{value}</div>
                        <div style="font-size:10px; color:#888888; text-transform:uppercase; letter-spacing:0.5px; margin-top:6px;">{label}</div>
                    </td>
                </tr>
            </table>
        </td>
        """

    kpi_row_html = f"""
    <table cellpadding="0" cellspacing="0" width="100%">
        <tr>
            {kpi_card(insights['total_tags'], "Total Tags", COLOR_NAVY)}
            {kpi_card(insights['oldest_date'], "Oldest Approval", COLOR_STEEL_BLUE)}
            {kpi_card(insights['newest_date'], "Newest Approval", COLOR_SUCCESS_GREEN)}
        </tr>
    </table>
    """

    # 3. Compile Full HTML Body
    html_body = f"""
    <html>
    <head><meta charset="UTF-8"></head>
    <body style="margin:0; padding:0; background-color:#EEF1F5; font-family:'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;">
    <table cellpadding="0" cellspacing="0" width="100%" style="background-color:#EEF1F5;">
    <tr><td align="center" style="padding:20px 10px;">
    <table cellpadding="0" cellspacing="0" width="820" style="background-color:#FFFFFF; border-radius:8px; border:1px solid {COLOR_LIGHT_GREY};">
        <tr>
            <td style="background-color:{COLOR_NAVY}; padding:24px 30px; border-radius:8px 8px 0 0;">
                <table cellpadding="0" cellspacing="0" width="100%">
                    <tr>
                        <td style="color:#FFFFFF; font-size:20px; font-weight:600;">
                            {insights['name']} Dashboard
                        </td>
                        <td align="right" style="color:#AFC3DC; font-size:13px;">
                            {datetime.datetime.now().strftime('%d %B %Y')}
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
        <tr><td style="background-color:{COLOR_GOLD_ACCENT}; height:4px; font-size:0; line-height:0;">&nbsp;</td></tr>
        <tr>
            <td style="padding:28px 30px;">
                <p style="font-size:14px; color:#333333; margin:0 0 20px 0;">
                    Hello Team,<br><br>
                    Please find below the consolidated summary for <strong>{insights['name']}</strong>. 
                    The full detailed dataset is attached as an Excel file.
                </p>
                {kpi_row_html}
                <div style="height:26px; font-size:0; line-height:0;">&nbsp;</div>
                <div style="font-size:15px; font-weight:600; color:{COLOR_NAVY}; margin-bottom:12px;">
                    Analytics Overview
                </div>
                <img src="cid:dashboard_img" width="760" style="display:block; max-width:100%; border:1px solid {COLOR_LIGHT_GREY}; border-radius:4px;" />
                <div style="height:26px; font-size:0; line-height:0;">&nbsp;</div>
                <div style="font-size:15px; font-weight:600; color:{COLOR_NAVY}; margin-bottom:12px;">
                    Top 5 Part Numbers
                </div>
                <table cellpadding="0" cellspacing="0" width="100%" style="border:1px solid {COLOR_LIGHT_GREY}; border-radius:4px;">
                    <tr style="background-color:{COLOR_NAVY};">
                        <td style="padding:10px 14px; color:#FFFFFF; font-size:12px; font-weight:bold; text-transform:uppercase;">Material</td>
                        <td style="padding:10px 14px; color:#FFFFFF; font-size:12px; font-weight:bold; text-transform:uppercase; text-align:center;">Total Qty</td>
                        <td style="padding:10px 14px; color:#FFFFFF; font-size:12px; font-weight:bold; text-transform:uppercase; text-align:center;">Tags</td>
                    </tr>
                    {rows_html}
                </table>
            </td>
        </tr>
        <tr>
            <td style="background-color:#F7F8FA; padding:18px 30px; border-top:1px solid {COLOR_LIGHT_GREY}; border-radius:0 0 8px 8px;">
                <p style="font-size:11px; color:#999999; margin:0;">
                    Regards,<br>
                    <strong style="color:#666666;">PPC Automation</strong><br>
                    (*Note: This is an auto-generated email.)
                </p>
            </td>
        </tr>
    </table>
    </td></tr>
    </table>
    </body>
    </html>
    """

    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    mail.Subject = subject
    mail.To = "; ".join(to_emails)

    if cc_emails:
        mail.CC = "; ".join(cc_emails)

    abs_excel_path = os.path.abspath(excel_path)
    abs_image_path = os.path.abspath(image_path)

    # 1. Attach the Excel file first
    if os.path.exists(abs_excel_path):
        mail.Attachments.Add(abs_excel_path)

    # 2. Attach the image and link it using PropertyAccessor BEFORE setting HTMLBody
    if os.path.exists(abs_image_path):
        attachment = mail.Attachments.Add(abs_image_path)
        attachment.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001E", "dashboard_img")

    # 3. SET THE HTML BODY 
    mail.HTMLBody = html_body 

    mail.Send()
    print(f"Outlook email sent successfully for {subject}")
 
# ==========================================
# MAIN EXECUTION
# ==========================================
def main():
    # --- NEW: Cleanup yesterday's Excel files ---
    print("Cleaning up yesterday's Excel files...")
    yesterday_str = (datetime.datetime.now() - datetime.timedelta(days=1)).strftime("%d%b%Y")
    files_to_remove = [
        f"LCL_Notif_to_create_{yesterday_str}.xlsx",
        f"QCL_Notif_to_create_{yesterday_str}.xlsx",
        f"NCP_Required_{yesterday_str}.xlsx"
    ]
    
    for file in files_to_remove:
        if os.path.exists(file):
            try:
                os.remove(file)
                print(f"Deleted old file: {file}")
            except Exception as e:
                print(f"Failed to delete {file}: {e}")
    # --------------------------------------------

    print("Loading data...")
    df = pd.read_excel(FILE_PATH, sheet_name=SHEET_NAME, header=2)
    df.columns = df.columns.str.strip()
    
    df['Approval Date'] = pd.to_datetime(df['Approval Date'], errors='coerce')

    print("Applying filters...")
    print(f"Starting rows before filters: {len(df)}")
    
    filtered_df = df[df['Approval Date'] > pd.Timestamp('2026-01-01')].copy()
    print(f"Rows after Date > 2026-01-01: {len(filtered_df)}")
    
    filtered_df = filtered_df[filtered_df['Order'] == "Claim"]
    print(f"Rows after Order='Claim': {len(filtered_df)}")
    
    # Filter for BOTH 'Notification to create' AND 'NCP Required'
    valid_statuses = ["Notification to create", "NCP Required"]
    filtered_df = filtered_df[filtered_df['Final Status'].isin(valid_statuses)]
    print(f"Rows after Status filter: {len(filtered_df)}")
    
    required_cols = [
        "tag numeric", "Pre Printed Tag", "Material", "Material Description", 
        "Approver Qty", "Approval Date", "Different models", "Order_Claim", "Final Status"
    ]
    
    available_cols = [c for c in required_cols if c in filtered_df.columns]
    filtered_df = filtered_df[available_cols]

    # --- CLEANING DECIMALS ---
    if 'tag numeric' in filtered_df.columns:
        filtered_df['tag numeric'] = filtered_df['tag numeric'].astype(str).str.replace(r'\.0$', '', regex=True).replace('nan', '')
        
    if 'Approver Qty' in filtered_df.columns:
        filtered_df['Approver Qty'] = pd.to_numeric(filtered_df['Approver Qty'], errors='coerce').fillna(0).astype(int)

    print("Calculating Ageing...")
    today = np.datetime64(datetime.date.today())
    filtered_df = filtered_df.dropna(subset=['Approval Date'])
    filtered_df['Ageing'] = np.busday_count(
        filtered_df['Approval Date'].values.astype('datetime64[D]'),
        today,
        weekmask='1111110'
    )

    print("Splitting datasets...")
    print(f"Total rows after filtering: {len(filtered_df)}")

    # Isolate 'Notification to create' for LCL and QCL splits
    df_notif = filtered_df[filtered_df['Final Status'] == "Notification to create"]
    df_lcl = df_notif[df_notif['Order_Claim'] == 'LCL']
    df_qcl = df_notif[df_notif['Order_Claim'] == 'QCL']
    
    # Isolate 'NCP Required'
    df_ncp = filtered_df[filtered_df['Final Status'] == "NCP Required"]
    
    date_str = datetime.datetime.now().strftime("%d%b%Y")

    # 1. Process LCL
    if not df_lcl.empty:
        lcl_excel = f"LCL_Notif_to_create_{date_str}.xlsx"
        lcl_image = f"LCL_Dashboard_{date_str}.png"
        
        df_lcl.to_excel(lcl_excel, index=False)
        lcl_insights = extract_insights(df_lcl, "LCL Notifications to create")
        create_dashboard_image(lcl_insights, lcl_image)
        
        # --- NEW: Using specific LCL_CC_STAKEHOLDERS ---
        send_outlook_email(f"Action Required: LCL Notifications to create - {date_str}", LCL_STAKEHOLDERS, lcl_excel, lcl_image, lcl_insights, cc_emails=LCL_CC_STAKEHOLDERS)
        
        if os.path.exists(lcl_image): os.remove(lcl_image)
        print("LCL processed.")
    else:
        print("No LCL data found after filtering.")

    # 2. Process QCL
    if not df_qcl.empty:
        qcl_excel = f"QCL_Notif_to_create_{date_str}.xlsx"
        qcl_image = f"QCL_Dashboard_{date_str}.png"
        
        df_qcl.to_excel(qcl_excel, index=False)
        qcl_insights = extract_insights(df_qcl, "QCL Notifications to create")
        create_dashboard_image(qcl_insights, qcl_image)
        
        # Using standard CC_STAKEHOLDERS
        send_outlook_email(f"Action Required: QCL Notifications to create - {date_str}", QCL_STAKEHOLDERS, qcl_excel, qcl_image, qcl_insights, cc_emails=CC_STAKEHOLDERS)
        
        if os.path.exists(qcl_image): os.remove(qcl_image)
        print("QCL processed.")
    else:
        print("No QCL data found after filtering.")

    # 3. Process NCP Required
    if not df_ncp.empty:
        ncp_excel = f"NCP_Required_{date_str}.xlsx"
        ncp_image = f"NCP_Dashboard_{date_str}.png"
        
        df_ncp.to_excel(ncp_excel, index=False)
        ncp_insights = extract_insights(df_ncp, "NCP Required")
        create_dashboard_image(ncp_insights, ncp_image)
        
        # Using standard CC_STAKEHOLDERS
        send_outlook_email(f"Action Required: NCP Required - {date_str}", NCP_STAKEHOLDERS, ncp_excel, ncp_image, ncp_insights, cc_emails=CC_STAKEHOLDERS)
        
        if os.path.exists(ncp_image): os.remove(ncp_image)
        print("NCP processed.")
    else:
        print("No NCP data found after filtering.")
 
if __name__ == "__main__":
    pd.set_option('display.max_columns', None) 
    main()
