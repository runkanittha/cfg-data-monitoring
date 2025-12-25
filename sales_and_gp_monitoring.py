import os
import json
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import urllib3
from google.cloud import bigquery
from google.oauth2 import service_account
from dotenv import load_dotenv

load_dotenv()

project_id = os.getenv("BQ_PROJECT_ID")
sa_file = os.getenv("BQ_SA_FILE")
sa = os.getenv("BQ_SA")

if sa_file:
    credentials = service_account.Credentials.from_service_account_file(sa_file)
else:
    sa_info = json.loads(sa)
    credentials = service_account.Credentials.from_service_account_info(sa_info)
bq_client = bigquery.Client(project=project_id, credentials=credentials)

tz = ZoneInfo("Asia/Bangkok")

yesterday = datetime.now(tz).date() - timedelta(days=1)
ym = yesterday.strftime("%Y%m")


def query_bigquery():
    """
    Run BigQuery query to get failed data quality results
    """
    query = f"""
        SELECT "CFM" AS store_format, ROUND(SUM(net_total)/1000000,2) AS sale, ROUND(SUM(gp)/1000000,2) AS gp
        FROM `cfg-analytics-landing-prd-01.sqlserver_prd_staging.cfm_sales_promotion_comp_{ym}` s
        WHERE DATE(trn_dte) = '{yesterday}'

        UNION ALL

        SELECT ds.store_format, ROUND(SUM(net_total)/1000000,2) AS sale, ROUND(SUM(gp)/1000000,2) AS gp
        FROM `cfg-analytics-landing-prd-01.sqlserver_prd_staging.sales_promotion_comp_{ym}` s
        LEFT JOIN `cfg-analytics-landing-prd-01.postgres_prd_staging.d_store` ds
        ON ds.store_code = s.store_id
        WHERE DATE(trn_dte) = '{yesterday}'
        GROUP BY store_format
        ORDER BY store_format ASC
    """
    return [dict(row) for row in bq_client.query(query).result()]


def create_adaptive_card(results):
    """
    Create Responsive Adaptive Card for Microsoft Teams
    Optimized for both mobile and desktop viewing
    """

    # Header section - ใช้ font ขนาดเล็กลงเล็กน้อยเพื่อความเหมาะสมบนมือถือ
    card_body = [
        {
            "type": "TextBlock",
            "text": "📊 Sales & GP by Store Format",
            "weight": "Bolder",
            "size": "Large",
            "color": "Accent",
            "wrap": True
        },
        {
            "type": "TextBlock",
            "text": f"TransactionDate: {yesterday}",
            "spacing": "None",
            "size": "Small",
            "isSubtle": True,
            "wrap": True
        }
    ]

    # Table Header - ใช้ weight แทน fixed width เพื่อให้ responsive
    card_body.append({
        "type": "Container",
        "style": "emphasis",
        "items": [
            {
                "type": "ColumnSet",
                "columns": [
                    {
                        "type": "Column",
                        "width": "stretch",  # ให้คอลัมน์ Store Format ยืดได้
                        "verticalContentAlignment": "Center",
                        "items": [{
                            "type": "TextBlock",
                            "text": "Store Format",
                            "weight": "Bolder",
                            "size": "Medium",
                            "wrap": True
                        }]
                    },
                    {
                        "type": "Column",
                        "width": "auto",  # ให้ปรับตามเนื้อหา
                        "verticalContentAlignment": "Center",
                        "items": [{
                            "type": "TextBlock",
                            "text": "Sales (M)",
                            "weight": "Bolder",
                            "size": "Medium",
                            "horizontalAlignment": "Right",
                            "wrap": True
                        }]
                    },
                    {
                        "type": "Column",
                        "width": "auto",
                        "verticalContentAlignment": "Center",
                        "items": [{
                            "type": "TextBlock",
                            "text": "GP (M)",
                            "weight": "Bolder",
                            "size": "Medium",
                            "horizontalAlignment": "Right",
                            "wrap": True
                        }]
                    }
                ],
                "spacing": "Small"
            }
        ],
        "spacing": "Medium",
        "separator": True,
        "bleed": True
    })
    
    # Table Rows - ใช้ pattern เดียวกันเพื่อความสม่ำเสมอ
    for idx, r in enumerate(results):
        # สลับสี background เบาๆ เพื่อให้อ่านง่าย (optional)
        row_style = "default" if idx % 2 == 0 else "default"
        
        card_body.append({
            "type": "Container",
            "style": row_style,
            "items": [
                {
                    "type": "ColumnSet",
                    "columns": [
                        {
                            "type": "Column",
                            "width": "stretch",
                            "verticalContentAlignment": "Center",
                            "items": [{
                                "type": "TextBlock",
                                "text": r['store_format'],
                                "wrap": True,
                                "size": "Default",
                                "weight": "Bolder",
                                "color": "Default"
                            }]
                        },
                        {
                            "type": "Column",
                            "width": "auto",
                            "verticalContentAlignment": "Center",
                            "spacing": "Medium",
                            "items": [{
                                "type": "TextBlock",
                                "text": f"{r['sale']:,.2f}",
                                "size": "Default",
                                "horizontalAlignment": "Right",
                                "color": "Good",
                                "weight": "Bolder",
                                "wrap": False
                            }]
                        },
                        {
                            "type": "Column",
                            "width": "auto",
                            "verticalContentAlignment": "Center",
                            "spacing": "Medium",
                            "items": [{
                                "type": "TextBlock",
                                "text": f"{r['gp']:,.2f}",
                                "size": "Default",
                                "horizontalAlignment": "Right",
                                "color": "Accent",
                                "weight": "Bolder",
                                "wrap": False
                            }]
                        }
                    ],
                    "spacing": "Small"
                }
            ],
            "spacing": "Small",
            "separator": True,
            "bleed": True
        })
    
    # Footer (optional) - เพิ่มข้อมูลสรุป
    total_sale = sum(r['sale'] for r in results)
    total_gp = sum(r['gp'] for r in results)
    
    card_body.append({
        "type": "Container",
        "style": "emphasis",
        "items": [
            {
                "type": "ColumnSet",
                "columns": [
                    {
                        "type": "Column",
                        "width": "stretch",
                        "verticalContentAlignment": "Center",
                        "items": [{
                            "type": "TextBlock",
                            "text": "**TOTAL**",
                            "weight": "Bolder",
                            "size": "Medium",
                            "wrap": True
                        }]
                    },
                    {
                        "type": "Column",
                        "width": "auto",
                        "verticalContentAlignment": "Center",
                        "spacing": "Medium",
                        "items": [{
                            "type": "TextBlock",
                            "text": f"**{total_sale:,.2f}**",
                            "size": "Medium",
                            "horizontalAlignment": "Right",
                            "weight": "Bolder",
                            "wrap": False
                        }]
                    },
                    {
                        "type": "Column",
                        "width": "auto",
                        "verticalContentAlignment": "Center",
                        "spacing": "Medium",
                        "items": [{
                            "type": "TextBlock",
                            "text": f"**{total_gp:,.2f}**",
                            "size": "Medium",
                            "horizontalAlignment": "Right",
                            "weight": "Bolder",
                            "wrap": False
                        }]
                    }
                ],
                "spacing": "Small"
            }
        ],
        "spacing": "Small",
        "separator": True,
        "bleed": True
    })
    
    adaptive_card = {
        "type": "message",
        "attachments": [{
            "contentType": "application/vnd.microsoft.card.adaptive",
            "content": {
                "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                "type": "AdaptiveCard",
                "version": "1.4",
                "body": card_body,
                # ลบ msteams width ออกเพื่อให้ responsive เต็มที่
                "msteams": {"width": "Full"}
            }
        }]
    }
    # print(json.dumps(adaptive_card, indent=2, ensure_ascii=False))
    return adaptive_card


def send_adaptive_card_to_teams(webhook_url, card_payload) -> None:
    """
    Send Adaptive Card to Microsoft Teams via webhook
    """
    http = urllib3.PoolManager()

    try:
        response = http.request(
            "POST",
            webhook_url,
            body=json.dumps(card_payload),
            headers={"Content-Type": "application/json"}
        )

        print("✅ Teams response status:", response.status)

        if response.status >= 300:
            print("❌ Error response:", response.data.decode("utf-8"))
        else:
            print("✅ Adaptive Card sent successfully!")

    except Exception as e:
        print(f"❌ Error sending to Teams: {str(e)}")
        raise


def main():
    print("🚀 Starting Data Quality notification check...")
    webhook = os.getenv("WEBHOOK")
    if not webhook:
        raise RuntimeError("❌ WEBHOOK environment variable is not set")
    print("📊 Querying BigQuery for failed data quality checks...")
    results = query_bigquery()

    if not results:
        print("✅ No failed rows found. Skip sending notification.")
        return
    print(f"⚠️  Found {len(results)} failed table(s). Preparing notification...")
    card_payload = create_adaptive_card(results)
    print("📤 Sending Adaptive Card to Microsoft Teams...")
    send_adaptive_card_to_teams(webhook, card_payload)
    print("✅ Process completed successfully!")


if __name__ == "__main__":
    main()