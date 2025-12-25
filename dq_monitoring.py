import os
import json
from datetime import datetime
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

# Get current Bangkok time
bangkok_time = datetime.now(ZoneInfo("Asia/Bangkok"))


def query_bigquery():
    """
    Run BigQuery query to get failed data quality results
    """
    query = """
        SELECT table_id, resource_name,
            ROUND(ANY_VALUE(score), 2) AS score,
            CASE
                WHEN LOGICAL_OR(passed = FALSE) THEN 'Failed'
                ELSE 'Passed'
            END AS status,
            STRING_AGG(DISTINCT rule_dimension ORDER BY rule_dimension) AS failed_dimensions,
            MAX(job_end_time) AS job_time,
            dq_link
        FROM `cfg-analytics-factory-prd-01.dq_monitoring.v_data_quality`
        WHERE DATE(job_start_time) = CURRENT_DATE() AND NOT rule_passed
        GROUP BY table_id, resource_name, dq_link
    """
    return [dict(row) for row in bq_client.query(query).result()]


def bq_resource_to_console_url(resource_name: str) -> str:
    """
    Convert BigQuery resource name to Console URL
    """
    parts = resource_name.strip("/").split("/")
    project = parts[2]
    dataset = parts[4]
    table = parts[6]
    return (
        f"https://console.cloud.google.com/bigquery?"
        f"project={project}&p={project}&d={dataset}&t={table}&page=table"
    )


def create_adaptive_card(results, user_name, dashboard_url):
    """
    Create Adaptive Card for Microsoft Teams - Mobile Optimized
    """
    cur_date_str = bangkok_time.strftime("%Y-%m-%d %H:%M")
    
    # Header section
    card_body = [
        {
            "type": "TextBlock",
            "text": "🚨 DATA QUALITY ALERT",
            "weight": "Bolder",
            "size": "Large",
            "color": "Attention"
        },
        {
            "type": "TextBlock",
            "text": f"🕒 {cur_date_str}",
            "spacing": "None",
            "isSubtle": True,
            "wrap": True,
            "size": "Small"
        },
        {
            "type": "TextBlock",
            "text": f"📌 Failed Tables: {len(results)}",
            "spacing": "None",
            "isSubtle": True,
            "wrap": True,
            "size": "Small"
        }
    ]
    
    # Table Rows - Mobile Optimized (No header row, use card style)
    for idx, r in enumerate(results, start=1):
        table_url = r["dq_link"]
        
        # แต่ละ failed table จะเป็น container แยกกัน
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
                            "items": [
                                {
                                    "type": "TextBlock",
                                    "text": f"**[{r['table_id']}]({table_url})**",
                                    "wrap": True,
                                    "size": "Medium",
                                    "weight": "Bolder"
                                },
                                {
                                    "type": "ColumnSet",
                                    "columns": [
                                        {
                                            "type": "Column",
                                            "width": "auto",
                                            "items": [
                                                {
                                                    "type": "TextBlock",
                                                    "text": "Score:",
                                                    "size": "Small",
                                                    "isSubtle": True
                                                }
                                            ]
                                        },
                                        {
                                            "type": "Column",
                                            "width": "auto",
                                            "items": [
                                                {
                                                    "type": "TextBlock",
                                                    "text": f"**{r['score']}**",
                                                    "size": "Small",
                                                    "color": "Attention",
                                                    "weight": "Bolder"
                                                }
                                            ],
                                            "spacing": "Small"
                                        }
                                    ],
                                    "spacing": "Small"
                                },
                                {
                                    "type": "TextBlock",
                                    "text": f"Rule: {r['failed_dimensions'] or '-'}",
                                    "wrap": True,
                                    "size": "Small",
                                    "isSubtle": True,
                                    "spacing": "Small"
                                }
                            ]
                        }
                    ]
                }
            ],
            "spacing": "Small",
            "separator": True,
            "bleed": True
        })
    
    # Footer
    card_body.append({
        "type": "ActionSet",
        "actions": [
            {
                "type": "Action.OpenUrl",
                "title": "🔎 View Dashboard",
                "url": dashboard_url,
                "style": "positive"
            }
        ],
        "spacing": "Medium"
    })
    
    return {
        "type": "message",
        "attachments": [{
            "contentType": "application/vnd.microsoft.card.adaptive",
            "content": {
                "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                "type": "AdaptiveCard",
                "version": "1.4",
                "body": card_body,
                "msteams": {"width": "200"}
            }
        }]
    }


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
    
    user_name = "Kanittha Rungyaem"
    dashboard_url = "https://lookerstudio.google.com/s/u25xK_f2YmM"
    
    card_payload = create_adaptive_card(
        results,
        user_name,
        dashboard_url
    )
    
    print("📤 Sending Adaptive Card to Microsoft Teams...")
    send_adaptive_card_to_teams(webhook, card_payload)
    
    print("✅ Process completed successfully!")


if __name__ == "__main__":
    main()
