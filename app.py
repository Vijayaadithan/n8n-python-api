from flask import Flask, request, jsonify
import requests
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

app = Flask(__name__)

@app.route("/", methods=["GET"])
def home():
    return jsonify({"status": "running", "message": "Python API is live on Render"})

@app.route("/run", methods=["POST"])
def run_script():
    try:
        data = request.get_json()
        organization = data.get("organization")
        project = data.get("project")
        query_id = data.get("query_id")
        personal_access_token = data.get("personal_access_token")

        if not all([organization, project, query_id, personal_access_token]):
            return jsonify({"error": "Missing required parameters"}), 400

        output_file = "QA_Item_Query_Results.xlsx"
        url = f"https://dev.azure.com/{organization}/{project}/_apis/wit/wiql/{query_id}?api-version=7.0"
        headers = {"Content-Type": "application/json"}

        response = requests.get(url, headers=headers, auth=("", personal_access_token))
        response.raise_for_status()
        data = response.json()
        work_item_ids = [item["id"] for item in data.get("workItems", [])]

        if not work_item_ids:
            return jsonify({"message": "No work items found."})

        ids_str = ",".join(map(str, work_item_ids))
        work_items_url = f"https://dev.azure.com/{organization}/_apis/wit/workitems?ids={ids_str}&api-version=7.0"
        work_items_response = requests.get(work_items_url, headers=headers, auth=("", personal_access_token))
        work_items_response.raise_for_status()
        work_items = work_items_response.json()["value"]

        rows = []
        for item in work_items:
            fields = item["fields"]
            rows.append({
                "ID": item["id"],
                "Title": fields.get("System.Title", ""),
                "Assigned To": fields.get("System.AssignedTo", {}).get("displayName", ""),
                "State": fields.get("System.State", ""),
                "Work Item Type": fields.get("System.WorkItemType", "")
            })

        df = pd.DataFrame(rows)
        df.to_excel(output_file, index=False)

        return jsonify({
            "status": "success",
            "message": "Excel generated successfully",
            "total_rows": len(rows)
        })

    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8080)
