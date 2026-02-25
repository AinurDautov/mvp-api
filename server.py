from flask import Flask, request, jsonify
import win32com.client
import pythoncom
from datetime import datetime

IB_PATH = r"C:\Users\ainur\1с\InfoBase6"

def connect_1c():
    pythoncom.CoInitialize()
    v8 = win32com.client.gencache.EnsureDispatch("V83.COMConnector")
    conn_str = f'File="{IB_PATH}";'
    return v8.Connect(conn_str)

app = Flask(__name__)

@app.get("/ping")
def ping():
    return jsonify({"ok": True, "msg": "API alive"})

@app.post("/inspection")
def create_inspection():
    data = request.get_json(force=True) or {}

    comment = data.get("comment", "")
    status = data.get("status", "NEW")
    mobile_id = data.get("mobileId", "")

    conn = connect_1c()

    doc = conn.Documents.Inspection.CreateDocument()
    doc.Date = datetime.now()
    doc.Comment = comment
    doc.Status = status
    doc.MobileID = mobile_id
    doc.Write()

    return jsonify({
        "ok": True,
        "number": doc.Number,
        "date": str(doc.Date)
    })

@app.get("/inspections")
def get_inspections():
    conn = connect_1c()

    q = conn.NewObject("Запрос")
    q.Text = """
    SELECT TOP 20
        Inspection.Ref AS Ref,
        Inspection.Date AS Date,
        Inspection.Number AS Number,
        Inspection.Comment AS Comment,
        Inspection.Status AS Status,
        Inspection.MobileID AS MobileID
    FROM
        Document.Inspection AS Inspection
    ORDER BY
        Inspection.Date DESC
    """

    res = q.Execute().Select()

    items = []
    while res.Next():
        items.append({
            "ref": str(res.Ref),
            "date": str(res.Date),
            "number": res.Number,
            "comment": res.Comment,
            "status": res.Status,
            "mobileId": res.MobileID
        })

    return jsonify({"ok": True, "items": items})

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8080)