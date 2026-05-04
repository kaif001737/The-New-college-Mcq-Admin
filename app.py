from flask import Flask, render_template, request, redirect, session, url_for, send_file
from pymongo import MongoClient
from bson.objectid import ObjectId
import os
import pandas as pd
import io
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from flask import jsonify

app = Flask(__name__)
app.secret_key = "admin123"

import certifi

client = MongoClient("mongodb+srv://umiraoutlook_db_user:umira123@cluster0.x4b4h0j.mongodb.net/?appName=Cluster0", tlsCAFile=certifi.where())
db = client["mcq_system"]

# Admin login
@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        if request.form["username"] == "admin" and request.form["password"] == "admin":
            session["admin"] = True
            return redirect("/dashboard")
        else:
            return render_template("login.html", error="Invalid credentials")
    return render_template("login.html")

# Dashboard with Filter
@app.route("/dashboard")
def dashboard():
    if "admin" not in session:
        return redirect("/")
        
    search_query = request.args.get("search", "").strip()
    
    user_query = {}
    if search_query:
        user_query = {
            "$or": [
                {"first_name": {"$regex": search_query, "$options": "i"}},
                {"last_name": {"$regex": search_query, "$options": "i"}},
                {"email": {"$regex": search_query, "$options": "i"}},
                {"register_number": {"$regex": search_query, "$options": "i"}}
            ]
        }
        
    users = list(db.users.find(user_query))
    
    result_query = {}
    if search_query:
        result_query = {
            "register_number": {"$regex": search_query, "$options": "i"}
        }
    results = list(db.results.find(result_query))
    
    return render_template("dashboard.html", users=users, results=results, search_query=search_query)

@app.route("/edit_user/<user_id>", methods=["GET", "POST"])
def edit_user(user_id):
    if "admin" not in session:
        return redirect("/")
        
    if request.method == "POST":
        db.users.update_one(
            {"_id": ObjectId(user_id)},
            {"$set": {
                "first_name": request.form.get("first_name"),
                "last_name": request.form.get("last_name"),
                "email": request.form.get("email"),
                "register_number": request.form.get("register_number"),
                "mobile": request.form.get("mobile"),
                "degree": request.form.get("degree"),
                "batch": request.form.get("batch"),
                "level": request.form.get("level"),
                "semester": request.form.get("semester"),
                "subject": request.form.get("subject")
            }}
        )
        return redirect("/dashboard")
        
    user = db.users.find_one({"_id": ObjectId(user_id)})
    return render_template("edit_user.html", user=user)

@app.route("/delete_user/<user_id>")
def delete_user(user_id):
    if "admin" not in session:
        return redirect("/")
    db.users.delete_one({"_id": ObjectId(user_id)})
    return redirect("/dashboard")

@app.route("/delete_result/<result_id>")
def delete_result(result_id):
    if "admin" not in session:
        return redirect("/")
    db.results.delete_one({"_id": ObjectId(result_id)})
    return redirect("/dashboard")

@app.route("/clear_all_data", methods=["POST"])
def clear_all_data():
    if "admin" not in session:
        return redirect("/")
        
    db.users.delete_many({})
    db.results.delete_many({})
    
    return redirect("/dashboard")

@app.route("/view_user/<user_id>")
def view_user(user_id):
    if "admin" not in session:
        return redirect("/")
        
    user = db.users.find_one({"_id": ObjectId(user_id)})
    if not user:
        return redirect("/dashboard")
        
    reg_no = user.get("register_number")
    user_results = list(db.results.find({"register_number": reg_no}))
    
    return render_template("view_user.html", user=user, results=user_results)

@app.route("/export")
def export_data():
    if "admin" not in session:
        return redirect("/")
        
    users = list(db.users.find({}, {"_id": 0}))
    results = list(db.results.find({}, {"_id": 0}))
    
    df_users = pd.DataFrame(users)
    df_results = pd.DataFrame(results)
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        if not df_users.empty:
            df_users.to_excel(writer, sheet_name='Registrations', index=False)
        else:
            pd.DataFrame({'Message': ['No data']}).to_excel(writer, sheet_name='Registrations', index=False)
            
        if not df_results.empty:
            df_results.to_excel(writer, sheet_name='Results', index=False)
        else:
            pd.DataFrame({'Message': ['No data']}).to_excel(writer, sheet_name='Results', index=False)
            
    output.seek(0)
    return send_file(output, download_name="mcq_portal_data.xlsx", as_attachment=True)

@app.route("/analytics")
def analytics():
    if "admin" not in session:
        return redirect("/")
        
    users = list(db.users.find())
    results = list(db.results.find())
    
    # Calculate statistics
    total_users = len(users)
    total_exams = len(results)
    
    # 1. Pass/Fail ratio (assuming pass is >= 50%)
    passed = 0
    failed = 0
    violation_count = 0
    score_distribution = {"0-20%": 0, "21-40%": 0, "41-60%": 0, "61-80%": 0, "81-100%": 0}
    
    user_map_full = {}
    user_map = {}
    for u in users:
        reg_no = u.get("register_number", "")
        if reg_no:
            user_map_full[reg_no] = u
            user_map[reg_no] = f"{u.get('first_name', '')} {u.get('last_name', '')}".strip()
            
    passed_students = []
    failed_students = []

    for r in results:
        score = r.get("score", 0)
        total = r.get("total", 1) if r.get("total", 0) > 0 else 1
        percent = (score / total) * 100
        
        reg_no = r.get("register_number", "")
        user_info = user_map_full.get(reg_no, {})
        name = user_map.get(reg_no, "Unknown Student")
        email = user_info.get("email", "")
        
        student_data = {
            "result_id": str(r.get("_id")),
            "name": name,
            "register_number": reg_no,
            "email": email,
            "score": score,
            "total": total,
            "percent": round(percent, 1),
            "violation": r.get("terminated_due_to_violation", False)
        }
        
        if percent >= 50:
            passed += 1
            passed_students.append(student_data)
        else:
            failed += 1
            failed_students.append(student_data)
            
        if r.get("terminated_due_to_violation"):
            violation_count += 1
            
        if percent <= 20: score_distribution["0-20%"] += 1
        elif percent <= 40: score_distribution["21-40%"] += 1
        elif percent <= 60: score_distribution["41-60%"] += 1
        elif percent <= 80: score_distribution["61-80%"] += 1
        else: score_distribution["81-100%"] += 1
        
    degree_counts = {}
    for u in users:
        degree = u.get("degree", "Unknown") or "Unknown"
        degree_counts[degree] = degree_counts.get(degree, 0) + 1
        
    # 3. Top Performers
    valid_results = [r for r in results if not r.get("terminated_due_to_violation")]
    valid_results.sort(key=lambda x: (x.get("score", 0) / (x.get("total", 1) if x.get("total", 0) > 0 else 1)), reverse=True)
    top_results = valid_results[:5]
    
    top_performers = []
    for r in top_results:
        reg_no = r.get("register_number", "")
        name = user_map.get(reg_no, "Unknown Student")
        score = r.get("score", 0)
        total = r.get("total", 1) if r.get("total", 0) > 0 else 1
        percent = round((score / total) * 100, 1)
        top_performers.append({
            "name": name,
            "register_number": reg_no,
            "score": score,
            "total": total,
            "percent": percent
        })
        
    stats = {
        "total_users": total_users,
        "total_exams": total_exams,
        "passed": passed,
        "failed": failed,
        "violation_count": violation_count,
        "normal_completion": total_exams - violation_count,
        "score_distribution": score_distribution,
        "degree_counts": degree_counts,
        "top_performers": top_performers
    }
    
    return render_template("analytics.html", stats=stats, passed_students=passed_students, failed_students=failed_students)

@app.route("/send_pass_email", methods=["POST"])
def send_pass_email():
    if "admin" not in session:
        return jsonify({"error": "Unauthorized"}), 401
        
    data = request.json
    email = data.get("email")
    name = data.get("name")
    score = data.get("score")
    total = data.get("total")
    percent = data.get("percent")
    
    if not email:
        return jsonify({"error": "No email provided"}), 400
        
    sender_email = "thenewcollegemcq@gmail.com"
    sender_password = "dgmd uaoy scus cmzp"
    
    msg = MIMEMultipart("alternative")
    msg["Subject"] = "Congratulations! You have Passed the Examination"
    msg["From"] = f"The New College Admin <{sender_email}>"
    msg["To"] = email
    
    html = f"""
    <html>
      <body style="font-family: Arial, sans-serif; background-color: #f9f4ec; padding: 30px; color: #101828;">
        <div style="max-width: 600px; margin: 0 auto; background: #ffffff; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 15px rgba(0,0,0,0.1);">
          <div style="background: linear-gradient(135deg, #7a0b0b 0%, #9b1515 100%); padding: 25px; text-align: center;">
            <h1 style="color: #ffffff; margin: 0; font-family: 'Georgia', serif;">Examination Results</h1>
          </div>
          <div style="padding: 30px;">
            <p style="font-size: 16px;">Dear <strong>{name}</strong>,</p>
            <p style="font-size: 16px; line-height: 1.6;">We are pleased to inform you that you have successfully passed your recent MCQ examination.</p>
            
            <div style="background-color: #fff7e6; border-left: 4px solid #d7b15c; padding: 15px; margin: 25px 0; border-radius: 0 8px 8px 0;">
                <h3 style="margin: 0 0 10px 0; color: #5b0707;">Your Score Details:</h3>
                <p style="margin: 5px 0;"><strong>Score:</strong> {score} out of {total}</p>
                <p style="margin: 5px 0;"><strong>Percentage:</strong> {percent}%</p>
                <p style="margin: 5px 0; color: #2e7d32; font-weight: bold;">Status: PASS</p>
            </div>
            
            <p style="font-size: 16px; line-height: 1.6;">Congratulations on your excellent performance. We wish you continued success in your academic journey.</p>
            
            <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid #eee; color: #667085; font-size: 14px;">
              <p style="margin: 5px 0;">Best regards,</p>
              <p style="margin: 5px 0;"><strong>Admin Team</strong></p>
              <p style="margin: 5px 0;">The New College</p>
            </div>
          </div>
        </div>
      </body>
    </html>
    """
    
    part = MIMEText(html, "html")
    msg.attach(part)
    
    try:
        server = smtplib.SMTP("smtp.gmail.com", 587)
        server.starttls()
        server.login(sender_email, sender_password)
        server.sendmail(sender_email, email, msg.as_string())
        server.quit()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/live_score_distribution")
def live_score_distribution():
    if "admin" not in session:
        return {"error": "Unauthorized"}, 401
    
    results = list(db.results.find())
    score_distribution = {"0-20%": 0, "21-40%": 0, "41-60%": 0, "61-80%": 0, "81-100%": 0}
    
    for r in results:
        score = r.get("score", 0)
        total = r.get("total", 1) if r.get("total", 0) > 0 else 1
        percent = (score / total) * 100
        
        if percent <= 20: score_distribution["0-20%"] += 1
        elif percent <= 40: score_distribution["21-40%"] += 1
        elif percent <= 60: score_distribution["41-60%"] += 1
        elif percent <= 80: score_distribution["61-80%"] += 1
        else: score_distribution["81-100%"] += 1
        
    return score_distribution

@app.route("/logout")
def logout():
    session.pop("admin", None)
    return redirect("/")

if __name__ == "__main__":
    app.run(host="0.0.0.0",port=5001, debug=True)