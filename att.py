import streamlit as st
import pandas as pd
import smtplib
import random
import os
from email.mime.text import MIMEText
from datetime import datetime
from openpyxl import load_workbook
st.set_page_config(page_title="Pro Attendance System", layout="wide")

# ================== 🔐 YOUR GMAIL ==================
SENDER_EMAIL = "fvishal87@gmail.com"
APP_PASSWORD = "fqaqpoormygrxdov"
# ===================================================

USER_FILE = "users.xlsx"
ATT_FILE = "attendance.xlsx"

# Create files if not exist
if not os.path.exists(USER_FILE):
    pd.DataFrame(columns=["Email","Password"]).to_excel(USER_FILE,index=False)

if not os.path.exists(ATT_FILE):
    pd.DataFrame(columns=["Name","Course","Roll","Status","Date"]).to_excel(ATT_FILE,index=False)

# ---------- SESSION ----------
if "logged_user" not in st.session_state:
    st.session_state.logged_user = None

if "otp" not in st.session_state:
    st.session_state.otp = None

if "temp_email" not in st.session_state:
    st.session_state.temp_email = None

# ---------- SEND OTP ----------
def send_otp(receiver_email):
    otp = str(random.randint(100000,999999))
    st.session_state.otp = otp
    st.session_state.temp_email = receiver_email

    msg = MIMEText(f"Your OTP is: {otp}")
    msg["Subject"] = "Email Verification OTP"
    msg["From"] = SENDER_EMAIL
    msg["To"] = receiver_email

    try:
        server = smtplib.SMTP("smtp.gmail.com",587)
        server.starttls()
        server.login(SENDER_EMAIL,APP_PASSWORD)
        server.send_message(msg)
        server.quit()
        st.success("OTP Sent Successfully ✅ Check your Email")
    except:
        st.error("Email Sending Failed ❌ Check Gmail & App Password")

# ================= AUTH SECTION =================
if st.session_state.logged_user is None:

    st.title("🎓 Pro Attendance System")

    option = st.radio("Select Option", ["Login", "Register"], horizontal=True)

    # ================= REGISTER =================
    if option == "Register":

        email = st.text_input("Email")
        password = st.text_input("Password", type="password")

        if st.button("Send OTP"):
            if email and password:
                st.session_state.temp_password = password
                send_otp(email)
            else:
                st.warning("Fill all fields")

        otp_input = st.text_input("Enter OTP")

        if st.button("Verify & Register"):
            if otp_input == st.session_state.otp:

                users = pd.read_excel(USER_FILE)

                new_user = pd.DataFrame(
                    [[st.session_state.temp_email,
                      st.session_state.temp_password]],
                    columns=["Email","Password"]
                )

                users = pd.concat([users,new_user],ignore_index=True)
                users.to_excel(USER_FILE,index=False)

                st.success("Registration Successful 🎉 Now Login")

            else:
                st.error("Invalid OTP")

    # ================= LOGIN =================
    elif option == "Login":

        email = st.text_input("Email")
        password = st.text_input("Password", type="password")

        if st.button("Login"):
            users = pd.read_excel(USER_FILE)

            user = users[(users["Email"]==email) &
                         (users["Password"]==password)]

            if not user.empty:
                st.session_state.logged_user = email
                st.rerun()
            else:
                st.error("Invalid Email or Password")

# ================= DASHBOARD =================
else:

    st.sidebar.title("📌 Menu")
    menu = st.sidebar.selectbox("Navigation",
        ["Home","Mark Attendance","View Records","Analytics","Logout"])

    st.title("🎓 Attendance Dashboard")

    if menu == "Home":
        st.success(f"Welcome {st.session_state.logged_user}")

    elif menu == "Mark Attendance":

        name = st.text_input("Student Name")
        course = st.selectbox("Course",["BCA","BTech","MBA","MCA"])
        roll = st.text_input("Roll Number")
        status = st.radio("Status",["Present","Absent"])

        if st.button("Submit Attendance"):
            if name and roll:
                df = pd.read_excel(ATT_FILE)

                new_data = pd.DataFrame(
                    [[name,course,roll,status,
                      datetime.now().strftime("%Y-%m-%d %H:%M:%S")]],
                    columns=["Name","Course","Roll","Status","Date"]
                )

                df = pd.concat([df,new_data],ignore_index=True)
                df.to_excel(ATT_FILE,index=False)

                # AUTO COLUMN WIDTH
                wb = load_workbook(ATT_FILE)
                ws = wb.active

                for column in ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    ws.column_dimensions[column_letter].width = max_length + 2

                wb.save(ATT_FILE)

                st.success("Attendance Saved ✅")
            else:
                st.warning("Fill all fields")

    elif menu == "View Records":
        df = pd.read_excel(ATT_FILE)
        st.dataframe(df,use_container_width=True)

    elif menu == "Analytics":
        df = pd.read_excel(ATT_FILE)
        st.bar_chart(df["Status"].value_counts())

    elif menu == "Logout":
        st.session_state.logged_user = None
        st.rerun()