"""
Attendance processing app with activation protection, voice prompts,
and per-employee Excel report generation.

Author: Amr Al Qarm
Description: On startup, this app requires activation by typing "Amr Al Qarm".
A valid activation is remembered for 48 hours.
"""

import json
import os
import re
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from datetime import datetime, timedelta
from tkinter import filedialog, messagebox
import pandas as pd
import pyttsx3

AUTH_PASSWORD = "Amr Al Qarm"
AUTH_FILE = "auth_status.json"
AUTH_EXPIRY_SECONDS = 48 * 3600


def process_excel(file_path, target_time_str, work_hours_required=8.0, overtime_enabled=False):
    try:
        required_hours = float(work_hours_required)
        if required_hours <= 0:
            raise ValueError("عدد ساعات العمل يجب أن يكون أكبر من صفر")

        # 1. قراءة ملف الإكسل الأصلي
        try:
            df = pd.read_excel(file_path, engine='openpyxl')
        except:
            try:
                df = pd.read_excel(file_path, engine='xlrd')
            except:
                df = pd.read_excel(file_path)

        # تنظيف أسماء الأعمدة من أي مسافات زائدة
        df.columns = df.columns.str.strip()

        # طباعة أسماء الأعمدة لمعرفة ما هو موجود فعلياً
        print("الأعمدة الموجودة في الملف:", df.columns.tolist())

        # البحث عن أعمدة الأسماء والتاريخ/الوقت بأسماء مختلفة محتملة
        name_col = None
        time_col = None
        
        # قائمة الأسماء المحتملة لعمود الأسماء
        possible_name_cols = ["الاسم", "اسم", "Name", "name", "employee_name", "الأسم"]
        
        # قائمة الأسماء المحتملة لعمود التاريخ/الوقت
        possible_time_cols = [
            "التاريخ/وقت", "التاريخ / وقت", "التاريخ/وقّت", "التاريخ / وقّت",
            "التاريخ", "وقت", "Time", "time", "Date", "date",
            "التاريخ/وقت", "تاريخ/وقت"
        ]
        
        for col in df.columns:
            # إزالة المسافات الزائدة والمقارنة
            col_clean = col.strip()
            if col_clean in possible_name_cols:
                name_col = col
                break
        
        for col in df.columns:
            col_clean = col.strip()
            if col_clean in possible_time_cols:
                time_col = col
                break
        
        # إذا لم يتم العثور على الأعمدة، حاول البحث باستخدام contains
        if name_col is None:
            for col in df.columns:
                if "اسم" in col or "Name" in col or "name" in col:
                    name_col = col
                    break
        
        if time_col is None:
            for col in df.columns:
                if "تاريخ" in col or "Time" in col or "time" in col or "Date" in col or "date" in col:
                    time_col = col
                    break
        
        if name_col is None:
            raise ValueError(f"لم يتم العثور على عمود الأسماء. الأعمدة الموجودة: {df.columns.tolist()}")
        
        if time_col is None:
            raise ValueError(f"لم يتم العثور على عمود التاريخ/الوقت. الأعمدة الموجودة: {df.columns.tolist()}")

        print(f"تم العثور على عمود الأسماء: '{name_col}'")
        print(f"تم العثور على عمود التاريخ/الوقت: '{time_col}'")

        # إعادة تسمية الأعمدة لتوحيدها
        df = df.rename(columns={name_col: "الاسم", time_col: "التاريخ / وقت"})

        # 2. فلترة البيانات (تجاهل الصفوف التي لا تحتوي على اسم موظف حقيقي أو بها أرقام فقط)
        def is_valid_name(name):
            if pd.isna(name):
                return False
            name_str = str(name).strip()
            # إذا كان الاسم عبارة عن أرقام فقط (خطأ جهاز البصمة)، يتم تجاهله
            if name_str.isdigit():
                return False
            # تجاهل الصفوف الفارغة أو التي تحتوي على مسافات فقط
            if not name_str:
                return False
            # تجاهل الأسماء التي تحتوي على "OUR COMPANY" (ليست أسماء موظفين)
            if "OUR COMPANY" in name_str.upper():
                return False
            return True

        # تصفية الأسماء الصالحة فقط
        df = df[df["الاسم"].apply(is_valid_name)]

        if df.empty:
            raise ValueError("لا توجد بيانات صالحة في الملف بعد التصفية")

        print(f"عدد الصفوف بعد التصفية: {len(df)}")
        print("الأسماء الموجودة:", df["الاسم"].unique().tolist())

        # 3. تحويل عمود التاريخ والوقت إلى صيغة datetime الخاصة ببايثون
        try:
            df["التاريخ / وقت"] = pd.to_datetime(df["التاريخ / وقت"], errors="coerce")
        except Exception as e:
            print(f"خطأ في تحويل التواريخ: {e}")
            # محاولة تحويل الأعمدة بشكل مختلف
            for col in df.columns:
                if "تاريخ" in col or "وقت" in col or "Time" in col or "Date" in col:
                    try:
                        df["التاريخ / وقت"] = pd.to_datetime(df[col], errors="coerce")
                        break
                    except:
                        continue
        
        df = df.dropna(subset=["التاريخ / وقت"])

        if df.empty:
            raise ValueError("لا توجد تواريخ صالحة في الملف")

        # استخراج التاريخ فقط والوقت فقط في أعمدة منفصلة لتسهيل الحسابات
        df["Date"] = df["التاريخ / وقت"].dt.date
        df["Time"] = df["التاريخ / وقت"].dt.time

        # تحويل وقت الحضور المستهدف المستلم من الواجهة (مثل "11:00") إلى صيغة وقت
        target_time = pd.to_datetime(target_time_str, format="%H:%M").time()

        # 4. تجميع البيانات لكل موظف على حدة
        grouped = df.groupby("الاسم")
        output_dir = "تقارير_الموظفين"
        os.makedirs(output_dir, exist_ok=True)

        for name, group in grouped:
            print(f"معالجة بيانات الموظف: {name}")
            employee_records = []
            # تجميع الحركات اليومية للموظف
            daily_groups = group.groupby("Date")

            for date, day_group in daily_groups:
                # ترتيب البصمات في اليوم تصاعدياً
                day_group = day_group.sort_values(by="التاريخ / وقت")

                # أول بصمة في اليوم هي الحضور، وآخر بصمة هي الانصراف
                first_punch = day_group["التاريخ / وقت"].iloc[0]
                last_punch = day_group["التاريخ / وقت"].iloc[-1]

                # أ) حساب دقائق التأخير (مقارنة أول بصمة بوقت الحضور المستهدف)
                punch_time = first_punch.time()
                # تحويل الأوقات لدقائق للمقارنة
                punch_minutes = punch_time.hour * 60 + punch_time.minute
                target_minutes = target_time.hour * 60 + target_time.minute

                delay_minutes = 0
                if punch_minutes > target_minutes:
                    delay_minutes = punch_minutes - target_minutes

                # ب) حساب عدد ساعات العمل (الفارق بين أول وأخر بصمة)
                work_duration = last_punch - first_punch
                work_hours = work_duration.total_seconds() / 3600

                # حساب العمل الإضافي فقط إذا تم تفعيله
                overtime_hours = 0.0
                expected_end = first_punch + timedelta(hours=required_hours)
                if overtime_enabled:
                    overtime_duration = last_punch - expected_end
                    overtime_hours = max(0.0, overtime_duration.total_seconds() / 3600)

                # تحديد ما إذا كان الموظف حقق ساعات العمل المطلوبة أم يعتبر غياب/يوم غير مكتمل
                is_full_day = 1 if work_hours >= required_hours else 0
                full_day_header = f"يوم عمل كامل (>={required_hours} ساعات)"

                employee_records.append(
                    {
                        "التاريخ": date,
                        "أول بصمة (حضور)": first_punch.strftime("%H:%M:%S"),
                        "آخر بصمة (انصراف)": last_punch.strftime("%H:%M:%S"),
                        "دقائق التأخير": delay_minutes,
                        "ساعات العمل": round(work_hours, 2),
                        full_day_header: "نعم" if is_full_day else "لا",
                        "ساعات العمل الإضافي": round(overtime_hours, 2) if overtime_enabled else 0.0,
                        "حالة اليوم": "مكتمل" if is_full_day else "غياب/غير مكتمل",
                    }
                )

            # تحويل سجلات الموظف إلى DataFrame
            emp_df = pd.DataFrame(employee_records)
            if emp_df.empty:
                continue

            # ج) إضافة أيام الجمعة تلقائياً بناءً على قاعدتك (إذا بصم الخميس ثم السبت)
            emp_df["التاريخ"] = pd.to_datetime(emp_df["التاريخ"])
            emp_df = emp_df.sort_values(by="التاريخ").reset_index(drop=True)

            all_dates = emp_df["التاريخ"].tolist()
            friday_records = []

            for i in range(len(all_dates) - 1):
                current_date = all_dates[i]
                next_date = all_dates[i + 1]

                # إذا كان اليوم الحالي هو الخميس واليوم التالي المكتوب هو السبت (الفارق يومين)
                if current_date.dayofweek == 3 and (next_date - current_date).days == 2:
                    friday_date = current_date + pd.Timedelta(days=1)

                    # التحقق من شرط ساعات العمل ليومي الخميس والسبت المحيطين بالجمعة
                    chk_thursday = emp_df.loc[
                        emp_df["التاريخ"] == current_date,
                        "ساعات العمل",
                    ].values[0]
                    chk_saturday = emp_df.loc[
                        emp_df["التاريخ"] == next_date, "ساعات العمل"
                    ].values[0]

                    friday_month_end = friday_date + pd.offsets.MonthEnd(0)
                    add_friday = False

                    if chk_thursday >= required_hours and chk_saturday >= required_hours:
                        add_friday = True
                    elif friday_date.day == 1 and friday_date.dayofweek == 4:
                        add_friday = True
                    elif friday_date == friday_month_end and friday_date.dayofweek == 4:
                        add_friday = True

                    if add_friday:
                        friday_records.append(
                            {
                                "التاريخ": friday_date,
                                "أول بصمة (حضور)": "يوم جمعة مضاف",
                                "آخر بصمة (انصراف)": "يوم جمعة مضاف",
                                "دقائق التأخير": 0,
                                "ساعات العمل": required_hours,
                                full_day_header: "نعم",
                                "ساعات العمل الإضافي": 0.0,
                                "حالة اليوم": "جمعة محسوبة",
                            }
                        )

            if friday_records:
                friday_df = pd.DataFrame(friday_records)
                emp_df = (
                    pd.concat([emp_df, friday_df])
                    .sort_values(by="التاريخ")
                    .reset_index(drop=True)
                )

            # إضافة أي جمعة مفقودة داخل نطاق التواريخ للموظف واعتبارها "جمعة محسوبة"
            if not emp_df.empty:
                emp_df = emp_df.sort_values(by="التاريخ").reset_index(drop=True)
                min_date = emp_df["التاريخ"].min()
                max_date = emp_df["التاريخ"].max()

                # جمع كل تواريخ الجُمَع (weekday == 4) بين min_date و max_date
                all_fridays = []
                cur = pd.to_datetime(min_date).normalize()
                end = pd.to_datetime(max_date).normalize()
                while cur <= end:
                    if cur.dayofweek == 4:
                        all_fridays.append(cur.date())
                    cur = cur + pd.Timedelta(days=1)

                existing_dates = set(emp_df["التاريخ"].dt.date.tolist())
                missing_fridays = [d for d in all_fridays if d not in existing_dates]

                added_fridays = []
                for friday_date in missing_fridays:
                    added_fridays.append(
                        {
                            "التاريخ": pd.to_datetime(friday_date),
                            "أول بصمة (حضور)": "يوم جمعة مضاف",
                            "آخر بصمة (انصراف)": "يوم جمعة مضاف",
                            "دقائق التأخير": 0,
                            "ساعات العمل": required_hours,
                            full_day_header: "نعم",
                            "ساعات العمل الإضافي": 0.0,
                            "حالة اليوم": "جمعة محسوبة",
                        }
                    )

                if added_fridays:
                    friday_add_df = pd.DataFrame(added_fridays)
                    emp_df = (
                        pd.concat([emp_df, friday_add_df])
                        .sort_values(by="التاريخ")
                        .reset_index(drop=True)
                    )

                # ضبط أيام بداية ونهاية الشهر إن كانت جمعة لتُعتبر ناجحة
                first_day = emp_df.loc[0, "التاريخ"]
                last_day = emp_df.loc[emp_df.index[-1], "التاريخ"]
                month_end = last_day + pd.offsets.MonthEnd(0)

                if first_day.day == 1 and first_day.dayofweek == 4:
                    emp_df.loc[emp_df["التاريخ"] == first_day, "حالة اليوم"] = "مكتمل"
                    emp_df.loc[emp_df["التاريخ"] == first_day, full_day_header] = "نعم"

                if last_day == month_end and last_day.dayofweek == 4:
                    emp_df.loc[emp_df["التاريخ"] == last_day, "حالة اليوم"] = "مكتمل"
                    emp_df.loc[emp_df["التاريخ"] == last_day, full_day_header] = "نعم"

            # د) حساب الخلاصة الإجمالية للموظف في أسفل الشيت
            total_delay = emp_df["دقائق التأخير"].sum()
            # الأيام غير المكتملة أو الغياب (الأيام التي عمل فيها أقل من ساعات العمل المطلوبة ولم تكن جمعة مضافة)
            total_absence_days = len(
                emp_df[
                    (emp_df["ساعات العمل"] < required_hours)
                    & (emp_df["حالة اليوم"] != "جمعة محسوبة")
                ]
            )
            total_overtime_hours = emp_df["ساعات العمل الإضافي"].sum() if overtime_enabled else 0.0

            # تنسيق التاريخ للعرض النهائي
            emp_df["التاريخ"] = emp_df["التاريخ"].dt.strftime("%Y-%m-%d")

            # إنشاء شيت الخلاصة التجميعية للموظف
            summary_data = {
                "التاريخ": ["إجمالي دقائق التأخير خلال الشهر", f"عدد أيام الغياب (< {required_hours} ساعات)"],
                "أول بصمة (حضور)": [total_delay, total_absence_days],
                "آخر بصمة (انصراف)": ["", ""],
                "دقائق التأخير": ["", ""],
                "ساعات العمل": ["", ""],
                full_day_header: ["", ""],
                "ساعات العمل الإضافي": [total_overtime_hours if overtime_enabled else "", ""],
                "حالة اليوم": ["", ""],
            }
            summary_df = pd.DataFrame(summary_data)

            # دمج جدول الأيام اليومي مع جدول الإجماليات النهائي
            final_emp_df = pd.concat([emp_df, summary_df], ignore_index=True)

            # تنظيف اسم الموظف ليكون صالحاً كاسم ملف إكسل
            clean_name = re.sub(r'[\\/*?:"<>|]', "", str(name)).strip()
            safe_filename = os.path.join(output_dir, f"{clean_name}.xlsx")

            # حفظ ملف الإكسل الخاص بالموظف الحالي
            final_emp_df.to_excel(safe_filename, index=False, engine='openpyxl')
            print(f"تم حفظ ملف: {safe_filename}")

        return len(grouped), output_dir
    except Exception as e:
        raise e

def open_link(url):
    try:
        webbrowser.open(url)
    except Exception as exc:
        print(f"Unable to open link: {exc}")

def _speak_sync(text):
    try:
        import win32com.client

        speaker = win32com.client.Dispatch("SAPI.SpVoice")
        voices = speaker.GetVoices()
        selected_voice = None
        for voice in voices:
            voice_name = voice.GetDescription().lower()
            if "female" in voice_name or "zira" in voice_name or "susan" in voice_name or "hazel" in voice_name:
                selected_voice = voice
                break
        if selected_voice:
            speaker.Voice = selected_voice
        speaker.Rate = 1
        speaker.Volume = 100
        speaker.Speak(str(text))
    except Exception as exc:
        try:
            engine = pyttsx3.init(driverName="sapi5")
            voices = engine.getProperty("voices")
            selected_voice = None
            for voice in voices:
                voice_name = voice.name.lower()
                if "female" in voice_name or "zira" in voice_name or "susan" in voice_name or "hazel" in voice_name:
                    selected_voice = voice.id
                    break
            if selected_voice:
                engine.setProperty("voice", selected_voice)
            engine.setProperty("rate", 170)
            engine.setProperty("volume", 1.0)
            engine.say(str(text))
            engine.runAndWait()
        except Exception as fallback_exc:
            print("[VOICE]", text, exc, fallback_exc)


def speak(text):
    threading.Thread(target=_speak_sync, args=(text,), daemon=True).start()


def normalize_activation_name(name):
    return " ".join(str(name).strip().lower().split())


def is_recent_activation():
    if not os.path.exists(AUTH_FILE):
        return False
    try:
        with open(AUTH_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        activated_at = data.get("activated_at")
        if not activated_at:
            return False
        last_time = datetime.fromisoformat(activated_at)
        return datetime.now() - last_time < timedelta(seconds=AUTH_EXPIRY_SECONDS)
    except Exception:
        return False


def save_activation_time():
    try:
        data = {"activated_at": datetime.now().isoformat()}
        with open(AUTH_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f)
    except Exception:
        pass


def prompt_activation(root):
    if is_recent_activation():
        speak("Welcome back. Your activation is still valid.")
        return True

    root.deiconify()

    dialog = tk.Toplevel(root)
    dialog.title("Welcome name activation required")
    dialog.geometry("460x250")
    dialog.resizable(False, False)
    dialog.configure(bg="#f4f4f9")
    dialog.transient(root)
    dialog.grab_set()

    def disable_close():
        speak("Please enter the correct activation name to continue.")

    dialog.protocol("WM_DELETE_WINDOW", disable_close)

    tk.Label(
        dialog,
        text="Welcome name activation required",
        font=("Arial", 13, "bold"),
        bg="#f4f4f9",
        fg="#333",
        pady=10,
    ).pack()

    tk.Label(
        dialog,
        text="Type: Amr Al Qarm and press Enter +20 10 68459476",
        font=("Arial", 10),
        bg="#f4f4f9",
        fg="#555",
    ).pack(pady=(0, 10))

    entry = tk.Entry(dialog, font=("Arial", 12), width=30, justify="center")
    entry.pack(pady=5)
    dialog.update_idletasks()
    entry.focus_set()
    dialog.after(100, entry.focus_set)

    status_label = tk.Label(
        dialog,
        text="",
        font=("Arial", 10),
        bg="#f4f4f9",
        fg="red",
    )
    status_label.pack(pady=(10, 0))

    def validate_activation(event=None):
        user_input = normalize_activation_name(entry.get())
        if user_input == normalize_activation_name(AUTH_PASSWORD):
            save_activation_time()
            status_label.config(text="تم التفعيل. مرحباً بك!", fg="green")
            speak("Welcome Amr Al Qarm. The app is now open.")
            dialog.destroy()
        else:
            status_label.config(text="Access denied. يرجى كتابة الاسم الصحيح.", fg="red")
            speak("Access denied. Please try again.")
            entry.delete(0, tk.END)

    submit_btn = tk.Button(
        dialog,
        text="Activate",
        command=validate_activation,
        font=("Arial", 11, "bold"),
        bg="#0078d7",
        fg="white",
        padx=12,
        pady=5,
    )
    submit_btn.pack(pady=15)

    entry.bind("<Return>", validate_activation)

    speak("Welcome name activation required. Please type Amr Al Qarm.")
    root.wait_window(dialog)
    return is_recent_activation()


# --- إنشاء واجهة المستخدم الرسومية (GUI) عبر Tkinter ---
class AttendanceApp:

    def __init__(self, root):
        self.root = root
        self.root.title("برنامج معالجة وحساب بصمة الموظفين")
        self.root.geometry("720x520")
        self.root.configure(bg="#f4f4f9")

        # متغيرات لتخزين مسار الملف والوقت المدخل
        self.file_path = ""

        # العنوان الرئيسي
        title_label = tk.Label(
            root,
            text="نظام معالجة وتعديل ملفات بصمة الحضور والغياب",
            font=("Arial", 14, "bold"),
            bg="#f4f4f9",
            fg="#333",
        )
        title_label.pack(pady=20)

          # العنوان الرئيسي
        title_label = tk.Label(
            root,
            text="  Eng: Amr Al Qarm +201068459476  م. عمر القرم ",
            font=("Arial", 12, "bold"),
            bg="#f4f4f9",
            fg="#333",
        )
        title_label.pack(pady=20)

        # حقل إدخال وقت العمل المطلوب والحد الأدنى لساعات العمل
        time_frame = tk.Frame(root, bg="#f4f4f9")
        time_frame.pack(pady=10)

        time_label = tk.Label(
            time_frame,
            text="أدخل وقت الحضور المستهدف (نظام 24 ساعة مثال 11:00):",
            font=("Arial", 11),
            bg="#f4f4f9",
        )
        time_label.pack(side=tk.RIGHT, padx=5)

        self.time_entry = tk.Entry(
            time_frame, font=("Arial", 11), width=10, justify="center"
        )
        self.time_entry.insert(0, "11:00")
        self.time_entry.pack(side=tk.LEFT, padx=5)

        work_time_frame = tk.Frame(root, bg="#f4f4f9")
        work_time_frame.pack(pady=(5, 10))

        work_hours_label = tk.Label(
            work_time_frame,
            text="عدد ساعات العمل المطلوب (افتراضي 8):",
            font=("Arial", 11),
            bg="#f4f4f9",
        )
        work_hours_label.pack(side=tk.RIGHT, padx=5)

        self.work_hours_entry = tk.Entry(
            work_time_frame, font=("Arial", 11), width=5, justify="center"
        )
        self.work_hours_entry.insert(0, "8")
        self.work_hours_entry.pack(side=tk.LEFT, padx=5)

        self.overtime_var = tk.BooleanVar(value=False)
        self.overtime_check = tk.Checkbutton(
            root,
            text="تفعيل حساب العمل الإضافي",
            variable=self.overtime_var,
            font=("Arial", 11),
            bg="#f4f4f9",
            activebackground="#f4f4f9",
            selectcolor="#f4f4f9",
        )
        self.overtime_check.pack(pady=(0, 10))

        # زر اختيار ملف الإكسل
        self.btn_select_file = tk.Button(
            root,
            text="اختيار ملف الإكسل (xlsx)",
            command=self.select_file,
            font=("Arial", 11, "bold"),
            bg="#0078d7",
            fg="white",
            padx=10,
            pady=5,
        )
        self.btn_select_file.pack(pady=15)

        # تسمية لعرض اسم الملف المختار
        self.lbl_file_name = tk.Label(
            root,
            text="لم يتم اختيار ملف بعد",
            font=("Arial", 9, "italic"),
            bg="#f4f4f9",
            fg="gray",
        )
        self.lbl_file_name.pack(pady=5)

        # زر بدء المعالجة والتعديل
        self.btn_process = tk.Button(
            root,
            text="بدء معالجة البيانات واستخراج الملفات",
            command=self.start_processing,
            font=("Arial", 12, "bold"),
            bg="#28a745",
            fg="white",
            padx=20,
            pady=8,
        )
        self.btn_process.pack(pady=20)
        self.btn_process.pack(pady=20)

        # Footer with clickable contact links
               # Footer with clickable contact links
        footer_frame = tk.Frame(root, bg="#f4f4f9")
        footer_frame.pack(pady=(5, 10))

        contact_label = tk.Label(
            footer_frame,
            text="Contact me:",
            font=("Arial", 10),
            bg="#f4f4f9",
            fg="#333",
        )
        contact_label.pack(side=tk.LEFT, padx=(0, 8))

        self.github_link = tk.Label(
            footer_frame,
            text="🐙 GitHub",
            font=("Arial", 10, "underline"),
            bg="#f4f4f9",
            fg="#0078d7",
            cursor="hand2",
        )
        self.github_link.pack(side=tk.LEFT, padx=5)
        self.github_link.bind(
            "<Button-1>",
            lambda event: open_link("https://github.com/amrelkerm?tab=repositories"),
        )

        self.linkedin_link = tk.Label(
            footer_frame,
            text="💼 LinkedIn",
            font=("Arial", 10, "underline"),
            bg="#f4f4f9",
            fg="#0078d7",
            cursor="hand2",
        )
        self.linkedin_link.pack(side=tk.LEFT, padx=5)
        self.linkedin_link.bind(
            "<Button-1>",
            lambda event: open_link("https://www.linkedin.com/in/amr-elkerm-1a0b75160"),
        )

        self.whatsapp_link = tk.Label(
            footer_frame,
            text="💬 WhatsApp",
            font=("Arial", 10, "underline"),
            bg="#f4f4f9",
            fg="#0078d7",
            cursor="hand2",
        )
        self.whatsapp_link.pack(side=tk.LEFT, padx=5)
        self.whatsapp_link.bind(
            "<Button-1>",
            lambda event: open_link("https://wtsi.me/201068459476"),
        )
        
        self.youtube_link = tk.Button(
            footer_frame,
            text="▶ YouTube",
            command=lambda: open_link("https://www.youtube.com/@learnenglishcomputer2644/playlists"),
            font=("Arial", 10, "underline"),
            bg="#f4f4f9",
            fg="#0078d7",
            bd=0,
            highlightthickness=0,
            cursor="hand2",
        )
        self.youtube_link.pack(side=tk.LEFT, padx=5)
        
        self.facebook_link = tk.Label(
            footer_frame,
            text="📘 ⓕ Facebook",
            font=("Arial", 10, "underline"),
            bg="#f4f4f9",
            fg="#0078d7",
            cursor="hand2",
        )
        self.facebook_link.pack(side=tk.LEFT, padx=5)
        self.facebook_link.bind(
            "<Button-1>",
            lambda event: open_link("https://www.facebook.com/m.mr.alqrm"),
        )

    def select_file(self):
        file_selected = filedialog.askopenfilename(
            filetypes=(
                ("Excel Files", "*.xlsx *.xls"),
                ("All Files", "*.*")
            )
        )
        if file_selected:
            self.file_path = file_selected
            self.lbl_file_name.config(text=os.path.basename(file_selected), fg="green")
            print(f"تم اختيار الملف: {file_selected}")
            speak("Selected file excel.")

    def start_processing(self):
        if not self.file_path:
            messagebox.showwarning("تنبيه", "الرجاء اختيار ملف إكسل أولاً!")
            speak("Please choose an Excel file first.")
            return
        
        target_time_input = self.time_entry.get().strip()
        work_hours_input = self.work_hours_entry.get().strip()
        overtime_enabled = self.overtime_var.get()

        # التحقق من صحة تنسيق الوقت المدخل عبر التعبير النمطي (HH:MM)
        if not re.match(r"^\d{2}:\d{2}$", target_time_input):
            messagebox.showerror(
                "خطأ في التنسيق",
                "الرجاء إدخال الوقت بشكل صحيح مثل 11:00 أو 09:30 بنظام 24 ساعة.",
            )
            speak("Please enter the time in HH colon MM format.")
            return

        try:
            work_hours_required = float(work_hours_input)
            if work_hours_required <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "خطأ في عدد ساعات العمل",
                "الرجاء إدخال عدد ساعات عمل صالح أكبر من 0.",
            )
            speak("Please enter a valid required work hours value.")
            return

        try:
            total_employees, output_folder = process_excel(
                self.file_path,
                target_time_input,
                work_hours_required,
                overtime_enabled,
            )
            full_path = os.path.abspath(output_folder)
            messagebox.showinfo(
                "نجاح العملية",
                f"تمت المعالجة بنجاح!\n\n"
                f"عدد الموظفين الذين تم استخراج تقاريرهم: {total_employees}\n"
                f"تجد الملفات في المجلد: {full_path}",
            )
            speak(f"Success. The report count is {total_employees} reports.")
        except Exception as ex:
            messagebox.showerror(
                "خطأ أثناء المعالجة", 
                f"حدث خطأ أثناء تعديل وحساب البيانات:\n{str(ex)}"
            )
            speak("Failed. Please try again or close the app and open it again.")
            print(f"تفاصيل الخطأ: {ex}")


def start_app(root):
    if prompt_activation(root):
        root.deiconify()
        AttendanceApp(root)
    else:
        root.destroy()


if __name__ == "__main__":
    if os.name == "nt" and not sys.executable.lower().endswith("pythonw.exe"):
        pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        if os.path.exists(pythonw):
            subprocess.Popen(
                [pythonw, os.path.abspath(__file__)],
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
            sys.exit(0)

    root = tk.Tk()
    root.withdraw()
    root.after(100, lambda: start_app(root))
    root.mainloop()