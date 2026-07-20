// ============================================================
//  نظام إدارة المشفى
//  Windows Forms + ADO.NET + SQL Server
//  يعتمد على: الوراثة + تعددية الأشكال + التغليف
// ============================================================
//
//  كيفية تشغيل المشروع:
//  1. افتح Visual Studio → Create New Project → Windows Forms App (.NET Framework)
//  2. احذف Form1.cs الافتراضي
//  3. أضف هذا الملف للمشروع
//  4. في SQL Server Management Studio نفّذ سكريبت قاعدة البيانات الموجود أدناه
//  5. عدّل ConnectionString في DatabaseHelper لتناسب سيرفرك
//  6. شغّل المشروع
//
// ============================================================
// سكريبت إنشاء قاعدة البيانات (نفّذه في SSMS)
// ============================================================
/*
CREATE DATABASE HospitalDB;
GO
USE HospitalDB;
GO

-- جدول الأطباء الأساسي
CREATE TABLE Doctors (
    ID          INT PRIMARY KEY,
    Name        NVARCHAR(100) NOT NULL,
    Address     NVARCHAR(200),
    BirthDate   NVARCHAR(20),
    DoctorType  NVARCHAR(20)   -- 'STAFF' | 'TRAINEE' | 'CONTRACT'
);

-- جدول طبيب مثبت
CREATE TABLE StaffDoctors (
    DoctorID    INT PRIMARY KEY REFERENCES Doctors(ID) ON DELETE CASCADE,
    BaseSalary  FLOAT,
    YearsWorked INT
);

-- جدول طبيب متدرب
CREATE TABLE TraineeDoctors (
    DoctorID      INT PRIMARY KEY REFERENCES Doctors(ID) ON DELETE CASCADE,
    StartDate     NVARCHAR(20),
    EndDate       NVARCHAR(20),
    TrainingYear  INT,
    StaffSalRef   FLOAT
);

-- جدول طبيب متعاقد
CREATE TABLE ContractDoctors (
    DoctorID    INT PRIMARY KEY REFERENCES Doctors(ID) ON DELETE CASCADE,
    TotalCosts  FLOAT DEFAULT 0
);

-- جدول المرضى الأساسي
CREATE TABLE Patients (
    ID           INT PRIMARY KEY,
    Name         NVARCHAR(100) NOT NULL,
    Address      NVARCHAR(200),
    BirthDate    NVARCHAR(20),
    PatientType  NVARCHAR(20)  -- 'INTERNAL' | 'EXTERNAL'
);

-- جدول مريض داخلي
CREATE TABLE InternalPatients (
    PatientID   INT PRIMARY KEY REFERENCES Patients(ID) ON DELETE CASCADE,
    IsReleased  BIT DEFAULT 0
);

-- جدول مريض خارجي
CREATE TABLE ExternalPatients (
    PatientID   INT PRIMARY KEY REFERENCES Patients(ID) ON DELETE CASCADE,
    IsAdmitted  BIT DEFAULT 0
);

-- جدول المعالجات
CREATE TABLE Treatments (
    ID             INT IDENTITY(1,1) PRIMARY KEY,
    PatientID      INT REFERENCES Patients(ID) ON DELETE CASCADE,
    TreatDate      NVARCHAR(20),
    Cost           FLOAT,
    TreatmentType  NVARCHAR(20),  -- 'INTERNAL' | 'EXTERNAL'
    -- للمعالجة الداخلية
    DeptNum        INT,
    DischargeDate  NVARCHAR(20),
    DoctorIDs      NVARCHAR(500),
    -- للمعالجة الخارجية
    ClinicNum      INT,
    DoctorID       INT
);
GO
*/

using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

// ============================================================
// شرح ADO.NET مقابل ASP.NET
// ============================================================
// ADO.NET = Active Data Objects .NET
//   - مكتبة للتواصل مع قواعد البيانات (SQL Server, Oracle, MySQL...)
//   - تستخدم داخل أي تطبيق: Console, WinForms, WPF, ASP.NET ...
//   - الأدوات الأساسية فيها:
//       SqlConnection  → يفتح اتصال بقاعدة البيانات
//       SqlCommand     → ينفذ استعلام SQL
//       SqlDataReader  → يقرأ النتائج سطراً بسطر (مثل مؤشر)
//       SqlDataAdapter → يملأ DataTable بالنتائج
//       DataTable      → جدول في الذاكرة
//
// ASP.NET = تقنية لبناء مواقع ويب وخدمات ويب
//   - يعمل على السيرفر ويرسل HTML للمتصفح
//   - يستخدم ADO.NET بداخله للتعامل مع قاعدة البيانات
//   - الفرق: ASP.NET = واجهة ويب، ADO.NET = طبقة البيانات
//
// مثال: مشروعنا يستخدم ADO.NET داخل WinForms
//        بينما لو أردنا موقع ويب لاستخدمنا ASP.NET ولكن ADO.NET يبقى نفسه بداخله

namespace HospitalSystem
{
    // ============================================================
    // مساعد قاعدة البيانات - يحتوي كل تعاملات ADO.NET
    // ============================================================
    static class DatabaseHelper
    {
        // *** عدّل هذا السطر ليناسب سيرفرك ***
        // Server=. يعني الجهاز المحلي، يمكن تغييره إلى اسم السيرفر
        private const string ConnectionString =
            "Server=.;Database=HospitalDB;Trusted_Connection=True;";

        // فتح اتصال جديد بقاعدة البيانات
        public static SqlConnection GetConnection()
        {
            return new SqlConnection(ConnectionString);
        }

        // تنفيذ استعلام لا يرجع بيانات (INSERT, UPDATE, DELETE)
        public static int ExecuteNonQuery(string sql, params SqlParameter[] prms)
        {
            using (SqlConnection con = GetConnection())
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(sql, con);
                if (prms != null) cmd.Parameters.AddRange(prms);
                return cmd.ExecuteNonQuery();
            }
        }

        // تنفيذ استعلام يرجع جدول بيانات (SELECT)
        public static DataTable ExecuteQuery(string sql, params SqlParameter[] prms)
        {
            using (SqlConnection con = GetConnection())
            {
                con.Open();
                SqlCommand     cmd = new SqlCommand(sql, con);
                if (prms != null) cmd.Parameters.AddRange(prms);
                SqlDataAdapter da  = new SqlDataAdapter(cmd);
                DataTable      dt  = new DataTable();
                da.Fill(dt);
                return dt;
            }
        }

        // تنفيذ استعلام يرجع قيمة واحدة (COUNT, MAX...)
        public static object ExecuteScalar(string sql, params SqlParameter[] prms)
        {
            using (SqlConnection con = GetConnection())
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(sql, con);
                if (prms != null) cmd.Parameters.AddRange(prms);
                return cmd.ExecuteScalar();
            }
        }
    }

    // ============================================================
    // صفوف المجال (Domain Classes) - نفس المنطق من المشروع القديم
    // لكن بدون ToLine/FromLine وبدون Console.WriteLine
    // ============================================================

    // --- الصف الأساسي للطبيب ---
    abstract class Doctor
    {
        public int    ID        { get; set; }
        public string Name      { get; set; }
        public string Address   { get; set; }
        public string BirthDate { get; set; }

        protected Doctor(int id, string name, string address, string bd)
        { ID = id; Name = name; Address = address; BirthDate = bd; }

        public abstract double GetSalary();
        public abstract string DoctorType { get; }
    }

    class StaffDoctor : Doctor
    {
        public double BaseSalary  { get; set; }
        public int    YearsWorked { get; set; }
        public override string DoctorType => "STAFF";

        public StaffDoctor(int id, string name, string addr, string bd, double sal, int yrs)
            : base(id, name, addr, bd)
        { BaseSalary = sal; YearsWorked = yrs; }

        public override double GetSalary()
        {
            double s = BaseSalary;
            for (int i = 0; i < YearsWorked / 2; i++) s *= 1.10;
            return Math.Round(s, 2);
        }
    }

    class TraineeDoctor : Doctor
    {
        public string StartDate    { get; set; }
        public string EndDate      { get; set; }
        public int    TrainingYear { get; set; }
        public double StaffSalRef  { get; set; }
        public override string DoctorType => "TRAINEE";

        public TraineeDoctor(int id, string name, string addr, string bd,
                             string start, string end, int yr, double salRef)
            : base(id, name, addr, bd)
        { StartDate = start; EndDate = end; TrainingYear = yr; StaffSalRef = salRef; }

        public override double GetSalary()
            => Math.Round(StaffSalRef * (TrainingYear == 1 ? 0.50 : 0.75), 2);
    }

    class ContractDoctor : Doctor
    {
        public double TotalCosts { get; set; }
        public override string DoctorType => "CONTRACT";

        public ContractDoctor(int id, string name, string addr, string bd)
            : base(id, name, addr, bd)
        { TotalCosts = 0; }

        public override double GetSalary() => Math.Round(TotalCosts * 0.50, 2);
    }

    // --- الصف الأساسي للمريض ---
    abstract class Patient
    {
        public int    ID        { get; set; }
        public string Name      { get; set; }
        public string Address   { get; set; }
        public string BirthDate { get; set; }

        protected Patient(int id, string name, string addr, string bd)
        { ID = id; Name = name; Address = addr; BirthDate = bd; }

        public abstract string PatientType { get; }
    }

    class InternalPatient : Patient
    {
        public bool IsReleased { get; set; }
        public override string PatientType => "INTERNAL";

        public InternalPatient(int id, string name, string addr, string bd)
            : base(id, name, addr, bd)
        { IsReleased = false; }
    }

    class ExternalPatient : Patient
    {
        public bool IsAdmitted { get; set; }
        public override string PatientType => "EXTERNAL";

        public ExternalPatient(int id, string name, string addr, string bd)
            : base(id, name, addr, bd)
        { IsAdmitted = false; }
    }

    // ============================================================
    // طبقة الوصول للبيانات (DAL) - تستخدم ADO.NET
    // ============================================================
    static class DoctorDAL
    {
        // إضافة طبيب مثبت
        public static void AddStaff(StaffDoctor d)
        {
            // أولاً: إدراج في جدول Doctors الأساسي
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO Doctors(ID,Name,Address,BirthDate,DoctorType) VALUES(@id,@nm,@ad,@bd,@tp)",
                new SqlParameter("@id", d.ID),
                new SqlParameter("@nm", d.Name),
                new SqlParameter("@ad", d.Address ?? ""),
                new SqlParameter("@bd", d.BirthDate ?? ""),
                new SqlParameter("@tp", "STAFF"));

            // ثانياً: إدراج في جدول StaffDoctors
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO StaffDoctors(DoctorID,BaseSalary,YearsWorked) VALUES(@id,@sal,@yrs)",
                new SqlParameter("@id",  d.ID),
                new SqlParameter("@sal", d.BaseSalary),
                new SqlParameter("@yrs", d.YearsWorked));
        }

        // إضافة طبيب متدرب
        public static void AddTrainee(TraineeDoctor d)
        {
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO Doctors(ID,Name,Address,BirthDate,DoctorType) VALUES(@id,@nm,@ad,@bd,@tp)",
                new SqlParameter("@id", d.ID),   new SqlParameter("@nm", d.Name),
                new SqlParameter("@ad", d.Address ?? ""),
                new SqlParameter("@bd", d.BirthDate ?? ""),
                new SqlParameter("@tp", "TRAINEE"));

            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO TraineeDoctors(DoctorID,StartDate,EndDate,TrainingYear,StaffSalRef) VALUES(@id,@st,@en,@yr,@sr)",
                new SqlParameter("@id", d.ID),   new SqlParameter("@st", d.StartDate ?? ""),
                new SqlParameter("@en", d.EndDate ?? ""),
                new SqlParameter("@yr", d.TrainingYear),
                new SqlParameter("@sr", d.StaffSalRef));
        }

        // إضافة طبيب متعاقد
        public static void AddContract(ContractDoctor d)
        {
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO Doctors(ID,Name,Address,BirthDate,DoctorType) VALUES(@id,@nm,@ad,@bd,@tp)",
                new SqlParameter("@id", d.ID),   new SqlParameter("@nm", d.Name),
                new SqlParameter("@ad", d.Address ?? ""),
                new SqlParameter("@bd", d.BirthDate ?? ""),
                new SqlParameter("@tp", "CONTRACT"));

            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO ContractDoctors(DoctorID,TotalCosts) VALUES(@id,0)",
                new SqlParameter("@id", d.ID));
        }

        // حذف طبيب (ON DELETE CASCADE يحذف من الجداول الفرعية تلقائياً)
        public static bool Remove(int id)
        {
            int rows = DatabaseHelper.ExecuteNonQuery(
                "DELETE FROM Doctors WHERE ID=@id",
                new SqlParameter("@id", id));
            return rows > 0;
        }

        // تثبيت متدرب: حذفه من TraineeDoctors وإضافته كـ STAFF
        public static void PromoteTrainee(int id, double newSalary)
        {
            // تحديث النوع في الجدول الأساسي
            DatabaseHelper.ExecuteNonQuery(
                "UPDATE Doctors SET DoctorType='STAFF' WHERE ID=@id",
                new SqlParameter("@id", id));

            // حذف سجل المتدرب
            DatabaseHelper.ExecuteNonQuery(
                "DELETE FROM TraineeDoctors WHERE DoctorID=@id",
                new SqlParameter("@id", id));

            // إضافة سجل المثبت
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO StaffDoctors(DoctorID,BaseSalary,YearsWorked) VALUES(@id,@sal,0)",
                new SqlParameter("@id",  id),
                new SqlParameter("@sal", newSalary));
        }

        // تحديث إجمالي تكاليف الطبيب المتعاقد
        public static void UpdateContractCosts(int id, double additionalCost)
        {
            DatabaseHelper.ExecuteNonQuery(
                "UPDATE ContractDoctors SET TotalCosts=TotalCosts+@c WHERE DoctorID=@id",
                new SqlParameter("@c",  additionalCost),
                new SqlParameter("@id", id));
        }

        // جلب كل الأطباء (SELECT مع JOIN)
        public static DataTable GetAll()
        {
            return DatabaseHelper.ExecuteQuery(@"
                SELECT d.ID, d.Name, d.Address, d.BirthDate, d.DoctorType,
                       s.BaseSalary, s.YearsWorked,
                       t.StartDate, t.EndDate, t.TrainingYear, t.StaffSalRef,
                       c.TotalCosts
                FROM Doctors d
                LEFT JOIN StaffDoctors   s ON d.ID = s.DoctorID
                LEFT JOIN TraineeDoctors t ON d.ID = t.DoctorID
                LEFT JOIN ContractDoctors c ON d.ID = c.DoctorID
                ORDER BY d.ID");
        }

        // عد الأطباء المتدربين
        public static int CountTrainees()
        {
            object res = DatabaseHelper.ExecuteScalar(
                "SELECT COUNT(*) FROM Doctors WHERE DoctorType='TRAINEE'");
            return Convert.ToInt32(res);
        }

        // التحقق من وجود طبيب
        public static bool Exists(int id)
        {
            object res = DatabaseHelper.ExecuteScalar(
                "SELECT COUNT(*) FROM Doctors WHERE ID=@id",
                new SqlParameter("@id", id));
            return Convert.ToInt32(res) > 0;
        }

        // جلب نوع الطبيب
        public static string GetType(int id)
        {
            object res = DatabaseHelper.ExecuteScalar(
                "SELECT DoctorType FROM Doctors WHERE ID=@id",
                new SqlParameter("@id", id));
            return res == null ? "" : res.ToString();
        }
    }

    static class PatientDAL
    {
        // إضافة مريض داخلي
        public static void AddInternal(InternalPatient p)
        {
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO Patients(ID,Name,Address,BirthDate,PatientType) VALUES(@id,@nm,@ad,@bd,'INTERNAL')",
                new SqlParameter("@id", p.ID),  new SqlParameter("@nm", p.Name),
                new SqlParameter("@ad", p.Address ?? ""),
                new SqlParameter("@bd", p.BirthDate ?? ""));

            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO InternalPatients(PatientID,IsReleased) VALUES(@id,0)",
                new SqlParameter("@id", p.ID));
        }

        // إضافة مريض خارجي
        public static void AddExternal(ExternalPatient p)
        {
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO Patients(ID,Name,Address,BirthDate,PatientType) VALUES(@id,@nm,@ad,@bd,'EXTERNAL')",
                new SqlParameter("@id", p.ID),  new SqlParameter("@nm", p.Name),
                new SqlParameter("@ad", p.Address ?? ""),
                new SqlParameter("@bd", p.BirthDate ?? ""));

            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO ExternalPatients(PatientID,IsAdmitted) VALUES(@id,0)",
                new SqlParameter("@id", p.ID));
        }

        // تخريج مريض داخلي
        public static bool Release(int id)
        {
            int rows = DatabaseHelper.ExecuteNonQuery(
                "UPDATE InternalPatients SET IsReleased=1 WHERE PatientID=@id",
                new SqlParameter("@id", id));
            return rows > 0;
        }

        // قبول مريض خارجي في عيادة
        public static bool Admit(int id)
        {
            int rows = DatabaseHelper.ExecuteNonQuery(
                "UPDATE ExternalPatients SET IsAdmitted=1 WHERE PatientID=@id",
                new SqlParameter("@id", id));
            return rows > 0;
        }

        // جلب كل المرضى
        public static DataTable GetAll()
        {
            return DatabaseHelper.ExecuteQuery(@"
                SELECT p.ID, p.Name, p.Address, p.BirthDate, p.PatientType,
                       ip.IsReleased, ep.IsAdmitted
                FROM Patients p
                LEFT JOIN InternalPatients ip ON p.ID = ip.PatientID
                LEFT JOIN ExternalPatients ep ON p.ID = ep.PatientID
                ORDER BY p.ID");
        }

        public static bool Exists(int id)
        {
            object res = DatabaseHelper.ExecuteScalar(
                "SELECT COUNT(*) FROM Patients WHERE ID=@id",
                new SqlParameter("@id", id));
            return Convert.ToInt32(res) > 0;
        }

        public static string GetType(int id)
        {
            object res = DatabaseHelper.ExecuteScalar(
                "SELECT PatientType FROM Patients WHERE ID=@id",
                new SqlParameter("@id", id));
            return res == null ? "" : res.ToString();
        }
    }

    static class TreatmentDAL
    {
        // إضافة معالجة داخلية
        public static void AddInternal(int patientID, int dept, double cost)
        {
            DatabaseHelper.ExecuteNonQuery(@"
                INSERT INTO Treatments(PatientID,TreatDate,Cost,TreatmentType,DeptNum,DischargeDate,DoctorIDs)
                VALUES(@pid,@dt,@cost,'INTERNAL',@dept,'Not yet','')",
                new SqlParameter("@pid",  patientID),
                new SqlParameter("@dt",   DateTime.Today.ToString("yyyy-MM-dd")),
                new SqlParameter("@cost", cost),
                new SqlParameter("@dept", dept));
        }

        // إضافة معالجة خارجية
        public static void AddExternal(int patientID, int clinicNum, int doctorID, double cost)
        {
            DatabaseHelper.ExecuteNonQuery(@"
                INSERT INTO Treatments(PatientID,TreatDate,Cost,TreatmentType,ClinicNum,DoctorID)
                VALUES(@pid,@dt,@cost,'EXTERNAL',@clin,@did)",
                new SqlParameter("@pid",  patientID),
                new SqlParameter("@dt",   DateTime.Today.ToString("yyyy-MM-dd")),
                new SqlParameter("@cost", cost),
                new SqlParameter("@clin", clinicNum),
                new SqlParameter("@did",  doctorID));
        }

        // جلب كل معالجات مريض
        public static DataTable GetByPatient(int patientID)
        {
            return DatabaseHelper.ExecuteQuery(
                "SELECT * FROM Treatments WHERE PatientID=@pid ORDER BY TreatDate",
                new SqlParameter("@pid", patientID));
        }

        // جلب مرضى قسم في فترة
        public static DataTable GetByDeptAndPeriod(int dept, string from, string to)
        {
            return DatabaseHelper.ExecuteQuery(@"
                SELECT DISTINCT p.ID, p.Name, p.Address, p.BirthDate
                FROM Treatments t
                JOIN Patients p ON t.PatientID = p.ID
                WHERE t.TreatmentType='INTERNAL'
                  AND t.DeptNum=@dept
                  AND t.TreatDate >= @from
                  AND t.TreatDate <= @to",
                new SqlParameter("@dept", dept),
                new SqlParameter("@from", from),
                new SqlParameter("@to",   to));
        }

        // عد مرضى قسم في فترة
        public static int CountByDeptAndPeriod(int dept, string from, string to)
        {
            object res = DatabaseHelper.ExecuteScalar(@"
                SELECT COUNT(DISTINCT PatientID) FROM Treatments
                WHERE TreatmentType='INTERNAL'
                  AND DeptNum=@dept
                  AND TreatDate >= @from
                  AND TreatDate <= @to",
                new SqlParameter("@dept", dept),
                new SqlParameter("@from", from),
                new SqlParameter("@to",   to));
            return Convert.ToInt32(res);
        }
    }

    // ============================================================
    // النافذة الرئيسية - MainForm
    // ============================================================
    class MainForm : Form
    {
        // ألوان التصميم
        static readonly Color C_BG      = Color.FromArgb(15, 23, 42);      // خلفية داكنة
        static readonly Color C_PANEL   = Color.FromArgb(30, 41, 59);      // بانيلات
        static readonly Color C_ACCENT  = Color.FromArgb(56, 189, 248);    // أزرق فاتح
        static readonly Color C_SUCCESS = Color.FromArgb(34, 197, 94);     // أخضر
        static readonly Color C_DANGER  = Color.FromArgb(239, 68, 68);     // أحمر
        static readonly Color C_TEXT    = Color.FromArgb(226, 232, 240);   // نص فاتح
        static readonly Color C_MUTED   = Color.FromArgb(100, 116, 139);   // نص خافت
        static readonly Font  F_TITLE   = new Font("Segoe UI", 16, FontStyle.Bold);
        static readonly Font  F_LABEL   = new Font("Segoe UI", 9,  FontStyle.Regular);
        static readonly Font  F_BTN     = new Font("Segoe UI", 9,  FontStyle.Bold);

        TabControl mainTab;

        public MainForm()
        {
            Text            = "نظام إدارة المشفى  |  Hospital Management System";
            Size            = new Size(1100, 720);
            StartPosition   = FormStartPosition.CenterScreen;
            BackColor       = C_BG;
            MinimumSize     = new Size(900, 600);

            BuildUI();
        }

        void BuildUI()
        {
            // شريط العنوان العلوي
            Panel header = new Panel {
                Dock = DockStyle.Top, Height = 60, BackColor = C_PANEL
            };
            Label title = new Label {
                Text = "🏥  Hospital Management System",
                Font = F_TITLE, ForeColor = C_ACCENT,
                AutoSize = false, Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(20, 0, 0, 0)
            };
            header.Controls.Add(title);

            // تبويبات رئيسية
            mainTab = new TabControl {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 10),
                Appearance = TabAppearance.FlatButtons
            };
            mainTab.DrawMode = TabDrawMode.OwnerDrawFixed;
            mainTab.DrawItem += DrawTabItem;

            mainTab.TabPages.Add(BuildDoctorsTab());
            mainTab.TabPages.Add(BuildPatientsTab());
            mainTab.TabPages.Add(BuildTreatmentsTab());
            mainTab.TabPages.Add(BuildReportsTab());

            Controls.Add(mainTab);
            Controls.Add(header);
        }

        // رسم تبويبات مخصصة
        void DrawTabItem(object sender, DrawItemEventArgs e)
        {
            TabPage page = mainTab.TabPages[e.Index];
            bool    sel  = (e.Index == mainTab.SelectedIndex);
            Color   bg   = sel ? C_ACCENT : C_PANEL;
            Color   fg   = sel ? C_BG : C_TEXT;

            e.Graphics.FillRectangle(new SolidBrush(bg), e.Bounds);
            StringFormat sf = new StringFormat { Alignment = StringAlignment.Center,
                                                 LineAlignment = StringAlignment.Center };
            e.Graphics.DrawString(page.Text, F_BTN, new SolidBrush(fg), e.Bounds, sf);
        }

        // ============================================================
        // تبويب الأطباء
        // ============================================================
        TabPage BuildDoctorsTab()
        {
            TabPage tab = MakeTab("  👨‍⚕️ Doctors  ");

            SplitContainer split = new SplitContainer {
                Dock = DockStyle.Fill, SplitterDistance = 340,
                BackColor = C_BG, BorderStyle = BorderStyle.None
            };

            // --- اليسار: نموذج الإضافة ---
            Panel left = new Panel { Dock = DockStyle.Fill, BackColor = C_PANEL, Padding = new Padding(14) };

            Label lbForm = MakeTitle("Add Doctor");

            ComboBox cbType = MakeCombo(new[]{"Staff (Permanent)", "Trainee (Resident)", "Contract"});

            TextBox txtID   = MakeInput(); TextBox txtName = MakeInput();
            TextBox txtAddr = MakeInput(); TextBox txtBD   = MakeInput("yyyy-MM-dd");

            // حقول إضافية حسب النوع
            Panel pStaff = new Panel { Dock = DockStyle.Top, Height = 90, BackColor = C_PANEL, Visible = true };
            TextBox txtSal = MakeInput("Base Salary"); TextBox txtYrs = MakeInput("Years Worked");
            pStaff.Controls.Add(MakeLabel("Base Salary")); pStaff.Controls.Add(txtSal);
            pStaff.Controls.Add(MakeLabel("Years Worked")); pStaff.Controls.Add(txtYrs);
            StackVertical(pStaff, 4);

            Panel pTrainee = new Panel { Dock = DockStyle.Top, Height = 140, BackColor = C_PANEL, Visible = false };
            TextBox txtSt    = MakeInput("Start Date yyyy-MM-dd");
            TextBox txtEn    = MakeInput("End Date   yyyy-MM-dd");
            TextBox txtYr    = MakeInput("Training Year 1/2");
            TextBox txtSRef  = MakeInput("Staff Salary Reference");
            pTrainee.Controls.AddRange(new Control[]{ MakeLabel("Start"), txtSt,
                MakeLabel("End"), txtEn, MakeLabel("Train Year"), txtYr,
                MakeLabel("Sal Ref"), txtSRef });
            StackVertical(pTrainee, 4);

            cbType.SelectedIndexChanged += (s,e) => {
                pStaff.Visible   = cbType.SelectedIndex == 0;
                pTrainee.Visible = cbType.SelectedIndex == 1;
            };

            Button btnAdd = MakeButton("➕  Add Doctor", C_SUCCESS);
            Label  lbMsg  = new Label { Dock = DockStyle.Top, Height = 30,
                ForeColor = C_ACCENT, Font = F_LABEL, Text = "", BackColor = C_PANEL };

            btnAdd.Click += (s, e) => {
                try {
                    int    id   = int.Parse(txtID.Text);
                    string nm   = txtName.Text.Trim();
                    string addr = txtAddr.Text.Trim();
                    string bd   = txtBD.Text.Trim();

                    if (nm == "") { ShowMsg(lbMsg, "Name is required.", C_DANGER); return; }
                    if (DoctorDAL.Exists(id)) { ShowMsg(lbMsg, "ID already exists!", C_DANGER); return; }

                    if (cbType.SelectedIndex == 0)
                        DoctorDAL.AddStaff(new StaffDoctor(id, nm, addr, bd,
                            double.Parse(txtSal.Text), int.Parse(txtYrs.Text)));
                    else if (cbType.SelectedIndex == 1)
                        DoctorDAL.AddTrainee(new TraineeDoctor(id, nm, addr, bd,
                            txtSt.Text, txtEn.Text,
                            int.Parse(txtYr.Text), double.Parse(txtSRef.Text)));
                    else
                        DoctorDAL.AddContract(new ContractDoctor(id, nm, addr, bd));

                    ShowMsg(lbMsg, "✔ Doctor added successfully.", C_SUCCESS);
                    RefreshGrid((DataGridView)split.Panel2.Controls[0]);
                } catch (Exception ex) { ShowMsg(lbMsg, "Error: " + ex.Message, C_DANGER); }
            };

            // زر حذف
            Button btnDel = MakeButton("🗑  Remove Doctor", C_DANGER);
            btnDel.Click += (s, e) => {
                try {
                    int id = int.Parse(txtID.Text);
                    if (!DoctorDAL.Exists(id)) { ShowMsg(lbMsg,"Not found.",C_DANGER); return; }
                    if (DoctorDAL.Remove(id)) ShowMsg(lbMsg, "✔ Doctor removed.", C_SUCCESS);
                    RefreshGrid((DataGridView)split.Panel2.Controls[0]);
                } catch (Exception ex) { ShowMsg(lbMsg, "Error: " + ex.Message, C_DANGER); }
            };

            // زر تثبيت متدرب
            Button btnProm = MakeButton("⭐ Promote Trainee", C_ACCENT);
            btnProm.ForeColor = C_BG;
            btnProm.Click += (s,e) => {
                try {
                    int id = int.Parse(txtID.Text);
                    if (DoctorDAL.GetType(id) != "TRAINEE") {
                        ShowMsg(lbMsg,"Doctor is not a trainee!",C_DANGER); return;
                    }
                    double newSal = double.Parse(txtSal.Text);
                    DoctorDAL.PromoteTrainee(id, newSal);
                    ShowMsg(lbMsg,"✔ Trainee promoted to Staff.",C_SUCCESS);
                    RefreshGrid((DataGridView)split.Panel2.Controls[0]);
                } catch (Exception ex) { ShowMsg(lbMsg,"Error: "+ex.Message,C_DANGER); }
            };

            // زر عد المتدربين
            Button btnCount = MakeButton("🔢 Count Trainees", C_MUTED);
            btnCount.Click += (s,e) =>
                ShowMsg(lbMsg, $"Resident trainees: {DoctorDAL.CountTrainees()}", C_ACCENT);

            FlowLayoutPanel flow = new FlowLayoutPanel {
                Dock = DockStyle.Bottom, Height = 44, BackColor = C_PANEL, FlowDirection = FlowDirection.LeftToRight
            };
            flow.Controls.AddRange(new Control[]{ btnAdd, btnDel, btnProm, btnCount });

            left.Controls.AddRange(new Control[]{
                lbMsg, flow, pTrainee, pStaff,
                MakeLabel("Birth Date"),  txtBD,
                MakeLabel("Address"),     txtAddr,
                MakeLabel("Name"),        txtName,
                MakeLabel("ID"),          txtID,
                MakeLabel("Type"),        cbType,
                lbForm
            });
            StackVertical(left, 0);

            // --- اليمين: جدول العرض ---
            DataGridView grid = MakeGrid();
            RefreshGrid(grid);
            Button btnRefresh = MakeButton("🔄 Refresh", C_MUTED);
            btnRefresh.Click += (s,e) => RefreshGrid(grid);
            Panel right = new Panel { Dock = DockStyle.Fill, BackColor = C_BG };
            right.Controls.Add(grid);
            right.Controls.Add(btnRefresh);
            btnRefresh.Dock = DockStyle.Top;

            split.Panel1.Controls.Add(left);
            split.Panel2.Controls.Add(right);
            tab.Controls.Add(split);
            return tab;
        }

        void RefreshGrid(DataGridView g)
        {
            try { g.DataSource = DoctorDAL.GetAll(); StyleGrid(g); }
            catch { }
        }

        // ============================================================
        // تبويب المرضى
        // ============================================================
        TabPage BuildPatientsTab()
        {
            TabPage tab = MakeTab("  🛏 Patients  ");
            SplitContainer split = new SplitContainer {
                Dock = DockStyle.Fill, SplitterDistance = 300,
                BackColor = C_BG, BorderStyle = BorderStyle.None
            };

            Panel left = new Panel { Dock = DockStyle.Fill, BackColor = C_PANEL, Padding = new Padding(14) };
            Label lbTitle = MakeTitle("Patient Management");

            ComboBox cbType = MakeCombo(new[]{"Internal Patient", "External Patient"});
            TextBox txtID = MakeInput(), txtName = MakeInput(),
                    txtAddr = MakeInput(), txtBD = MakeInput("yyyy-MM-dd");
            Label lbMsg = new Label { Dock = DockStyle.Top, Height = 30,
                ForeColor = C_ACCENT, Font = F_LABEL, Text = "", BackColor = C_PANEL };

            DataGridView grid = MakeGrid();
            RefreshPatientGrid(grid);

            Button btnAdd = MakeButton("➕ Add Patient", C_SUCCESS);
            btnAdd.Click += (s,e) => {
                try {
                    int id = int.Parse(txtID.Text);
                    string nm = txtName.Text.Trim(), addr = txtAddr.Text.Trim(), bd = txtBD.Text.Trim();
                    if (nm == "") { ShowMsg(lbMsg,"Name required.",C_DANGER); return; }
                    if (PatientDAL.Exists(id)) { ShowMsg(lbMsg,"ID exists!",C_DANGER); return; }

                    if (cbType.SelectedIndex == 0)
                        PatientDAL.AddInternal(new InternalPatient(id,nm,addr,bd));
                    else
                        PatientDAL.AddExternal(new ExternalPatient(id,nm,addr,bd));

                    ShowMsg(lbMsg,"✔ Patient added.",C_SUCCESS);
                    RefreshPatientGrid(grid);
                } catch (Exception ex) { ShowMsg(lbMsg,"Error: "+ex.Message,C_DANGER); }
            };

            Button btnRelease = MakeButton("🚪 Discharge", C_DANGER);
            btnRelease.Click += (s,e) => {
                try {
                    int id = int.Parse(txtID.Text);
                    if (PatientDAL.GetType(id) != "INTERNAL") {
                        ShowMsg(lbMsg,"Not an internal patient!",C_DANGER); return;
                    }
                    PatientDAL.Release(id);
                    ShowMsg(lbMsg,"✔ Patient discharged.",C_SUCCESS);
                    RefreshPatientGrid(grid);
                } catch (Exception ex) { ShowMsg(lbMsg,"Error: "+ex.Message,C_DANGER); }
            };

            FlowLayoutPanel flow = new FlowLayoutPanel {
                Dock = DockStyle.Bottom, Height = 44, BackColor = C_PANEL,
                FlowDirection = FlowDirection.LeftToRight
            };
            flow.Controls.AddRange(new Control[]{ btnAdd, btnRelease });

            left.Controls.AddRange(new Control[]{
                lbMsg, flow,
                MakeLabel("Birth Date"), txtBD,
                MakeLabel("Address"),    txtAddr,
                MakeLabel("Name"),       txtName,
                MakeLabel("ID"),         txtID,
                MakeLabel("Type"),       cbType,
                lbTitle
            });
            StackVertical(left, 0);

            Button btnRefresh = MakeButton("🔄 Refresh", C_MUTED);
            btnRefresh.Click += (s,e) => RefreshPatientGrid(grid);
            Panel right = new Panel { Dock = DockStyle.Fill, BackColor = C_BG };
            right.Controls.Add(grid);
            right.Controls.Add(btnRefresh);
            btnRefresh.Dock = DockStyle.Top;

            split.Panel1.Controls.Add(left);
            split.Panel2.Controls.Add(right);
            tab.Controls.Add(split);
            return tab;
        }

        void RefreshPatientGrid(DataGridView g)
        {
            try { g.DataSource = PatientDAL.GetAll(); StyleGrid(g); }
            catch { }
        }

        // ============================================================
        // تبويب المعالجات
        // ============================================================
        TabPage BuildTreatmentsTab()
        {
            TabPage tab = MakeTab("  💊 Treatments  ");
            Panel main = new Panel { Dock = DockStyle.Fill, BackColor = C_BG, Padding = new Padding(10) };

            // نموذج إضافة معالجة
            GroupBox gbAdd = new GroupBox {
                Text = "Add Treatment", Font = F_BTN, ForeColor = C_ACCENT,
                Dock = DockStyle.Top, Height = 180, BackColor = C_PANEL, Padding = new Padding(10)
            };

            ComboBox cbType    = MakeCombo(new[]{"Internal Treatment","External Treatment"});
            TextBox txtPID     = MakeInput("Patient ID");
            TextBox txtDept    = MakeInput("Dept Num");
            TextBox txtClinic  = MakeInput("Clinic Num");
            TextBox txtDoctorID= MakeInput("Doctor ID");
            TextBox txtCost    = MakeInput("Cost");
            Label   lbMsg      = new Label { Height=25, ForeColor=C_SUCCESS, Font=F_LABEL, BackColor=C_PANEL, AutoSize=false, Width=400 };

            Panel pInternal = new Panel { BackColor=C_PANEL, Height=36, Visible=true };
            pInternal.Controls.Add(MakeLabel("Dept")); pInternal.Controls.Add(txtDept);
            StackVertical(pInternal, 0);

            Panel pExternal = new Panel { BackColor=C_PANEL, Height=36, Visible=false };
            pExternal.Controls.AddRange(new Control[]{MakeLabel("Clinic"),txtClinic,MakeLabel("Doc ID"),txtDoctorID});
            StackVertical(pExternal, 0);

            cbType.SelectedIndexChanged += (s,e) => {
                pInternal.Visible = cbType.SelectedIndex == 0;
                pExternal.Visible = cbType.SelectedIndex == 1;
            };

            Button btnAdd = MakeButton("➕ Add", C_SUCCESS);
            btnAdd.Click += (s,e) => {
                try {
                    int    pid  = int.Parse(txtPID.Text);
                    double cost = double.Parse(txtCost.Text);
                    if (!PatientDAL.Exists(pid)) { lbMsg.ForeColor=C_DANGER; lbMsg.Text="Patient not found!"; return; }

                    if (cbType.SelectedIndex == 0) {
                        if (PatientDAL.GetType(pid) != "INTERNAL") {
                            lbMsg.ForeColor=C_DANGER; lbMsg.Text="Not internal patient!"; return;
                        }
                        TreatmentDAL.AddInternal(pid, int.Parse(txtDept.Text), cost);
                    } else {
                        int clin = int.Parse(txtClinic.Text);
                        int did  = int.Parse(txtDoctorID.Text);
                        TreatmentDAL.AddExternal(pid, clin, did, cost);
                        PatientDAL.Admit(pid);
                        if (DoctorDAL.Exists(did) && DoctorDAL.GetType(did) == "CONTRACT")
                            DoctorDAL.UpdateContractCosts(did, cost);
                    }
                    lbMsg.ForeColor=C_SUCCESS; lbMsg.Text="✔ Treatment added.";
                } catch (Exception ex) { lbMsg.ForeColor=C_DANGER; lbMsg.Text="Error: "+ex.Message; }
            };

            FlowLayoutPanel flowAdd = new FlowLayoutPanel {
                Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight,
                BackColor = C_PANEL, Padding = new Padding(4)
            };
            flowAdd.Controls.AddRange(new Control[]{
                MakeLabel("Patient ID"), txtPID,
                MakeLabel("Type"),       cbType,
                MakeLabel("Cost"),       txtCost,
                pInternal, pExternal,
                btnAdd, lbMsg
            });
            gbAdd.Controls.Add(flowAdd);

            // عرض معالجات مريض
            GroupBox gbView = new GroupBox {
                Text = "Patient Treatments", Font = F_BTN, ForeColor = C_ACCENT,
                Dock = DockStyle.Fill, BackColor = C_PANEL, Padding = new Padding(10)
            };
            TextBox txtViewID = MakeInput("Patient ID");
            Button btnView = MakeButton("🔍 Show", C_ACCENT);
            btnView.ForeColor = C_BG;
            DataGridView gridT = MakeGrid();
            btnView.Click += (s,e) => {
                try {
                    int pid = int.Parse(txtViewID.Text);
                    gridT.DataSource = TreatmentDAL.GetByPatient(pid);
                    StyleGrid(gridT);
                } catch (Exception ex) {
                    MessageBox.Show("Error: "+ex.Message,"Error",MessageBoxButtons.OK,MessageBoxIcon.Error);
                }
            };

            FlowLayoutPanel flowView = new FlowLayoutPanel {
                Dock = DockStyle.Top, Height = 44, BackColor = C_PANEL,
                FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(4)
            };
            flowView.Controls.AddRange(new Control[]{ MakeLabel("Patient ID"), txtViewID, btnView });
            gbView.Controls.Add(gridT);
            gbView.Controls.Add(flowView);

            main.Controls.Add(gbView);
            main.Controls.Add(gbAdd);
            tab.Controls.Add(main);
            return tab;
        }

        // ============================================================
        // تبويب التقارير
        // ============================================================
        TabPage BuildReportsTab()
        {
            TabPage tab = MakeTab("  📊 Reports  ");
            Panel main = new Panel { Dock = DockStyle.Fill, BackColor = C_BG, Padding = new Padding(10) };

            // تقرير مرضى قسم في فترة
            GroupBox gbDept = new GroupBox {
                Text = "Patients by Department & Period", Font = F_BTN, ForeColor = C_ACCENT,
                Dock = DockStyle.Top, Height = 260, BackColor = C_PANEL, Padding = new Padding(10)
            };
            TextBox txtDept = MakeInput("Dept Number");
            TextBox txtFrom = MakeInput("From yyyy-MM-dd");
            TextBox txtTo   = MakeInput("To   yyyy-MM-dd");
            Button btnSearch = MakeButton("🔍 Search", C_ACCENT);
            btnSearch.ForeColor = C_BG;
            Label lbCount = new Label { ForeColor=C_ACCENT, Font=F_BTN, AutoSize=true, BackColor=C_PANEL, Text="" };
            DataGridView gridR = MakeGrid();

            btnSearch.Click += (s,e) => {
                try {
                    int    dept = int.Parse(txtDept.Text);
                    string from = txtFrom.Text.Trim();
                    string to   = txtTo.Text.Trim();
                    gridR.DataSource = TreatmentDAL.GetByDeptAndPeriod(dept, from, to);
                    StyleGrid(gridR);
                    lbCount.Text = $"Total patients: {TreatmentDAL.CountByDeptAndPeriod(dept,from,to)}";
                } catch (Exception ex) {
                    MessageBox.Show("Error: "+ex.Message,"Error",MessageBoxButtons.OK,MessageBoxIcon.Error);
                }
            };

            FlowLayoutPanel flowR = new FlowLayoutPanel {
                Dock = DockStyle.Top, Height = 44, BackColor = C_PANEL,
                FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(4)
            };
            flowR.Controls.AddRange(new Control[]{
                MakeLabel("Dept"), txtDept,
                MakeLabel("From"), txtFrom,
                MakeLabel("To"),   txtTo,
                btnSearch, lbCount
            });
            gbDept.Controls.Add(gridR);
            gbDept.Controls.Add(flowR);

            main.Controls.Add(gbDept);
            tab.Controls.Add(main);
            return tab;
        }

        // ============================================================
        // دوال مساعدة لبناء عناصر الواجهة
        // ============================================================
        TabPage MakeTab(string text)
        {
            return new TabPage {
                Text = text, BackColor = C_BG,
                Padding = new Padding(10)
            };
        }

        Label MakeTitle(string text)
        {
            return new Label {
                Text = text, Font = new Font("Segoe UI", 13, FontStyle.Bold),
                ForeColor = C_TEXT, AutoSize = false,
                Dock = DockStyle.Top, Height = 38, BackColor = C_PANEL
            };
        }

        Label MakeLabel(string text)
        {
            return new Label {
                Text = text, Font = F_LABEL, ForeColor = C_MUTED,
                AutoSize = false, Dock = DockStyle.Top,
                Height = 22, BackColor = C_PANEL, TextAlign = ContentAlignment.BottomLeft
            };
        }

        TextBox MakeInput(string placeholder = "")
        {
            return new TextBox {
                Dock = DockStyle.Top, Height = 30,
                BackColor = Color.FromArgb(51, 65, 85),
                ForeColor = C_TEXT, Font = F_LABEL,
                BorderStyle = BorderStyle.FixedSingle,
             
            };
        }

        ComboBox MakeCombo(string[] items)
        {
            var cb = new ComboBox {
                Dock = DockStyle.Top, Height = 30,
                BackColor = Color.FromArgb(51, 65, 85),
                ForeColor = C_TEXT, Font = F_LABEL,
                DropDownStyle = ComboBoxStyle.DropDownList,
                FlatStyle = FlatStyle.Flat
            };
            cb.Items.AddRange(items);
            cb.SelectedIndex = 0;
            return cb;
        }

        Button MakeButton(string text, Color bg)
        {
            return new Button {
                Text = text, BackColor = bg, ForeColor = C_TEXT,
                Font = F_BTN, FlatStyle = FlatStyle.Flat,
                Height = 36, AutoSize = true, Margin = new Padding(4, 4, 4, 4),
                Cursor = Cursors.Hand
            };
        }

        DataGridView MakeGrid()
        {
            var g = new DataGridView {
                Dock = DockStyle.Fill,
                BackgroundColor = C_BG,
                GridColor = Color.FromArgb(51, 65, 85),
                BorderStyle = BorderStyle.None,
                RowHeadersVisible = false,
                AllowUserToAddRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells,
                Font = F_LABEL
            };
            return g;
        }

        void StyleGrid(DataGridView g)
        {
            g.DefaultCellStyle.BackColor       = Color.FromArgb(30, 41, 59);
            g.DefaultCellStyle.ForeColor       = C_TEXT;
            g.DefaultCellStyle.SelectionBackColor = C_ACCENT;
            g.DefaultCellStyle.SelectionForeColor = C_BG;
            g.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(15, 23, 42);
            g.ColumnHeadersDefaultCellStyle.ForeColor = C_ACCENT;
            g.ColumnHeadersDefaultCellStyle.Font      = F_BTN;
            g.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(20, 30, 48);
            g.EnableHeadersVisualStyles = false;
        }

        void ShowMsg(Label lbl, string msg, Color color)
        {
            lbl.Text      = msg;
            lbl.ForeColor = color;
        }

        // ترتيب عناصر البانيل عمودياً
        void StackVertical(Panel p, int extra)
        {
            p.AutoScroll = true;
        }
    }

    // ============================================================
    // نقطة البداية
    // ============================================================
    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }
    }
}
