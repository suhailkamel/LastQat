using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data;
using System.Data.SqlClient;
using System.Drawing.Printing;
using System.IO;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.Windows.Forms;

namespace ACUONTING
{
    public partial class الحركه_اليوميه : Form
    {
        private string connectionString;
        private string amount;
        private string userID;
        private string username;
        private int yearNumber;
        private string manualText = "";
        private int currentRowIndex = 0; // لتتبع الصفوف الحالية أثناء الطباعة
        private bool isHeaderPrinted = false; // للتحكم في طباعة رأس الجدول مرة واحدة فقط
        private List<int> columnWidths = new List<int>(); // لتخزين عرض الأعمدة

        private PrintDocument printDocument = new PrintDocument();
        private PrintPreviewDialog printPreviewDialog = new PrintPreviewDialog();
        private DataTable itemsDataTable;
        private object totalAmount;
        private object totalDiscountAmount;
        public الحركه_اليوميه(string userID, string username, int yearNumber)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمه الحركه اليوميه - مستخدم النظام   " + username;
        }
        private void ShowTotals(DataTable dataTable)
        {
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات لحساب الإجماليات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // حساب الإجماليات
            decimal totalDebit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("مدين محلي"));
            decimal totalCredit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("دائن محلي"));
            decimal totalDebitF = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("مدين خارجي"));
            decimal totalCreditF = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("دائن خارجي"));
            decimal balanceDifference = totalDebit - totalCredit;
            decimal balanceDifferenceF = totalDebitF - totalCreditF;

            // إنشاء صف الإجماليات
            DataRow totalRow = dataTable.NewRow();
            totalRow["اسم الحساب"] = "الإجمالي";
            totalRow["مدين محلي"] = totalDebit;
            totalRow["دائن محلي"] = totalCredit;
            totalRow["مدين خارجي"] = totalDebitF;
            totalRow["دائن خارجي"] = totalCreditF;
            totalRow["العملة"] = DBNull.Value; // ترك هذا الحقل فارغًا للإجمالي
            totalRow["رقم الحساب"] = DBNull.Value; // ترك هذا الحقل فارغًا للإجمالي

            // إضافة صف الإجماليات إلى DataTable
            dataTable.Rows.Add(totalRow);

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = dataTable;

            // تخصيص الألوان لتمييز صف الإجماليات
            foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
            {
                if (gridViewRow.Cells["اسم الحساب"].Value != null && gridViewRow.Cells["اسم الحساب"].Value.ToString() == "الإجمالي")
                {
                    gridViewRow.DefaultCellStyle.BackColor = Color.LightGreen; // يمكنك اختيار اللون المناسب
                    gridViewRow.DefaultCellStyle.Font = new Font(dataGridView1.Font, FontStyle.Bold);
                }
            }

            // تحديث TextBoxes بالإجماليات
            guna2TextBox2.Text = totalDebit.ToString("N2");
            guna2TextBox3.Text = totalCredit.ToString("N2");
            guna2TextBox1.Text = balanceDifference.ToString("N2");
        }
        private void ShowTotalsd(DataTable dataTable)
        {
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات لحساب الإجماليات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // حساب الإجماليات
            decimal totalDebit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("مدين محلي"));
            decimal totalCredit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("دائن محلي"));
          
            decimal balanceDifference = totalDebit - totalCredit;
           

            // إنشاء صف الإجماليات
            DataRow totalRow = dataTable.NewRow();
            totalRow["اسم الحساب"] = "الإجمالي";
            totalRow["مدين محلي"] = totalDebit;
            totalRow["دائن محلي"] = totalCredit;
           
            totalRow["العملة"] = DBNull.Value; // ترك هذا الحقل فارغًا للإجمالي
            totalRow["رقم الحساب"] = DBNull.Value; // ترك هذا الحقل فارغًا للإجمالي

            // إضافة صف الإجماليات إلى DataTable
            dataTable.Rows.Add(totalRow);

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = dataTable;

            // تخصيص الألوان لتمييز صف الإجماليات
            foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
            {
                if (gridViewRow.Cells["اسم الحساب"].Value != null && gridViewRow.Cells["اسم الحساب"].Value.ToString() == "الإجمالي")
                {
                    gridViewRow.DefaultCellStyle.BackColor = Color.LightGreen; // يمكنك اختيار اللون المناسب
                    gridViewRow.DefaultCellStyle.Font = new Font(dataGridView1.Font, FontStyle.Bold);
                }
            }

            // تحديث TextBoxes بالإجماليات
            guna2TextBox2.Text = totalDebit.ToString("N2");
            guna2TextBox3.Text = totalCredit.ToString("N2");
            guna2TextBox1.Text = balanceDifference.ToString("N2");
        }


        private void guna2Button4_Click(object sender, EventArgs e)
        {
            if (guna2RadioButton1.Checked)
            {


                try
                {
                    dataGridView1.DataSource = null;
                    dataGridView1.Columns.Clear();
                    // استرجاع البيانات من عناصر واجهة المستخدم
                    DateTime startDate = guna2DateTimePicker1.Value.Date; // بداية اليوم 00:00
                    DateTime endDate = guna2DateTimePicker2.Value.Date.AddDays(1).AddTicks(-1); // نهاية اليوم 23:59:59.9999999


                    // التحقق من اختيار "كافة المستندات"

                    // استدعاء الكلاس لتنفيذ البحث
                    workday dailyActivitySearch = new workday(connectionString);
                    DataTable dailyActivityResults = dailyActivitySearch.SearchDailyActivity(startDate, endDate); // إضافة يوم واحد إلى تاريخ النهاية

                    // عرض البيانات في DataGridView
                    dataGridView1.DataSource = dailyActivityResults;

                    // استدعاء الدالة لإظهار الإجماليات
                    ShowTotals(dailyActivityResults);
                }



                catch (Exception ex)
                {
                    MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                try
                {
                    dataGridView1.DataSource = null;
                    dataGridView1.Columns.Clear();
                    // استرجاع البيانات من عناصر واجهة المستخدم
                    DateTime startDate = guna2DateTimePicker1.Value.Date;
                    DateTime endDate = guna2DateTimePicker2.Value.Date;

                    // التحقق من اختيار "كافة المستندات"

                    // استدعاء الكلاس لتنفيذ البحث
                    AccountSummarySearch accountSummarySearch = new AccountSummarySearch(connectionString);
                    DataTable accountSummaryResults = accountSummarySearch.SearchAccountSummary(startDate, endDate.AddDays(1)); // إضافة يوم واحد إلى تاريخ النهاية

                    // مسح الأعمدة الحالية في DataGridView
                    dataGridView1.Columns.Clear();

                    // تعيين مصدر البيانات لـ DataGridView
                    dataGridView1.DataSource = accountSummaryResults;

                    // استدعاء دالة ShowTotals لحساب وعرض الإجماليات
                    ShowTotalsd(accountSummaryResults);

                }
                catch (Exception ex)
                {
                    MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

    }
        private void SetPageToLandscape()
        {
            printDocument1.DefaultPageSettings.Landscape = true;
            if (printDialog1.ShowDialog() == DialogResult.OK)
            {
                printPreviewDialog1.ShowDialog();
            }
        }
        private void guna2Button1_Click(object sender, EventArgs e)
        {

            string companyName = string.Empty;
            byte[] photoBytes = null;
            string arabicDesc = string.Empty;
            string englishDesc = string.Empty;
            string phone = string.Empty;
            string fax = string.Empty;

            // استخدام كلاس CON_1 لاتصال قاعدة البيانات
            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                if (connection.State == ConnectionState.Closed)
                {
                    connection.Open();
                }

                string query = "SELECT Name, photo, Disc, Englidhdisc, phone, fax FROM CompanyInform";
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    SqlDataReader reader = command.ExecuteReader();
                    if (reader.Read())
                    {
                        companyName = reader["Name"].ToString();
                        photoBytes = reader["photo"] as byte[];
                        arabicDesc = reader["Disc"].ToString();
                        englishDesc = reader["Englidhdisc"].ToString();
                        phone = reader["phone"].ToString();
                        fax = reader["fax"].ToString();
                    }
                    reader.Close();
                }
            }

            DataSet ds = new DataSet();
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("مدين محلي", typeof(decimal));
            dataTable.Columns.Add("دائن محلي", typeof(decimal));
            dataTable.Columns.Add("مدين خارجي", typeof(decimal));
            dataTable.Columns.Add("دائن خارجي", typeof(decimal));
            dataTable.Columns.Add("العملة", typeof(string));
            dataTable.Columns.Add("رقم الحساب", typeof(string));
            dataTable.Columns.Add("اسم الحساب", typeof(string));
            dataTable.Columns.Add("نوع القيد", typeof(string));
            dataTable.Columns.Add("التاريخ", typeof(DateTime));
            dataTable.Columns.Add("البيان", typeof(string));
            dataTable.Columns.Add("مستخدم النظام", typeof(string));
            dataTable.Columns.Add("من تاريخ", typeof(DateTime));
            dataTable.Columns.Add("الى تاريخ", typeof(DateTime));
            dataTable.Columns.Add("اجمالي الفارق", typeof(decimal));
            dataTable.Columns.Add("اجمالي مدين", typeof(decimal));
            dataTable.Columns.Add("اجمالي دائن", typeof(decimal));



            // تعبئة DataTable بالبيانات من DataGridView
            foreach (DataGridViewRow dgv in dataGridView1.Rows)
            {
                if (dgv.IsNewRow) continue;
                dataTable.Rows.Add(
                    dgv.Cells[0].Value ?? DBNull.Value,
                    dgv.Cells[1].Value ?? DBNull.Value,
                    dgv.Cells[2].Value ?? DBNull.Value,
                    dgv.Cells[3].Value ?? DBNull.Value,
                    dgv.Cells[5].Value ?? DBNull.Value,
                    dgv.Cells[6].Value ?? DBNull.Value,
                    dgv.Cells[7].Value ?? DBNull.Value,
                    dgv.Cells[8].Value ?? DBNull.Value,
                    dgv.Cells[9].Value ?? DBNull.Value,
                     dgv.Cells[10].Value ?? DBNull.Value,
                      username,
                       guna2DateTimePicker1.Value.Date,
                    guna2DateTimePicker2.Value.Date,
                    guna2TextBox1.Text,
                    guna2TextBox2.Text,
                    guna2TextBox3.Text
                   
                );
            }

            ds.Tables.Add(dataTable);

            // إضافة بيانات الشركة بشكل منفصل في التقرير
            DataTable companyTable = new DataTable();
            companyTable.Columns.Add("اسم الشركة", typeof(string));
            companyTable.Columns.Add("الوصف العربي", typeof(string));
            companyTable.Columns.Add("الوصف الإنجليزي", typeof(string));
            companyTable.Columns.Add("الهاتف", typeof(string));
            companyTable.Columns.Add("الفاكس", typeof(string));
            companyTable.Columns.Add("الصورة", typeof(byte[]));
            companyTable.Rows.Add(companyName, arabicDesc, englishDesc, phone, fax, photoBytes);
            ds.Tables.Add(companyTable);

            ds.WriteXmlSchema("applicant12.xml");
            طباعه_الحركه_اليوميه xm = new طباعه_الحركه_اليوميه();
            CrystalReport3 crm = new CrystalReport3();
            crm.SetDataSource(ds);
            xm.crystalReportViewer1.ReportSource = crm;
            xm.crystalReportViewer1.Refresh();
            xm.Show();

        }

        private void الحركه_اليوميه_Load(object sender, EventArgs e)
        {
            guna2DateTimePicker1.Value = DateTime.Now;
           guna2DateTimePicker2.Value = DateTime.Now;
            guna2RadioButton1.Checked=true;
        }

       

        private void printDocument1_PrintPage(object sender, PrintPageEventArgs e)
        {

            // إعداد الفونت وتنسيق الطباعة
            Font headerFont = new Font("Arial", 18, FontStyle.Bold);
            Font subHeaderFont = new Font("Arial", 12, FontStyle.Bold);
            Font font = new Font("Arial", 10);
            float fontHeight = font.GetHeight();
            int startX = 10;
            int startY = 20; // ضبط المسافة العلوية
            int offset = 40;

            // الاتصال بقاعدة البيانات واستدعاء البيانات من جدول CompanyInform
            CON_1 dbConnection = new CON_1();
            string companyName = "";
            string arabicDesc = "";
            string englishDesc = "";
            string phone = "";
            string fax = "";
            byte[] photoBytes = null;

            using (SqlConnection connection = dbConnection.connect())
            {
                if (connection.State == ConnectionState.Closed)
                {
                    connection.Open();
                }

                string query = "SELECT Name, photo, Disc, Englidhdisc, phone, fax FROM CompanyInform";
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    SqlDataReader reader = command.ExecuteReader();
                    if (reader.Read())
                    {
                        companyName = reader["Name"].ToString();
                        photoBytes = reader["photo"] as byte[];
                        arabicDesc = reader["Disc"].ToString();
                        englishDesc = reader["Englidhdisc"].ToString();
                        phone = reader["phone"].ToString();
                        fax = reader["fax"].ToString();
                    }
                    reader.Close();
                }

                if (connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }

            // طباعة الوصف بالعربية في يمين الصفحة في رأس الصفحة
            e.Graphics.DrawString(arabicDesc, subHeaderFont, Brushes.Black, startX, startY);

            // طباعة الوصف بالإنجليزية في يسار الصفحة في رأس الصفحة
            SizeF englishDescSize = e.Graphics.MeasureString(englishDesc, subHeaderFont);
            e.Graphics.DrawString(englishDesc, subHeaderFont, Brushes.Black, e.PageBounds.Width - englishDescSize.Width - startX, startY);

            // طباعة أرقام الهاتف والفاكس تحت الوصف
            int contactInfoY = startY + (int)fontHeight + 5;
            e.Graphics.DrawString($"الهاتف: {phone}", font, Brushes.Black, startX, contactInfoY);
            e.Graphics.DrawString($"فاكس: {fax}", font, Brushes.Black, e.PageBounds.Width - englishDescSize.Width - startX, contactInfoY);

            // طباعة الصورة في رأس الصفحة في الوسط
            if (photoBytes != null && photoBytes.Length > 0)
            {
                try
                {
                    using (MemoryStream ms = new MemoryStream(photoBytes))
                    {
                        Image companyLogo = Image.FromStream(ms);
                        int centerX = (int)(e.PageBounds.Width / 2 - companyLogo.Width / 2);
                        e.Graphics.DrawImage(companyLogo, centerX, startY, 100, 100); // رسم الصورة بحجم محدد
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء تحميل الصورة: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            // طباعة اسم الشركة تحت الصورة في الوسط
            int nameY = startY + (photoBytes != null ? 110 : 0);
            SizeF nameSize = e.Graphics.MeasureString(companyName, headerFont);
            int nameX = (int)(e.PageBounds.Width / 2 - nameSize.Width / 2);
            e.Graphics.DrawString(companyName, headerFont, Brushes.Black, nameX, nameY);

            // طباعة "بيانات الأصناف" تحت اسم الشركة
            int dataY = nameY + (int)nameSize.Height + 10;
            SizeF dataSize = e.Graphics.MeasureString("بيانات الأصناف", headerFont);
            int dataX = (int)(e.PageBounds.Width / 2 - dataSize.Width / 2);
            e.Graphics.DrawString("بيانات الأصناف", headerFont, Brushes.Black, dataX, dataY);

            offset = dataY + (int)dataSize.Height + 20;

            // رسم خط تحت المعلومات الرئيسية في رأس الصفحة
            e.Graphics.DrawLine(new Pen(Color.Black, 2), startX, offset, e.PageBounds.Width - startX, offset);
            offset += 10;

            // إعدادات طباعة DataGridView
            int cellHeight = 30;
            int totalWidth = e.MarginBounds.Width; // عرض الصفحة المتاحة للطباعة

            // حساب عرض كل عمود بناءً على أكبر محتوى في العمود وزيادته بشكل إضافي
            if (!isHeaderPrinted)
            {
                columnWidths.Clear(); // تصفية قائمة عرض الأعمدة في كل مرة
                for (int i = 0; i < dataGridView1.Columns.Count; i++)
                {
                    int columnWidth = (int)e.Graphics.MeasureString(dataGridView1.Columns[i].HeaderText, font).Width + 10;
                    foreach (DataGridViewRow row in dataGridView1.Rows)
                    {
                        int cellWidth = (int)e.Graphics.MeasureString(row.Cells[i].Value?.ToString() ?? "", font).Width + 10;
                        if (cellWidth > columnWidth)
                        {
                            columnWidth = cellWidth;
                        }
                    }
                    columnWidths.Add(columnWidth);
                }

                // توزيع العرض الكلي للصفحة على الأعمدة بحيث تملأ الصفحة
                int totalColumnWidth = columnWidths.Sum();
                if (totalColumnWidth < totalWidth)
                {
                    float extraSpace = (totalWidth - totalColumnWidth) / columnWidths.Count;
                    for (int i = 0; i < columnWidths.Count; i++)
                    {
                        columnWidths[i] += (int)extraSpace;
                    }
                }

                // طباعة رؤوس الأعمدة
                startX = 10;
                for (int i = 0; i < dataGridView1.Columns.Count; i++)
                {
                    e.Graphics.FillRectangle(Brushes.LightGray, new Rectangle(startX, offset, columnWidths[i], cellHeight));
                    e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[i], cellHeight));
                    e.Graphics.DrawString(dataGridView1.Columns[i].HeaderText, font, Brushes.Black, startX, offset);
                    startX += columnWidths[i];
                }
                isHeaderPrinted = true;
                offset += cellHeight;
            }

            // طباعة الصفوف
            startX = 10;
            while (currentRowIndex < dataGridView1.Rows.Count)
            {
                for (int j = 0; j < dataGridView1.Columns.Count; j++)
                {
                    if (columnWidths.Count > j) // التحقق من أن الفهرس ضمن نطاق الحجم
                    {
                        string cellValue = dataGridView1.Rows[currentRowIndex].Cells[j].Value != null ? dataGridView1.Rows[currentRowIndex].Cells[j].Value.ToString() : string.Empty;
                        e.Graphics.FillRectangle(Brushes.White, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                        e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                        e.Graphics.DrawString(cellValue, font, Brushes.Black, new RectangleF(startX, offset, columnWidths[j], cellHeight), new StringFormat(StringFormatFlags.LineLimit));
                        startX += columnWidths[j];
                    }
                }

                // إعادة تعيين الإزاحة الأفقية والتحقق من الصفحة التالية
                startX = 10;
                offset += cellHeight;
                if (offset + cellHeight > e.MarginBounds.Bottom)
                {
                    e.HasMorePages = true;
                    currentRowIndex++;
                    return;
                }
                currentRowIndex++;
            }

            // إعادة تعيين القيم عند الانتهاء من الطباعة
            e.HasMorePages = false;
            currentRowIndex = 0;
            isHeaderPrinted = false;

            // إضافة اسم المستخدم وتاريخ الطباعة في التذييل في اليسار
            string printDate = DateTime.Now.ToString("dd/MM/yyyy");
            e.Graphics.DrawString($"اسم المستخدم: {username}", font, Brushes.Black, startX, e.PageBounds.Height - 50);
            e.Graphics.DrawString($"تاريخ الطباعة: {printDate}", font, Brushes.Black, startX, e.PageBounds.Height - 30);
        }


    }
}
