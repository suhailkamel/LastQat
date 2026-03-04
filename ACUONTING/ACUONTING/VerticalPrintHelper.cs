using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Linq;
using ACUONTING;

public class VerticalPrintHelper
{
    private DataGridView dataGridView;
    private string username;
    private string headerTitle;

    public VerticalPrintHelper(DataGridView dgv, string user, string title)
    {
        dataGridView = dgv;
        username = user;
        headerTitle = title;
    }

    public void PrintDocument(PrintPageEventArgs e)
    {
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
        SizeF arabicDescSize = e.Graphics.MeasureString(arabicDesc, subHeaderFont);
        e.Graphics.DrawString(arabicDesc, subHeaderFont, Brushes.Black, e.PageBounds.Width - arabicDescSize.Width - startX, startY);

        // طباعة الوصف بالإنجليزية في يسار الصفحة في رأس الصفحة
        e.Graphics.DrawString(englishDesc, subHeaderFont, Brushes.Black, startX, startY);

        // طباعة أرقام الهاتف والفاكس تحت الوصف
        int contactInfoY = startY + (int)fontHeight + 5;
        e.Graphics.DrawString($"الهاتف: {phone}", font, Brushes.Black, e.PageBounds.Width - arabicDescSize.Width - startX, contactInfoY);
        e.Graphics.DrawString($"فاكس: {fax}", font, Brushes.Black, startX, contactInfoY);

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

        // طباعة العنوان في رأس الصفحة
        int titleY = nameY + (int)nameSize.Height + 10;
        SizeF titleSize = e.Graphics.MeasureString(headerTitle, headerFont);
        int titleX = (int)(e.PageBounds.Width / 2 - titleSize.Width / 2);
        e.Graphics.DrawString(headerTitle, headerFont, Brushes.Black, titleX, titleY);

        offset = titleY + (int)titleSize.Height + 20;

        // رسم خط تحت المعلومات الرئيسية في رأس الصفحة
        e.Graphics.DrawLine(new Pen(Color.Black, 2), startX, offset, e.PageBounds.Width - startX, offset);
        offset += 10;

        // إعدادات طباعة DataGridView
        int cellHeight = 30;
        int totalWidth = e.MarginBounds.Width; // عرض الصفحة المتاحة للطباعة
        List<int> columnWidths = new List<int>();

        // حساب عرض كل عمود بناءً على أكبر محتوى في العمود وزيادته بشكل إضافي
        foreach (DataGridViewColumn column in dataGridView.Columns)
        {
            int columnWidth = (int)e.Graphics.MeasureString(column.HeaderText, font).Width + 10;
            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                int cellWidth = (int)e.Graphics.MeasureString(row.Cells[column.Index].Value?.ToString() ?? "", font).Width + 10;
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
        for (int i = 0; i < dataGridView.Columns.Count; i++) // الطباعة من اليسار إلى اليمين
        {
            e.Graphics.FillRectangle(Brushes.LightGray, new Rectangle(startX, offset, columnWidths[i], cellHeight));
            e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[i], cellHeight));
            e.Graphics.DrawString(dataGridView.Columns[i].HeaderText, font, Brushes.Black, startX, offset);
            startX += columnWidths[i];
        }

        // طباعة الصفوف
        startX = 10;
        for (int i = 0; i < dataGridView.Rows.Count; i++)
        {
            offset += cellHeight;
            for (int j = 0; j < dataGridView.Columns.Count; j++) // الطباعة من اليسار إلى اليمين
            {
                string cellValue = dataGridView.Rows[i].Cells[j].Value != null ? dataGridView.Rows[i].Cells[j].Value.ToString() : string.Empty;
                e.Graphics.FillRectangle(Brushes.White, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                e.Graphics.DrawString(cellValue, font, Brushes.Black, new RectangleF(startX, offset, columnWidths[j], cellHeight), new StringFormat(StringFormatFlags.LineLimit));
                startX += columnWidths[j];
            }
            startX = 10;
        }

        // رسم خط في نهاية الصفحة
        int footerY = e.MarginBounds.Bottom - 50;
        e.Graphics.DrawLine(new Pen(Color.Black, 2), startX, footerY, e.PageBounds.Width - startX, footerY);

        // إضافة اسم المستخدم وتاريخ الطباعة في التذييل
        string printDate = DateTime.Now.ToString("dd/MM/yyyy");
        e.Graphics.DrawString($"اسم المستخدم: {username}", font, Brushes.Black, e.PageBounds.Width - 150, footerY + 10);
        e.Graphics.DrawString($"تاريخ الطباعة: {printDate}", font, Brushes.Black, startX, footerY + 10);
    }
}
