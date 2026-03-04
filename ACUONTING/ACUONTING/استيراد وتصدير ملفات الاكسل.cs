using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using OfficeOpenXml;
using System.IO;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeOpenXml;
using System.Data.SqlClient;

namespace ACUONTING
{
    public partial class استيراد_وتصدير_ملفات_الاكسل : Form
    {
        public استيراد_وتصدير_ملفات_الاكسل()
        {
            InitializeComponent();
        }





        public void ExportToExcel(string connectionString)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Excel Files|*.xlsx";
            saveFileDialog.Title = "Save Excel File";

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                string filePath = saveFileDialog.FileName;
                string query = "SELECT * FROM CATOGRAY";

                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                    DataTable dataTable = new DataTable();
                    adapter.Fill(dataTable);

                    using (ExcelPackage package = new ExcelPackage())
                    {
                        ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("CATOGRAY");

                        for (int i = 0; i < dataTable.Columns.Count; i++)
                        {
                            worksheet.Cells[1, i + 1].Value = dataTable.Columns[i].ColumnName;
                        }

                        for (int i = 0; i < dataTable.Rows.Count; i++)
                        {
                            for (int j = 0; j < dataTable.Columns.Count; j++)
                            {
                                worksheet.Cells[i + 2, j + 1].Value = dataTable.Rows[i][j];
                            }
                        }

                        FileInfo fileInfo = new FileInfo(filePath);
                        package.SaveAs(fileInfo);
                    }
                }
            }
        }



        public void ExportToExcelFORAC(string connectionString)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Excel Files|*.xlsx";
            saveFileDialog.Title = "Save Excel File";

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                string filePath = saveFileDialog.FileName;
                string query = "SELECT * FROM ACCOUNT";

                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                    DataTable dataTable = new DataTable();
                    adapter.Fill(dataTable);

                    using (ExcelPackage package = new ExcelPackage())
                    {
                        ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("ACCOUNT");

                        for (int i = 0; i < dataTable.Columns.Count; i++)
                        {
                            worksheet.Cells[1, i + 1].Value = dataTable.Columns[i].ColumnName;
                        }

                        for (int i = 0; i < dataTable.Rows.Count; i++)
                        {
                            for (int j = 0; j < dataTable.Columns.Count; j++)
                            {
                                worksheet.Cells[i + 2, j + 1].Value = dataTable.Rows[i][j];
                            }
                        }

                        FileInfo fileInfo = new FileInfo(filePath);
                        package.SaveAs(fileInfo);
                    }
                }
            }
        }


        public void ImportFromExcelCATOGRAY(string connectionString)
        {
            try
            {
                Console.WriteLine("بدأت عملية الاستيراد...");

                // إنشاء مربع حوار لاختيار ملف
                OpenFileDialog openFileDialog = new OpenFileDialog
                {
                    Filter = "Excel Files|*.xls;*.xlsx;*.xlsm",
                    Title = "Select an Excel File"
                };

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = openFileDialog.FileName;
                    Console.WriteLine("تم تحديد ملف Excel: " + filePath);

                    // التأكد من أن الملف موجود وغير مشفر
                    FileInfo fileInfo = new FileInfo(filePath);
                    if (!fileInfo.Exists)
                    {
                        MessageBox.Show("ملف Excel غير موجود.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // قراءة ملف Excel
                    using (var package = new ExcelPackage(fileInfo))
                    {
                        int worksheetCount = package.Workbook.Worksheets.Count;
                        if (worksheetCount == 0)
                        {
                            MessageBox.Show("ملف Excel لا يحتوي على أي أوراق عمل.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        Console.WriteLine("عدد أوراق العمل في الملف: " + worksheetCount);

                        // استخدام الورقة الأولى فقط إذا كانت موجودة
                        var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                        if (worksheet == null)
                        {
                            MessageBox.Show("لم يتم العثور على ورقة العمل المطلوبة.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        int rowCount = worksheet.Dimension.Rows;
                        int colCount = worksheet.Dimension.Columns;
                        Console.WriteLine("عدد الصفوف في الورقة: " + rowCount);
                        Console.WriteLine("عدد الأعمدة في الورقة: " + colCount);

                        // طباعة أسماء الأعمدة للتحقق
                        for (int col = 1; col <= colCount; col++)
                        {
                            var colName = worksheet.Cells[1, col].Value?.ToString();
                            Console.WriteLine($"العمود {col}: {colName}");
                        }

                        // إنشاء DataTable بناءً على بيانات Excel
                        DataTable dataTable = new DataTable();

                        // إضافة الأعمدة إلى DataTable وتجاهل العمود الأول
                        for (int col = 2; col <= colCount; col++) // يبدأ من 2 لتجاهل العمود الأول
                        {
                            dataTable.Columns.Add(worksheet.Cells[1, col].Value?.ToString());
                        }

                        // إضافة الصفوف إلى DataTable
                        for (int row = 2; row <= rowCount; row++) // البدء من الصف الثاني لتجاهل رؤوس الأعمدة
                        {
                            DataRow dataRow = dataTable.NewRow();
                            for (int col = 2; col <= colCount; col++) // يبدأ من 2 لتجاهل العمود الأول
                            {
                                string cellValue = worksheet.Cells[row, col].Value?.ToString();

                                // تحويل الأرقام التسلسلية إلى تواريخ
                                if (dataTable.Columns[col - 2].ColumnName.Contains("Date") && double.TryParse(cellValue, out double oaDate))
                                {
                                    cellValue = DateTime.FromOADate(oaDate).ToString("yyyy-MM-dd");
                                }

                                // التحقق من نوع البيانات لكل عمود
                                switch (dataTable.Columns[col - 2].ColumnName)
                                {
                                    case "ClassName":
                                    case "Unit":
                                    case "Category":
                                    case "note":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : cellValue;
                                        break;
                                    case "discountRatio":
                                    case "purPrice":
                                    case "SelPrice":
                                    case "topPriceSel":
                                    case "lessPriceSel":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : decimal.TryParse(cellValue, out decimal decimalValue) ? (object)decimalValue : DBNull.Value;
                                        break;
                                    case "parcNum":
                                    case "YerDate":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : long.TryParse(cellValue, out long longValue) ? (object)longValue : DBNull.Value;
                                        break;
                                    case "DateAdd":
                                    case "dateModify":
                                    case "Dateproduced":
                                    case "ExpirationDate":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : DateTime.TryParse(cellValue, out DateTime dateValue) ? (object)dateValue : DBNull.Value;
                                        break;
                                    case "IDUserAdd":
                                    case "IDUserModify":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : int.TryParse(cellValue, out int intValue) ? (object)intValue : DBNull.Value;
                                        break;
                                    default:
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : cellValue;
                                        break;
                                }
                            }
                            dataTable.Rows.Add(dataRow);
                        }

                        // الاتصال بقاعدة البيانات
                        CON_1 dbConnection = new CON_1();
                        using (SqlConnection connection = dbConnection.connect())
                        {
                            Console.WriteLine("تم الاتصال بقاعدة البيانات بنجاح.");

                            // استخدام SqlBulkCopy لإدخال البيانات دفعة واحدة
                            using (SqlBulkCopy bulkCopy = new SqlBulkCopy(connection))
                            {
                                bulkCopy.DestinationTableName = "CATOGRAY";
                                foreach (DataColumn column in dataTable.Columns)
                                {
                                    bulkCopy.ColumnMappings.Add(column.ColumnName, column.ColumnName);
                                }
                                bulkCopy.WriteToServer(dataTable);
                                Console.WriteLine("تم إدخال جميع البيانات بنجاح.");
                            }
                        }
                        dbConnection.disconnect();
                        Console.WriteLine("تم فصل الاتصال بقاعدة البيانات.");
                    }

                    MessageBox.Show("تم استيراد البيانات بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء استيراد البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine($"خطأ: {ex.Message}");
            }
        }
        public void ImportFromExcelACCOUNT(string connectionString)
        {
            try
            {
                Console.WriteLine("بدأت عملية الاستيراد...");

                // إنشاء مربع حوار لاختيار ملف
                OpenFileDialog openFileDialog = new OpenFileDialog
                {
                    Filter = "Excel Files|*.xls;*.xlsx;*.xlsm",
                    Title = "Select an Excel File"
                };

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = openFileDialog.FileName;
                    Console.WriteLine("تم تحديد ملف Excel: " + filePath);

                    // التأكد من أن الملف موجود وغير مشفر
                    FileInfo fileInfo = new FileInfo(filePath);
                    if (!fileInfo.Exists)
                    {
                        MessageBox.Show("ملف Excel غير موجود.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // قراءة ملف Excel
                    using (var package = new ExcelPackage(fileInfo))
                    {
                        int worksheetCount = package.Workbook.Worksheets.Count;
                        if (worksheetCount == 0)
                        {
                            MessageBox.Show("ملف Excel لا يحتوي على أي أوراق عمل.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        Console.WriteLine("عدد أوراق العمل في الملف: " + worksheetCount);

                        // استخدام الورقة الأولى فقط إذا كانت موجودة
                        var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                        if (worksheet == null)
                        {
                            MessageBox.Show("لم يتم العثور على ورقة العمل المطلوبة.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        int rowCount = worksheet.Dimension.Rows;
                        int colCount = worksheet.Dimension.Columns;
                        Console.WriteLine("عدد الصفوف في الورقة: " + rowCount);
                        Console.WriteLine("عدد الأعمدة في الورقة: " + colCount);

                        // طباعة أسماء الأعمدة للتحقق
                        for (int col = 1; col <= colCount; col++)
                        {
                            var colName = worksheet.Cells[1, col].Value?.ToString();
                            Console.WriteLine($"العمود {col}: {colName}");
                        }

                        // إنشاء DataTable بناءً على بيانات Excel
                        DataTable dataTable = new DataTable();

                        // إضافة الأعمدة إلى DataTable وتجاهل العمود الأول
                        for (int col = 2; col <= colCount; col++) // يبدأ من 2 لتجاهل العمود الأول
                        {
                            dataTable.Columns.Add(worksheet.Cells[1, col].Value?.ToString());
                        }

                        // إضافة الصفوف إلى DataTable
                        for (int row = 2; row <= rowCount; row++) // البدء من الصف الثاني لتجاهل رؤوس الأعمدة
                        {
                            DataRow dataRow = dataTable.NewRow();
                            for (int col = 2; col <= colCount; col++) // يبدأ من 2 لتجاهل العمود الأول
                            {
                                string cellValue = worksheet.Cells[row, col].Value?.ToString();

                                // تحويل الأرقام التسلسلية إلى تواريخ
                                if (dataTable.Columns[col - 2].ColumnName.Contains("Date") && double.TryParse(cellValue, out double oaDate))
                                {
                                    cellValue = DateTime.FromOADate(oaDate).ToString("yyyy-MM-dd");
                                }

                                // التحقق من نوع البيانات لكل عمود
                                switch (dataTable.Columns[col - 2].ColumnName)
                                {
                                    case "AcName":
                                    case "Note":
                                    case "Address":
                                    case "PhoneN":
                                    case "AcType":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : cellValue;
                                        break;
                                    case "OpBalance":
                                    case "Salary":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : decimal.TryParse(cellValue, out decimal decimalValue) ? (object)decimalValue : DBNull.Value;
                                        break;
                                    case "AcId":
                                    case "AcNu":
                                    case "ParAc":
                                    case "AcRank":
                                    case "AcMD":
                                    case "AmID":
                                    case "AcStatute":
                                    case "YerDate":
                                    case "IDuserAdd":
                                    case "IDuserModify":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : long.TryParse(cellValue, out long longValue) ? (object)longValue : DBNull.Value;
                                        break;
                                    case "DateAdd":
                                    case "DateModify":
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : DateTime.TryParse(cellValue, out DateTime dateValue) ? (object)dateValue : DBNull.Value;
                                        break;
                                    default:
                                        dataRow[col - 2] = string.IsNullOrEmpty(cellValue) ? (object)DBNull.Value : cellValue;
                                        break;
                                }
                            }
                            dataTable.Rows.Add(dataRow);
                        }

                        // الاتصال بقاعدة البيانات
                        CON_1 dbConnection = new CON_1();
                        using (SqlConnection connection = dbConnection.connect())
                        {
                            Console.WriteLine("تم الاتصال بقاعدة البيانات بنجاح.");

                            // استخدام SqlBulkCopy لإدخال البيانات دفعة واحدة
                            using (SqlBulkCopy bulkCopy = new SqlBulkCopy(connection))
                            {
                                bulkCopy.DestinationTableName = "ACCOUNT";
                                foreach (DataColumn column in dataTable.Columns)
                                {
                                    bulkCopy.ColumnMappings.Add(column.ColumnName, column.ColumnName);
                                }
                                bulkCopy.WriteToServer(dataTable);
                                Console.WriteLine("تم إدخال جميع البيانات بنجاح.");
                            }
                        }
                        dbConnection.disconnect();
                        Console.WriteLine("تم فصل الاتصال بقاعدة البيانات.");
                    }

                    MessageBox.Show("تم استيراد البيانات بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء استيراد البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine($"خطأ: {ex.Message}");
            }
        }

        private List<Dictionary<string, object>> ReadExcelData(string filePath)
        {
            var dataList = new List<Dictionary<string, object>>();
            var fileInfo = new FileInfo(filePath);

            using (var package = new ExcelPackage(fileInfo))
            {
                var worksheet = package.Workbook.Worksheets.FirstOrDefault();

                if (worksheet != null)
                {
                    int rowCount = worksheet.Dimension.Rows;
                    int colCount = worksheet.Dimension.Columns;

                    for (int row = 2; row <= rowCount; row++)
                    {
                        var data = new Dictionary<string, object>
                {
                    { "AcNu", worksheet.Cells[row, 1].Value },
                    { "AmID", worksheet.Cells[row, 2].Value },
                    { "AcName", worksheet.Cells[row, 3].Value },
                    { "ParAc", worksheet.Cells[row, 4].Value },
                    { "AcRank", worksheet.Cells[row, 5].Value },
                    { "AcMD", worksheet.Cells[row, 6].Value },
                    { "AcTy", worksheet.Cells[row, 7].Value }
                };

                        // التأكد من وجود البيانات في جميع الأعمدة
                        if (data.Values.Any(value => value == null))
                        {
                            Console.WriteLine($"تخطي الصف {row} بسبب نقص البيانات.");
                            continue;
                        }

                        dataList.Add(data);
                    }
                }
            }

            return dataList;
        }

        private void InsertDataToDatabase(List<Dictionary<string, object>> dataList)
        {
            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                Console.WriteLine("تم الاتصال بقاعدة البيانات بنجاح.");

                // مسح جميع البيانات في الجدول المستهدف
                using (SqlCommand deleteCommand = new SqlCommand("DELETE FROM ACCOUNT", connection))
                {
                    deleteCommand.ExecuteNonQuery();
                    Console.WriteLine("تم مسح جميع البيانات الحالية في الجدول.");
                }

                using (SqlTransaction transaction = connection.BeginTransaction())
                {
                    foreach (var data in dataList)
                    {
                        try
                        {
                            long acNu = Convert.ToInt64(data["AcNu"]);
                            int amID = Convert.ToInt32(data["AmID"]);
                            string acName = data["AcName"].ToString();
                            long parAc = Convert.ToInt64(data["ParAc"]);
                            int acRank = Convert.ToInt32(data["AcRank"]);
                            int acMD = Convert.ToInt32(data["AcMD"]);
                            byte acTy = Convert.ToByte(data["AcTy"]);

                            Console.WriteLine($"استيراد البيانات: AcNu={acNu}, AmID={amID}, AcName={acName}, ParAc={parAc}, AcRank={acRank}, AcMD={acMD}");

                            // إدخال البيانات في جدول ACCOUNT
                            string query = "INSERT INTO ACCOUNT (AcNu, AcName, ParAc, AcRank, AcMD, AmID, Atype) VALUES (@AcNu, @AcName, @ParAc, @AcRank, @AcMD, @AmID, @Atype)";
                            using (SqlCommand command = new SqlCommand(query, connection, transaction))
                            {
                                command.Parameters.AddWithValue("@AcNu", acNu);
                                command.Parameters.AddWithValue("@AcName", acName);
                                command.Parameters.AddWithValue("@ParAc", parAc);
                                command.Parameters.AddWithValue("@AcRank", acRank);
                                command.Parameters.AddWithValue("@AcMD", acMD);
                                command.Parameters.AddWithValue("@AmID", amID);
                                command.Parameters.AddWithValue("@Atype", acTy);

                                command.ExecuteNonQuery();
                                Console.WriteLine($"تم إدخال الصف بنجاح.");
                            }
                        }
                        catch (Exception rowEx)
                        {
                            Console.WriteLine($"خطأ في الصف: {rowEx.Message}");
                        }
                    }

                    // تأكيد المعاملة
                    transaction.Commit();
                }
            }
            dbConnection.disconnect();
            Console.WriteLine("تم فصل الاتصال بقاعدة البيانات.");
        }


        private void ImportFromExcel()
        {
            try
            {
                Console.WriteLine("بدأت عملية الاستيراد...");

                // إنشاء مربع حوار لاختيار ملف
                OpenFileDialog openFileDialog = new OpenFileDialog
                {
                    Filter = "Excel Files|*.xls;*.xlsx;*.xlsm",
                    Title = "Select an Excel File"
                };

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = openFileDialog.FileName;
                    Console.WriteLine("تم تحديد ملف Excel: " + filePath);

                    // التأكد من أن الملف موجود وغير مشفر
                    FileInfo fileInfo = new FileInfo(filePath);
                    if (!fileInfo.Exists)
                    {
                        MessageBox.Show("ملف Excel غير موجود.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // قراءة ملف Excel
                    using (var package = new ExcelPackage(fileInfo))
                    {
                        var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                        if (worksheet == null)
                        {
                            MessageBox.Show("لم يتم العثور على ورقة العمل المطلوبة.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        int rowCount = worksheet.Dimension.Rows;
                        int colCount = worksheet.Dimension.Columns;
                        Console.WriteLine("عدد الصفوف في الورقة: " + rowCount);
                        Console.WriteLine("عدد الأعمدة في الورقة: " + colCount);

                        // التأكد من وجود البيانات في الأعمدة المطلوبة
                        if (colCount < 8) // نفترض أن العمود المرقم هو العمود الثامن
                        {
                            MessageBox.Show("ملف Excel لا يحتوي على الأعمدة المطلوبة.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        // الاتصال بقاعدة البيانات
                        CON_1 dbConnection = new CON_1();
                        using (SqlConnection connection = dbConnection.connect())
                        {
                            Console.WriteLine("تم الاتصال بقاعدة البيانات بنجاح.");
                            using (SqlTransaction transaction = connection.BeginTransaction())
                            {
                                // مسح جميع البيانات في الجدول المستهدف
                                using (SqlCommand deleteCommand = new SqlCommand("DELETE FROM ACCOUNT", connection, transaction))
                                {
                                    deleteCommand.ExecuteNonQuery();
                                    Console.WriteLine("تم مسح جميع البيانات الحالية في الجدول.");
                                }

                                // إنشاء قائمة لتخزين البيانات المقرؤة بالترتيب
                                var dataList = new List<Dictionary<string, object>>();

                                for (int row = 2; row <= rowCount; row++) // البدء من الصف الثاني لتجاهل رؤوس الأعمدة
                                {
                                    var cell1 = worksheet.Cells[row, 1].Value;
                                    var cell2 = worksheet.Cells[row, 2].Value;
                                    var cell3 = worksheet.Cells[row, 3].Value;
                                    var cell4 = worksheet.Cells[row, 4].Value;
                                    var cell5 = worksheet.Cells[row, 5].Value;
                                    var cell6 = worksheet.Cells[row, 6].Value;
                                    var cell7 = worksheet.Cells[row, 7].Value;
                                    var importIndex = worksheet.Cells[row, 8].Value; // الرقم المرقم في العمود الثامن

                                    if (cell1 == null || cell2 == null || cell3 == null || cell4 == null || cell5 == null || cell6 == null || cell7 == null || importIndex == null)
                                    {
                                        Console.WriteLine($"تخطي الصف {row} بسبب نقص البيانات.");
                                        continue;
                                    }

                                    Console.WriteLine($"تحويل البيانات في الصف {row}");

                                    var data = new Dictionary<string, object>
                            {
                                { "AcNu", Convert.ToInt64(cell1) },
                                { "AmID", Convert.ToInt32(cell2) },
                                { "AcName", cell3.ToString() },
                                { "ParAc", Convert.ToInt64(cell4) },
                                { "AcRank", Convert.ToInt32(cell5) },
                                { "AcMD", Convert.ToInt32(cell6) },
                                { "AcTy", Convert.ToByte(cell7) },
                                { "ImportIndex", Convert.ToInt32(importIndex) }
                            };

                                    dataList.Add(data);
                                }

                                // ترتيب البيانات باستخدام عمود ImportIndex
                                dataList = dataList.OrderBy(d => d["ImportIndex"]).ToList();

                                // إدراج البيانات في جدول ACCOUNT بالترتيب
                                foreach (var data in dataList)
                                {
                                    string query = "INSERT INTO ACCOUNT (AcNu, AcName, ParAc, AcRank, AcMD, AmID, Atype) VALUES (@AcNu, @AcName, @ParAc, @AcRank, @AcMD, @AmID, @Atype)";
                                    using (SqlCommand command = new SqlCommand(query, connection, transaction))
                                    {
                                        command.Parameters.AddWithValue("@AcNu", data["AcNu"]);
                                        command.Parameters.AddWithValue("@AcName", data["AcName"]);
                                        command.Parameters.AddWithValue("@ParAc", data["ParAc"]);
                                        command.Parameters.AddWithValue("@AcRank", data["AcRank"]);
                                        command.Parameters.AddWithValue("@AcMD", data["AcMD"]);
                                        command.Parameters.AddWithValue("@AmID", data["AmID"]);
                                        command.Parameters.AddWithValue("@Atype", data["AcTy"]);

                                        command.ExecuteNonQuery();
                                        Console.WriteLine($"تم إدخال الصف بالترتيب ImportIndex: {data["ImportIndex"]} بنجاح.");
                                    }
                                }

                                // تأكيد المعاملة
                                transaction.Commit();
                            }
                        }
                        dbConnection.disconnect();
                        Console.WriteLine("تم فصل الاتصال بقاعدة البيانات.");
                    }

                    MessageBox.Show("تم استيراد البيانات بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء استيراد البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine($"خطأ: {ex.Message}");
            }
        }






        private void guna2Button3_Click(object sender, EventArgs e)
        {
            ImportFromExcel();
            }




            private void استيراد_وتصدير_ملفات_الاكسل_Load(object sender, EventArgs e)
        {

        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
              string connectionString = @"Data Source=.;Initial Catalog=SAIDALIA;Integrated Security=True";
                string filePath = "path_to_save_excel_file.xlsx";

           

                ExportToExcel(connectionString);
                MessageBox.Show("تم تصدير البيانات بنجاح!");
          


        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
            
                string connectionString = @"Data Source=.;Initial Catalog=SAIDALIA;Integrated Security=True";
                string filePath = "path_to_excel_file.xlsx";


            ImportFromExcelCATOGRAY( connectionString);
                MessageBox.Show("تم استيراد البيانات بنجاح!");
            



        }

        private void guna2Button4_Click(object sender, EventArgs e)
        {
            string connectionString = @"Data Source=.;Initial Catalog=SAIDALIA;Integrated Security=True";
            string filePath = "path_to_save_excel_file.xlsx";



            ExportToExcelFORAC(connectionString);
            MessageBox.Show("تم تصدير البيانات بنجاح!");
        }

        private void guna2Button5_Click(object sender, EventArgs e)
        {
            string connectionString = @"Data Source=.;Initial Catalog=SAIDALIA;Integrated Security=True";
            string filePath = "path_to_excel_file.xlsx";


            ImportFromExcelACCOUNT(connectionString);
            MessageBox.Show("تم استيراد البيانات بنجاح!");

        }
    }
    }
