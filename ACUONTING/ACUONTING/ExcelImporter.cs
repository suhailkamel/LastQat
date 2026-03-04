using System;
using System.Data.SqlClient;
using System.IO;
using ACUONTING;
using OfficeOpenXml;

public class ExcelImporter
{
    public void ImportExcelToDatabase(string filePath)
    {
        try
        {
            // قراءة ملف Excel
            using (var package = new ExcelPackage(new FileInfo(filePath)))
            {
                var worksheet = package.Workbook.Worksheets[0]; // قراءة أول ورقة عمل
                int rowCount = worksheet.Dimension.Rows;

                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    for (int row = 2; row <= rowCount; row++) // البدء من الصف الثاني لتجاهل رؤوس الأعمدة
                    {
                        try
                        {
                            long acNu = Convert.ToInt64(worksheet.Cells[row, 1].Value);
                            int amID = Convert.ToInt32(worksheet.Cells[row, 2].Value);
                            string acName = worksheet.Cells[row, 3].Value.ToString();
                            long parAc = Convert.ToInt64(worksheet.Cells[row, 4].Value);
                            int acRank = Convert.ToInt32(worksheet.Cells[row, 5].Value);
                            string aType = worksheet.Cells[row, 6].Value.ToString();
                            byte acMD = Convert.ToByte(worksheet.Cells[row, 7].Value);

                            // إدخال البيانات في جدول ACCUONT
                            string query = "INSERT INTO ACCOUNT (AcNu, AmID, AcName, ParAc, AcRank, Atype, AcMD) VALUES (@AcNu, @AmID, @AcName, @ParAc, @AcRank, @Atype, @AcMD)";
                            using (SqlCommand command = new SqlCommand(query, connection))
                            {
                                command.Parameters.AddWithValue("@AcNu", acNu);
                                command.Parameters.AddWithValue("@AmID", amID);
                                command.Parameters.AddWithValue("@AcName", acName);
                                command.Parameters.AddWithValue("@ParAc", parAc);
                                command.Parameters.AddWithValue("@AcRank", acRank);
                                command.Parameters.AddWithValue("@Atype", aType);
                                command.Parameters.AddWithValue("@AcMD", acMD);

                                command.ExecuteNonQuery();
                            }
                        }
                        catch (Exception rowEx)
                        {
                            Console.WriteLine($"خطأ في الصف {row}: {rowEx.Message}");
                        }
                    }
                }
                dbConnection.disconnect();
            }

            Console.WriteLine("تم استيراد البيانات بنجاح.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"حدث خطأ أثناء استيراد البيانات: {ex.Message}");
        }
    }
}
