using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;

public class AccountSummarySearch
{
    private string connectionString;

    public AccountSummarySearch(string connectionString)
    {
        this.connectionString = connectionString;
    }

    public DataTable SearchAccountSummary(DateTime startDate, DateTime endDate)
    {
        DataTable result = new DataTable();
        
        result.Columns.Add("مدين محلي", typeof(decimal));
        result.Columns.Add("دائن محلي", typeof(decimal));
        result.Columns.Add("العملة", typeof(string));
        result.Columns.Add("رقم الحساب", typeof(long));
        result.Columns.Add("اسم الحساب", typeof(string));      
        result.Columns.Add("له/عليه", typeof(string)); // إضافة العمود الجديد
       
       

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // البحث في جميع الجداول وتجميع الإجماليات
            string query = @"
                SELECT 
                    A.AcName AS [اسم الحساب],
                    B.AmID AS [العملة],
                    SUM(CASE WHEN BD.TRTYPE = 1 THEN BD.Amuont ELSE 0 END) AS [إجمالي مدين],
                    SUM(CASE WHEN BD.TRTYPE = 2 THEN BD.Amuont ELSE 0 END) AS [إجمالي دائن],
                    A.AcNu AS [رقم الحساب]
                FROM BILL B
                INNER JOIN BILLDETAILS BD ON B.BID = BD.BID
                INNER JOIN ACCOUNT A ON BD.AcNu = A.AcNu
                WHERE B.DateAdd BETWEEN @StartDate AND @EndDate
                GROUP BY A.AcName, B.AmID, A.AcNu

                UNION ALL

                SELECT 
                    A.AcName AS [اسم الحساب],
                    GD.AmID AS [العملة],
                    SUM(CASE WHEN GD.Gtype = 1 THEN GD.Amount ELSE 0 END) AS [إجمالي مدين],
                    SUM(CASE WHEN GD.Gtype = 2 THEN GD.Amount ELSE 0 END) AS [إجمالي دائن],
                    A.AcNu AS [رقم الحساب]
                FROM GAID G
                INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID
                INNER JOIN ACCOUNT A ON GD.AcNu = A.AcNu
                WHERE G.dateadd BETWEEN @StartDate AND @EndDate
                GROUP BY A.AcName, GD.AmID, A.AcNu

                UNION ALL

                SELECT 
                    A.AcName AS [اسم الحساب],
                    S.AmID AS [العملة],
                    SUM(CASE WHEN SD.TRTYPE = 1 THEN S.Amount ELSE 0 END) AS [إجمالي مدين],
                    SUM(CASE WHEN SD.TRTYPE = 2 THEN S.Amount ELSE 0 END) AS [إجمالي دائن],
                    A.AcNu AS [رقم الحساب]
                FROM SANADAT S
                INNER JOIN SANDDITEL SD ON S.IDsan = SD.IDsan
                INNER JOIN ACCOUNT A ON SD.AcNu = A.AcNu
                WHERE S.dateadd BETWEEN @StartDate AND @EndDate
                GROUP BY A.AcName, S.AmID, A.AcNu";

            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.Parameters.AddWithValue("@StartDate", startDate);
                command.Parameters.AddWithValue("@EndDate", endDate);

                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        string accountName = reader["اسم الحساب"].ToString();
                        string currency = reader["العملة"].ToString();
                        decimal totalDebit = reader.IsDBNull(2) ? 0 : reader.GetDecimal(2);
                        decimal totalCredit = reader.IsDBNull(3) ? 0 : reader.GetDecimal(3);
                        long accountNumber = reader.GetInt64(4);
                        decimal balance = totalDebit - totalCredit;
                        string status = balance >= 0 ? "له" : "عليه";

                        DataRow row = result.NewRow();
                       
                        row["مدين محلي"] = totalDebit;
                        row["دائن محلي"] = totalCredit;
                        row["العملة"] = currency;
                        row["رقم الحساب"] = accountNumber;
                        row["اسم الحساب"] = accountName;
                        row["له/عليه"] = status; // تحديد القيمة بناءً على الرصيد
                        
                       

                        result.Rows.Add(row);
                    }
                }
            }
        }

        dbConnection.disconnect();
        return result;
    }
}
