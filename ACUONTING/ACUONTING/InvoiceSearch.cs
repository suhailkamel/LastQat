using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;

public class InvoiceSearch
{
    private string connectionString;

    public InvoiceSearch(string connectionString)
    {
        this.connectionString = connectionString;
    }

    public DataTable SearchInvoices(DateTime startDate, DateTime endDate, string currency, long accountNumber)
    {
        DataTable result = new DataTable();

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            string query = @"
                SELECT 
                    B.BID, B.DateAdd, B.note, B.IDuserAdd, 
                    BD.AcNu, BD.BType, BD.Amuont, BD.TRTYPE,
                    B.AmID,B.BiType
                FROM 
                    BILL B
                    INNER JOIN BILLDETAILS BD ON B.BID = BD.BID
                WHERE 
                    B.DateAdd BETWEEN @StartDate AND DATEADD(day, 1, @EndDate)
                    AND B.AmID = @Currency
                    AND BD.AcNu = @AccountNumber";

            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.Parameters.AddWithValue("@StartDate", startDate);
                command.Parameters.AddWithValue("@EndDate", endDate);
                command.Parameters.AddWithValue("@Currency", currency);
                command.Parameters.AddWithValue("@AccountNumber", accountNumber);

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                adapter.Fill(result);
            }
        }
        dbConnection.disconnect();
        return result;
    }
}
