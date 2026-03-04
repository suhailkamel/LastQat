using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;

public class GaidSearch
{
    private string connectionString;

    public GaidSearch(string connectionString)
    {
        this.connectionString = connectionString;
    }

    public DataTable SearchGaid(DateTime startDate, DateTime endDate, string currency, long accountNumber)
    {
        DataTable result = new DataTable();

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            string query = @"
                SELECT 
                    G.GidID, G.dateadd, G.note, G.useradd, 
                    GD.AcNu, G.GaidType, G.Amount, GD.Gtype,
                    G.AmID
                FROM 
                    GAID G
                    INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID
                WHERE 
                    G.dateadd BETWEEN @StartDate AND DATEADD(day, 1, @EndDate)
                    AND G.AmID = @Currency
                    AND GD.AcNu = @AccountNumber";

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
