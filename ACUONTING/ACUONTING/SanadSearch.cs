using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;

public class SanadSearch
{
    private string connectionString;

    public SanadSearch(string connectionString)
    {
        this.connectionString = connectionString;
    }

    public DataTable SearchSanad(DateTime startDate, DateTime endDate, string currency, long accountNumber)
    {
        DataTable result = new DataTable();

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            string query = @"
                SELECT 
                    S.IDsan, S.dateadd, S.note, S.usaerAdd, 
                    SD.AcNu, S.SanType, S.Amount, SD.TRTYPE,
                    S.AmID
                FROM 
                    SANADAT S
                    INNER JOIN SANDDITEL SD ON S.IDsan = SD.IDsan
                WHERE 
                    S.dateadd BETWEEN @StartDate AND DATEADD(day, 1, @EndDate)
                    AND S.AmID = @Currency
                    AND SD.AcNu = @AccountNumber";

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
