using ACUONTING;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Windows.Forms;

public class CombinedSearch
{
    private string connectionString;
    
    
    public CombinedSearch(string connectionString)
    {
        this.connectionString = connectionString;
    }
    public DataTable SearchAllDocumentsWithoutPreviousBalance(DateTime startDate, DateTime endDate, string currency, long accountNumber)
    {
        DataTable result = new DataTable();
        result.Columns.Add("مدين", typeof(decimal));
        result.Columns.Add("دائن", typeof(decimal));
        result.Columns.Add("الرصيد", typeof(string));
        result.Columns.Add("لكم/عليكم", typeof(string));
        result.Columns.Add("العملة", typeof(string));
        result.Columns.Add("رقم القيد", typeof(string));
        result.Columns.Add("نوع القيد", typeof(string));
        result.Columns.Add("البيان", typeof(string));
        result.Columns.Add("التاريخ", typeof(DateTime));
        result.Columns.Add("مستخدم النظام", typeof(string));

        List<DataRow> rows = new List<DataRow>();

        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            try
            {
                string unifiedQuery = @"
                -- فواتير
                SELECT 
                    BD.Amount,
                    BD.TRTYPE,
                    B.AmID,
                    CAST(B.BID AS NVARCHAR(50)) AS RefID,
                    B.BiType AS RefType,
                    B.note,
                    B.DateAdd,
                    B.IDuserAdd
                FROM BILL B
                INNER JOIN BILLDETAILS BD ON B.BID = BD.BID
                WHERE B.DateAdd BETWEEN @StartDate AND  @EndDate
                AND B.AmID = @Currency
                AND BD.AcNu = @AccountNumber

                UNION ALL

                -- قيود
                SELECT 
                    GD.Amount,
                    GD.Gtype AS TRTYPE,
                    GD.AmID,
                    CAST(G.GidID AS NVARCHAR(50)) AS RefID,
                    G.GaidType AS RefType,
                    GD.note,
                    G.dateadd AS DateAdd,
                    G.useradd AS IDuserAdd
                FROM GAID G
                INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID
                WHERE G.dateadd BETWEEN @StartDate AND @EndDate
                AND GD.AmID = @Currency
                AND GD.AcNu = @AccountNumber

                UNION ALL

                -- سندات
                SELECT 
                    S.Amount,
                    SD.TRTYPE,
                    S.AmID,
                    CAST(S.IDsan AS NVARCHAR(50)) AS RefID,
                    S.SanType AS RefType,
                    S.note,
                    S.dateadd AS DateAdd,
                    S.usaerAdd AS IDuserAdd
                FROM SANADAT S
                INNER JOIN SANDDITEL SD ON S.IDsan = SD.IDsan
                WHERE S.dateadd BETWEEN @StartDate AND @EndDate
                AND S.AmID = @Currency
                AND SD.AcNu = @AccountNumber
            ";

                using (SqlCommand command = new SqlCommand(unifiedQuery, connection))
                {
                    command.Parameters.AddWithValue("@StartDate", startDate);
                    command.Parameters.AddWithValue("@EndDate", endDate);
                    command.Parameters.AddWithValue("@Currency", currency);
                    command.Parameters.AddWithValue("@AccountNumber", accountNumber);

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            DataRow row = result.NewRow();

                            decimal amount = Convert.ToDecimal(reader["Amount"]);
                            int trType = Convert.ToInt32(reader["TRTYPE"]);

                            row["مدين"] = trType == 1 ? amount : 0;
                            row["دائن"] = trType == 2 ? amount : 0;
                            row["العملة"] = reader["AmID"].ToString();
                            row["رقم القيد"] = reader["RefID"].ToString();
                            row["نوع القيد"] = reader["RefType"].ToString();
                            row["البيان"] = reader["note"].ToString();
                            row["التاريخ"] = Convert.ToDateTime(reader["DateAdd"]);
                            row["مستخدم النظام"] = reader["IDuserAdd"].ToString();

                            rows.Add(row);
                        }
                    }
                }

                // ترتيب حسب التاريخ
                var sortedRows = rows.OrderBy(r => (DateTime)r["التاريخ"]).ToList();

                decimal balance = 0;
                foreach (var row in sortedRows)
                {
                    decimal debit = Convert.ToDecimal(row["مدين"]);
                    decimal credit = Convert.ToDecimal(row["دائن"]);

                    balance += debit - credit;

                    string balanceStatus = balance >= 0 ? "عليكم" : "لكم";
                    string balanceDisplay = balance.ToString("N2"); // بدون أقواس

                    row["الرصيد"] = balanceDisplay;
                    row["لكم/عليكم"] = balanceStatus;

                    result.Rows.Add(row);
                }
            }
            catch (Exception ex)
            {
                throw new Exception("حدث خطأ أثناء جلب البيانات: " + ex.Message, ex);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }

        return result;
    }

    public DataTable SearchAllDocuments(DateTime startDate, DateTime endDate, string currency, long accountNumber)
    {
        DataTable result = new DataTable();
        result.Columns.Add("مدين", typeof(decimal));
        result.Columns.Add("دائن", typeof(decimal));
        result.Columns.Add("الرصيد", typeof(decimal));
        result.Columns.Add("لكم/عليكم", typeof(string));
        result.Columns.Add("العملة", typeof(string));
        result.Columns.Add("رقم القيد", typeof(string));
        result.Columns.Add("نوع القيد", typeof(string));
        result.Columns.Add("البيان", typeof(string));
        result.Columns.Add("التاريخ", typeof(DateTime));
        result.Columns.Add("مستخدم النظام", typeof(string));

        decimal balance = 0;
        decimal totalDebit = 0;
        decimal totalCredit = 0;

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // حساب الرصيد السابق من جدول الفواتير
            string previousBalanceQueryBills = @"
                SELECT 
                    SUM(CASE WHEN BD.TRTYPE = 1 THEN BD.Amount ELSE 0 END) AS TotalDebit,
                    SUM(CASE WHEN BD.TRTYPE = 2 THEN BD.Amount ELSE 0 END) AS TotalCredit
                FROM BILLDETAILS BD
                INNER JOIN BILL B ON BD.BID = B.BID
                WHERE B.DateAdd < @StartDate
                AND BD.AcNu = @AccountNumber
                AND B.AmID = @Currency";

            using (SqlCommand previousCommandBills = new SqlCommand(previousBalanceQueryBills, connection))
            {
                previousCommandBills.Parameters.AddWithValue("@StartDate", startDate);
                previousCommandBills.Parameters.AddWithValue("@AccountNumber", accountNumber);
                previousCommandBills.Parameters.AddWithValue("@Currency", currency);

                using (SqlDataReader reader = previousCommandBills.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        totalDebit += reader.IsDBNull(0) ? 0 : reader.GetDecimal(0);
                        totalCredit += reader.IsDBNull(1) ? 0 : reader.GetDecimal(1);
                        balance = totalDebit - totalCredit;
                    }
                }
            }

            // حساب الرصيد السابق من جدول القيود
            string previousBalanceQueryGaid = @"
                SELECT 
                    SUM(CASE WHEN GD.Gtype = 1 THEN GD.Amount ELSE 0 END) AS TotalDebit,
                    SUM(CASE WHEN GD.Gtype = 2 THEN GD.Amount ELSE 0 END) AS TotalCredit
                FROM GAIDDITELS GD
                INNER JOIN GAID G ON GD.GidID = G.GidID
                WHERE G.dateadd < @StartDate
                AND GD.AcNu = @AccountNumber
                AND GD.AmID = @Currency";

            using (SqlCommand previousCommandGaid = new SqlCommand(previousBalanceQueryGaid, connection))
            {
                previousCommandGaid.Parameters.AddWithValue("@StartDate", startDate);
                previousCommandGaid.Parameters.AddWithValue("@AccountNumber", accountNumber);
                previousCommandGaid.Parameters.AddWithValue("@Currency", currency);

                using (SqlDataReader reader = previousCommandGaid.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        totalDebit += reader.IsDBNull(0) ? 0 : reader.GetDecimal(0);
                        totalCredit += reader.IsDBNull(1) ? 0 : reader.GetDecimal(1);
                        balance = totalDebit - totalCredit;
                    }
                }
            }

            // حساب الرصيد السابق من جدول السندات
            string previousBalanceQuerySanad = @"
                SELECT 
                    SUM(CASE WHEN SD.TRTYPE = 1 THEN S.Amount ELSE 0 END) AS TotalDebit,
                    SUM(CASE WHEN SD.TRTYPE = 2 THEN S.Amount ELSE 0 END) AS TotalCredit
                FROM SANDDITEL SD
                INNER JOIN SANADAT S ON SD.IDsan = S.IDsan
                WHERE S.dateadd < @StartDate
                AND SD.AcNu = @AccountNumber
                AND S.AmID = @Currency";

            using (SqlCommand previousCommandSanad = new SqlCommand(previousBalanceQuerySanad, connection))
            {
                previousCommandSanad.Parameters.AddWithValue("@StartDate", startDate);
                previousCommandSanad.Parameters.AddWithValue("@AccountNumber", accountNumber);
                previousCommandSanad.Parameters.AddWithValue("@Currency", currency);

                using (SqlDataReader reader = previousCommandSanad.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        totalDebit += reader.IsDBNull(0) ? 0 : reader.GetDecimal(0);
                        totalCredit += reader.IsDBNull(1) ? 0 : reader.GetDecimal(1);
                        balance = totalDebit - totalCredit;
                    }
                }
            }

            // إضافة صف الرصيد السابق
            string previousBalanceStatus = balance >= 0 ? "عليكم" : "لكم";
            result.Rows.Add(0, 0, balance, previousBalanceStatus, currency, "-", "رصيد سابق", "رصيد سابق", startDate.AddDays(-1), "-");

            // تنفيذ باقي الاستعلامات واسترجاع البيانات بين الفترتين المحددتين
            // البحث في جدول الفواتير
            string invoiceQuery = @"
                SELECT 
                    B.BID, B.DateAdd, B.note, B.IDuserAdd, 
                    BD.AcNu, BD.Amount, BD.TRTYPE,
                    B.AmID, B.BiType
                FROM BILL B
                INNER JOIN BILLDETAILS BD ON B.BID = BD.BID
                WHERE B.DateAdd BETWEEN @StartDate AND @EndDate
                AND B.AmID = @Currency
                AND BD.AcNu = @AccountNumber";

            using (SqlCommand invoiceCommand = new SqlCommand(invoiceQuery, connection))
            {
                invoiceCommand.Parameters.AddWithValue("@StartDate", startDate);
                invoiceCommand.Parameters.AddWithValue("@EndDate", endDate);
                invoiceCommand.Parameters.AddWithValue("@Currency", currency);
                invoiceCommand.Parameters.AddWithValue("@AccountNumber", accountNumber);

                using (SqlDataReader reader = invoiceCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal debit = 0;
                        decimal credit = 0;
                        if (reader["TRTYPE"].ToString() == "1") // مدين
                        {
                            debit = Convert.ToDecimal(reader["Amount"]);
                            totalDebit += debit;
                            balance += debit;
                        }
                        else if (reader["TRTYPE"].ToString() == "2") // دائن
                        {
                            credit = Convert.ToDecimal(reader["Amount"]);
                            totalCredit += credit;
                            balance -= credit;
                        }

                        string balanceStatus = balance >= 0 ? "عليكم" : "لكم";

                        result.Rows.Add(
                            debit,
                            credit,
                            balance,
                            balanceStatus,
                            reader["AmID"],
                            reader["BID"],
                            reader["BiType"],
                            reader["note"],
                            Convert.ToDateTime(reader["DateAdd"]),
                            reader["IDuserAdd"]
                        );
                    }
                }
            }


            // البحث في جدول القيود
            string gaidQuery = @"
                SELECT 
                    G.GidID, G.dateadd, GD.note, G.useradd, 
                    GD.AcNu, G.GaidType, GD.Amount, GD.Gtype,
                    GD.AmID
                FROM GAID G
                INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID
                WHERE G.dateadd BETWEEN @StartDate AND  @EndDate
                AND GD.AmID = @Currency
                AND GD.AcNu = @AccountNumber";

            using (SqlCommand gaidCommand = new SqlCommand(gaidQuery, connection))
            {
                gaidCommand.Parameters.AddWithValue("@StartDate", startDate);
                gaidCommand.Parameters.AddWithValue("@EndDate", endDate);
                gaidCommand.Parameters.AddWithValue("@Currency", currency);
                gaidCommand.Parameters.AddWithValue("@AccountNumber", accountNumber);

                using (SqlDataReader reader = gaidCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal debit = 0;
                        decimal credit = 0;
                        if (reader["Gtype"].ToString() == "1") // مدين
                        {
                            debit = Convert.ToDecimal(reader["Amount"]);
                            totalDebit += debit;
                            balance += debit;
                        }
                        else if (reader["Gtype"].ToString() == "2") // دائن
                        {
                            credit = Convert.ToDecimal(reader["Amount"]);
                            totalCredit += credit;
                            balance -= credit;
                        }

                        string balanceStatus = balance >= 0 ? "عليكم" : "لكم";

                        result.Rows.Add(
                            debit,
                            credit,
                            balance,
                            balanceStatus,
                            reader["AmID"],
                            reader["GidID"],
                            reader["GaidType"],
                            reader["note"],
                            Convert.ToDateTime(reader["dateadd"]),
                            reader["useradd"]
                        );
                    }
                }
            }

            // البحث في جدول السندات
            string sanadQuery = @"
                SELECT 
                    S.IDsan, S.dateadd, S.note, S.usaerAdd, 
                    SD.AcNu, S.SanType, S.Amount, SD.TRTYPE,
                    S.AmID
                FROM SANADAT S
                INNER JOIN SANDDITEL SD ON S.IDsan = SD.IDsan
                WHERE S.dateadd BETWEEN @StartDate AND @EndDate
                AND S.AmID = @Currency
                AND SD.AcNu = @AccountNumber";

            using (SqlCommand sanadCommand = new SqlCommand(sanadQuery, connection))
            {
                sanadCommand.Parameters.AddWithValue("@StartDate", startDate);
                sanadCommand.Parameters.AddWithValue("@EndDate", endDate);
                sanadCommand.Parameters.AddWithValue("@Currency", currency);
                sanadCommand.Parameters.AddWithValue("@AccountNumber", accountNumber);

                using (SqlDataReader reader = sanadCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal debit = 0;
                        decimal credit = 0;
                        if (reader["TRTYPE"].ToString() == "1") // مدين
                        {
                            debit = Convert.ToDecimal(reader["Amount"]);
                            totalDebit += debit;
                            balance += debit;
                        }
                        else if (reader["TRTYPE"].ToString() == "2") // دائن
                        {
                            credit = Convert.ToDecimal(reader["Amount"]);
                            totalCredit += credit;
                            balance -= credit;
                        }

                        string balanceStatus = balance >= 0 ? "عليكم" : "لكم";

                        result.Rows.Add(
                                debit,
                            credit,
                            balance,
                            balanceStatus,
                            reader["AmID"],
                            reader["IDsan"],
                            reader["SanType"],
                            reader["note"],
                            Convert.ToDateTime(reader["dateadd"]),
                            reader["usaerAdd"]
                        );
                    }
                }
            }
        }
        // ترتيب النتائج حسب التاريخ
        DataView view = result.DefaultView;
        view.Sort = "التاريخ ASC";
        result = view.ToTable();

        dbConnection.disconnect();
        return result;
    }

    public DataTable GetTotalBalancesByCurrency(long accountNumber)
    {
        DataTable result = new DataTable();
        result.Columns.Add("العملة", typeof(string));
        result.Columns.Add("مدين", typeof(decimal));
        result.Columns.Add("دائن", typeof(decimal));
        result.Columns.Add("الرصيد", typeof(decimal));
        result.Columns.Add("لكم/عليكم", typeof(string));

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // استعلام SQL لاستعادة الأرصدة لكل عملة بدون تواريخ
            string query = @"
            SELECT 
                C.Name AS العملة,
                SUM(CASE WHEN T.TRTYPE = 1 THEN T.Amount ELSE 0 END) AS مدين,
                SUM(CASE WHEN T.TRTYPE = 2 THEN T.Amount ELSE 0 END) AS دائن
            FROM (
                SELECT 
                    BD.TRTYPE, BD.Amount, B.AmID
                FROM BILLDETAILS BD
                INNER JOIN BILL B ON BD.BID = B.BID
                WHERE BD.AcNu = @AccountNumber

                UNION ALL

                SELECT 
                    GD.Gtype AS TRTYPE, GD.Amount, GD.AmID
                FROM GAIDDITELS GD
                INNER JOIN GAID G ON GD.GidID = G.GidID
                WHERE GD.AcNu = @AccountNumber

                UNION ALL

                SELECT 
                    SD.TRTYPE, S.Amount, S.AmID
                FROM SANDDITEL SD
                INNER JOIN SANADAT S ON SD.IDsan = S.IDsan
                WHERE SD.AcNu = @AccountNumber
            ) T
            INNER JOIN AMLA C ON T.AmID = C.AmID
            GROUP BY C.Name";

            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.Parameters.AddWithValue("@AccountNumber", accountNumber);

                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal totalDebit = reader.IsDBNull(1) ? 0 : reader.GetDecimal(1);
                        decimal totalCredit = reader.IsDBNull(2) ? 0 : reader.GetDecimal(2);
                        decimal balance = totalDebit - totalCredit;
                        string balanceStatus = balance >= 0 ? "عليكم" : "لكم";

                        result.Rows.Add(
                            reader["العملة"],
                            totalDebit,
                            totalCredit,
                            balance,
                            balanceStatus
                        );
                    }
                }
            }
        }

        dbConnection.disconnect();
        return result;
    }

    public DataTable GetAllAccountBalancesByCurrency()
    {
        DataTable result = new DataTable();
        result.Columns.Add("رقم الحساب", typeof(long));
        result.Columns.Add("اسم الحساب", typeof(string));
        result.Columns.Add("العملة", typeof(string));
        result.Columns.Add("مدين", typeof(decimal));
        result.Columns.Add("دائن", typeof(decimal));
        result.Columns.Add("الرصيد", typeof(decimal));
        result.Columns.Add("لكم/عليكم", typeof(string));

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // استعلام SQL لاستعادة الأرصدة لكل حساب ولكل عملة
            string query = @"
        SELECT 
            A.AcNu AS [رقم الحساب],
            A.AcName AS [اسم الحساب],
            C.Name AS [العملة],
            SUM(CASE WHEN T.TRTYPE = 1 THEN T.Amount ELSE 0 END) AS [مدين],
            SUM(CASE WHEN T.TRTYPE = 2 THEN T.Amount ELSE 0 END) AS [دائن]
        FROM (
            SELECT 
                BD.TRTYPE, BD.Amount, B.AmID, BD.AcNu
            FROM BILLDETAILS BD
            INNER JOIN BILL B ON BD.BID = B.BID

            UNION ALL

            SELECT 
                GD.Gtype AS TRTYPE, GD.Amount, GD.AmID, GD.AcNu
            FROM GAIDDITELS GD
            INNER JOIN GAID G ON GD.GidID = G.GidID

            UNION ALL

            SELECT 
                SD.TRTYPE, S.Amount, S.AmID, SD.AcNu
            FROM SANDDITEL SD
            INNER JOIN SANADAT S ON SD.IDsan = S.IDsan
        ) T
        INNER JOIN ACCOUNT A ON T.AcNu = A.AcNu
        INNER JOIN AMLA C ON T.AmID = C.AmID
        GROUP BY A.AcNu, A.AcName, C.Name";

            using (SqlCommand command = new SqlCommand(query, connection))
            {
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        long accountNumber = (long)reader["رقم الحساب"];
                        string accountName = reader["اسم الحساب"].ToString();
                        string currencyName = reader["العملة"].ToString();
                        decimal totalDebit = reader.IsDBNull(3) ? 0 : reader.GetDecimal(3);
                        decimal totalCredit = reader.IsDBNull(4) ? 0 : reader.GetDecimal(4);
                        decimal balance = totalDebit - totalCredit;
                        string balanceStatus = balance >= 0 ? "عليكم" : "لكم";

                        result.Rows.Add(
                            accountNumber,
                            accountName,
                            currencyName,
                            totalDebit,
                            totalCredit,
                            balance,
                            balanceStatus
                        );
                    }
                }
            }
        }

        dbConnection.disconnect();
        return result;
    }

    public DataTable GetAccountBalancesByDateRange(DateTime startDate, DateTime endDate)
    {
        DataTable result = new DataTable();
        result.Columns.Add("رقم الحساب", typeof(long));
        result.Columns.Add("اسم الحساب", typeof(string));
        result.Columns.Add("العملة", typeof(string));
        result.Columns.Add("مدين", typeof(decimal));
        result.Columns.Add("دائن", typeof(decimal));
        result.Columns.Add("الرصيد", typeof(decimal));
        result.Columns.Add("لكم/عليكم", typeof(string));

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // استعلام SQL لاستعادة الأرصدة حسب التواريخ
            string query = @"
        SELECT 
            A.AcNu AS [رقم الحساب],
            A.AcName AS [اسم الحساب],
            C.Name AS [العملة],
            SUM(CASE WHEN T.TRTYPE = 1 THEN T.Amount ELSE 0 END) AS [مدين],
            SUM(CASE WHEN T.TRTYPE = 2 THEN T.Amount ELSE 0 END) AS [دائن]
        FROM (
            SELECT 
                BD.TRTYPE, BD.Amount, B.AmID, BD.AcNu, B.DateAdd
            FROM BILLDETAILS BD
            INNER JOIN BILL B ON BD.BID = B.BID
            WHERE B.DateAdd BETWEEN @StartDate AND @EndDate

            UNION ALL

            SELECT 
                GD.Gtype AS TRTYPE, GD.Amount, GD.AmID, GD.AcNu, G.dateadd
            FROM GAIDDITELS GD
            INNER JOIN GAID G ON GD.GidID = G.GidID
            WHERE G.dateadd BETWEEN @StartDate AND @EndDate

            UNION ALL

            SELECT 
                SD.TRTYPE, S.Amount, S.AmID, SD.AcNu, S.dateadd
            FROM SANDDITEL SD
            INNER JOIN SANADAT S ON SD.IDsan = S.IDsan
            WHERE S.dateadd BETWEEN @StartDate AND @EndDate
        ) T
        INNER JOIN ACCOUNT A ON T.AcNu = A.AcNu
        INNER JOIN AMLA C ON T.AmID = C.AmID
        GROUP BY A.AcNu, A.AcName, C.Name";

            using (SqlCommand command = new SqlCommand(query, connection))
            {
                // إضافة معاملات التواريخ إلى الاستعلام
                command.Parameters.AddWithValue("@StartDate", startDate);
                command.Parameters.AddWithValue("@EndDate", endDate);

                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        long accountNumber = (long)reader["رقم الحساب"];
                        string accountName = reader["اسم الحساب"].ToString();
                        string currencyName = reader["العملة"].ToString();
                        decimal totalDebit = reader.IsDBNull(3) ? 0 : reader.GetDecimal(3);
                        decimal totalCredit = reader.IsDBNull(4) ? 0 : reader.GetDecimal(4);
                        decimal balance = totalDebit - totalCredit;
                        string balanceStatus = balance >= 0 ? "عليكم" : "لكم";

                        result.Rows.Add(
                            accountNumber,
                            accountName,
                            currencyName,
                            totalDebit,
                            totalCredit,
                            balance,
                            balanceStatus
                        );
                    }
                }
            }
        }

        dbConnection.disconnect();
        return result;
    }


public DataTable balanceofmainaccont(DateTime startDate, DateTime endDate, string accountNumberPrefix)
{
    DataTable result = new DataTable();
    result.Columns.Add("رقم الحساب", typeof(long));
    result.Columns.Add("اسم الحساب", typeof(string));
    result.Columns.Add("العملة", typeof(string));
    result.Columns.Add("مدين", typeof(decimal));
    result.Columns.Add("دائن", typeof(decimal));
    result.Columns.Add("الرصيد", typeof(decimal));
    result.Columns.Add("لكم/عليكم", typeof(string));

    CON_1 dbConnection = new CON_1();
    using (SqlConnection connection = dbConnection.connect())
    {
        string query = @"
            SELECT 
                A.AcNu AS [رقم الحساب],
                A.AcName AS [اسم الحساب],
                C.Name AS [العملة],
                SUM(CASE WHEN T.TRTYPE = 1 THEN T.Amount ELSE 0 END) AS [مدين],
                SUM(CASE WHEN T.TRTYPE = 2 THEN T.Amount ELSE 0 END) AS [دائن]
            FROM (
                SELECT BD.TRTYPE, BD.Amount, B.AmID, BD.AcNu, B.DateAdd
                FROM BILLDETAILS BD
                INNER JOIN BILL B ON BD.BID = B.BID
                WHERE B.DateAdd BETWEEN @StartDate AND @EndDate

                UNION ALL

                SELECT GD.Gtype AS TRTYPE, GD.Amount, GD.AmID, GD.AcNu, G.dateadd
                FROM GAIDDITELS GD
                INNER JOIN GAID G ON GD.GidID = G.GidID
                WHERE G.dateadd BETWEEN @StartDate AND @EndDate

                UNION ALL

                SELECT SD.TRTYPE, S.Amount, S.AmID, SD.AcNu, S.dateadd
                FROM SANDDITEL SD
                INNER JOIN SANADAT S ON SD.IDsan = S.IDsan
                WHERE S.dateadd BETWEEN @StartDate AND @EndDate
            ) T
            INNER JOIN ACCOUNT A ON T.AcNu = A.AcNu
            INNER JOIN AMLA C ON T.AmID = C.AmID
            WHERE A.AcNu LIKE @AccountPrefix + '%'
            GROUP BY A.AcNu, A.AcName, C.Name";

        using (SqlCommand command = new SqlCommand(query, connection))
        {
            command.Parameters.AddWithValue("@StartDate", startDate);
            command.Parameters.AddWithValue("@EndDate", endDate);
            command.Parameters.AddWithValue("@AccountPrefix", accountNumberPrefix);

            using (SqlDataReader reader = command.ExecuteReader())
            {
                while (reader.Read())
                {
                    long accountNumber = (long)reader["رقم الحساب"];
                    string accountName = reader["اسم الحساب"].ToString();
                    string currencyName = reader["العملة"].ToString();
                    decimal totalDebit = reader.IsDBNull(3) ? 0 : reader.GetDecimal(3);
                    decimal totalCredit = reader.IsDBNull(4) ? 0 : reader.GetDecimal(4);
                    decimal balance = totalDebit - totalCredit;
                    string balanceStatus = balance >= 0 ? "عليكم" : "لكم";

                    result.Rows.Add(
                        accountNumber,
                        accountName,
                        currencyName,
                        totalDebit,
                        totalCredit,
                        balance,
                        balanceStatus
                    );
                }
            }
        }
    }

    dbConnection.disconnect();
    return result;
}
}