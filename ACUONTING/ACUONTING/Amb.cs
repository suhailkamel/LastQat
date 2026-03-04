using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Linq;

public class Amb
{
    private string connectionString;
    private decimal totalAssets = 0;
    private decimal totalLiabilities = 0;
    private decimal totalirad = 0;
    private decimal totalMas = 0;

    public Amb(string connectionString)
    {
        this.connectionString = connectionString;
    }

    public DataTable SerchAmb(int ms)
    {
        DataTable result = new DataTable();

        result.Columns.Add("رقم الحساب", typeof(long));
        result.Columns.Add("اسم الحساب", typeof(string));
        result.Columns.Add("مدين محلي", typeof(string));
        result.Columns.Add("دائن محلي", typeof(string));
        result.Columns.Add("رتبه الحساب", typeof(int)); // إضافة حقل الرتبة

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // استعلام لاستعادة البيانات
            string query = @"
            SELECT 
              A.AcNu, A.AcName, A.ParAc, A.AcRank, B.Amount
            FROM ACCOUNT A
            LEFT JOIN balanceAm B ON A.AcNu = B.AcNu
            WHERE A.AcNu LIKE '1%' OR A.AcNu LIKE '2%'";
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    Dictionary<long, Account> accounts = new Dictionary<long, Account>();

                    // قراءة البيانات وتخزينها في قاموس الحسابات
                    while (reader.Read())
                    {
                        long acNu = Convert.ToInt64(reader["AcNu"]);
                        string acName = reader["AcName"].ToString();
                        long parentAcNu = reader["ParAc"] != DBNull.Value ? Convert.ToInt64(reader["ParAc"]) : 0;
                        int acRank = reader["AcRank"] != DBNull.Value ? Convert.ToInt32(reader["AcRank"]) : 0;
                        decimal amount = reader["Amount"] != DBNull.Value ? Convert.ToDecimal(reader["Amount"]) : 0;

                        if (!accounts.ContainsKey(acNu))
                        {
                            accounts[acNu] = new Account
                            {
                                AcNu = acNu,
                                AcName = acName,
                                ParentAcNu = parentAcNu,
                                AcRank = acRank,
                                Amount = amount,
                                Children = new List<Account>()
                            };
                        }
                    }

                    // بناء الهيكلية الشجرية للحسابات
                    foreach (var account in accounts.Values)
                    {
                        if (account.ParentAcNu != 0 && accounts.ContainsKey(account.ParentAcNu))
                        {
                            accounts[account.ParentAcNu].Children.Add(account);
                        }
                    }

                    // احتساب إجمالي المبالغ لكل حساب
                    foreach (var account in accounts.Values)
                    {
                        account.TotalAmount = CalculateTotalAmount(account);
                    }

                    // استعادة الحسابات بترتيب الشجري وإضافتها إلى الجدول
                    // استعادة الحسابات بترتيب الشجري وإضافتها إلى الجدول
                    AddAccountsToDataTable(accounts.Values.Where(a => a.AcRank <= ms && !IsChildOf(a, new List<long> { 3, 4 })).OrderBy(a => a.AcRank).ToList(), result, 0, ms, new HashSet<long>());

                }
            }
            dbConnection.disconnect();
        }

        // إضافة صف الإجمالي النهائي
        AddTotalRow(result, "إجمالي الأصول", totalAssets);
        AddTotalRow(result, "إجمالي الخصوم", totalLiabilities);
        return result;
    }

    public DataTable IncSt(int ms)
    {
        DataTable result = new DataTable();

        result.Columns.Add("رقم الحساب", typeof(long));
        result.Columns.Add("اسم الحساب", typeof(string));
        result.Columns.Add("مدين محلي", typeof(string));
        result.Columns.Add("دائن محلي", typeof(string));
        result.Columns.Add("رتبه الحساب", typeof(int)); // إضافة حقل الرتبة

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // استعلام لاستعادة البيانات
            string query = @"
            SELECT 
              A.AcNu, A.AcName, A.ParAc, A.AcRank, B.Amount
            FROM ACCOUNT A
            LEFT JOIN balanceAm B ON A.AcNu = B.AcNu
            WHERE A.AcNu LIKE '3%' OR A.AcNu LIKE '4%'";
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    Dictionary<long, Account> accounts = new Dictionary<long, Account>();

                    // قراءة البيانات وتخزينها في قاموس الحسابات
                    while (reader.Read())
                    {
                        long acNu = Convert.ToInt64(reader["AcNu"]);
                        string acName = reader["AcName"].ToString();
                        long parentAcNu = reader["ParAc"] != DBNull.Value ? Convert.ToInt64(reader["ParAc"]) : 0;
                        int acRank = reader["AcRank"] != DBNull.Value ? Convert.ToInt32(reader["AcRank"]) : 0;
                        decimal amount = reader["Amount"] != DBNull.Value ? Convert.ToDecimal(reader["Amount"]) : 0;

                        if (!accounts.ContainsKey(acNu))
                        {
                            accounts[acNu] = new Account
                            {
                                AcNu = acNu,
                                AcName = acName,
                                ParentAcNu = parentAcNu,
                                AcRank = acRank,
                                Amount = amount,
                                Children = new List<Account>()
                            };
                        }
                    }

                    // بناء الهيكلية الشجرية للحسابات
                    foreach (var account in accounts.Values)
                    {
                        if (account.ParentAcNu != 0 && accounts.ContainsKey(account.ParentAcNu))
                        {
                            accounts[account.ParentAcNu].Children.Add(account);
                        }
                    }

                    // احتساب إجمالي المبالغ لكل حساب
                    foreach (var account in accounts.Values)
                    {
                        account.TotalAmount = CalculateTotalAmount(account);
                    }

                    // استعادة الحسابات بترتيب الشجري وإضافتها إلى الجدول
                    AddAccountsToDataTable2(accounts.Values.Where(a => a.AcRank <= ms && !IsChildOf(a, new List<long> { 1, 2 })).OrderBy(a => a.AcRank).ToList(), result, 0, ms, new HashSet<long>());
                }
            }
            dbConnection.disconnect();
        }

        // إضافة صف الإجمالي النهائي
        AddTotalRow(result, "إجمالي المصروفات", totalMas);
        AddTotalRow(result, "إجمالي الايرادات", totalirad);
        return result;
    }

    private void AddAccountsToDataTable(List<Account> accounts, DataTable result, int level, int ms, HashSet<long> addedAccounts)
    {
        foreach (var account in accounts)
        {
            if (addedAccounts.Contains(account.AcNu))
            {
                continue;
            }

            // تحويل السالب إلى قوسين
            string debit = account.TotalAmount < 0 ? $"({Math.Abs(account.TotalAmount)})" : "0";
            string credit = account.TotalAmount > 0 ? $"{account.TotalAmount}" : "0";

            DataRow row = result.Rows.Add(account.AcNu, new string(' ', level * 4) + account.AcName, debit, credit, account.AcRank); // إضافة الرتبة إلى الصف

            // إضافة لون للحسابات الرئيسية حسب الرتبة
            if (account.AcNu == 1 || account.AcNu == 2 || account.AcNu == 11 || account.AcNu == 12)
            {
                row["اسم الحساب"] = $"{account.AcName} (رئيسي)";
            }

            if (account.AcNu == 1)
            {
                totalAssets = account.TotalAmount;
            }
            else if (account.AcNu == 2)
            {
                totalLiabilities = account.TotalAmount;
            }

            addedAccounts.Add(account.AcNu);

            // إضافة الحسابات الفرعية فقط إذا كانت الرتبة الحالية أقل من الرتبة المحددة
            if (account.AcRank < ms)
            {
                AddAccountsToDataTable(account.Children, result, level + 1, ms, addedAccounts);
            }
        }
    }

    private void AddAccountsToDataTable2(List<Account> accounts, DataTable result, int level, int ms, HashSet<long> addedAccounts)
    {
        foreach (var account in accounts)
        {
            if (addedAccounts.Contains(account.AcNu))
            {
                continue;
            }

            // تحويل السالب إلى قوسين
            string debit = account.TotalAmount < 0 ? $"({Math.Abs(account.TotalAmount)})" : "0";
            string credit = account.TotalAmount > 0 ? $"{account.TotalAmount}" : "0";

            DataRow row = result.Rows.Add(account.AcNu, new string(' ', level * 4) + account.AcName, debit, credit, account.AcRank); // إضافة الرتبة إلى الصف

            // إضافة لون للحسابات الرئيسية حسب الرتبة
            if (account.AcNu == 3 || account.AcNu == 4)
            {
                row["اسم الحساب"] = $"{account.AcName} (رئيسي)";
            }

            if (account.AcNu == 3)
            {
                totalMas = account.TotalAmount;
            }
            else if (account.AcNu == 4)
            {
                totalirad = account.TotalAmount;
            }

            addedAccounts.Add(account.AcNu);

            // إضافة الحسابات الفرعية فقط إذا كانت الرتبة الحالية أقل من الرتبة المحددة
            if (account.AcRank < ms)
            {
                AddAccountsToDataTable2(account.Children, result, level + 1, ms, addedAccounts);
            }
        }
    }

    private void AddTotalRow(DataTable result, string label, decimal total)
    {
        string debit = total < 0 ? $"({Math.Abs(total)})" : "0";
        string credit = total > 0 ? $"{total}" : "0";
        result.Rows.Add(null, label, debit, credit, null);
    }

    public void DisplayEquality(Label label1)
    {
        decimal difference = totalAssets - totalLiabilities;
        string diffText = difference != 0 ? $"فارق: {Math.Abs(difference)}" : "";
        label1.Text = $"مساواة الحسابات: إجمالي الأصول = {totalAssets}, إجمالي الخصوم = {totalLiabilities}. {diffText}";
    }
    public void DisplayEquality2(Label label1)
    {
        decimal difference = totalMas - totalirad;
        string diffText = difference != 0 ? $"فارق: {Math.Abs(difference)}" : "";
        label1.Text = $"مساواة الحسابات: إجمالي المصروفات = {totalMas}, إجمالي الايرادات = {totalirad}. {diffText}";
    }
    private decimal CalculateTotalAmount(Account account)
    {
        decimal totalAmount = account.Amount;
        foreach (var child in account.Children)
        {
            totalAmount += CalculateTotalAmount(child);
        }
        return totalAmount;
    }

    private bool IsChildOf(Account account, List<long> parentAccountNumbers)
    {
        if (parentAccountNumbers.Contains(account.ParentAcNu))
        {
            return true;
        }

        foreach (var child in account.Children)
        {
            if (IsChildOf(child, parentAccountNumbers))
            {
                return true;
            }
        }

        return false;
    }
}

public class Account
{
    public long AcNu { get; set; }
    public string AcName { get; set; }
    public long ParentAcNu { get; set; }
    public int AcRank { get; set; }
    public decimal Amount { get; set; }
    public decimal TotalAmount { get; set; }
    public List<Account> Children { get; set; }
}
