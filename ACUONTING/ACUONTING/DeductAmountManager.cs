using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

using System.Data.SqlClient;
using System.Drawing.Printing;
using System.IO;

namespace ACUONTING
{
    public class DeductAmountManager
    {
        private readonly CON_1 _dbConnection;

        public DeductAmountManager(CON_1 dbConnection)
        {
            _dbConnection = dbConnection;
        }

        public void DeductAmount(string accountName, decimal amount)
        {
            using (SqlConnection connection = _dbConnection.connect())
            {
                // استرداد رقم الحساب من اسم الحساب
                string getAccountNumberQuery = "SELECT AcNu FROM ACCOUNT WHERE AcName = @AcName";
                long accountNumber;
                using (SqlCommand getAccountNumberCommand = new SqlCommand(getAccountNumberQuery, connection))
                {
                    getAccountNumberCommand.Parameters.AddWithValue("@AcName", accountName);
                    var result = getAccountNumberCommand.ExecuteScalar();
                    if (result == null)
                    {
                        throw new Exception("Account name not found.");
                    }
                    accountNumber = Convert.ToInt64(result);
                }

                // تحقق من وجود الحساب في جدول balanceAm
                string checkAccountQuery = "SELECT COUNT(*) FROM balanceAm WHERE AcNu = @AcNu";
                using (SqlCommand checkAccountCommand = new SqlCommand(checkAccountQuery, connection))
                {
                    checkAccountCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                    int count = (int)checkAccountCommand.ExecuteScalar();
                    if (count == 0)
                    {
                        // إذا لم يتم العثور على الحساب، قم بإدخال حساب جديد بالمبلغ السالب
                        string insertAccountQuery = "INSERT INTO balanceAm (AcNu, Amount) VALUES (@AcNu, @Amount)";
                        using (SqlCommand insertAccountCommand = new SqlCommand(insertAccountQuery, connection))
                        {
                            insertAccountCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                            insertAccountCommand.Parameters.AddWithValue("@Amount", -amount);
                            insertAccountCommand.ExecuteNonQuery();
                        }
                    }
                    else
                    {
                        // إذا كان الحساب موجودًا، قم بالتحديث
                        string updateAmountQuery = "UPDATE balanceAm SET Amount = Amount - @Amount WHERE AcNu = @AcNu";
                        using (SqlCommand updateAmountCommand = new SqlCommand(updateAmountQuery, connection))
                        {
                            updateAmountCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                            updateAmountCommand.Parameters.AddWithValue("@Amount", amount);
                            updateAmountCommand.ExecuteNonQuery();
                        }
                    }
                }

                _dbConnection.disconnect();
            }
        }
    }
}
