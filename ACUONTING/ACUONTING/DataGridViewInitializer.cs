using System.Windows.Forms;

public class DataGridViewInitializer
{
    private DataGridView dataGridView;

    public DataGridViewInitializer(DataGridView dgv)
    {
        dataGridView = dgv;
    }

    public void Initialize()
    {
        dataGridView.Columns.Clear();

        // عمود رقم الصنف (الكود)
        var barcodeColumn = dataGridView.Columns.Add("ParcNum", "ParcNum");
        dataGridView.Columns[barcodeColumn].ReadOnly = false; // السماح بالتعديل

        // عمود رقم الصنف (IDClass) - يتم إضافته بعد العمود الأول
        var idClassColumn = dataGridView.Columns.Add("رقم الصنف", "رقم الصنف");
        dataGridView.Columns[idClassColumn].ReadOnly = false; // السماح بالتعديل
        dataGridView.Columns[idClassColumn].DisplayIndex = 1; // تأكيد العرض بعد العمود الأول

        // عمود اسم الصنف
        var itemNameColumn = dataGridView.Columns.Add("اسم الصنف", "اسم الصنف");
        dataGridView.Columns[itemNameColumn].ReadOnly = true; // منع التعديل

        // عمود تاريخ الانتهاء
        var dateentha = dataGridView.Columns.Add("تاريخ الانتهاء", "تاريخ الانتهاء");
        dataGridView.Columns[dateentha].ReadOnly = false; // السماح بالتعديل

        // عمود الوحدة
        var unitColumn = dataGridView.Columns.Add("الوحدة", "الوحدة");
        dataGridView.Columns[unitColumn].ReadOnly = true; // منع التعديل

        // عمود سعر الوحدة
        var unitPriceColumn = dataGridView.Columns.Add("سعر الوحدة", "سعر الوحدة");
        dataGridView.Columns[unitPriceColumn].ReadOnly = false; // السماح بالتعديل
        dataGridView.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة


        // عمود سعر البيع
        var saralb = dataGridView.Columns.Add("سعر البيع", "سعر البيع");
        dataGridView.Columns[saralb].ReadOnly = false; // السماح بالتعديل
        dataGridView.Columns[saralb].DefaultCellStyle.Format = "N2";

        // عمود الكمية
        var quantityColumn = dataGridView.Columns.Add("الكمية", "الكمية");
        dataGridView.Columns[quantityColumn].ReadOnly = false; // السماح بالتعديل
        dataGridView.Columns[quantityColumn].DefaultCellStyle.Format = "N2";

        // عمود إجمالي السعر بدون خصم
        var totalWithoutDiscountColumn = dataGridView.Columns.Add("إجمالي السعر", "إجمالي السعر");
        dataGridView.Columns[totalWithoutDiscountColumn].ReadOnly = true; // منع التعديل
        dataGridView.Columns[totalWithoutDiscountColumn].DefaultCellStyle.Format = "N2";

        // عمود نسبة الخصم
        var discountRatioColumn = dataGridView.Columns.Add("نسبة الخصم", "نسبة الخصم");
        dataGridView.Columns[discountRatioColumn].ReadOnly = false; // السماح بالتعديل
        dataGridView.Columns[discountRatioColumn].DefaultCellStyle.Format = "N2";
        dataGridView.Columns[discountRatioColumn].Visible = false;
        // عمود مبلغ الخصم
        var discountAmountColumn = dataGridView.Columns.Add("مبلغ الخصم", "مبلغ الخصم");
        dataGridView.Columns[discountAmountColumn].ReadOnly = true; // منع التعديل
        dataGridView.Columns[discountAmountColumn].DefaultCellStyle.Format = "N2";

        // عمود الإجمالي النهائي
        var finalTotalColumn = dataGridView.Columns.Add("اجمالي المبلغ", "اجمالي المبلغ");
        dataGridView.Columns[finalTotalColumn].ReadOnly = true; // منع التعديل
        dataGridView.Columns[finalTotalColumn].DefaultCellStyle.Format = "N2";
    }
}
