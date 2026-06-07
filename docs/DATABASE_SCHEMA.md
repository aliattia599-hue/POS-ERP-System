# مخطط قاعدة البيانات

## جداول النظام الأساسية

### 1. جدول Products (الأصناف)
يحتوي على معلومات جميع الأصناف المباعة

```sql
Column Name         | Data Type    | Description
------------------- | ------------ | -----------
ProductID           | Integer      | معرف فريد للصنف
Barcode             | String(50)   | رمز الباركود
ProductName         | String(100)  | اسم الصنف
Category            | String(50)   | التصنيف
Unit                | String(20)   | الوحدة
BuyCost             | Currency     | سعر الشراء
SellPrice           | Currency     | سعر البيع
MinStock            | Integer      | الحد الأدنى
CurrentStock        | Integer      | الكمية الحالية
SupplierID          | Integer      | معرف المورد
LastUpdate          | DateTime     | آخر تحديث
IsActive            | Boolean      | نشط/غير نشط
```

### 2. جدول Customers (العملاء)
بيانات العملاء والحسابات المستحقة

```sql
Column Name         | Data Type    | Description
------------------- | ------------ | -----------
CustomerID          | Integer      | معرف فريد
CustomerName        | String(100)  | الاسم
Phone               | String(20)   | الهاتف
Email               | String(100)  | البريد
Address             | String(200)  | العنوان
City                | String(50)   | المدينة
CreditLimit         | Currency     | حد الائتمان
BalanceDue          | Currency     | الرصيد المستحق
TaxID               | String(20)   | رقم الضريبة
CreatedDate         | DateTime     | تاريخ الإنشاء
IsActive            | Boolean      | نشط/غير نشط
```

### 3. جدول Users (المستخدمين)
حسابات المستخدمين والصلاحيات

```sql
Column Name         | Data Type    | Description
------------------- | ------------ | -----------
UserID              | Integer      | معرف فريد
Username            | String(50)   | اسم المستخدم
PasswordHash        | String(255)  | كلمة السر المشفرة
FullName            | String(100)  | الاسم الكامل
Email               | String(100)  | البريد
Phone               | String(20)   | الهاتف
Role                | String(50)   | الدور
Department          | String(50)   | القسم
IsActive            | Boolean      | نشط/غير نشط
CreatedDate         | DateTime     | تاريخ الإنشاء
LastLogin           | DateTime     | آخر دخول
```

### 4. جدول Sales (المبيعات)
سجل الفواتير والمبيعات

```sql
Column Name         | Data Type    | Description
------------------- | ------------ | -----------
SaleID              | Integer      | معرف الفاتورة
InvoiceNumber       | String(50)   | رقم الفاتورة
SaleDate            | DateTime     | تاريخ البيع
CustomerID          | Integer      | معرف العميل
UserID              | Integer      | معرف الكاشير
TotalAmount         | Currency     | الإجمالي
Discount            | Currency     | الخصم
DiscountPercent     | Decimal      | نسبة الخصم
Tax                 | Currency     | الضريبة
TaxPercent          | Decimal      | نسبة الضريبة
NetAmount           | Currency     | الصافي
PaidAmount          | Currency     | المبلغ المدفوع
RemainingAmount     | Currency     | المتبقي
PaymentMethod       | String(50)   | طريقة الدفع
Notes               | String(500)  | ملاحظات
Status              | String(20)   | الحالة
CreatedDate         | DateTime     | تاريخ الإنشاء
```

### 5. جدول Logs (سجل العمليات)
تتبع جميع العمليات الحساسة

```sql
Column Name         | Data Type    | Description
------------------- | ------------ | -----------
LogID               | Integer      | معرف فريد
UserID              | Integer      | معرف المستخدم
Action              | String(100)  | العملية
Module              | String(50)   | الوحدة
TargetID            | Integer      | معرف الهدف
OldValue            | String(500)  | القيمة القديمة
NewValue            | String(500)  | القيمة الجديدة
IPAddress           | String(50)   | عنوان IP
Timestamp           | DateTime     | الوقت
Status              | String(20)   | النتيجة
```

## العلاقات بين الجداول

```
Products ←─── Purchases_Details
    ↓
    └─── Sales_Details ←─── Sales ───→ Customers
    ↓                                      ↓
    └─── Inventory_Movement               └─→ Users
    ↓
    └─── Returns
```
