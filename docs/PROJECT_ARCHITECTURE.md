# معمارية نظام POS والمحاسبة العربي المصري

## 🏗️ هيكل المشروع الشامل

```
POS-ERP-System/
│
├── 📚 Documentation (التوثيق)
│   ├── PROJECT_ARCHITECTURE.md
│   ├── USER_GUIDE.md
│   ├── DEVELOPER_GUIDE.md
│   ├── DATABASE_SCHEMA.md
│   ├── API_REFERENCE.md
│   └── FAQ.md
│
├── 💾 Database Schema (قاعدة البيانات)
│   ├── SHEETS_STRUCTURE.md
│   └── SAMPLE_DATA.md
│
├── 🎨 Design (التصميم)
│   ├── UI_WIREFRAMES.md
│   ├── COLOR_SCHEME.md
│   └── FONTS_AND_STYLES.md
│
├── 📋 Configuration (الإعدادات)
│   ├── INSTALLATION.md
│   ├── CONFIGURATION.md
│   └── SECURITY_SETTINGS.md
│
└── 📄 Project Files
    ├── README.md
    ├── LICENSE
    ├── .gitignore
    └── CHANGELOG.md
```

---

## 📊 جداول قاعدة البيانات (Sheets)

### 1. جدول Products (الأصناف)
| العمود | النوع | الطول | ملاحظات |
|-------|------|-------|--------|
| ProductID | Integer | - | معرف فريد (Primary Key) |
| Barcode | String | 50 | رمز الباركود |
| ProductName | String | 100 | اسم الصنف |
| Category | String | 50 | التصنيف |
| Unit | String | 20 | الوحدة (كيس، قطعة، علبة) |
| BuyCost | Currency | - | سعر الشراء |
| SellPrice | Currency | - | سعر البيع |
| MinStock | Integer | - | الحد الأدنى للمخزون |
| CurrentStock | Integer | - | الكمية الحالية |
| SupplierID | Integer | - | معرف المورد |
| LastUpdate | DateTime | - | آخر تحديث |
| IsActive | Boolean | - | نشط أم لا |

### 2. جدول Customers (العملاء)
| العمود | النوع | الطول | ملاحظات |
|-------|------|-------|--------|
| CustomerID | Integer | - | معرف فريد |
| CustomerName | String | 100 | اسم العميل |
| Phone | String | 20 | رقم الهاتف |
| Email | String | 100 | البريد الإلكتروني |
| Address | String | 200 | العنوان |
| City | String | 50 | المدينة |
| CreditLimit | Currency | - | حد الائتمان |
| BalanceDue | Currency | - | الرصيد المستحق |
| TaxID | String | 20 | رقم الضريبة |
| CreatedDate | DateTime | - | تاريخ الإنشاء |
| IsActive | Boolean | - | نشط أم لا |

### 3. جدول Suppliers (الموردين)
| العمود | النوع | الطول | ملاحظات |
|-------|------|-------|--------|
| SupplierID | Integer | - | معرف فريد |
| SupplierName | String | 100 | اسم المورد |
| Phone | String | 20 | الهاتف |
| Email | String | 100 | البريد |
| Address | String | 200 | العنوان |
| City | String | 50 | المدينة |
| PaymentTerms | String | 50 | شروط الدفع |
| TaxID | String | 20 | رقم الضريبة |
| CreatedDate | DateTime | - | تاريخ الإنشاء |
| IsActive | Boolean | - | نشط أم لا |

### 4. جدول Users (المستخدمين)
| العمود | النوع | الطول | ملاحظات |
|-------|------|-------|--------|
| UserID | Integer | - | معرف فريد |
| Username | String | 50 | اسم المستخدم (فريد) |
| PasswordHash | String | 255 | كلمة السر المشفرة |
| FullName | String | 100 | الاسم الكامل |
| Email | String | 100 | البريد الإلكتروني |
| Phone | String | 20 | الهاتف |
| Role | String | 50 | الدور (Admin, Cashier, Warehouse, Accountant) |
| Department | String | 50 | القسم |
| IsActive | Boolean | - | نشط أم لا |
| CreatedDate | DateTime | - | تاريخ الإنشاء |
| LastLogin | DateTime | - | آخر دخول |

### 5. جدول Permissions (الصلاحيات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| PermissionID | Integer | - | معرف فريد |
| Role | String | 50 | الدور |
| Module | String | 50 | الوحدة (Sales, Inventory, etc) |
| Action | String | 50 | الإجراء (Read, Create, Edit, Delete) |
| IsGranted | Boolean | - | ممنوح أم لا |

### 6. جدول Sales (المبيعات)
| العمود | النوع | الطول | ملاحظات |
|-------|------|-------|--------|
| SaleID | Integer | - | معرف الفاتورة (Primary Key) |
| InvoiceNumber | String | 50 | رقم الفاتورة |
| SaleDate | DateTime | - | تاريخ البيع |
| CustomerID | Integer | - | معرف العميل |
| UserID | Integer | - | معرف الكاشير |
| TotalAmount | Currency | - | الإجمالي قبل الخصم |
| Discount | Currency | - | قيمة الخصم |
| DiscountPercent | Decimal | - | نسبة الخصم |
| Tax | Currency | - | الضريبة |
| TaxPercent | Decimal | - | نسبة الضريبة |
| NetAmount | Currency | - | الصافي (بعد الخصم والضريبة) |
| PaidAmount | Currency | - | المبلغ المدفوع |
| RemainingAmount | Currency | - | المبلغ المتبقي |
| PaymentMethod | String | 50 | طريقة الدفع (نقدي، شيك، بطاقة، آجل) |
| Notes | String | 500 | ملاحظات |
| Status | String | 20 | الحالة (Completed, Pending, Cancelled) |
| CreatedDate | DateTime | - | تاريخ الإنشاء |

### 7. جدول Sales_Details (تفاصيل المبيعات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| DetailID | Integer | - | معرف فريد |
| SaleID | Integer | - | معرف الفاتورة (Foreign Key) |
| ProductID | Integer | - | معرف الصنف |
| Quantity | Integer | - | الكمية |
| UnitPrice | Currency | - | سعر الوحدة |
| LineDiscount | Currency | - | خصم السطر |
| LineTax | Currency | - | ضريبة السطر |
| LineTotal | Currency | - | إجمالي السطر |

### 8. جدول Purchases (المشتريات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| PurchaseID | Integer | - | معرف المشتراة |
| PurchaseNumber | String | 50 | رقم المشتراة |
| PurchaseDate | DateTime | - | تاريخ الشراء |
| SupplierID | Integer | - | معرف المورد |
| UserID | Integer | - | معرف المستخدم |
| TotalAmount | Currency | - | الإجمالي |
| Discount | Currency | - | الخصم |
| Tax | Currency | - | الضريبة |
| NetAmount | Currency | - | الصافي |
| PaymentMethod | String | 50 | طريقة الدفع |
| Status | String | 20 | الحالة (Pending, Received, Completed) |
| Notes | String | 500 | ملاحظات |
| CreatedDate | DateTime | - | تاريخ الإنشاء |

### 9. جدول Purchases_Details (تفاصيل المشتريات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| DetailID | Integer | - | معرف فريد |
| PurchaseID | Integer | - | معرف المشتراة |
| ProductID | Integer | - | معرف الصنف |
| Quantity | Integer | - | الكمية |
| UnitPrice | Currency | - | سعر الوحدة |
| LineTotal | Currency | - | إجمالي السطر |
| ReceivedQuantity | Integer | - | الكمية المستلمة |

### 10. جدول Expenses (المصروفات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| ExpenseID | Integer | - | معرف فريد |
| ExpenseDate | DateTime | - | تاريخ المصروف |
| Category | String | 100 | الفئة (كهرباء، إيجار، إصلاحات) |
| Description | String | 200 | الوصف |
| Amount | Currency | - | المبلغ |
| PaymentMethod | String | 50 | طريقة الدفع |
| UserID | Integer | - | معرف المستخدم |
| AttachmentPath | String | 200 | مسار المرفق |
| Status | String | 20 | الحالة (Approved, Pending) |
| CreatedDate | DateTime | - | تاريخ الإنشاء |

### 11. جدول Revenues (الإيرادات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| RevenueID | Integer | - | معرف فريد |
| RevenueDate | DateTime | - | تاريخ الإيراد |
| Category | String | 100 | الفئة (خدمات، فوائد، عمولات) |
| Description | String | 200 | الوصف |
| Amount | Currency | - | المبلغ |
| PaymentMethod | String | 50 | طريقة الدفع |
| UserID | Integer | - | معرف المستخدم |
| Status | String | 20 | الحالة |
| CreatedDate | DateTime | - | تاريخ الإنشاء |

### 12. جدول Treasury (الخزينة)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| TreasuryID | Integer | - | معرف فريد |
| TreasuryDate | DateTime | - | التاريخ |
| TransactionType | String | 50 | نوع العملية (In, Out) |
| Amount | Currency | - | المبلغ |
| Balance | Currency | - | الرصيد |
| Description | String | 200 | الوصف |
| ReferenceType | String | 50 | نوع المرجع (Sale, Expense, etc) |
| ReferenceID | Integer | - | معرف المرجع |
| UserID | Integer | - | معرف المستخدم |
| CreatedDate | DateTime | - | تاريخ الإنشاء |

### 13. جدول Inventory_Movement (حركة المخزون)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| MovementID | Integer | - | معرف فريد |
| ProductID | Integer | - | معرف الصنف |
| MovementDate | DateTime | - | تاريخ الحركة |
| MovementType | String | 50 | نوع الحركة (In, Out, Adjustment) |
| Quantity | Integer | - | الكمية |
| QuantityBefore | Integer | - | الكمية قبل |
| QuantityAfter | Integer | - | الكمية بعد |
| Reference | String | 100 | المرجع (Sales, Purchases, Adjustment) |
| ReferenceID | Integer | - | معرف المرجع |
| UserID | Integer | - | معرف المستخدم |
| Notes | String | 200 | ملاحظات |
| CreatedDate | DateTime | - | تاريخ الإنشاء |

### 14. جدول Returns (المرتجعات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| ReturnID | Integer | - | معرف فريد |
| ReturnNumber | String | 50 | رقم المرتجع |
| ReturnDate | DateTime | - | تاريخ المرتجع |
| OriginalSaleID | Integer | - | معرف الفاتورة الأصلية |
| CustomerID | Integer | - | معرف العميل |
| UserID | Integer | - | معرف المستخدم |
| TotalAmount | Currency | - | الإجمالي |
| Reason | String | 200 | سبب المرتجع |
| Status | String | 20 | الحالة (Approved, Pending) |
| CreatedDate | DateTime | - | تاريخ الإنشاء |

### 15. جدول Return_Details (تفاصيل المرتجعات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| DetailID | Integer | - | معرف فريد |
| ReturnID | Integer | - | معرف المرتجع |
| ProductID | Integer | - | معرف الصنف |
| Quantity | Integer | - | الكمية المرتجعة |
| UnitPrice | Currency | - | سعر الوحدة |
| LineTotal | Currency | - | إجمالي السطر |

### 16. جدول Settings (الإعدادات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| SettingID | Integer | - | معرف فريد |
| SettingKey | String | 100 | مفتاح الإعداد |
| SettingValue | String | 500 | قيمة الإعداد |
| SettingType | String | 50 | نوع الإعداد (String, Number, Boolean) |
| Description | String | 200 | الوصف |
| LastModified | DateTime | - | آخر تعديل |

**الإعدادات الأساسية:**
- `StoreName`: اسم المتجر
- `StoreAddress`: عنوان المتجر
- `StoreTaxID`: رقم الضريبة
- `StorePhone`: رهاتف المتجر
- `CurrencyCode`: رمز العملة (EGP)
- `DateFormat`: صيغة التاريخ
- `PrinterPort`: منفذ الطابعة
- `PrinterModel`: موديل الطابعة
- `DefaultTaxRate`: نسبة الضريبة الافتراضية
- `BackupPath`: مسار النسخ الاحتياطية
- `LogPath`: مسار السجلات

### 17. جدول Logs (سجل العمليات)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| LogID | Integer | - | معرف فريد |
| UserID | Integer | - | معرف المستخدم |
| Action | String | 100 | العملية |
| Module | String | 50 | الوحدة |
| TargetID | Integer | - | معرف الهدف |
| OldValue | String | 500 | القيمة القديمة |
| NewValue | String | 500 | القيمة الجديدة |
| IPAddress | String | 50 | عنوان IP |
| Timestamp | DateTime | - | التاريخ والوقت |
| Status | String | 20 | النتيجة (Success, Failed) |

### 18. جدول Backup (النسخ الاحتياطية)
| العمول | النوع | الطول | ملاحظات |
|--------|------|-------|--------|
| BackupID | Integer | - | معرف فريد |
| BackupDate | DateTime | - | تاريخ النسخة |
| BackupPath | String | 200 | مسار الملف |
| BackupSize | Long | - | حجم الملف بالبايت |
| BackupType | String | 50 | النوع (Auto, Manual) |
| Description | String | 200 | الوصف |
| Status | String | 20 | الحالة (Success, Failed) |
| CreatedBy | Integer | - | معرف المستخدم |

---

## 🎨 الواجهات (UserForms)

### 1. frmLogin (تسجيل الدخول)
**الحقول:**
- Username (اسم المستخدم)
- Password (كلمة السر)
- Remember Me (تذكري)

**الأزرار:**
- Login (دخول)
- Exit (خروج)

### 2. frmMainDashboard (الرئيسية)
**العناصر:**
- رقم المستخدم الحالي
- التاريخ والوقت
- إجمالي المبيعات اليومية
- إجمالي الأرباح
- أفضل 10 أصناف مبيعاً
- الأصناف الناقصة
- الرسوم البيانية
- قائمة الملاحة

### 3. frmPOS (نقطة البيع)
**العناصر:**
- شريط البحث (اسم، باركود، كود)
- جدول الأصناف المتاحة
- سلة المشتريات (DataGrid)
- حقول الخصم والضريبة
- إجمالي الفاتورة
- طريقة الدفع
- أزرار العمليات

### 4. frmProducts (إدارة الأصناف)
**العناصر:**
- جدول الأصناف
- حقول الإضافة والتعديل
- البحث والفرز
- زر الاستيراد من الملفات

### 5. frmCustomers (إدارة العملاء)
**العناصر:**
- جدول العملاء
- حقول الإضافة والتعديل
- تاريخ العميل
- الرصيد المستحق

### 6. frmSuppliers (إدارة الموردين)
**العناصر:**
- جدول الموردين
- معلومات التواصل
- شروط الدفع

### 7. frmPurchases (المشتريات)
**العناصر:**
- إنشاء مشتراة جديدة
- إضافة الأصناف
- تفاصيل المورد
- حفظ وطباعة

### 8. frmSales (المبيعات)
**العناصر:**
- عرض المبيعات
- التفاصيل
- الفلاتر والبحث

### 9. frmReturns (المرتجعات)
**العناصر:**
- إنشاء مرتجع
- تحديد الفاتورة الأصلية
- الأصناف المرتجعة

### 10. frmExpenses (المصروفات)
**العناصر:**
- إضافة مصروف جديد
- التصنيفات
- التاريخ والمبلغ

### 11. frmRevenues (الإيرادات)
**العناصر:**
- إضافة إيراد جديد
- الفئات
- التفاصيل

### 12. frmInventory (الجرد)
**العناصر:**
- عرض المخزون الحالي
- تعديل الكميات
- حركة المخزون

### 13. frmReports (التقارير)
**الخيارات:**
- تقارير المبيعات (يومي، أسبوعي، شهري، سنوي)
- تقرير الأرباح
- تقرير الأصناف الراكدة
- تقرير المخزون
- تقرير العملاء والموردين

### 14. frmBackup (النسخ الاحتياطي)
**العناصر:**
- نسخ احتياطي يدوي
- استعادة نسخة
- سجل النسخ الاحتياطية

### 15. frmSettings (الإعدادات)
**الأقسام:**
- بيانات المتجر
- المستخدمين
- الطباعة والأجهزة
- النسخ الاحتياطي
- الأمان

---

## 📚 Modules (الأكواد)

### 1. modDatabase
- إدارة الاتصال بقاعدة البيانات
- دوال البحث والإضافة والتعديل
- دوال التقارير

### 2. modSecurity
- التشفير وفك التشفير
- التحقق من الصلاحيات
- إدارة الجلسات

### 3. modReports
- توليد التقارير
- تصدير البيانات
- الرسوم البيانية

### 4. modInventory
- إدارة المخزون
- حركة المخزون
- التنبيهات

### 5. modSales
- معالجة الفواتير
- الخصوم والضرائب
- حفظ المبيعات

### 6. modPurchases
- إدارة المشتريات
- استقبال البضائع
- التسويات

### 7. modPrinting
- الطباعة الحرارية
- طباعة الفواتير
- طباعة التقارير

### 8. modBarcode
- قراءة الباركود
- التعرف على الأصناف
- الإضافة السريعة

### 9. modValidation
- التحقق من المدخلات
- التحقق من الأرقام
- التحقق من التواريخ

### 10. modUtility
- دوال مساعدة عامة
- معالجة النصوص
- معالجة التاريخ والوقت

### 11. modBackup
- النسخ الاحتياطي التلقائي
- النسخ الاحتياطي اليدوي
- الاستعادة

---

## 🏆 Classes (الكلاسات)

### 1. clsUser
خصائص المستخدم وصلاحياته

### 2. clsProduct
بيانات الصنف وإدارته

### 3. clsCustomer
معلومات العميل والحسابات

### 4. clsSupplier
معلومات المورد

### 5. clsInvoice
بيانات الفاتورة والعمليات عليها

### 6. clsInventory
إدارة المخزون والحركات

### 7. clsAuditLog
سجل العمليات

### 8. clsDatabase
إدارة قاعدة البيانات

---

## 🔐 الصلاحيات

| العملية | Admin | Cashier | Warehouse | Accountant |
|---------|:-----:|:-------:|:---------:|:----------:|
| إضافة منتج | ✅ | ❌ | ✅ | ❌ |
| تعديل سعر | ✅ | ❌ | ❌ | ❌ |
| حذف منتج | ✅ | ❌ | ❌ | ❌ |
| نقطة البيع | ✅ | ✅ | ❌ | ❌ |
| حذف فاتورة | ✅ | ❌ | ❌ | ❌ |
| مشتريات | ✅ | ❌ | ✅ | ❌ |
| تسويات المشتريات | ✅ | ❌ | ❌ | ✅ |
| مصروفات | ✅ | ❌ | ❌ | ✅ |
| إيرادات | ✅ | ❌ | ❌ | ✅ |
| التقارير | ✅ | ❌ | ❌ | ✅ |
| الإعدادات | ✅ | ❌ | ❌ | ❌ |
| إدارة المستخدمين | ✅ | ❌ | ❌ | ❌ |
| النسخ الاحتياطي | ✅ | ❌ | ❌ | ❌ |
| سجل العمليات | ✅ | ❌ | ❌ | ✅ |

---

**آخر تحديث**: يونيو 2026
**الإصدار**: 1.0.0
**الحالة**: 🟢 جاهز للبدء في البرمجة
