# Excel VBA \| Data Management Practice

::: {dir="rtl"}
## نظرة عامة

مشروع تطبيقي باستخدام **Microsoft Excel** و**Visual Basic for
Applications (VBA)**، يوثّق تطبيقاً عملياً لمهارات Excel والبرمجة باستخدام
VBA.

يعرض المشروع كيفية استخدام نماذج المستخدم (UserForms) للتفاعل مع
البيانات المخزنة في أوراق Excel، ويتضمن واجهة تسجيل دخول، وواجهة رئيسية،
وواجهة لإدارة السجلات.

الهدف من المشروع هو إبراز المهارات المكتسبة في التعامل مع الجداول
والبيانات، واستخدام الدوال، وكتابة إجراءات VBA المرتبطة بأحداث عناصر
الواجهة.
:::

::: {dir="ltr"}
## Overview

A practical project built with **Microsoft Excel** and **Visual Basic
for Applications (VBA)**. It demonstrates applied skills in Excel and
VBA programming.

The project shows how UserForms can be used to interact with data stored
in Excel worksheets. It includes a login form, a main interface, and a
data management form.

The purpose of this project is to showcase practical skills in
spreadsheet data handling, Excel formulas, and event-driven VBA
procedures.
:::

------------------------------------------------------------------------

::: {dir="rtl"}
## التقنيات والمفاهيم المستخدمة

-   Microsoft Excel
-   Visual Basic for Applications (VBA)
-   Excel UserForms
-   Worksheets and cell ranges
-   Excel formulas
-   Event-driven programming
-   عمليات CRUD: الإضافة والبحث والتعديل والحذف
:::

::: {dir="ltr"}
## Technologies & Concepts

-   Microsoft Excel
-   Visual Basic for Applications (VBA)
-   Excel UserForms
-   Worksheets and cell ranges
-   Excel formulas
-   Event-driven programming
-   CRUD operations: Create, Read/Search, Update, and Delete
:::

------------------------------------------------------------------------

::: {dir="rtl"}
## واجهات المشروع

### 1. واجهة تسجيل الدخول
تتضمن حقول اسم المستخدم وكلمة المرور، وخيار إظهار كلمة المرور أو
إخفائها، وأزرار الدخول والإلغاء، مع رسائل تنبيه وتأكيد.
:::

![Login Form](Screenshots/Login_01.png)

::: {dir="ltr"}
### 1. Login Form

Includes username and password fields, a password visibility option,
login and cancel buttons, and feedback messages.

## Test Credentials
- Username: Ahmed
- Password: 123
:::

------------------------------------------------------------------------

::: {dir="rtl"}
### 2. الواجهة الرئيسية

توفّر نقطة تنقل إلى واجهة إدخال البيانات، وصفحات التقارير والبيانات
والإعدادات. كما تعرض التاريخ والوقت وتتضمن خياراً للخروج من النظام.

**ملاحظة:** أقسام التقارير والإعدادات لا تزال قيد التطوير.
:::

![Main Interface](Screenshots/MainForm_02.png)

::: {dir="ltr"}
### 2. Main Interface

Provides navigation to the data entry form and the reports, data, and
settings sections. It also displays the date and time and provides an
exit option.

**Note:** The reports and settings sections are still in progress.
:::

------------------------------------------------------------------------

::: {dir="rtl"}
### 3. واجهة إدارة البيانات

تتيح التعامل مع سجلات تحتوي على الحقول التالية:

-   الاسم الكامل
-   تاريخ الميلاد
-   العنوان
-   رقم الهاتف
-   الراتب

وتتضمن أزراراً لتنفيذ عمليات الإضافة والبحث والتعديل والحذف.
:::

![Data Entry Form](Screenshots/DataEntry_03.png)

::: {dir="ltr"}
### 3. Data Management Form

Works with records containing the following fields:

-   Full name
-   Date of birth
-   Address
-   Phone number
-   Salary

The form provides actions to add, search, update, and delete records.
:::

------------------------------------------------------------------------

::: {dir="rtl"}
## المهارات التي يبرزها المشروع

-   تنظيم البيانات والتعامل مع أوراق العمل والخلايا في Excel.
-   استخدام معادلات Excel ضمن عمليات البحث.
-   كتابة إجراءات VBA وربطها بأحداث الأزرار والنماذج.
-   إنشاء واجهات تفاعلية باستخدام UserForms وعناصر التحكم.
-   تنفيذ عمليات الإضافة والبحث والتعديل والحذف.
-   التحقق من المدخلات والتعامل مع الحالات غير المتوقعة.
:::

::: {dir="ltr"}
## Skills Demonstrated

-   Organizing data and working with Excel worksheets and cell ranges.
-   Using Excel formulas in search operations.
-   Writing VBA procedures and connecting them to form and button
    events.
-   Building interactive interfaces with UserForms and controls.
-   Implementing add, search, update, and delete operations.
-   Validating user input and handling unexpected cases.
:::

------------------------------------------------------------------------

::: {dir="rtl"}
## هيكلية الملفات
:::

``` text
Excel-VBA-Data-Management/
│
├── README.md
│
├── Project/
│   └── DataManagementSystem.xlsm
│
└── Screenshots/
    ├── Login_01.png
    ├── MainForm_02.png
    └── DataEntry_03.png
```

::: {dir="rtl"}
## تشغيل المشروع

1.  حمّل ملف `DataManagementSystem.xlsm` من مجلد `Project`.
2.  افتحه باستخدام Microsoft Excel على جهاز يدعم تشغيل وحدات الماكرو.
3.  فعّل وحدات الماكرو إذا طلب Excel ذلك.
4.  استخدم بيانات الدخول التجريبية الموجودة في الملف.

**تنبيه:** يحتوي الملف على وحدات ماكرو VBA؛ لذلك افتحه فقط إذا كنت تثق
بمصدره.

## حالة المشروع

المشروع تطبيق تعليمي/عملي قابل للتحسين والتوسّع. واجهات تسجيل الدخول
والواجهة الرئيسية وإدارة البيانات موجودة، بينما لا تزال وظائف التقارير
والإعدادات قيد التطوير.
:::

::: {dir="ltr"}
## Running the Project

1.  Download `DataManagementSystem.xlsm` from the `Project` folder.
2.  Open it with a desktop version of Microsoft Excel that supports
    macros.
3.  Enable macros if prompted.
4.  Use the sample login credentials included in the workbook.

**Security note:** This workbook contains VBA macros. Only enable macros
if you trust the source.

## Project Status

This is a practical learning project that can be improved and extended.
The login, main, and data management interfaces are included, while the
reports and settings features are still in progress.
:::
