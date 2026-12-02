# Excel VBA | Data Management Practice

<div dir="rtl">

## نظرة عامة

مشروع تطبيقي باستخدام <span dir="ltr">**Microsoft Excel**</span> و<span dir="ltr">**Visual Basic for Applications (VBA)**</span>، يوثق تطبيقا عمليا لمهارات <span dir="ltr">Excel</span> والبرمجة باستخدام <span dir="ltr">VBA</span>.

يعرض المشروع كيفية استخدام نماذج المستخدم (<span dir="ltr">UserForms</span>) للتفاعل مع البيانات المخزنة في أوراق <span dir="ltr">Excel</span>، ويتضمن واجهة تسجيل دخول، وواجهة رئيسية، وواجهة لإدارة السجلات.

الهدف من المشروع هو إبراز المهارات المكتسبة في التعامل مع الجداول والبيانات، واستخدام الدوال، وكتابة إجراءات <span dir="ltr">VBA</span> المرتبطة بأحداث عناصر الواجهة.

---

## التقنيات والمفاهيم المستخدمة

- <span dir="ltr">Microsoft Excel</span>
- <span dir="ltr">Visual Basic for Applications (VBA)</span>
- نماذج المستخدم (<span dir="ltr">Excel UserForms</span>)
- أوراق العمل ونطاقات الخلايا (<span dir="ltr">Worksheets and cell ranges</span>)
- معادلات ودوال <span dir="ltr">Excel</span>
- البرمجة الموجهة بالأحداث (<span dir="ltr">Event-driven programming</span>)
- عمليات <span dir="ltr">CRUD</span>: الإضافة والبحث والتعديل والحذف

---

## واجهات المشروع

### 1. واجهة تسجيل الدخول
تتضمن حقول اسم المستخدم وكلمة المرور، وخيار إظهار كلمة المرور أو إخفائها، وأزرار الدخول والإلغاء، مع رسائل تنبيه وتأكيد.

<div dir="ltr">

![Login Form](Screenshots/Login_01.png)

**Test Credentials**
- Username: `Ahmed`
- Password: `123`

</div>

---

### 2. الواجهة الرئيسية
توفر نقطة تنقل إلى واجهة إدخال البيانات، وصفحات التقارير والبيانات والإعدادات. كما تعرض التاريخ والوقت وتتضمن خيارا للخروج من النظام.

**ملاحظة:** أقسام التقارير والإعدادات لا تزال قيد التطوير.

<div dir="ltr">

![Main Interface](Screenshots/MainForm_02.png)

</div>

---

### 3. واجهة إدارة البيانات
تتيح التعامل مع سجلات تحتوي على الحقول التالية:

- الاسم الكامل
- تاريخ الميلاد
- العنوان
- رقم الهاتف
- الراتب

وتتضمن أزرارا لتنفيذ عمليات الإضافة والبحث والتعديل والحذف.

<div dir="ltr">

![Data Entry Form](Screenshots/DataEntry_03.png)

</div>

---

## المهارات التي يبرزها المشروع

- تنظيم البيانات والتعامل مع أوراق العمل والخلايا في <span dir="ltr">Excel</span>.
- استخدام معادلات <span dir="ltr">Excel</span> ضمن عمليات البحث.
- كتابة إجراءات <span dir="ltr">VBA</span> وربطها بأحداث الأزرار والنماذج.
- إنشاء واجهات تفاعلية باستخدام <span dir="ltr">UserForms</span> وعناصر التحكم.
- تنفيذ عمليات الإضافة والبحث والتعديل والحذف (<span dir="ltr">CRUD</span>).
- التحقق من المدخلات والتعامل مع الحالات غير المتوقعة.

---

## هيكلية الملفات

</div>

```text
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

<div dir="rtl">

---

## تشغيل المشروع

1. حمل ملف <span dir="ltr">`DataManagementSystem.xlsm`</span> من مجلد <span dir="ltr">`Project`</span>.
2. افتحه باستخدام <span dir="ltr">Microsoft Excel</span> على جهاز يدعم تشغيل وحدات الماكرو.
3. فعل وحدات الماكرو إذا طلب <span dir="ltr">Excel</span> ذلك.
4. استخدم بيانات الدخول التجريبية الموضحة في قسم واجهة تسجيل الدخول.

**تنبيه:** يحتوي الملف على وحدات ماكرو <span dir="ltr">VBA</span>؛ لذلك افتحه فقط إذا كنت تثق بمصدره.

---

## حالة المشروع

المشروع تطبيق تعليمي/عملي قابل للتحسين والتوسع. واجهات تسجيل الدخول والواجهة الرئيسية وإدارة البيانات موجودة، بينما لا تزال وظائف التقارير والإعدادات قيد التطوير.

</div>

---

<div dir="ltr">

## Overview

A practical project built with **Microsoft Excel** and **Visual Basic for Applications (VBA)**. It demonstrates applied skills in Excel and VBA programming.

The project shows how UserForms can be used to interact with data stored in Excel worksheets. It includes a login form, a main interface, and a data management form.

The purpose of this project is to showcase practical skills in spreadsheet data handling, Excel formulas, and event-driven VBA procedures.

---

## Technologies & Concepts

- Microsoft Excel
- Visual Basic for Applications (VBA)
- Excel UserForms
- Worksheets and cell ranges
- Excel formulas
- Event-driven programming
- CRUD operations: Create, Read/Search, Update, and Delete

---

## Application Screens

### 1. Login Form

Includes username and password fields, a password visibility toggle, login and cancel buttons, and feedback messages.

![Login Form](Screenshots/Login_01.png)

**Test Credentials**
- Username: `Ahmed`
- Password: `123`

---

### 2. Main Interface

Provides navigation to the data entry form and the reports, data, and settings sections. It also displays the date and time and provides an exit option.

**Note:** The reports and settings sections are still in progress.

![Main Interface](Screenshots/MainForm_02.png)

---

### 3. Data Management Form

Works with records containing the following fields:

- Full name
- Date of birth
- Address
- Phone number
- Salary

The form provides actions to add, search, update, and delete records.

![Data Entry Form](Screenshots/DataEntry_03.png)

---

## Skills Demonstrated

- Organizing data and working with Excel worksheets and cell ranges.
- Using Excel formulas in search operations.
- Writing VBA procedures and connecting them to form and button events.
- Building interactive interfaces with UserForms and controls.
- Implementing add, search, update, and delete operations.
- Validating user input and handling unexpected cases.

---

## Project Structure

</div>

```text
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

<div dir="ltr">

---

## Running the Project

1. Download `DataManagementSystem.xlsm` from the `Project` folder.
2. Open it with a desktop version of Microsoft Excel that supports macros.
3. Enable macros if prompted.
4. Use the test login credentials (`Ahmed` / `123`).

**Security note:** This workbook contains VBA macros. Only enable macros if you trust the source.

---

## Project Status

This is a practical learning project that can be improved and extended. The login, main, and data management interfaces are included, while the reports and settings features are still in progress.

</div>
