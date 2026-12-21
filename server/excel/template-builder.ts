import { XLSX } from './sheet-utils.ts';

export function generateStandardTemplateWorkbook(): Uint8Array {
  const wb = XLSX.utils.book_new();

  const sheetsData: Record<string, string[][]> = {
    'VF05N (2)': [
      ['Billing Document', 'Billing Date', 'Payer', 'Name of Payer', 'Sold-to Party', 'Name of Sold-to Party', 'Material', 'Material Description', 'Sales Employee', 'Billed Quantity', 'New Growth Value BD&T', 'New Net Value BT', 'New Total Tax'],
    ],
    'Zsales_Price (2)': [
      ['Billing Document', 'Billing Dt.', 'Customer', 'Customer Name', 'Material', 'Material Description', 'Sales Emp.', 'Billed Quantity', 'New Growth Value BD&T', 'Net Value Without TA', 'Total Tax'],
    ],
    'القطاعات': [['كود القطاع', 'القطاع']],
    'اهداف القطاعات': [['القطاع', 'الهدف']],
    'تعريف المستخدمين': [['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات']],
    'تعريف الفروع و الاهداف': [['كود الفرع', 'اسم الفرع', 'القطاع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف']],
    'تعريف الادارات والقطاعات': [['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف']],
    'تعريف مندوبى البيع': [['كود المندوب', 'اسم المندوب', 'القطاع', 'المشرف']],
    'تعريف الاصناف': [['كود الصنف', 'اسم الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل', 'العلامة التجارية', 'الوحدة']],
    'أهداف الفئات': [['القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف']],
  };

  for (const [name, rows] of Object.entries(sheetsData)) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }

  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer);
}
