/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import { Plus, Search, UserPlus, Users, Activity, FileText, CreditCard, AlertCircle, ChevronDown, ChevronUp, FileBarChart, Upload } from 'lucide-react';
import { supabase, isSupabaseConfigured } from './lib/supabase';
import { Employee, MedicalCondition, MedicalInvoice, ChronicCondition } from './types';
import { cn } from './lib/utils';
import { format } from 'date-fns';
import { ar } from 'date-fns/locale';
import * as XLSX from 'xlsx';

export default function App() {
  const [employees, setEmployees] = useState<Employee[]>([]);
  const [loading, setLoading] = useState(true);
  const [searchName, setSearchName] = useState('');
  const [searchDept, setSearchDept] = useState('');
  const [searchCode, setSearchCode] = useState('');
  const [searchOne, setSearchOne] = useState('');
  const [isAddModalOpen, setIsAddModalOpen] = useState(false);
  const [expandedEmployeeId, setExpandedEmployeeId] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<'basic' | 'medical' | 'invoices' | 'chronic' | 'report'>('basic');
  const [isAddConditionModalOpen, setIsAddConditionModalOpen] = useState(false);
  const [selectedEmployee, setSelectedEmployee] = useState<Employee | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Form states
  const [newEmployee, setNewEmployee] = useState({ name: '', department: '', employee_code: '' });
  const [newCondition, setNewCondition] = useState({ condition_name: '', description: '', start_date: '', end_date: '' });

  useEffect(() => {
    fetchEmployees();
  }, []);

  const fetchEmployees = async () => {
    setLoading(true);
    if (supabase) {
      const { data, error } = await supabase.from('employees').select('*');
      if (data) setEmployees(data);
      if (error) console.error(error);
    } else {
      // Mock data for demo
      const mockEmployees: Employee[] = [
        { id: '1', name: 'أحمد محمد', department: 'الموارد البشرية', employee_code: 'HR001', created_at: new Date().toISOString() },
        { id: '2', name: 'سارة أحمد', department: 'تكنولوجيا المعلومات', employee_code: 'IT005', created_at: new Date().toISOString() },
        { id: '3', name: 'محمود علي', department: 'الحسابات', employee_code: 'ACC012', created_at: new Date().toISOString() },
      ];
      setEmployees(mockEmployees);
    }
    setLoading(false);
  };

  const handleAddEmployee = async (e: React.FormEvent) => {
    e.preventDefault();
    if (supabase) {
      const { data, error } = await supabase.from('employees').insert([newEmployee]).select();
      if (data) setEmployees([...employees, data[0]]);
      if (error) alert('Error adding employee');
    } else {
      const mockNew: Employee = {
        id: Math.random().toString(36).substr(2, 9),
        ...newEmployee,
        created_at: new Date().toISOString()
      };
      setEmployees([...employees, mockNew]);
    }
    setNewEmployee({ name: '', department: '', employee_code: '' });
    setIsAddModalOpen(false);
  };

  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setLoading(true);
    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const data = evt.target?.result;
        const wb = XLSX.read(data, { type: 'array', codepage: 65001 });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const jsonData = XLSX.utils.sheet_to_json(ws);
        const jsonDataRaw = XLSX.utils.sheet_to_json(ws, { header: 1 }); // Get raw rows as arrays

        let importedEmployees = jsonData.map((row: any) => {
          // Flexible header mapping
          const name = row['الاسم'] || row['الاسم الكامل'] || row['name'] || row['Name'] || row['Full Name'] || '';
          const dept = row['القسم'] || row['الإدارة'] || row['department'] || row['Department'] || row['Dept'] || '';
          const code = row['الكود الوظيفي'] || row['كود الموظف'] || row['الرقم الوظيفي'] || row['employee_code'] || row['Code'] || row['Employee Code'] || '';
          
          return {
            name: String(name).trim(),
            department: String(dept).trim(),
            employee_code: String(code).trim(),
          };
        }).filter(emp => emp.name && emp.department && emp.employee_code);

        // Fallback: If no employees found by headers, try by index (assuming Name, Dept, Code are first 3 columns)
        if (importedEmployees.length === 0 && jsonDataRaw.length > 1) {
          const rows = jsonDataRaw.slice(1) as any[][]; // Skip header row
          importedEmployees = rows.map(row => ({
            name: String(row[0] || '').trim(),
            department: String(row[1] || '').trim(),
            employee_code: String(row[2] || '').trim(),
          })).filter(emp => emp.name && emp.department && emp.employee_code);
        }

        if (importedEmployees.length === 0) {
          alert('لم يتم العثور على بيانات صالحة. يرجى التأكد من أسماء الأعمدة (الاسم، القسم، الكود الوظيفي).');
          setLoading(false);
          return;
        }

        if (supabase) {
          const { data: insertedData, error } = await supabase.from('employees').insert(importedEmployees).select();
          if (insertedData) {
            setEmployees(prev => [...prev, ...insertedData]);
            alert(`تم استيراد ${insertedData.length} موظف بنجاح إلى قاعدة البيانات.`);
          }
          if (error) {
            console.error('Supabase Error:', error);
            alert('خطأ أثناء الاستيراد لقاعدة البيانات: ' + error.message);
          }
        } else {
          const mockImported = importedEmployees.map(emp => ({
            id: Math.random().toString(36).substr(2, 9),
            ...emp,
            created_at: new Date().toISOString()
          }));
          setEmployees(prev => [...prev, ...mockImported]);
          alert(`وضع العرض التجريبي: تم استيراد ${mockImported.length} موظف محلياً.`);
        }
      } catch (error) {
        console.error(error);
        alert('حدث خطأ أثناء قراءة الملف. تأكد من أن الملف بصيغة CSV أو Excel صحيحة.');
      } finally {
        setLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const [medicalConditions, setMedicalConditions] = useState<Record<string, MedicalCondition[]>>({
    '1': [{ id: 'm1', employee_id: '1', condition_name: 'نزلة برد حادة', description: 'إجازة مرضية مع علاج', start_date: '2024-01-10', end_date: '2024-01-13', created_at: new Date().toISOString() }]
  });

  const handleAddCondition = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedEmployee) return;

    if (supabase) {
      const { data, error } = await supabase.from('medical_conditions').insert([{
        employee_id: selectedEmployee.id,
        ...newCondition
      }]).select();
      if (data) {
        setMedicalConditions(prev => ({
          ...prev,
          [selectedEmployee.id]: [...(prev[selectedEmployee.id] || []), data[0]]
        }));
      }
      if (error) alert('Error adding condition');
    } else {
      const mockNew: MedicalCondition = {
        id: Math.random().toString(36).substr(2, 9),
        employee_id: selectedEmployee.id,
        ...newCondition,
        created_at: new Date().toISOString()
      };
      setMedicalConditions(prev => ({
        ...prev,
        [selectedEmployee.id]: [...(prev[selectedEmployee.id] || []), mockNew]
      }));
      alert('تمت الإضافة بنجاح (وضع العرض التجريبي)');
    }
    setNewCondition({ condition_name: '', description: '', start_date: '', end_date: '' });
    setIsAddConditionModalOpen(false);
  };

  const filteredEmployees = employees.filter(emp => 
    emp.name.includes(searchName) &&
    emp.department.includes(searchDept) &&
    emp.employee_code.includes(searchCode) &&
    (searchOne === '' || emp.name.includes(searchOne) || emp.employee_code.includes(searchOne) || emp.department.includes(searchOne))
  );

  const toggleExpand = (id: string) => {
    if (expandedEmployeeId === id) {
      setExpandedEmployeeId(null);
    } else {
      setExpandedEmployeeId(id);
      setActiveTab('basic');
    }
  };

  return (
    <div className="min-h-screen bg-stone-50 text-stone-900 font-sans" dir="rtl">
      {/* Fixed Header */}
      <header className="fixed top-0 left-0 right-0 bg-white border-b border-stone-200 z-50 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 py-4">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="flex items-center gap-2">
              <Users className="text-emerald-600 w-8 h-8" />
              <h1 className="text-2xl font-bold tracking-tight">نظام إدارة الموظفين</h1>
            </div>
            
            <div className="flex flex-wrap items-center gap-3">
              <div className="relative">
                <Search className="absolute right-3 top-1/2 -translate-y-1/2 text-stone-400 w-4 h-4" />
                <input 
                  type="text" 
                  placeholder="بحث بالاسم..." 
                  className="pr-10 pl-4 py-2 bg-stone-100 border-transparent rounded-lg focus:bg-white focus:ring-2 focus:ring-emerald-500 transition-all text-sm w-40"
                  value={searchName}
                  onChange={(e) => setSearchName(e.target.value)}
                />
              </div>
              <div className="relative">
                <Search className="absolute right-3 top-1/2 -translate-y-1/2 text-stone-400 w-4 h-4" />
                <input 
                  type="text" 
                  placeholder="بحث بالقسم..." 
                  className="pr-10 pl-4 py-2 bg-stone-100 border-transparent rounded-lg focus:bg-white focus:ring-2 focus:ring-emerald-500 transition-all text-sm w-40"
                  value={searchDept}
                  onChange={(e) => setSearchDept(e.target.value)}
                />
              </div>
              <div className="relative">
                <Search className="absolute right-3 top-1/2 -translate-y-1/2 text-stone-400 w-4 h-4" />
                <input 
                  type="text" 
                  placeholder="الكود الوظيفي..." 
                  className="pr-10 pl-4 py-2 bg-stone-100 border-transparent rounded-lg focus:bg-white focus:ring-2 focus:ring-emerald-500 transition-all text-sm w-40"
                  value={searchCode}
                  onChange={(e) => setSearchCode(e.target.value)}
                />
              </div>

              <div className="relative">
                <Search className="absolute right-3 top-1/2 -translate-y-1/2 w-4 h-4 text-stone-400 pointer-events-none" />
                <input 
                  type="text" 
                  placeholder="1..." 
                  className="pr-10 pl-4 py-2 bg-stone-100 border-transparent rounded-lg focus:bg-white focus:ring-2 focus:ring-emerald-500 transition-all text-sm w-32"
                  value={searchOne}
                  onChange={(e) => setSearchOne(e.target.value)}
                />
              </div>
              
              <input 
                type="file" 
                ref={fileInputRef}
                onChange={handleImport}
                accept=".xlsx, .xls, .csv"
                className="hidden"
              />
              <button 
                onClick={() => fileInputRef.current?.click()}
                className="bg-white border border-stone-200 hover:bg-stone-50 text-stone-700 px-4 py-2 rounded-lg flex items-center gap-2 transition-colors text-sm font-medium"
              >
                <Upload className="w-4 h-4" />
                استيراد
              </button>

              <button 
                onClick={() => setIsAddModalOpen(true)}
                className="bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded-lg flex items-center gap-2 transition-colors text-sm font-medium"
              >
                <UserPlus className="w-4 h-4" />
                إضافة موظف
              </button>
            </div>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="pt-32 pb-12 max-w-7xl mx-auto px-4">
        {!isSupabaseConfigured() && (
          <div className="mb-6 p-4 bg-amber-50 border border-amber-200 rounded-xl flex items-center gap-3 text-amber-800">
            <AlertCircle className="w-5 h-5 flex-shrink-0" />
            <p className="text-sm">تنبيه: Supabase غير مهيأ. يتم عرض بيانات تجريبية حالياً. يرجى ضبط VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY.</p>
          </div>
        )}

        <div className="grid gap-4">
          {loading ? (
            <div className="text-center py-20 text-stone-500">جاري التحميل...</div>
          ) : filteredEmployees.length > 0 ? (
            filteredEmployees.map((emp) => (
              <div key={emp.id} className="bg-white border border-stone-200 rounded-2xl overflow-hidden shadow-sm hover:shadow-md transition-shadow">
                <div 
                  onClick={() => toggleExpand(emp.id)}
                  className="p-5 flex items-center justify-between cursor-pointer hover:bg-stone-50 transition-colors"
                >
                  <div className="flex items-center gap-4">
                    <div className="w-12 h-12 bg-emerald-100 text-emerald-700 rounded-full flex items-center justify-center font-bold text-lg">
                      {emp.name.charAt(0)}
                    </div>
                    <div>
                      <h3 className="text-lg font-bold text-stone-900">{emp.name}</h3>
                      <div className="flex gap-4 mt-1 text-sm text-stone-500">
                        <span>القسم: {emp.department}</span>
                        <span>الكود: {emp.employee_code}</span>
                      </div>
                    </div>
                  </div>
                  {expandedEmployeeId === emp.id ? <ChevronUp className="text-stone-400" /> : <ChevronDown className="text-stone-400" />}
                </div>

                {expandedEmployeeId === emp.id && (
                  <div className="border-t border-stone-100 bg-stone-50/50">
                    <div className="flex border-b border-stone-100 overflow-x-auto">
                      {[
                        { id: 'basic', label: 'البيانات الأساسية', icon: Users },
                        { id: 'medical', label: 'الحالات المرضية', icon: Activity },
                        { id: 'invoices', label: 'الفواتير الطبية', icon: CreditCard },
                        { id: 'chronic', label: 'الحالات المزمنة', icon: AlertCircle },
                        { id: 'report', label: 'تقرير كامل', icon: FileBarChart },
                      ].map((tab) => (
                        <button
                          key={tab.id}
                          onClick={() => setActiveTab(tab.id as any)}
                          className={cn(
                            "flex items-center gap-2 px-6 py-4 text-sm font-medium transition-all border-b-2 whitespace-nowrap",
                            activeTab === tab.id 
                              ? "border-emerald-600 text-emerald-700 bg-white" 
                              : "border-transparent text-stone-500 hover:text-stone-700 hover:bg-stone-100"
                          )}
                        >
                          <tab.icon className="w-4 h-4" />
                          {tab.label}
                        </button>
                      ))}
                    </div>

                    <div className="p-6 bg-white">
                      {activeTab === 'basic' && (
                        <div className="grid md:grid-cols-2 gap-6">
                          <div className="space-y-4">
                            <div>
                              <label className="text-xs text-stone-400 uppercase tracking-wider font-semibold">الاسم الكامل</label>
                              <p className="text-lg font-medium">{emp.name}</p>
                            </div>
                            <div>
                              <label className="text-xs text-stone-400 uppercase tracking-wider font-semibold">القسم</label>
                              <p className="text-lg font-medium">{emp.department}</p>
                            </div>
                          </div>
                          <div className="space-y-4">
                            <div>
                              <label className="text-xs text-stone-400 uppercase tracking-wider font-semibold">الكود الوظيفي</label>
                              <p className="text-lg font-medium">{emp.employee_code}</p>
                            </div>
                            <div>
                              <label className="text-xs text-stone-400 uppercase tracking-wider font-semibold">تاريخ التسجيل</label>
                              <p className="text-lg font-medium">{format(new Date(emp.created_at), 'PPP', { locale: ar })}</p>
                            </div>
                          </div>
                        </div>
                      )}

                      {activeTab === 'medical' && (
                        <div className="space-y-4">
                          <div className="flex justify-between items-center mb-4">
                            <h4 className="font-bold text-stone-800">سجل الحالات المرضية</h4>
                            <button 
                              onClick={() => {
                                setSelectedEmployee(emp);
                                setIsAddConditionModalOpen(true);
                              }}
                              className="text-emerald-600 hover:text-emerald-700 flex items-center gap-1 text-sm font-medium"
                            >
                              <Plus className="w-4 h-4" />
                              إضافة حالة
                            </button>
                          </div>
                          <div className="bg-stone-50 rounded-xl border border-stone-200 overflow-hidden">
                            <table className="w-full text-right text-sm">
                              <thead className="bg-stone-100 text-stone-600">
                                <tr>
                                  <th className="p-3 font-semibold">الحالة</th>
                                  <th className="p-3 font-semibold">الوصف</th>
                                  <th className="p-3 font-semibold">من</th>
                                  <th className="p-3 font-semibold">إلى</th>
                                </tr>
                              </thead>
                              <tbody>
                                {(medicalConditions[emp.id] || []).length > 0 ? (
                                  (medicalConditions[emp.id] || []).map((cond) => (
                                    <tr key={cond.id} className="border-t border-stone-200 bg-white">
                                      <td className="p-3 font-medium">{cond.condition_name}</td>
                                      <td className="p-3 text-stone-600">{cond.description || '-'}</td>
                                      <td className="p-3">{cond.start_date}</td>
                                      <td className="p-3">{cond.end_date}</td>
                                    </tr>
                                  ))
                                ) : (
                                  <tr>
                                    <td colSpan={4} className="p-8 text-center text-stone-400 italic">لا توجد حالات مسجلة.</td>
                                  </tr>
                                )}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      )}

                      {activeTab === 'invoices' && (
                        <div className="text-center py-10 text-stone-400 italic">لا توجد فواتير طبية مسجلة حالياً.</div>
                      )}

                      {activeTab === 'chronic' && (
                        <div className="text-center py-10 text-stone-400 italic">لا توجد حالات مزمنة مسجلة.</div>
                      )}

                      {activeTab === 'report' && (
                        <div className="space-y-6">
                          <div className="flex items-center justify-between border-b pb-4">
                            <h4 className="text-xl font-bold text-stone-800">تقرير طبي شامل</h4>
                            <button className="bg-stone-900 text-white px-4 py-2 rounded-lg text-sm flex items-center gap-2">
                              <FileText className="w-4 h-4" />
                              تصدير PDF
                            </button>
                          </div>
                          <div className="grid gap-4">
                            <div className="p-4 bg-emerald-50 rounded-xl border border-emerald-100">
                              <h5 className="font-bold text-emerald-900 mb-2">ملخص الحالة</h5>
                              <p className="text-sm text-emerald-800">
                                {(medicalConditions[emp.id] || []).length > 0 
                                  ? `الموظف لديه ${(medicalConditions[emp.id] || []).length} حالات مرضية مسجلة.`
                                  : "الموظف يتمتع بحالة صحية جيدة بشكل عام، مع وجود سجل بسيط للحالات العارضة."}
                              </p>
                            </div>
                            <div className="grid md:grid-cols-3 gap-4">
                              <div className="p-4 border border-stone-200 rounded-xl text-center">
                                <span className="block text-2xl font-bold text-emerald-600">{(medicalConditions[emp.id] || []).length}</span>
                                <span className="text-xs text-stone-500 uppercase">حالات مرضية</span>
                              </div>
                              <div className="p-4 border border-stone-200 rounded-xl text-center">
                                <span className="block text-2xl font-bold text-stone-900">0</span>
                                <span className="text-xs text-stone-500 uppercase">فواتير طبية</span>
                              </div>
                              <div className="p-4 border border-stone-200 rounded-xl text-center">
                                <span className="block text-2xl font-bold text-stone-900">0</span>
                                <span className="text-xs text-stone-500 uppercase">حالات مزمنة</span>
                              </div>
                            </div>
                          </div>
                        </div>
                      )}
                    </div>
                  </div>
                )}
              </div>
            ))
          ) : (
            <div className="text-center py-20 bg-white border border-dashed border-stone-300 rounded-2xl text-stone-400">
              لم يتم العثور على موظفين يطابقون البحث.
            </div>
          )}
        </div>
      </main>

      {/* Add Employee Modal */}
      {isAddModalOpen && (
        <div className="fixed inset-0 bg-black/50 backdrop-blur-sm z-[100] flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl w-full max-w-md shadow-2xl overflow-hidden">
            <div className="p-6 border-b border-stone-100 flex items-center justify-between">
              <h3 className="text-xl font-bold">إضافة موظف جديد</h3>
              <button onClick={() => setIsAddModalOpen(false)} className="text-stone-400 hover:text-stone-600">×</button>
            </div>
            <form onSubmit={handleAddEmployee} className="p-6 space-y-4">
              <div>
                <label className="block text-sm font-medium text-stone-700 mb-1">الاسم الكامل</label>
                <input 
                  required
                  type="text" 
                  className="w-full px-4 py-2 border border-stone-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                  value={newEmployee.name}
                  onChange={(e) => setNewEmployee({...newEmployee, name: e.target.value})}
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-stone-700 mb-1">القسم</label>
                <input 
                  required
                  type="text" 
                  className="w-full px-4 py-2 border border-stone-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                  value={newEmployee.department}
                  onChange={(e) => setNewEmployee({...newEmployee, department: e.target.value})}
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-stone-700 mb-1">الكود الوظيفي</label>
                <input 
                  required
                  type="text" 
                  className="w-full px-4 py-2 border border-stone-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                  value={newEmployee.employee_code}
                  onChange={(e) => setNewEmployee({...newEmployee, employee_code: e.target.value})}
                />
              </div>
              <div className="flex gap-3 pt-4">
                <button type="submit" className="flex-1 bg-emerald-600 text-white py-2 rounded-lg font-bold hover:bg-emerald-700 transition-colors">حفظ</button>
                <button type="button" onClick={() => setIsAddModalOpen(false)} className="flex-1 bg-stone-100 text-stone-600 py-2 rounded-lg font-bold hover:bg-stone-200 transition-colors">إلغاء</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Add Medical Condition Modal */}
      {isAddConditionModalOpen && (
        <div className="fixed inset-0 bg-black/50 backdrop-blur-sm z-[100] flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl w-full max-w-md shadow-2xl overflow-hidden">
            <div className="p-6 border-b border-stone-100 flex items-center justify-between">
              <h3 className="text-xl font-bold">إضافة حالة مرضية لـ {selectedEmployee?.name}</h3>
              <button onClick={() => setIsAddConditionModalOpen(false)} className="text-stone-400 hover:text-stone-600">×</button>
            </div>
            <form onSubmit={handleAddCondition} className="p-6 space-y-4">
              <div>
                <label className="block text-sm font-medium text-stone-700 mb-1">اسم الحالة</label>
                <input 
                  required
                  type="text" 
                  className="w-full px-4 py-2 border border-stone-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                  value={newCondition.condition_name}
                  onChange={(e) => setNewCondition({...newCondition, condition_name: e.target.value})}
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-stone-700 mb-1">الوصف / التشخيص</label>
                <textarea 
                  className="w-full px-4 py-2 border border-stone-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                  rows={3}
                  value={newCondition.description}
                  onChange={(e) => setNewCondition({...newCondition, description: e.target.value})}
                ></textarea>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-sm font-medium text-stone-700 mb-1">من تاريخ</label>
                  <input 
                    required
                    type="date" 
                    className="w-full px-4 py-2 border border-stone-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                    value={newCondition.start_date}
                    onChange={(e) => setNewCondition({...newCondition, start_date: e.target.value})}
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-stone-700 mb-1">إلى تاريخ</label>
                  <input 
                    required
                    type="date" 
                    className="w-full px-4 py-2 border border-stone-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                    value={newCondition.end_date}
                    onChange={(e) => setNewCondition({...newCondition, end_date: e.target.value})}
                  />
                </div>
              </div>
              <div className="flex gap-3 pt-4">
                <button type="submit" className="flex-1 bg-emerald-600 text-white py-2 rounded-lg font-bold hover:bg-emerald-700 transition-colors">إضافة</button>
                <button type="button" onClick={() => setIsAddConditionModalOpen(false)} className="flex-1 bg-stone-100 text-stone-600 py-2 rounded-lg font-bold hover:bg-stone-200 transition-colors">إلغاء</button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
