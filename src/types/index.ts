
export interface Employee {
  id: string;
  name: string;
  department: string;
  employee_code: string;
  created_at: string;
}

export interface MedicalCondition {
  id: string;
  employee_id: string;
  condition_name: string;
  description: string;
  start_date: string;
  end_date: string;
  created_at: string;
}

export interface MedicalInvoice {
  id: string;
  employee_id: string;
  amount: number;
  date: string;
  description: string;
  created_at: string;
}

export interface ChronicCondition {
  id: string;
  employee_id: string;
  condition_name: string;
  notes: string;
  created_at: string;
}
