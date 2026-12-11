

export interface PlandayApiCredentials {
  clientId: string;
  refreshToken: string;
}

export interface Employee {
  id: number;
  firstName: string;
  lastName: string;
  email?: string;
  userName?: string;
  departmentIds?: number[];
  employeeGroupIds?: number[];
  salaryIdentifier?: string | null;
  employeeTypeId?: number;
}


export interface IdName {
    id: number;
    name: string;
}

export interface Department extends IdName {}
export interface EmployeeGroup extends IdName {}
export interface EmployeeType extends IdName {}
export interface ContractRule extends IdName {}
export interface SalaryType extends IdName {}

export interface Skill {
    id: number;
    name: string;
}

export interface Supervisor {
    id: number; // This is the record ID, not employee ID
    employeeId: number;
    name: string;
}

export interface FieldDefinition {
    id: number | string;
    originalName: string; // API key (e.g. custom_123)
    description: string; // Display name
    type: 'Text' | 'Numeric' | 'Date' | 'Boolean' | 'Dropdown';
    dropdownOptions?: string[];
}

// Payload structures for Updates
export interface UpdateEmployeePayload {
    [key: string]: any;
}

export interface UpdateWageRatePayload {
    wageType: 'HourlyRate' | 'ShiftRate';
    rate: number;
    employeeIds: number[];
    validFrom?: string;
    salaryCode?: string;
    overwriteSalaries?: boolean;
}

export interface UpdateSalaryPayload {
    salaryTypeId: number;
    hours: number;
    salary: number;
    from: string;
    salaryCode?: string;
}

export type SalaryAllocationCostType = 'NoAllocation' | 'ScheduledHours' | 'MonthlySalary' | 'BusinessDays';

export interface BusinessDaysWeekDaysWeight {
    None: 0;
    Monday: 0 | 1;
    Tuesday: 0 | 1;
    Wednesday: 0 | 1;
    Thursday: 0 | 1;
    Friday: 0 | 1;
    Saturday: 0 | 1;
    Sunday: 0 | 1;
}

export interface WeeklyDepartmentDistributionModel {
    departmentId: number;
    departmentWeight: number;
    weekDaysWeight: BusinessDaysWeekDaysWeight;
}

export interface UpdateSalaryAllocationPayload {
    costAllocation: SalaryAllocationCostType;
    dayOfMonth?: number;
    businessDays?: string[];
    businessDaysDepartment?: string;
    businessDaysDepartmentId?: number;
}

// Result status for specific update actions
export interface UpdateActionResult {
    success: boolean;
    message: string;
}

// Review Item
export interface EmployeeUpdateReview {
    employeeId: number;
    employeeName: string;
    changes: string[]; // Description of what will change
    payloads: {
        main?: UpdateEmployeePayload;
        departments?: { departments: number[], primaryDepartmentId: number | null };
        groups?: { employeeGroups: number[] };
        skills?: { skillIds: number[], userName?: string };
        contractRule?: number | null; // ID or null for unassign
        supervisor?: number | null; // RecordID or null
        pendingSupervisorName?: string; // Name to resolve after main updates
        fixedSalary?: { isDelete: boolean; data?: UpdateSalaryPayload };
        salaryAllocation?: UpdateSalaryAllocationPayload;
        groupRates?: UpdateWageRatePayload[];
        username?: string;
    };
    status?: 'pending' | 'success' | 'error' | 'partial' | 'no_updates' | 'aborted';
    resultMessage?: string;
    
    // Detailed results for each step
    results?: {
        main?: UpdateActionResult;
        username?: UpdateActionResult;
        supervisor?: UpdateActionResult;
        contract?: UpdateActionResult;
        salary?: UpdateActionResult;
        salaryAllocation?: UpdateActionResult;
        rates?: UpdateActionResult;
    };

    // Pre-flight validation errors detected during parsing
    validationErrors?: {
        supervisor?: string;
        contract?: string;
        departments?: string;
    };
}

export interface DefaultGroupRate {
    employeeGroupId: number;
    defaultWageType: 'HourlyRate' | 'ShiftRate';
    hourlyRate: number;
    shiftRate: number;
    salaryCode: string | null;
    salaryCode2: string | null;
}

export interface DefinitionCollection {
    departments: Department[];
    employeeGroups: EmployeeGroup[];
    defaultGroupRates: DefaultGroupRate[];
    employeeTypes: EmployeeType[];
    contractRules: ContractRule[];
    salaryTypes: SalaryType[];
    skills: Skill[];
    supervisors: Supervisor[];
    customFields: FieldDefinition[];
    availableSystemFields: string[]; // List of system fields actually returned by the API
    countryCodes?: string[];
    requiredFields?: string[];
}

export interface DiscrepancyItem {
    rowIndex: number;
    rowNumber: number;
    idValue: string;
    idField: string;
    idMethod: 'ID' | 'API_ID' | 'USERNAME';
    expectedEmployeeId?: number;
    expectedName: string;
    uploadedName: string;
    isSharedSalaryId?: boolean;
    sharedCandidates?: { id: number; name: string }[];
}

export interface SharedSalaryIdGroup {
    salaryId: string;
    employees: Employee[];
}

export interface SharedSalaryIdState {
    detected: boolean;
    sharedGroups: SharedSalaryIdGroup[];
    smartMatchedRowIndices: Set<number>;
    unresolvedRowIndices: Set<number>;
    salaryIdColumn?: string;
}


export interface SkippedUnmappedEmployee {
    rowIndex: number;
    rowNumber: number;
    employeeName: string;
    identifier?: string;
    rowData: Record<string, any>;
    reason: string;
}

