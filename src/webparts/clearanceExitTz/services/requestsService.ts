/**
 * Requests Service
 * Handles CRUD operations for the Requests SharePoint list
 * Note: Business_x0020_Unit and Department are lookup columns
 */

import { getSP } from './spConfig';

const LIST_NAME = 'Requests';

/**
 * Interface for Request item from SharePoint
 */
export interface IRequest {
  Id: number;
  Title: string;
  Email: string;
  // Lookup columns
  Business_x0020_UnitId: number;
  Business_x0020_Unit?: {
    Id: number;
    Title: string;
  };
  DepartmentId: number;
  Department?: {
    Id: number;
    Title: string;
  };
  // Other fields
  Company_x0020_No: string;
  Mobile_x0020_Number: string;
  Job_x0020_Title: string;
  Address: string;
  POBOX: string;
  Country: string;
  Location: string;
  Gender: string;
  Level: string;
  Date: string;
  Reason_x0020_of_x0020_Exit: string;
  Remarks: string;
  // Approvers (text fields - storing approver names/emails)
  Line_x0020_Manager_x0020_Approve: string;
  Line_x0020_Manager_x0020_Email: string;
  Staff_x0020_Shop_x0020_Approver: string;
  Sacco_x0020_Approver: string;
  Facilities_x0020_Approver: string;
  Clinic_x0020_Approver: string;
  T_x0020__x0026__x0020_E_x0020_Ap: string; // T & E Approver
  Finance_x0020_Approver: string;
  Security_x0020_Approver: string;
  HR_x0020_Business_x0020_Partner_: string;
  DBS_x0020_Approver: string;
  // Approver emails (for notification flows)
  Employee_x0020_Email: string;
  Staff_x0020_Shop_x0020_Email: string;
  Sacco_x0020_Email: string;
  Facilities_x0020_Email: string;
  Clinic_x0020_Email: string;
  T_x0026_E_x0020_Email: string;
  Finance_x0020_Email: string;
  Security_x0020_Email: string;
  HR_x0020_Email: string;
  DBS_x0020_Email: string;
  // Line Manager extra fields
  JML_x0020_Date: string;
  Files_x0020_Manuals: string;
  Tools_x0020_Keys: string;
  Company_x0020_Assets: string;
  WhatsApp_x0020_Removal: string;
  Hand_x0020_over_x0020_note: string;
  // Other approver extra fields
  Sales_x0020_Deductions: string;
  Loan_x0020_Cleared: string;
  Employee_x0020_Housed: string;
  Car_x0020_Keys: string;
  Fuel_x0020_Card: string;
  Fuel_x0020_Card_x0020_Returned: string;
  Company_x0020_Car_x0020_Keys: string;
  Medical_x0020_Loan: string;
  Medical_x0020_Card: string;
  Uniform_x0020_PPE: string;
  Credit_x0020_Card: string;
  Cash_x0020_Advances: string;
  Deleted_x0020_Concur: string;
  Card_x0020_Deactivated: string;
  Free_x0020_Issue: string;
  Staff_x0020_ID: string;
  Medical_x0020_Cards: string;
  Exit_x0020_Interview_x0020_Signe: string;
  Save_x0020_Option: string;
  Exit_x0020_Interview: string;
  JML_x0020_Reference_x0020_No: string;
  Sap_x0020_Reference_x0020_No: string;
  Deactivated_x0020_Voice_x0020_Da: string;
  Laptop_x0020_Accessories: string;
  Phone_x0020_Accessories: string;
  Mobile_x0020_Recharge: string;
  Software_x0020_Cleared: string;
  Hardware_x0020_Cleared: string;
  Laptop_x0020_Returned: string;
  // Approval Comments & Status per approver
  Line_x0020_Manager_x0020_Comment: string;
  Line_x0020_Manager_x0020_Status: string;
  Staff_x0020_Comments: string;
  Staff_x0020_Status: string;
  Sacco_x0020_Comments: string;
  Sacco_x0020_Status: string;
  Facilities_x0020_Comments: string;
  Facilities_x0020_Status: string;
  Clinic_x0020_Comments: string;
  Clinic_x0020_Status: string;
  T_x0026_E_x0020_Comments: string;
  T_x0026_E_x0020_Status: string;
  Finance_x0020_Comments: string;
  Finance_x0020_Status: string;
  Security_x0020_Comments: string;
  Security_x0020_Status: string;
  HR_x0020_Comments: string;
  HR_x0020_Status: string;
  DBS_x0020_Comments: string;
  DBS_x0020_Status: string;
  // Reroute reporting fields
  Rerouted: string;
  ReroutedBy?: {
    Id: number;
    Title: string;
    EMail?: string;
  };
  ReroutedFrom: string;
  ReroutedTo: string;
  ReroutedToName?: string;
  RerouteReason: string;
  // Status
  Status: string;
  // Metadata
  Created?: string;
  Modified?: string;
}

/**
 * Interface for creating a new Request
 * For lookup columns, we submit the ID with "Id" suffix
 */
export interface IRequestCreate {
  Title: string;
  Email: string;
  Business_x0020_UnitId: number; // Lookup ID
  Company_x0020_No: string;
  DepartmentId: number; // Lookup ID
  Mobile_x0020_Number: string;
  Job_x0020_Title: string;
  Address: string;
  POBOX: string;
  Country: string;
  Location: string;
  Gender: string;
  Level: string;
  Date: string;
  Reason_x0020_of_x0020_Exit: string;
  Remarks: string;
  // Approvers
  Line_x0020_Manager_x0020_Approve: string;
  Line_x0020_Manager_x0020_Email: string;
  Staff_x0020_Shop_x0020_Approver: string;
  Sacco_x0020_Approver: string;
  Facilities_x0020_Approver: string;
  Clinic_x0020_Approver: string;
  T_x0020__x0026__x0020_E_x0020_Ap: string;
  Finance_x0020_Approver: string;
  Security_x0020_Approver: string;
  HR_x0020_Business_x0020_Partner_: string;
  DBS_x0020_Approver: string;
  // Approver emails
  Employee_x0020_Email: string;
  Staff_x0020_Shop_x0020_Email: string;
  Sacco_x0020_Email: string;
  Facilities_x0020_Email: string;
  Clinic_x0020_Email: string;
  T_x0026_E_x0020_Email: string;
  Finance_x0020_Email: string;
  Security_x0020_Email: string;
  HR_x0020_Email: string;
  DBS_x0020_Email: string;
  // Status
  Status: string;
}

/**
 * Interface for updating a Request
 */
export interface IRequestUpdate {
  Title?: string;
  Email?: string;
  Business_x0020_UnitId?: number;
  Company_x0020_No?: string;
  DepartmentId?: number;
  Mobile_x0020_Number?: string;
  Job_x0020_Title?: string;
  Address?: string;
  POBOX?: string;
  Country?: string;
  Location?: string;
  Gender?: string;
  Level?: string;
  Date?: string;
  Reason_x0020_of_x0020_Exit?: string;
  Remarks?: string;
  Line_x0020_Manager_x0020_Approve?: string;
  Line_x0020_Manager_x0020_Email?: string;
  Staff_x0020_Shop_x0020_Approver?: string;
  Sacco_x0020_Approver?: string;
  Facilities_x0020_Approver?: string;
  Clinic_x0020_Approver?: string;
  T_x0020__x0026__x0020_E_x0020_Ap?: string;
  Finance_x0020_Approver?: string;
  Security_x0020_Approver?: string;
  HR_x0020_Business_x0020_Partner_?: string;
  DBS_x0020_Approver?: string;
  Employee_x0020_Email?: string;
  Staff_x0020_Shop_x0020_Email?: string;
  Sacco_x0020_Email?: string;
  Facilities_x0020_Email?: string;
  Clinic_x0020_Email?: string;
  T_x0026_E_x0020_Email?: string;
  Finance_x0020_Email?: string;
  Security_x0020_Email?: string;
  HR_x0020_Email?: string;
  DBS_x0020_Email?: string;
  // Line Manager extra fields
  JML_x0020_Date?: string;
  Files_x0020_Manuals?: string;
  Tools_x0020_Keys?: string;
  Company_x0020_Assets?: string;
  WhatsApp_x0020_Removal?: string;
  Hand_x0020_over_x0020_note?: string;
  // Other approver extra fields
  Sales_x0020_Deductions?: string;
  Loan_x0020_Cleared?: string;
  Employee_x0020_Housed?: string;
  Car_x0020_Keys?: string;
  Fuel_x0020_Card?: string;
  Fuel_x0020_Card_x0020_Returned?: string;
  Company_x0020_Car_x0020_Keys?: string;
  Medical_x0020_Loan?: string;
  Medical_x0020_Card?: string;
  Uniform_x0020_PPE?: string;
  Credit_x0020_Card?: string;
  Cash_x0020_Advances?: string;
  Deleted_x0020_Concur?: string;
  Card_x0020_Deactivated?: string;
  Free_x0020_Issue?: string;
  Staff_x0020_ID?: string;
  Medical_x0020_Cards?: string;
  Exit_x0020_Interview_x0020_Signe?: string;
  Save_x0020_Option?: string;
  Exit_x0020_Interview?: string;
  JML_x0020_Reference_x0020_No?: string;
  Sap_x0020_Reference_x0020_No?: string;
  Deactivated_x0020_Voice_x0020_Da?: string;
  Laptop_x0020_Accessories?: string;
  Phone_x0020_Accessories?: string;
  Mobile_x0020_Recharge?: string;
  Software_x0020_Cleared?: string;
  Hardware_x0020_Cleared?: string;
  Laptop_x0020_Returned?: string;
  // Approval Comments & Status
  Line_x0020_Manager_x0020_Comment?: string;
  Line_x0020_Manager_x0020_Status?: string;
  Staff_x0020_Comments?: string;
  Staff_x0020_Status?: string;
  Sacco_x0020_Comments?: string;
  Sacco_x0020_Status?: string;
  Facilities_x0020_Comments?: string;
  Facilities_x0020_Status?: string;
  Clinic_x0020_Comments?: string;
  Clinic_x0020_Status?: string;
  T_x0026_E_x0020_Comments?: string;
  T_x0026_E_x0020_Status?: string;
  Finance_x0020_Comments?: string;
  Finance_x0020_Status?: string;
  Security_x0020_Comments?: string;
  Security_x0020_Status?: string;
  HR_x0020_Comments?: string;
  HR_x0020_Status?: string;
  DBS_x0020_Comments?: string;
  DBS_x0020_Status?: string;
  Rerouted?: string;
  ReroutedById?: number;
  ReroutedFrom?: string;
  ReroutedTo?: string;
  ReroutedToName?: string;
  RerouteReason?: string;
  Status?: string;
}

// All select fields used by query functions
const SELECT_FIELDS = [
  'Id',
  'Title',
  'Email',
  'Business_x0020_UnitId',
  'Business_x0020_Unit/Id',
  'Business_x0020_Unit/Title',
  'Company_x0020_No',
  'DepartmentId',
  'Department/Id',
  'Department/Title',
  'Mobile_x0020_Number',
  'Job_x0020_Title',
  'Address',
  'POBOX',
  'Country',
  'Location',
  'Gender',
  'Level',
  'Date',
  'Reason_x0020_of_x0020_Exit',
  'Remarks',
  'Line_x0020_Manager_x0020_Approve',
  'Line_x0020_Manager_x0020_Email',
  'Staff_x0020_Shop_x0020_Approver',
  'Sacco_x0020_Approver',
  'Facilities_x0020_Approver',
  'Clinic_x0020_Approver',
  'T_x0020__x0026__x0020_E_x0020_Ap',
  'Finance_x0020_Approver',
  'Security_x0020_Approver',
  'HR_x0020_Business_x0020_Partner_',
  'DBS_x0020_Approver',
  'Employee_x0020_Email',
  'Staff_x0020_Shop_x0020_Email',
  'Sacco_x0020_Email',
  'Facilities_x0020_Email',
  'Clinic_x0020_Email',
  'T_x0026_E_x0020_Email',
  'Finance_x0020_Email',
  'Security_x0020_Email',
  'HR_x0020_Email',
  'DBS_x0020_Email',
  'JML_x0020_Date',
  'Files_x0020_Manuals',
  'Tools_x0020_Keys',
  'Company_x0020_Assets',
  'WhatsApp_x0020_Removal',
  'Hand_x0020_over_x0020_note',
  'Sales_x0020_Deductions',
  'Loan_x0020_Cleared',
  'Employee_x0020_Housed',
  'Car_x0020_Keys',
  'Fuel_x0020_Card',
  'Fuel_x0020_Card_x0020_Returned',
  'Company_x0020_Car_x0020_Keys',
  'Medical_x0020_Loan',
  'Medical_x0020_Card',
  'Uniform_x0020_PPE',
  'Credit_x0020_Card',
  'Cash_x0020_Advances',
  'Deleted_x0020_Concur',
  'Card_x0020_Deactivated',
  'Free_x0020_Issue',
  'Staff_x0020_ID',
  'Medical_x0020_Cards',
  'Exit_x0020_Interview_x0020_Signe',
  'Save_x0020_Option',
  'Exit_x0020_Interview',
  'JML_x0020_Reference_x0020_No',
  'Sap_x0020_Reference_x0020_No',
  'Deactivated_x0020_Voice_x0020_Da',
  'Laptop_x0020_Accessories',
  'Phone_x0020_Accessories',
  'Mobile_x0020_Recharge',
  'Software_x0020_Cleared',
  'Hardware_x0020_Cleared',
  'Laptop_x0020_Returned',
  'Line_x0020_Manager_x0020_Comment',
  'Line_x0020_Manager_x0020_Status',
  'Staff_x0020_Comments',
  'Staff_x0020_Status',
  'Sacco_x0020_Comments',
  'Sacco_x0020_Status',
  'Facilities_x0020_Comments',
  'Facilities_x0020_Status',
  'Clinic_x0020_Comments',
  'Clinic_x0020_Status',
  'T_x0026_E_x0020_Comments',
  'T_x0026_E_x0020_Status',
  'Finance_x0020_Comments',
  'Finance_x0020_Status',
  'Security_x0020_Comments',
  'Security_x0020_Status',
  'HR_x0020_Comments',
  'HR_x0020_Status',
  'DBS_x0020_Comments',
  'DBS_x0020_Status',
  'Rerouted',
  'ReroutedBy/Id',
  'ReroutedBy/Title',
  'ReroutedBy/EMail',
  'ReroutedFrom',
  'ReroutedTo',
  'ReroutedToName',
  'RerouteReason',
  'Status',
  'Created',
  'Modified',
];

// Minimal fields needed by My Requests page (kept short to avoid URL length limits)
const MY_REQUESTS_SELECT_FIELDS = [
  'Id',
  'Title',
  'Email',
  'Business_x0020_UnitId',
  'Business_x0020_Unit/Title',
  'DepartmentId',
  'Department/Title',
  'Company_x0020_No',
  'Mobile_x0020_Number',
  'Job_x0020_Title',
  'Address',
  'POBOX',
  'Country',
  'Location',
  'Gender',
  'Level',
  'Date',
  'Reason_x0020_of_x0020_Exit',
  'Remarks',
  'Line_x0020_Manager_x0020_Approve',
  'Staff_x0020_Shop_x0020_Approver',
  'Sacco_x0020_Approver',
  'Facilities_x0020_Approver',
  'Clinic_x0020_Approver',
  'T_x0020__x0026__x0020_E_x0020_Ap',
  'Finance_x0020_Approver',
  'Security_x0020_Approver',
  'HR_x0020_Business_x0020_Partner_',
  'DBS_x0020_Approver',
  'Line_x0020_Manager_x0020_Status',
  'Staff_x0020_Status',
  'Sacco_x0020_Status',
  'Facilities_x0020_Status',
  'Clinic_x0020_Status',
  'T_x0026_E_x0020_Status',
  'Finance_x0020_Status',
  'Security_x0020_Status',
  'HR_x0020_Status',
  'DBS_x0020_Status',
  'Status',
  'Created',
  'Modified',
];

// Fields needed by Approvals and HR Advisors screens
const APPROVALS_REQUESTS_SELECT_FIELDS = [
  'Id',
  'Title',
  'Email',
  'Business_x0020_UnitId',
  'Business_x0020_Unit/Id',
  'Business_x0020_Unit/Title',
  'DepartmentId',
  'Department/Id',
  'Department/Title',
  'Company_x0020_No',
  'Mobile_x0020_Number',
  'Job_x0020_Title',
  'Address',
  'POBOX',
  'Country',
  'Location',
  'Gender',
  'Level',
  'Date',
  'Reason_x0020_of_x0020_Exit',
  'Remarks',
  'Line_x0020_Manager_x0020_Approve',
  'Staff_x0020_Shop_x0020_Approver',
  'Sacco_x0020_Approver',
  'Facilities_x0020_Approver',
  'Clinic_x0020_Approver',
  'T_x0020__x0026__x0020_E_x0020_Ap',
  'Finance_x0020_Approver',
  'Security_x0020_Approver',
  'HR_x0020_Business_x0020_Partner_',
  'DBS_x0020_Approver',
  'Line_x0020_Manager_x0020_Comment',
  'Line_x0020_Manager_x0020_Status',
  'Staff_x0020_Comments',
  'Staff_x0020_Status',
  'Sacco_x0020_Comments',
  'Sacco_x0020_Status',
  'Facilities_x0020_Comments',
  'Facilities_x0020_Status',
  'Clinic_x0020_Comments',
  'Clinic_x0020_Status',
  'T_x0026_E_x0020_Comments',
  'T_x0026_E_x0020_Status',
  'Finance_x0020_Comments',
  'Finance_x0020_Status',
  'Security_x0020_Comments',
  'Security_x0020_Status',
  'HR_x0020_Comments',
  'HR_x0020_Status',
  'DBS_x0020_Comments',
  'DBS_x0020_Status',
  'JML_x0020_Date',
  'Files_x0020_Manuals',
  'Tools_x0020_Keys',
  'Company_x0020_Assets',
  'WhatsApp_x0020_Removal',
  'Hand_x0020_over_x0020_note',
  'Sales_x0020_Deductions',
  'Loan_x0020_Cleared',
  'Employee_x0020_Housed',
  'Car_x0020_Keys',
  'Fuel_x0020_Card',
  'Fuel_x0020_Card_x0020_Returned',
  'Company_x0020_Car_x0020_Keys',
  'Medical_x0020_Loan',
  'Medical_x0020_Card',
  'Uniform_x0020_PPE',
  'Credit_x0020_Card',
  'Cash_x0020_Advances',
  'Deleted_x0020_Concur',
  'Card_x0020_Deactivated',
  'Free_x0020_Issue',
  'Staff_x0020_ID',
  'Medical_x0020_Cards',
  'Exit_x0020_Interview_x0020_Signe',
  'Save_x0020_Option',
  'Exit_x0020_Interview',
  'JML_x0020_Reference_x0020_No',
  'Sap_x0020_Reference_x0020_No',
  'Deactivated_x0020_Voice_x0020_Da',
  'Laptop_x0020_Accessories',
  'Phone_x0020_Accessories',
  'Mobile_x0020_Recharge',
  'Software_x0020_Cleared',
  'Hardware_x0020_Cleared',
  'Laptop_x0020_Returned',
  'Status',
  'Created',
];

/**
 * Get all requests from SharePoint list
 * Expands lookup columns to get display values
 */
export const getRequests = async (): Promise<IRequest[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select(...APPROVALS_REQUESTS_SELECT_FIELDS)
      .expand('Business_x0020_Unit', 'Department')
      .orderBy('Created', false)();

    return items as IRequest[];
  } catch (error) {
    console.error('Error fetching Requests:', error);
    throw error;
  }
};

/**
 * Get requests created by the current user
 */
export const getMyRequests = async (): Promise<IRequest[]> => {
  try {
    const sp = getSP();
    const currentUser = await sp.web.currentUser.select('Id')();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select(...MY_REQUESTS_SELECT_FIELDS)
      .expand('Business_x0020_Unit', 'Department')
      .filter(`AuthorId eq ${currentUser.Id}`)
      .orderBy('Created', false)();

    return items as IRequest[];
  } catch (error) {
    console.error('Error fetching user requests:', error);
    throw error;
  }
};

/**
 * Get a single request by ID
 */
export const getRequestById = async (id: number): Promise<IRequest> => {
  try {
    const sp = getSP();
    const item = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .select(...SELECT_FIELDS)
      .expand('Business_x0020_Unit', 'Department', 'ReroutedBy')();

    return item as IRequest;
  } catch (error) {
    console.error(`Error fetching Request with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Create a new request
 * Note: For lookup columns, we submit the ID (e.g., Business_x0020_UnitId)
 */
export const createRequest = async (request: IRequestCreate): Promise<IRequest> => {
  try {
    const sp = getSP();
    const result = await sp.web.lists.getByTitle(LIST_NAME).items.add({
      Title: request.Title,
      Email: request.Email,
      Business_x0020_UnitId: request.Business_x0020_UnitId,
      Company_x0020_No: request.Company_x0020_No,
      DepartmentId: request.DepartmentId,
      Mobile_x0020_Number: request.Mobile_x0020_Number,
      Job_x0020_Title: request.Job_x0020_Title,
      Address: request.Address,
      POBOX: request.POBOX,
      Country: request.Country,
      Location: request.Location,
      Gender: request.Gender,
      Level: request.Level,
      Date: request.Date,
      Reason_x0020_of_x0020_Exit: request.Reason_x0020_of_x0020_Exit,
      Remarks: request.Remarks,
      Line_x0020_Manager_x0020_Approve: request.Line_x0020_Manager_x0020_Approve,
      Line_x0020_Manager_x0020_Email: request.Line_x0020_Manager_x0020_Email,
      Staff_x0020_Shop_x0020_Approver: request.Staff_x0020_Shop_x0020_Approver,
      Sacco_x0020_Approver: request.Sacco_x0020_Approver,
      Facilities_x0020_Approver: request.Facilities_x0020_Approver,
      Clinic_x0020_Approver: request.Clinic_x0020_Approver,
      T_x0020__x0026__x0020_E_x0020_Ap: request.T_x0020__x0026__x0020_E_x0020_Ap,
      Finance_x0020_Approver: request.Finance_x0020_Approver,
      Security_x0020_Approver: request.Security_x0020_Approver,
      HR_x0020_Business_x0020_Partner_: request.HR_x0020_Business_x0020_Partner_,
      DBS_x0020_Approver: request.DBS_x0020_Approver,
      Employee_x0020_Email: request.Employee_x0020_Email,
      Staff_x0020_Shop_x0020_Email: request.Staff_x0020_Shop_x0020_Email,
      Sacco_x0020_Email: request.Sacco_x0020_Email,
      Facilities_x0020_Email: request.Facilities_x0020_Email,
      Clinic_x0020_Email: request.Clinic_x0020_Email,
      T_x0026_E_x0020_Email: request.T_x0026_E_x0020_Email,
      Finance_x0020_Email: request.Finance_x0020_Email,
      Security_x0020_Email: request.Security_x0020_Email,
      HR_x0020_Email: request.HR_x0020_Email,
      DBS_x0020_Email: request.DBS_x0020_Email,
      Status: request.Status,
    });

    return result as IRequest;
  } catch (error) {
    console.error('Error creating Request:', error);
    throw error;
  }
};

/**
 * Update an existing request — accepts a partial record of any updatable fields
 */
export const updateRequest = async (id: number, request: IRequestUpdate): Promise<void> => {
  try {
    const sp = getSP();
    const updateData: Record<string, unknown> = {};

    // Dynamically build update payload from non-undefined fields
    for (const key in request) {
      if (!Object.prototype.hasOwnProperty.call(request, key)) continue;
      const value = request[key as keyof IRequestUpdate];
      if (value !== undefined) {
        updateData[key] = value;
      }
    }

    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).update(updateData);
  } catch (error) {
    console.error(`Error updating Request with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Delete a request
 */
export const deleteRequest = async (id: number): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).delete();
  } catch (error) {
    console.error(`Error deleting Request with ID ${id}:`, error);
    throw error;
  }
};
