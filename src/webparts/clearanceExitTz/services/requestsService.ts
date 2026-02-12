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
  Country: string;
  Date: string;
  Remarks: string;
  // Approvers (text fields - storing approver names/emails)
  Line_x0020_Manager_x0020_Approve: string;
  Staff_x0020_Shop_x0020_Approver: string;
  Sacco_x0020_Approver: string;
  Facilities_x0020_Approver: string;
  Clinic_x0020_Approver: string;
  T_x0020__x0026__x0020_E_x0020_Ap: string; // T & E Approver
  Finance_x0020_Approver: string;
  Security_x0020_Approver: string;
  HR_x0020_Business_x0020_Partner_: string;
  DBS_x0020_Approver: string;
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
  Country: string;
  Date: string;
  Remarks: string;
  // Approvers
  Line_x0020_Manager_x0020_Approve: string;
  Staff_x0020_Shop_x0020_Approver: string;
  Sacco_x0020_Approver: string;
  Facilities_x0020_Approver: string;
  Clinic_x0020_Approver: string;
  T_x0020__x0026__x0020_E_x0020_Ap: string;
  Finance_x0020_Approver: string;
  Security_x0020_Approver: string;
  HR_x0020_Business_x0020_Partner_: string;
  DBS_x0020_Approver: string;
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
  Country?: string;
  Date?: string;
  Remarks?: string;
  Line_x0020_Manager_x0020_Approve?: string;
  Staff_x0020_Shop_x0020_Approver?: string;
  Sacco_x0020_Approver?: string;
  Facilities_x0020_Approver?: string;
  Clinic_x0020_Approver?: string;
  T_x0020__x0026__x0020_E_x0020_Ap?: string;
  Finance_x0020_Approver?: string;
  Security_x0020_Approver?: string;
  HR_x0020_Business_x0020_Partner_?: string;
  DBS_x0020_Approver?: string;
  Status?: string;
}

/**
 * Get all requests from SharePoint list
 * Expands lookup columns to get display values
 */
export const getRequests = async (): Promise<IRequest[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select(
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
        'Country',
        'Date',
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
        'Status',
        'Created',
        'Modified'
      )
      .expand('Business_x0020_Unit', 'Department')
      .orderBy('Created', false)();

    return items as IRequest[];
  } catch (error) {
    console.error('Error fetching Requests:', error);
    throw error;
  }
};

/**
 * Get requests for the current user
 */
export const getMyRequests = async (userEmail: string): Promise<IRequest[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select(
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
        'Country',
        'Date',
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
        'Status',
        'Created',
        'Modified'
      )
      .expand('Business_x0020_Unit', 'Department')
      .filter(`Email eq '${userEmail}'`)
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
      .select(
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
        'Country',
        'Date',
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
        'Status',
        'Created',
        'Modified'
      )
      .expand('Business_x0020_Unit', 'Department')();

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
      Country: request.Country,
      Date: request.Date,
      Remarks: request.Remarks,
      Line_x0020_Manager_x0020_Approve: request.Line_x0020_Manager_x0020_Approve,
      Staff_x0020_Shop_x0020_Approver: request.Staff_x0020_Shop_x0020_Approver,
      Sacco_x0020_Approver: request.Sacco_x0020_Approver,
      Facilities_x0020_Approver: request.Facilities_x0020_Approver,
      Clinic_x0020_Approver: request.Clinic_x0020_Approver,
      T_x0020__x0026__x0020_E_x0020_Ap: request.T_x0020__x0026__x0020_E_x0020_Ap,
      Finance_x0020_Approver: request.Finance_x0020_Approver,
      Security_x0020_Approver: request.Security_x0020_Approver,
      HR_x0020_Business_x0020_Partner_: request.HR_x0020_Business_x0020_Partner_,
      DBS_x0020_Approver: request.DBS_x0020_Approver,
      Status: request.Status,
    });

    return result as IRequest;
  } catch (error) {
    console.error('Error creating Request:', error);
    throw error;
  }
};

/**
 * Update an existing request
 */
export const updateRequest = async (id: number, request: IRequestUpdate): Promise<void> => {
  try {
    const sp = getSP();

    // Build update object, only including provided fields
    const updateData: Record<string, unknown> = {};

    if (request.Title !== undefined) updateData.Title = request.Title;
    if (request.Email !== undefined) updateData.Email = request.Email;
    if (request.Business_x0020_UnitId !== undefined)
      updateData.Business_x0020_UnitId = request.Business_x0020_UnitId;
    if (request.Company_x0020_No !== undefined)
      updateData.Company_x0020_No = request.Company_x0020_No;
    if (request.DepartmentId !== undefined) updateData.DepartmentId = request.DepartmentId;
    if (request.Mobile_x0020_Number !== undefined)
      updateData.Mobile_x0020_Number = request.Mobile_x0020_Number;
    if (request.Country !== undefined) updateData.Country = request.Country;
    if (request.Date !== undefined) updateData.Date = request.Date;
    if (request.Remarks !== undefined) updateData.Remarks = request.Remarks;
    if (request.Line_x0020_Manager_x0020_Approve !== undefined)
      updateData.Line_x0020_Manager_x0020_Approve = request.Line_x0020_Manager_x0020_Approve;
    if (request.Staff_x0020_Shop_x0020_Approver !== undefined)
      updateData.Staff_x0020_Shop_x0020_Approver = request.Staff_x0020_Shop_x0020_Approver;
    if (request.Sacco_x0020_Approver !== undefined)
      updateData.Sacco_x0020_Approver = request.Sacco_x0020_Approver;
    if (request.Facilities_x0020_Approver !== undefined)
      updateData.Facilities_x0020_Approver = request.Facilities_x0020_Approver;
    if (request.Clinic_x0020_Approver !== undefined)
      updateData.Clinic_x0020_Approver = request.Clinic_x0020_Approver;
    if (request.T_x0020__x0026__x0020_E_x0020_Ap !== undefined)
      updateData.T_x0020__x0026__x0020_E_x0020_Ap = request.T_x0020__x0026__x0020_E_x0020_Ap;
    if (request.Finance_x0020_Approver !== undefined)
      updateData.Finance_x0020_Approver = request.Finance_x0020_Approver;
    if (request.Security_x0020_Approver !== undefined)
      updateData.Security_x0020_Approver = request.Security_x0020_Approver;
    if (request.HR_x0020_Business_x0020_Partner_ !== undefined)
      updateData.HR_x0020_Business_x0020_Partner_ = request.HR_x0020_Business_x0020_Partner_;
    if (request.DBS_x0020_Approver !== undefined)
      updateData.DBS_x0020_Approver = request.DBS_x0020_Approver;
    if (request.Status !== undefined) updateData.Status = request.Status;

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
