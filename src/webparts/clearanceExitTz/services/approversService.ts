/**
 * Approvers Service
 * Handles CRUD operations for the Approvers SharePoint list
 * Note: Role is a lookup column referencing the "Approver Roles" list
 */

import { getSP } from './spConfig';

const LIST_NAME = 'Approver List';

/**
 * Interface for Approver item from SharePoint
 * Role is a lookup column, so we get RoleId and expanded Role object
 */
export interface IApprover {
  Id: number;
  Title: string; // Approver name
  Email: string;
  RoleId: number; // Lookup column ID
  Role?: {
    Id: number;
    Title: string;
  };
}

/**
 * Interface for creating a new Approver
 * For lookup columns, we submit the ID with "Id" suffix
 */
export interface IApproverCreate {
  Title: string;
  Email: string;
  RoleId: number; // Submit the lookup ID
}

/**
 * Interface for updating an Approver
 */
export interface IApproverUpdate {
  Title?: string;
  Email?: string;
  RoleId?: number;
}

/**
 * Get all approvers from SharePoint list
 * Expands the Role lookup to get the role title
 */
export const getApprovers = async (): Promise<IApprover[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select('Id', 'Title', 'Email', 'RoleId', 'Role/Id', 'Role/Title')
      .expand('Role')
      .orderBy('Title', true)();

    return items as IApprover[];
  } catch (error) {
    console.error('Error fetching Approvers:', error);
    throw error;
  }
};

/**
 * Get a single approver by ID
 */
export const getApproverById = async (id: number): Promise<IApprover> => {
  try {
    const sp = getSP();
    const item = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .select('Id', 'Title', 'Email', 'RoleId', 'Role/Id', 'Role/Title')
      .expand('Role')();

    return item as IApprover;
  } catch (error) {
    console.error(`Error fetching Approver with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Create a new approver
 * Note: For lookup column, we submit RoleId (not Role)
 */
export const createApprover = async (approver: IApproverCreate): Promise<IApprover> => {
  try {
    const sp = getSP();
    const result = await sp.web.lists.getByTitle(LIST_NAME).items.add({
      Title: approver.Title,
      Email: approver.Email,
      RoleId: approver.RoleId, // Lookup column - submit ID
    });

    return result as IApprover;
  } catch (error) {
    console.error('Error creating Approver:', error);
    throw error;
  }
};

/**
 * Update an existing approver
 */
export const updateApprover = async (id: number, approver: IApproverUpdate): Promise<void> => {
  try {
    const sp = getSP();

    // Build update object, only including provided fields
    const updateData: Record<string, unknown> = {};
    if (approver.Title !== undefined) updateData.Title = approver.Title;
    if (approver.Email !== undefined) updateData.Email = approver.Email;
    if (approver.RoleId !== undefined) updateData.RoleId = approver.RoleId;

    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).update(updateData);
  } catch (error) {
    console.error(`Error updating Approver with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Delete an approver
 */
export const deleteApprover = async (id: number): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).delete();
  } catch (error) {
    console.error(`Error deleting Approver with ID ${id}:`, error);
    throw error;
  }
};
