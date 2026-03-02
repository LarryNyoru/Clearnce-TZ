import { getSP } from './spConfig';

// List name in SharePoint
const LIST_NAME = 'Approver Roles';

/**
 * Role type to distinguish between managerial and approver roles
 */
export type RoleType = 'Managerial' | 'Approver';

/**
 * Approver Role item interface matching SharePoint list columns
 */
export interface IApproverRole {
  Id: number;
  Title: string; // Role name (SharePoint uses Title as default)
  Description: string;
  RoleType: RoleType;
}

/**
 * Interface for creating a new Approver Role
 */
export interface IApproverRoleCreate {
  Title: string;
  Description?: string;
  RoleType: RoleType;
}

/**
 * Interface for updating an Approver Role
 */
export interface IApproverRoleUpdate {
  Title?: string;
  Description?: string;
  RoleType?: RoleType;
}

/**
 * Fetch all Approver Roles from SharePoint list
 */
export const getApproverRoles = async (): Promise<IApproverRole[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select('Id', 'Title', 'Description', 'RoleType')
      .orderBy('Title', true)();

    return items as IApproverRole[];
  } catch (error) {
    console.error('Error fetching Approver Roles:', error);
    throw error;
  }
};

/**
 * Fetch Approver Roles filtered by type
 */
export const getApproverRolesByType = async (roleType: RoleType): Promise<IApproverRole[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select('Id', 'Title', 'Description', 'RoleType')
      .filter(`RoleType eq '${roleType}'`)
      .orderBy('Title', true)();

    return items as IApproverRole[];
  } catch (error) {
    console.error(`Error fetching ${roleType} Roles:`, error);
    throw error;
  }
};

/**
 * Fetch a single Approver Role by ID
 */
export const getApproverRoleById = async (id: number): Promise<IApproverRole> => {
  try {
    const sp = getSP();
    const item = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .select('Id', 'Title', 'Description', 'RoleType')();

    return item as IApproverRole;
  } catch (error) {
    console.error(`Error fetching Approver Role with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Create a new Approver Role
 */
export const createApproverRole = async (data: IApproverRoleCreate): Promise<IApproverRole> => {
  try {
    const sp = getSP();
    const result = await sp.web.lists.getByTitle(LIST_NAME).items.add({
      Title: data.Title,
      Description: data.Description || '',
      RoleType: data.RoleType,
    });

    return {
      Id: result.Id,
      Title: data.Title,
      Description: data.Description || '',
      RoleType: data.RoleType,
    };
  } catch (error) {
    console.error('Error creating Approver Role:', error);
    throw error;
  }
};

/**
 * Update an existing Approver Role
 */
export const updateApproverRole = async (id: number, data: IApproverRoleUpdate): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .update({
        ...(data.Title !== undefined && { Title: data.Title }),
        ...(data.Description !== undefined && { Description: data.Description }),
        ...(data.RoleType !== undefined && { RoleType: data.RoleType }),
      });
  } catch (error) {
    console.error(`Error updating Approver Role with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Delete an Approver Role
 */
export const deleteApproverRole = async (id: number): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).delete();
  } catch (error) {
    console.error(`Error deleting Approver Role with ID ${id}:`, error);
    throw error;
  }
};
