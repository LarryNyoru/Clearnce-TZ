import { getSP } from './spConfig';

// List name in SharePoint
const LIST_NAME = 'Departments';

/**
 * Department item interface matching SharePoint list columns
 */
export interface IDepartment {
  Id: number;
  Title: string; // Name column (SharePoint uses Title as default)
  Description: string;
}

/**
 * Interface for creating a new Department
 */
export interface IDepartmentCreate {
  Title: string;
  Description?: string;
}

/**
 * Interface for updating a Department
 */
export interface IDepartmentUpdate {
  Title?: string;
  Description?: string;
}

/**
 * Fetch all Departments from SharePoint list
 */
export const getDepartments = async (): Promise<IDepartment[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select('Id', 'Title', 'Description')
      .orderBy('Title', true)();

    return items as IDepartment[];
  } catch (error) {
    console.error('Error fetching Departments:', error);
    throw error;
  }
};

/**
 * Fetch a single Department by ID
 */
export const getDepartmentById = async (id: number): Promise<IDepartment> => {
  try {
    const sp = getSP();
    const item = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .select('Id', 'Title', 'Description')();

    return item as IDepartment;
  } catch (error) {
    console.error(`Error fetching Department with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Create a new Department
 */
export const createDepartment = async (data: IDepartmentCreate): Promise<IDepartment> => {
  try {
    const sp = getSP();
    const result = await sp.web.lists.getByTitle(LIST_NAME).items.add({
      Title: data.Title,
      Description: data.Description || '',
    });

    // Return the created item with its ID
    return {
      Id: result.Id,
      Title: data.Title,
      Description: data.Description || '',
    };
  } catch (error) {
    console.error('Error creating Department:', error);
    throw error;
  }
};

/**
 * Update an existing Department
 */
export const updateDepartment = async (id: number, data: IDepartmentUpdate): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .update({
        ...(data.Title !== undefined && { Title: data.Title }),
        ...(data.Description !== undefined && { Description: data.Description }),
      });
  } catch (error) {
    console.error(`Error updating Department with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Delete a Department
 */
export const deleteDepartment = async (id: number): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).delete();
  } catch (error) {
    console.error(`Error deleting Department with ID ${id}:`, error);
    throw error;
  }
};
