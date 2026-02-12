import { getSP } from './spConfig';

// List name in SharePoint
const LIST_NAME = 'Business Units';

/**
 * Business Unit item interface matching SharePoint list columns
 */
export interface IBusinessUnit {
  Id: number;
  Title: string; // Name column (SharePoint uses Title as default)
  Description: string;
}

/**
 * Interface for creating a new Business Unit
 */
export interface IBusinessUnitCreate {
  Title: string;
  Description?: string;
}

/**
 * Interface for updating a Business Unit
 */
export interface IBusinessUnitUpdate {
  Title?: string;
  Description?: string;
}

/**
 * Fetch all Business Units from SharePoint list
 */
export const getBusinessUnits = async (): Promise<IBusinessUnit[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select('Id', 'Title', 'Description')
      .orderBy('Title', true)();

    return items as IBusinessUnit[];
  } catch (error) {
    console.error('Error fetching Business Units:', error);
    throw error;
  }
};

/**
 * Fetch a single Business Unit by ID
 */
export const getBusinessUnitById = async (id: number): Promise<IBusinessUnit> => {
  try {
    const sp = getSP();
    const item = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .select('Id', 'Title', 'Description')();

    return item as IBusinessUnit;
  } catch (error) {
    console.error(`Error fetching Business Unit with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Create a new Business Unit
 */
export const createBusinessUnit = async (data: IBusinessUnitCreate): Promise<IBusinessUnit> => {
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
    console.error('Error creating Business Unit:', error);
    throw error;
  }
};

/**
 * Update an existing Business Unit
 */
export const updateBusinessUnit = async (id: number, data: IBusinessUnitUpdate): Promise<void> => {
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
    console.error(`Error updating Business Unit with ID ${id}:`, error);
    throw error;
  }
};

/**
 * Delete a Business Unit
 */
export const deleteBusinessUnit = async (id: number): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).delete();
  } catch (error) {
    console.error(`Error deleting Business Unit with ID ${id}:`, error);
    throw error;
  }
};
