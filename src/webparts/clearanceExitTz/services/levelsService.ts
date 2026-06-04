import { getSP } from './spConfig';

const LIST_NAME = 'levels';

export interface ILevel {
  Id: number;
  Title: string;
  Description: string;
}

export interface ILevelCreate {
  Title: string;
  Description?: string;
}

export interface ILevelUpdate {
  Title?: string;
  Description?: string;
}

export const getLevels = async (): Promise<ILevel[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select('Id', 'Title', 'Description')
      .orderBy('Title', true)();

    return items as ILevel[];
  } catch (error) {
    console.error('Error fetching Levels:', error);
    throw error;
  }
};

export const createLevel = async (data: ILevelCreate): Promise<ILevel> => {
  try {
    const sp = getSP();
    const result = await sp.web.lists.getByTitle(LIST_NAME).items.add({
      Title: data.Title,
      Description: data.Description || '',
    });

    return {
      Id: result.Id,
      Title: data.Title,
      Description: data.Description || '',
    };
  } catch (error) {
    console.error('Error creating Level:', error);
    throw error;
  }
};

export const updateLevel = async (id: number, data: ILevelUpdate): Promise<void> => {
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
    console.error(`Error updating Level with ID ${id}:`, error);
    throw error;
  }
};

export const deleteLevel = async (id: number): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).delete();
  } catch (error) {
    console.error(`Error deleting Level with ID ${id}:`, error);
    throw error;
  }
};
