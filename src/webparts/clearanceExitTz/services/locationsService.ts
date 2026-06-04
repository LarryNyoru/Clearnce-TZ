import { getSP } from './spConfig';

const LIST_NAME = 'Locations';

export interface ILocation {
  Id: number;
  Title: string;
}

export interface ILocationCreate {
  Title: string;
}

export interface ILocationUpdate {
  Title?: string;
}

export const getLocations = async (): Promise<ILocation[]> => {
  try {
    const sp = getSP();
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.select('Id', 'Title')
      .orderBy('Title', true)();

    return items as ILocation[];
  } catch (error) {
    console.error('Error fetching Locations:', error);
    throw error;
  }
};

export const createLocation = async (data: ILocationCreate): Promise<ILocation> => {
  try {
    const sp = getSP();
    const result = await sp.web.lists.getByTitle(LIST_NAME).items.add({
      Title: data.Title,
    });

    return {
      Id: result.Id,
      Title: data.Title,
    };
  } catch (error) {
    console.error('Error creating Location:', error);
    throw error;
  }
};

export const updateLocation = async (id: number, data: ILocationUpdate): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .update({
        ...(data.Title !== undefined && { Title: data.Title }),
      });
  } catch (error) {
    console.error(`Error updating Location with ID ${id}:`, error);
    throw error;
  }
};

export const deleteLocation = async (id: number): Promise<void> => {
  try {
    const sp = getSP();
    await sp.web.lists.getByTitle(LIST_NAME).items.getById(id).delete();
  } catch (error) {
    console.error(`Error deleting Location with ID ${id}:`, error);
    throw error;
  }
};
