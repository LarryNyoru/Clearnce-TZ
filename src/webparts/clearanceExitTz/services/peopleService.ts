import { getSP } from './spConfig';

export interface IPersonResult {
  name: string;
  email: string;
  loginName: string;
  imageUrl: string;
}

/**
 * Build the profile photo URL for a user based on their email.
 */
export const getProfilePhotoUrl = (email: string, siteUrl: string): string => {
  return `${siteUrl}/_layouts/15/userphoto.aspx?size=S&accountname=${encodeURIComponent(email)}`;
};

/**
 * Search for people in the tenant using SharePoint's ClientPeoplePickerSearchUser API.
 * Returns users matching the search query with profile photo URLs.
 */
export const searchPeople = async (query: string): Promise<IPersonResult[]> => {
  if (!query || query.trim().length < 2) {
    return [];
  }

  const sp = getSP();

  // Get the site URL for building photo URLs
  const webInfo = await sp.web.select('Url')();
  const siteUrl = webInfo.Url;

  const results = await sp.profiles.clientPeoplePickerSearchUser({
    AllowEmailAddresses: true,
    AllowMultipleEntities: false,
    MaximumEntitySuggestions: 10,
    QueryString: query.trim(),
    PrincipalSource: 15, // All sources
    PrincipalType: 1, // Users only
  });

  return results
    .filter((r: { EntityData?: { Email?: string } }) => r.EntityData?.Email)
    .map((r: { DisplayText?: string; EntityData?: { Email?: string }; Key?: string }) => ({
      name: r.DisplayText || '',
      email: r.EntityData?.Email || '',
      loginName: r.Key || '',
      imageUrl: getProfilePhotoUrl(r.EntityData?.Email || '', siteUrl),
    }));
};
