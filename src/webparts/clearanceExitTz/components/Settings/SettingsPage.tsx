import {
  makeStyles,
  tokens,
  Text,
  Button,
  Table,
  TableHeader,
  TableRow,
  TableHeaderCell,
  TableBody,
  TableCell,
  Input,
  Field,
  Spinner,
  MessageBar,
  MessageBarBody,
  MessageBarTitle,
  Tab,
  TabList,
} from '@fluentui/react-components';
import type { SelectTabEvent, SelectTabData } from '@fluentui/react-components';
import {
  OrganizationRegular,
  BuildingRegular,
  PeopleTeamRegular,
  PersonTagRegular,
  ArrowLeftRegular,
  AddRegular,
  EditRegular,
  DeleteRegular,
  EyeRegular,
  ChevronLeftRegular,
  ChevronRightRegular,
  SearchRegular,
  DismissCircleRegular,
} from '@fluentui/react-icons';

import * as React from 'react';

import {
  searchPeople,
  getBusinessUnits,
  createBusinessUnit,
  updateBusinessUnit,
  deleteBusinessUnit,
  getApproverRolesByType,
  createApproverRole,
  updateApproverRole,
  deleteApproverRole,
  getDepartments,
  createDepartment,
  updateDepartment,
  deleteDepartment,
  getLocations,
  createLocation,
  updateLocation,
  deleteLocation,
  getLevels,
  createLevel,
  updateLevel,
  deleteLevel,
  getApprovers,
  createApprover,
  updateApprover,
  deleteApprover,
} from '../../services';
import type {
  IPersonResult,
  IBusinessUnit,
  IDepartment,
  ILocation,
  ILevel,
  IApproverRole,
  IApprover,
  RoleType,
} from '../../services';
import { Panel } from '../common';

// Styles
const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    padding: tokens.spacingHorizontalL,
  },
  header: {
    marginBottom: tokens.spacingVerticalL,
  },
  pageTitle: {
    fontSize: tokens.fontSizeBase500,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  // Cards Grid
  cardsGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))',
    gap: tokens.spacingHorizontalL,
  },
  settingCard: {
    display: 'flex',
    alignItems: 'flex-start',
    gap: tokens.spacingHorizontalM,
    padding: tokens.spacingHorizontalL,
    backgroundColor: tokens.colorNeutralBackground1,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    cursor: 'pointer',
    transition: 'all 0.15s ease',
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground1Hover,
      border: `1px solid ${tokens.colorBrandStroke1}`,
      boxShadow: tokens.shadow4,
    },
  },
  cardIcon: {
    fontSize: '24px',
    color: tokens.colorBrandForeground1,
    marginTop: '2px',
  },
  cardContent: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalXS,
  },
  cardTitle: {
    fontSize: tokens.fontSizeBase400,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorBrandForeground1,
  },
  cardDescription: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
  },
  // Table View
  tableViewHeader: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalM,
    marginBottom: tokens.spacingVerticalL,
  },
  backButton: {
    alignSelf: 'flex-start',
    color: tokens.colorBrandForeground1,
  },
  tableViewTitle: {
    fontSize: tokens.fontSizeBase500,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  subTabList: {
    display: 'flex',
    justifyContent: 'center',
    marginBottom: tokens.spacingVerticalL,
  },
  tableToolbar: {
    display: 'flex',
    justifyContent: 'flex-end',
    marginBottom: tokens.spacingVerticalM,
  },
  tableContainer: {
    backgroundColor: tokens.colorNeutralBackground1,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    overflow: 'hidden',
  },
  viewLink: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalXS,
    color: tokens.colorBrandForeground1,
    cursor: 'pointer',
    fontSize: tokens.fontSizeBase300,
    ':hover': {
      textDecoration: 'underline',
    },
  },
  pagination: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'flex-start',
    gap: tokens.spacingHorizontalS,
    padding: tokens.spacingVerticalM,
    borderTop: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  paginationButton: {
    minWidth: 'auto',
    padding: '4px 8px',
  },
  emptyState: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    padding: tokens.spacingVerticalXXL,
    gap: tokens.spacingVerticalM,
    color: tokens.colorNeutralForeground3,
  },
  loadingState: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    padding: tokens.spacingVerticalXXL,
    gap: tokens.spacingVerticalM,
  },
  // Form styles
  form: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalL,
  },
  formButtons: {
    display: 'flex',
    gap: tokens.spacingHorizontalM,
    justifyContent: 'flex-start',
    marginTop: tokens.spacingVerticalM,
  },
  messageBar: {
    marginBottom: tokens.spacingVerticalM,
  },
  // Select styles
  select: {
    width: '100%',
    padding: '8px 12px',
    fontSize: tokens.fontSizeBase300,
    fontFamily: tokens.fontFamilyBase,
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    cursor: 'pointer',
    outline: 'none',
  },
  // Table styles
  table: {
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: tokens.borderRadiusMedium,
    boxShadow: tokens.shadow4,
    overflow: 'hidden',
  },
  tableHeader: {
    backgroundColor: tokens.colorNeutralBackground3,
  },
  tableHeaderCell: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
    padding: `${tokens.spacingVerticalM} ${tokens.spacingHorizontalM}`,
    borderBottom: `2px solid ${tokens.colorBrandBackground}`,
  },
  tableRow: {
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  tableCell: {
    padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
  },
  // Person picker styles
  personPickerWrapper: {
    position: 'relative',
    width: '100%',
  },
  personPickerInputWrapper: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    padding: '0 12px',
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
    ':focus-within': {
      border: `2px solid ${tokens.colorBrandStroke1}`,
      padding: '0 11px',
    },
  },
  personPickerSearchIcon: {
    color: tokens.colorNeutralForeground3,
    fontSize: '18px',
    flexShrink: 0,
  },
  personPickerInput: {
    flex: 1,
    padding: '8px 0',
    fontSize: tokens.fontSizeBase300,
    fontFamily: tokens.fontFamilyBase,
    border: 'none',
    backgroundColor: 'transparent',
    color: tokens.colorNeutralForeground1,
    outline: 'none',
    boxSizing: 'border-box' as const,
  },
  personPickerResults: {
    position: 'absolute',
    top: '100%',
    left: '0',
    right: '0',
    zIndex: 1000,
    backgroundColor: tokens.colorNeutralBackground1,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    boxShadow: tokens.shadow16,
    maxHeight: '240px',
    overflowY: 'auto' as const,
    marginTop: '4px',
  },
  personPickerItem: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    cursor: 'pointer',
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
  },
  personPickerAvatar: {
    width: '36px',
    height: '36px',
    borderRadius: '50%',
    objectFit: 'cover' as const,
    flexShrink: 0,
    backgroundColor: tokens.colorNeutralBackground3,
  },
  personPickerAvatarFallback: {
    width: '36px',
    height: '36px',
    borderRadius: '50%',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    flexShrink: 0,
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
  },
  personPickerItemInfo: {
    display: 'flex',
    flexDirection: 'column' as const,
    minWidth: 0,
    flex: 1,
  },
  personPickerItemName: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap' as const,
  },
  personPickerItemEmail: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap' as const,
  },
  personPickerSelected: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    padding: '4px 8px 4px 4px',
    backgroundColor: tokens.colorNeutralBackground3,
    borderRadius: '16px',
    border: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  personPickerSelectedAvatar: {
    width: '28px',
    height: '28px',
    borderRadius: '50%',
    objectFit: 'cover' as const,
    flexShrink: 0,
    backgroundColor: tokens.colorNeutralBackground3,
  },
  personPickerSelectedAvatarFallback: {
    width: '28px',
    height: '28px',
    borderRadius: '50%',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    flexShrink: 0,
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  personPickerSelectedInfo: {
    display: 'flex',
    flexDirection: 'column' as const,
  },
  personPickerSelectedName: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
    lineHeight: '1.2',
  },
  personPickerSelectedEmail: {
    fontSize: tokens.fontSizeBase100,
    color: tokens.colorNeutralForeground3,
    lineHeight: '1.2',
  },
  personPickerRemoveBtn: {
    color: tokens.colorNeutralForeground3,
    cursor: 'pointer',
    flexShrink: 0,
    fontSize: '18px',
    ':hover': {
      color: tokens.colorPaletteRedForeground1,
    },
  },
  personPickerNoResults: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: tokens.spacingHorizontalXS,
    padding: `${tokens.spacingVerticalM} ${tokens.spacingHorizontalM}`,
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
  },
});

// Types
export type SettingCategory =
  | 'businessUnits'
  | 'departments'
  | 'locations'
  | 'levels'
  | 'approvers'
  | 'userRoles';
type UserRolesSubTab = 'managerialRoles' | 'approverRoles';
type ApproversSubTab = 'managers' | 'approvers';

// Get initials from a name (e.g. "John Doe" => "JD")
const getInitials = (name: string): string => {
  if (!name) return '?';
  const parts = name.trim().split(/\s+/);
  if (parts.length === 1) return parts[0].charAt(0).toUpperCase();
  return (parts[0].charAt(0) + parts[parts.length - 1].charAt(0)).toUpperCase();
};

interface ISettingItem {
  id: number;
  name: string;
  email?: string;
  imageUrl?: string;
  description?: string;
  role?: string;
  roleId?: number; // For lookup columns
}

interface ISettingCardConfig {
  key: SettingCategory;
  title: string;
  description: string;
  icon: React.ReactElement;
}

type ViewMode = 'cards' | 'table';
type FormMode = 'closed' | 'add' | 'edit' | 'view';

// Settings card configurations
const settingCards: ISettingCardConfig[] = [
  {
    key: 'businessUnits',
    title: 'Business Units',
    description: 'Manage business units and divisions',
    icon: <OrganizationRegular />,
  },
  {
    key: 'departments',
    title: 'Departments',
    description: 'Manage departments across the organization',
    icon: <BuildingRegular />,
  },
  {
    key: 'locations',
    title: 'Locations',
    description: 'Manage request locations',
    icon: <BuildingRegular />,
  },
  {
    key: 'levels',
    title: 'Levels',
    description: 'Manage employee levels',
    icon: <OrganizationRegular />,
  },
  {
    key: 'userRoles',
    title: 'User Roles',
    description: 'Manage managerial and approver roles',
    icon: <PersonTagRegular />,
  },
  {
    key: 'approvers',
    title: 'Approvers',
    description: 'Manage managers and approvers from one place',
    icon: <PeopleTeamRegular />,
  },
];

// Table column configs per effective view
const tableColumnsMap: Record<string, string[]> = {
  businessUnits: ['Name', 'Description', 'Actions'],
  departments: ['Name', 'Description', 'Actions'],
  locations: ['Name', 'Actions'],
  levels: ['Name', 'Description', 'Actions'],
  managerialRoles: ['Name', 'Description', 'Actions'],
  approverRoles: ['Name', 'Description', 'Actions'],
  managers: ['Name', 'Email', 'Role', 'Actions'],
  approvers: ['Name', 'Email', 'Role', 'Actions'],
};

export const SettingsPage: React.FC = () => {
  const styles = useStyles();

  // State
  const [viewMode, setViewMode] = React.useState<ViewMode>('cards');
  const [selectedCategory, setSelectedCategory] = React.useState<SettingCategory | null>(null);
  const [formMode, setFormMode] = React.useState<FormMode>('closed');
  const [selectedItem, setSelectedItem] = React.useState<ISettingItem | null>(null);

  // Data state
  const [data, setData] = React.useState<ISettingItem[]>([]);
  const [currentPage, setCurrentPage] = React.useState(1);
  const [isLoading, setIsLoading] = React.useState(false);
  const [isSubmitting, setIsSubmitting] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);
  const [successMessage, setSuccessMessage] = React.useState<string | null>(null);

  // Form state
  const [formData, setFormData] = React.useState<Partial<ISettingItem>>({});

  // Sub-tab state
  const [userRolesSubTab, setUserRolesSubTab] = React.useState<UserRolesSubTab>('managerialRoles');
  const [approversSubTab, setApproversSubTab] = React.useState<ApproversSubTab>('managers');

  // Approver roles for dropdown (used when adding/editing Approvers)
  const [approverRolesOptions, setApproverRolesOptions] = React.useState<IApproverRole[]>([]);

  // Person picker state
  const [peopleSearchQuery, setPeopleSearchQuery] = React.useState('');
  const [peopleResults, setPeopleResults] = React.useState<IPersonResult[]>([]);
  const [isSearchingPeople, setIsSearchingPeople] = React.useState(false);
  const [showPeopleResults, setShowPeopleResults] = React.useState(false);
  const searchTimeoutRef = React.useRef<ReturnType<typeof setTimeout>>();

  // Determine the effective sub-category for data operations
  const effectiveSubCategory = React.useMemo((): string => {
    if (selectedCategory === 'userRoles') return userRolesSubTab;
    if (selectedCategory === 'approvers') return approversSubTab;
    return selectedCategory || '';
  }, [selectedCategory, userRolesSubTab, approversSubTab]);

  // Get current category config
  const currentCategoryConfig = settingCards.find(c => c.key === selectedCategory);
  const currentColumns = tableColumnsMap[effectiveSubCategory] || [];
  const ITEMS_PER_PAGE = 6;
  const totalPages = Math.max(1, Math.ceil(data.length / ITEMS_PER_PAGE));
  const pagedData = React.useMemo(() => {
    const start = (currentPage - 1) * ITEMS_PER_PAGE;
    return data.slice(start, start + ITEMS_PER_PAGE);
  }, [data, currentPage]);

  // Fetch data based on effective sub-category
  const fetchData = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    setError(null);

    try {
      switch (effectiveSubCategory) {
        case 'businessUnits': {
          const businessUnits = await getBusinessUnits();
          setData(
            businessUnits.map((bu: IBusinessUnit) => ({
              id: bu.Id,
              name: bu.Title,
              description: bu.Description,
            }))
          );
          break;
        }
        case 'departments': {
          const departments = await getDepartments();
          setData(
            departments.map((dept: IDepartment) => ({
              id: dept.Id,
              name: dept.Title,
              description: dept.Description,
            }))
          );
          break;
        }
        case 'locations': {
          const locations = await getLocations();
          setData(
            locations.map((location: ILocation) => ({
              id: location.Id,
              name: location.Title,
            }))
          );
          break;
        }
        case 'levels': {
          const levels = await getLevels();
          setData(
            levels.map((level: ILevel) => ({
              id: level.Id,
              name: level.Title,
              description: level.Description,
            }))
          );
          break;
        }
        case 'managerialRoles': {
          const managerialRoles = await getApproverRolesByType('Managerial');
          setData(
            managerialRoles.map((role: IApproverRole) => ({
              id: role.Id,
              name: role.Title,
              description: role.Description,
            }))
          );
          break;
        }
        case 'approverRoles': {
          const approverRoles = await getApproverRolesByType('Approver');
          setData(
            approverRoles.map((role: IApproverRole) => ({
              id: role.Id,
              name: role.Title,
              description: role.Description,
            }))
          );
          break;
        }
        case 'managers': {
          // Fetch all managerial role IDs, then filter approvers by those roles
          const [managerRoles, allApprovers] = await Promise.all([
            getApproverRolesByType('Managerial'),
            getApprovers(),
          ]);
          const managerRoleIds = new Set(managerRoles.map(r => r.Id));
          setData(
            allApprovers
              .filter((approver: IApprover) => managerRoleIds.has(approver.RoleId))
              .map((approver: IApprover) => ({
                id: approver.Id,
                name: approver.Title,
                email: approver.Email,
                role: approver.Role?.Title || '',
                roleId: approver.RoleId,
              }))
          );
          break;
        }
        case 'approvers': {
          // Fetch all approver role IDs, then filter approvers by those roles
          const [approverOnlyRoles, allApps] = await Promise.all([
            getApproverRolesByType('Approver'),
            getApprovers(),
          ]);
          const approverRoleIds = new Set(approverOnlyRoles.map(r => r.Id));
          setData(
            allApps
              .filter((approver: IApprover) => approverRoleIds.has(approver.RoleId))
              .map((approver: IApprover) => ({
                id: approver.Id,
                name: approver.Title,
                email: approver.Email,
                role: approver.Role?.Title || '',
                roleId: approver.RoleId,
              }))
          );
          break;
        }
        default:
          setData([]);
      }
    } catch (err) {
      console.error('Error fetching data:', err);
      setError('Failed to load data. Please try again.');
    } finally {
      setIsLoading(false);
    }
  }, [effectiveSubCategory]);

  // Fetch data when category or sub-tab changes
  React.useEffect(() => {
    if (selectedCategory && viewMode === 'table') {
      fetchData().catch(() => undefined);
    }
  }, [selectedCategory, viewMode, fetchData, effectiveSubCategory]);

  React.useEffect(() => {
    setCurrentPage(1);
  }, [effectiveSubCategory]);

  React.useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  // Clear messages after 5 seconds
  React.useEffect(() => {
    if (successMessage) {
      const timer = setTimeout(() => setSuccessMessage(null), 5000);
      return () => clearTimeout(timer);
    }
  }, [successMessage]);

  // Fetch roles for dropdown when opening Managers/Approvers form
  React.useEffect(() => {
    const fetchRolesForDropdown = async (): Promise<void> => {
      try {
        // Show only roles matching the sub-tab type
        const roleType: RoleType = effectiveSubCategory === 'managers' ? 'Managerial' : 'Approver';
        const roles = await getApproverRolesByType(roleType);
        setApproverRolesOptions(roles);
      } catch (err) {
        console.error('Error fetching roles for dropdown:', err);
      }
    };

    if (
      (effectiveSubCategory === 'approvers' || effectiveSubCategory === 'managers') &&
      (formMode === 'add' || formMode === 'edit' || formMode === 'view')
    ) {
      fetchRolesForDropdown().catch(() => undefined);
    }
  }, [effectiveSubCategory, formMode]);

  // People search handler with debounce
  const handlePeopleSearch = React.useCallback((query: string): void => {
    setPeopleSearchQuery(query);

    if (searchTimeoutRef.current) {
      clearTimeout(searchTimeoutRef.current);
    }

    if (query.trim().length < 2) {
      setPeopleResults([]);
      setShowPeopleResults(false);
      return;
    }

    setIsSearchingPeople(true);
    setShowPeopleResults(true);

    searchTimeoutRef.current = setTimeout(() => {
      searchPeople(query)
        .then(results => {
          setPeopleResults(results);
          setIsSearchingPeople(false);
        })
        .catch(() => {
          setPeopleResults([]);
          setIsSearchingPeople(false);
        });
    }, 400);
  }, []);

  const handlePersonSelect = React.useCallback((person: IPersonResult): void => {
    setFormData(prev => ({
      ...prev,
      name: person.name,
      email: person.email,
      imageUrl: person.imageUrl,
    }));
    setPeopleSearchQuery('');
    setPeopleResults([]);
    setShowPeopleResults(false);
  }, []);

  const handleClearPerson = React.useCallback((): void => {
    setFormData(prev => ({
      ...prev,
      name: '',
      email: '',
    }));
    setPeopleSearchQuery('');
    setPeopleResults([]);
  }, []);

  // Handlers
  const handleCardClick = (category: SettingCategory): void => {
    setSelectedCategory(category);
    setViewMode('table');
    setError(null);
    setSuccessMessage(null);
  };

  const handleBackClick = (): void => {
    setViewMode('cards');
    setSelectedCategory(null);
    setData([]);
    setError(null);
    setSuccessMessage(null);
  };

  const handleAddClick = (): void => {
    setFormData({});
    setSelectedItem(null);
    setFormMode('add');
  };

  const handleFormClose = (): void => {
    setFormMode('closed');
    setSelectedItem(null);
    setFormData({});
    setPeopleSearchQuery('');
    setPeopleResults([]);
    setShowPeopleResults(false);
  };

  // eslint-disable-next-line @typescript-eslint/no-unused-vars
  const handleEditClick = (item: ISettingItem): void => {
    setFormData(item);
    setSelectedItem(item);
    setFormMode('edit');
  };

  const handleViewClick = (item: ISettingItem): void => {
    setFormData(item);
    setSelectedItem(item);
    setFormMode('view');
  };

  const handleDeleteClick = async (item: ISettingItem): Promise<void> => {
    if (!confirm(`Are you sure you want to delete "${item.name}"?`)) {
      return;
    }

    setIsLoading(true);
    setError(null);

    try {
      switch (effectiveSubCategory) {
        case 'businessUnits':
          await deleteBusinessUnit(item.id);
          break;
        case 'departments':
          await deleteDepartment(item.id);
          break;
        case 'locations':
          await deleteLocation(item.id);
          break;
        case 'levels':
          await deleteLevel(item.id);
          break;
        case 'managerialRoles':
        case 'approverRoles':
          await deleteApproverRole(item.id);
          break;
        case 'managers':
        case 'approvers':
          await deleteApprover(item.id);
          break;
        default:
          break;
      }

      // Close the drawer if it's open
      handleFormClose();

      setSuccessMessage(`"${item.name}" deleted successfully.`);
      await fetchData(); // Refresh the list
    } catch (err) {
      console.error('Error deleting item:', err);
      setError('Failed to delete item. Please try again.');
    } finally {
      setIsLoading(false);
    }
  };

  const handleFormSubmit = async (): Promise<void> => {
    if (!selectedCategory) return;
    const isPeoplePicker =
      effectiveSubCategory === 'approvers' || effectiveSubCategory === 'managers';
    // For people-based categories, validate name and email from people picker
    if (isPeoplePicker && (!formData.name || !formData.email)) {
      setError('Please select a person using the people picker.');
      return;
    }
    // For other categories, validate name
    if (!isPeoplePicker && !formData.name) return;

    setIsSubmitting(true);
    setError(null);

    try {
      switch (effectiveSubCategory) {
        case 'businessUnits':
          if (formMode === 'add') {
            await createBusinessUnit({
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Business Unit created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateBusinessUnit(selectedItem.id, {
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Business Unit updated successfully.');
          }
          break;
        case 'departments':
          if (formMode === 'add') {
            await createDepartment({
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Department created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateDepartment(selectedItem.id, {
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Department updated successfully.');
          }
          break;
        case 'locations':
          if (formMode === 'add') {
            await createLocation({
              Title: formData.name || '',
            });
            setSuccessMessage('Location created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateLocation(selectedItem.id, {
              Title: formData.name || '',
            });
            setSuccessMessage('Location updated successfully.');
          }
          break;
        case 'levels':
          if (formMode === 'add') {
            await createLevel({
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Level created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateLevel(selectedItem.id, {
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Level updated successfully.');
          }
          break;
        case 'managerialRoles':
          if (formMode === 'add') {
            await createApproverRole({
              Title: formData.name || '',
              Description: formData.description || '',
              RoleType: 'Managerial',
            });
            setSuccessMessage('Managerial role created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateApproverRole(selectedItem.id, {
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Managerial role updated successfully.');
          }
          break;
        case 'approverRoles':
          if (formMode === 'add') {
            await createApproverRole({
              Title: formData.name || '',
              Description: formData.description || '',
              RoleType: 'Approver',
            });
            setSuccessMessage('Approver role created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateApproverRole(selectedItem.id, {
              Title: formData.name || '',
              Description: formData.description || '',
            });
            setSuccessMessage('Approver role updated successfully.');
          }
          break;
        case 'managers':
        case 'approvers':
          if (formMode === 'add') {
            if (!formData.roleId) {
              setError('Please select a role.');
              setIsSubmitting(false);
              return;
            }
            await createApprover({
              Title: formData.name || '',
              Email: formData.email || '',
              RoleId: formData.roleId,
            });
            setSuccessMessage(
              `${effectiveSubCategory === 'managers' ? 'Manager' : 'Approver'} created successfully.`
            );
          } else if (formMode === 'edit' && selectedItem) {
            await updateApprover(selectedItem.id, {
              Title: formData.name || '',
              Email: formData.email || '',
              RoleId: formData.roleId,
            });
            setSuccessMessage(
              `${effectiveSubCategory === 'managers' ? 'Manager' : 'Approver'} updated successfully.`
            );
          }
          break;
        default:
          break;
      }

      handleFormClose();
      await fetchData(); // Refresh the list
    } catch (err) {
      console.error('Error submitting form:', err);
      setError('Failed to save. Please try again.');
    } finally {
      setIsSubmitting(false);
    }
  };

  // Get form title
  const getFormTitle = (): string => {
    const subNames: Record<string, string> = {
      managerialRoles: 'Managerial Role',
      approverRoles: 'Approver Role',
      managers: 'Manager',
      approvers: 'Approver',
    };
    const name = subNames[effectiveSubCategory] || currentCategoryConfig?.title || 'Item';
    const singularName = name.endsWith('s') ? name.slice(0, -1) : name;
    switch (formMode) {
      case 'add':
        return `Add ${singularName}`;
      case 'edit':
        return `Edit ${singularName}`;
      case 'view':
        return `View ${singularName}`;
      default:
        return '';
    }
  };

  // Render cards view
  const renderCardsView = (): React.ReactNode => (
    <>
      <div className={styles.header}>
        <Text className={styles.pageTitle}>Settings</Text>
      </div>
      <div className={styles.cardsGrid}>
        {settingCards.map(card => (
          <button
            key={card.key}
            className={styles.settingCard}
            onClick={() => handleCardClick(card.key)}
            type="button"
          >
            <span className={styles.cardIcon}>{card.icon}</span>
            <div className={styles.cardContent}>
              <Text className={styles.cardTitle}>{card.title}</Text>
              <Text className={styles.cardDescription}>{card.description}</Text>
            </div>
          </button>
        ))}
      </div>
    </>
  );

  // Sub-tab change handlers
  const handleUserRolesTabChange = (_e: SelectTabEvent, data: SelectTabData): void => {
    setUserRolesSubTab(data.value as UserRolesSubTab);
    setFormMode('closed');
    setFormData({});
  };

  const handleApproversTabChange = (_e: SelectTabEvent, data: SelectTabData): void => {
    setApproversSubTab(data.value as ApproversSubTab);
    setFormMode('closed');
    setFormData({});
  };

  // Render table view
  const renderTableView = (): React.ReactNode => (
    <>
      <div className={styles.tableViewHeader}>
        <Button
          appearance="transparent"
          icon={<ArrowLeftRegular />}
          onClick={handleBackClick}
          className={styles.backButton}
        >
          Back
        </Button>
        <Text className={styles.tableViewTitle}>Manage {currentCategoryConfig?.title}</Text>
      </div>

      {/* Sub-tabs for User Roles */}
      {selectedCategory === 'userRoles' && (
        <div className={styles.subTabList}>
          <TabList selectedValue={userRolesSubTab} onTabSelect={handleUserRolesTabChange}>
            <Tab value="managerialRoles">Admin Roles</Tab>
            <Tab value="approverRoles">Approver Roles</Tab>
          </TabList>
        </div>
      )}

      {/* Sub-tabs for Approvers */}
      {selectedCategory === 'approvers' && (
        <div className={styles.subTabList}>
          <TabList selectedValue={approversSubTab} onTabSelect={handleApproversTabChange}>
            <Tab value="managers">Managers</Tab>
            <Tab value="approvers">Approvers</Tab>
          </TabList>
        </div>
      )}

      {/* Success Message */}
      {successMessage && (
        <MessageBar intent="success" className={styles.messageBar}>
          <MessageBarBody>
            <MessageBarTitle>Success</MessageBarTitle>
            {successMessage}
          </MessageBarBody>
        </MessageBar>
      )}

      {/* Error Message */}
      {error && (
        <MessageBar intent="error" className={styles.messageBar}>
          <MessageBarBody>
            <MessageBarTitle>Error</MessageBarTitle>
            {error}
          </MessageBarBody>
        </MessageBar>
      )}

      <div className={styles.tableToolbar}>
        <Button appearance="primary" icon={<AddRegular />} onClick={handleAddClick}>
          Add
        </Button>
      </div>

      <div className={styles.tableContainer}>
        {isLoading ? (
          <div className={styles.loadingState}>
            <Spinner size="large" label="Loading..." />
          </div>
        ) : data.length === 0 ? (
          <div className={styles.emptyState}>
            <Text size={400}>No items found</Text>
            <Text size={300}>Click &quot;Add&quot; to create a new item</Text>
          </div>
        ) : (
          <>
            <Table className={styles.table}>
              <TableHeader className={styles.tableHeader}>
                <TableRow>
                  {currentColumns.map(col => (
                    <TableHeaderCell key={col} className={styles.tableHeaderCell}>
                      {col}
                    </TableHeaderCell>
                  ))}
                </TableRow>
              </TableHeader>
              <TableBody>
                {pagedData.map(item => (
                  <TableRow key={item.id} className={styles.tableRow}>
                    <TableCell className={styles.tableCell}>{item.name}</TableCell>
                    {effectiveSubCategory === 'approvers' || effectiveSubCategory === 'managers' ? (
                      <>
                        <TableCell className={styles.tableCell}>{item.email || '-'}</TableCell>
                        <TableCell className={styles.tableCell}>{item.role || '-'}</TableCell>
                      </>
                    ) : currentColumns.indexOf('Description') !== -1 ? (
                      <TableCell className={styles.tableCell}>{item.description || '-'}</TableCell>
                    ) : undefined}
                    <TableCell className={styles.tableCell}>
                      <span
                        className={styles.viewLink}
                        onClick={() => handleViewClick(item)}
                        role="button"
                        tabIndex={0}
                        onKeyDown={e => e.key === 'Enter' && handleViewClick(item)}
                      >
                        <EyeRegular />
                        View
                      </span>
                    </TableCell>
                  </TableRow>
                ))}
              </TableBody>
            </Table>
            <div className={styles.pagination}>
              <Text size={200}>
                Page {currentPage} of {totalPages}
              </Text>
              <Button
                appearance="subtle"
                icon={<ChevronLeftRegular />}
                className={styles.paginationButton}
                disabled={currentPage === 1}
                onClick={() => setCurrentPage(1)}
              />
              <Button
                appearance="subtle"
                icon={<ChevronLeftRegular />}
                className={styles.paginationButton}
                disabled={currentPage === 1}
                onClick={() => setCurrentPage(prev => Math.max(1, prev - 1))}
              />
              <Button
                appearance="subtle"
                icon={<ChevronRightRegular />}
                className={styles.paginationButton}
                disabled={currentPage === totalPages}
                onClick={() => setCurrentPage(prev => Math.min(totalPages, prev + 1))}
              />
              <Button
                appearance="subtle"
                icon={<ChevronRightRegular />}
                className={styles.paginationButton}
                disabled={currentPage === totalPages}
                onClick={() => setCurrentPage(totalPages)}
              />
            </div>
          </>
        )}
      </div>
    </>
  );

  // Render form based on category
  const renderForm = (): React.ReactNode => {
    const isViewMode = formMode === 'view';

    const isPeopleCategory =
      effectiveSubCategory === 'approvers' || effectiveSubCategory === 'managers';

    return (
      <div className={styles.form}>
        {isPeopleCategory ? (
          <>
            {isViewMode ? (
              <>
                <Field label="Name">
                  <Input value={formData.name || ''} readOnly />
                </Field>
                <Field label="Email">
                  <Input value={formData.email || ''} readOnly />
                </Field>
              </>
            ) : (
              <Field label="Select Person" required>
                {formData.name && formData.email ? (
                  <div className={styles.personPickerSelected}>
                    {formData.imageUrl ? (
                      <img
                        src={formData.imageUrl}
                        alt={formData.name}
                        className={styles.personPickerSelectedAvatar}
                      />
                    ) : (
                      <div className={styles.personPickerSelectedAvatarFallback}>
                        {getInitials(formData.name)}
                      </div>
                    )}
                    <div className={styles.personPickerSelectedInfo}>
                      <span className={styles.personPickerSelectedName}>{formData.name}</span>
                      <span className={styles.personPickerSelectedEmail}>{formData.email}</span>
                    </div>
                    <DismissCircleRegular
                      className={styles.personPickerRemoveBtn}
                      onClick={handleClearPerson}
                      role="button"
                      tabIndex={0}
                    />
                  </div>
                ) : (
                  <div className={styles.personPickerWrapper}>
                    <div className={styles.personPickerInputWrapper}>
                      <SearchRegular className={styles.personPickerSearchIcon} />
                      <input
                        className={styles.personPickerInput}
                        type="text"
                        value={peopleSearchQuery}
                        onChange={e => handlePeopleSearch(e.target.value)}
                        onFocus={() => {
                          if (peopleResults.length > 0) setShowPeopleResults(true);
                        }}
                        onBlur={() => {
                          setTimeout(() => setShowPeopleResults(false), 200);
                        }}
                        placeholder="Search by name or email..."
                      />
                      {isSearchingPeople && <Spinner size="tiny" />}
                    </div>
                    {showPeopleResults && (
                      <div className={styles.personPickerResults}>
                        {peopleResults.length === 0 ? (
                          <div className={styles.personPickerNoResults}>
                            {isSearchingPeople
                              ? 'Searching...'
                              : peopleSearchQuery.length >= 2
                                ? 'No people found'
                                : 'Type at least 2 characters to search'}
                          </div>
                        ) : (
                          peopleResults.map((person, idx) => (
                            <div
                              key={`${person.email}-${idx}`}
                              className={styles.personPickerItem}
                              onClick={() => handlePersonSelect(person)}
                              role="button"
                              tabIndex={0}
                              onKeyDown={e => e.key === 'Enter' && handlePersonSelect(person)}
                            >
                              {person.imageUrl ? (
                                <img
                                  src={person.imageUrl}
                                  alt={person.name}
                                  className={styles.personPickerAvatar}
                                />
                              ) : (
                                <div className={styles.personPickerAvatarFallback}>
                                  {getInitials(person.name)}
                                </div>
                              )}
                              <div className={styles.personPickerItemInfo}>
                                <span className={styles.personPickerItemName}>{person.name}</span>
                                <span className={styles.personPickerItemEmail}>{person.email}</span>
                              </div>
                            </div>
                          ))
                        )}
                      </div>
                    )}
                  </div>
                )}
              </Field>
            )}
            <Field label="Role" required={!isViewMode}>
              {isViewMode ? (
                <Input value={formData.role || ''} readOnly />
              ) : (
                <select
                  className={styles.select}
                  value={formData.roleId ? String(formData.roleId) : ''}
                  onChange={e => {
                    const selectedRoleId = e.target.value ? Number(e.target.value) : undefined;
                    const selectedRole = approverRolesOptions.find(r => r.Id === selectedRoleId);
                    setFormData(prev => ({
                      ...prev,
                      role: selectedRole?.Title || '',
                      roleId: selectedRoleId,
                    }));
                  }}
                  disabled={approverRolesOptions.length === 0}
                >
                  <option value="">Select approver role</option>
                  {approverRolesOptions.map(role => (
                    <option key={role.Id} value={String(role.Id)}>
                      {role.Title}
                    </option>
                  ))}
                </select>
              )}
            </Field>
          </>
        ) : (
          <>
            <Field label="Name" required={!isViewMode}>
              <Input
                value={formData.name || ''}
                onChange={(_e: React.ChangeEvent<HTMLInputElement>, d: { value: string }) =>
                  setFormData(prev => ({ ...prev, name: d.value }))
                }
                placeholder="Enter name"
                readOnly={isViewMode}
              />
            </Field>
            {effectiveSubCategory !== 'locations' && (
              <Field label="Description">
                <Input
                  value={formData.description || ''}
                  onChange={(_e: React.ChangeEvent<HTMLInputElement>, d: { value: string }) =>
                    setFormData(prev => ({ ...prev, description: d.value }))
                  }
                  placeholder="Enter description"
                  readOnly={isViewMode}
                />
              </Field>
            )}
          </>
        )}

        <div className={styles.formButtons}>
          {isViewMode ? (
            <>
              <Button
                appearance="primary"
                icon={<EditRegular />}
                onClick={() => setFormMode('edit')}
              >
                Edit
              </Button>
              <Button
                appearance="secondary"
                icon={<DeleteRegular />}
                onClick={() => {
                  if (selectedItem) {
                    handleDeleteClick(selectedItem).catch(() => undefined);
                  }
                }}
              >
                Delete
              </Button>
              <Button appearance="subtle" onClick={handleFormClose}>
                Close
              </Button>
            </>
          ) : (
            <>
              <Button
                appearance="primary"
                onClick={handleFormSubmit}
                disabled={isSubmitting || !formData.name}
              >
                {isSubmitting ? <Spinner size="tiny" /> : formMode === 'add' ? 'Add' : 'Save'}
              </Button>
              <Button appearance="secondary" onClick={handleFormClose} disabled={isSubmitting}>
                Cancel
              </Button>
            </>
          )}
        </div>
      </div>
    );
  };

  return (
    <div className={styles.container}>
      {viewMode === 'cards' && renderCardsView()}
      {viewMode === 'table' && renderTableView()}

      {/* Form Panel */}
      <Panel
        isOpen={formMode !== 'closed'}
        onDismiss={handleFormClose}
        title={getFormTitle()}
        size="medium"
      >
        {renderForm()}
      </Panel>
    </div>
  );
};
