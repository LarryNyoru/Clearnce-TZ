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
} from '@fluentui/react-components';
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
} from '@fluentui/react-icons';

import * as React from 'react';

import {
  getBusinessUnits,
  createBusinessUnit,
  updateBusinessUnit,
  deleteBusinessUnit,
  IBusinessUnit,
  getDepartments,
  createDepartment,
  updateDepartment,
  deleteDepartment,
  IDepartment,
  getApproverRoles,
  createApproverRole,
  updateApproverRole,
  deleteApproverRole,
  IApproverRole,
  getApprovers,
  createApprover,
  updateApprover,
  deleteApprover,
  IApprover,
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
});

// Types
export type SettingCategory = 'businessUnits' | 'departments' | 'approvers' | 'approverRoles';

interface ISettingItem {
  id: number;
  name: string;
  email?: string;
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
    key: 'approvers',
    title: 'Approvers',
    description: 'Manage all approvers and their roles from one place',
    icon: <PeopleTeamRegular />,
  },
  {
    key: 'approverRoles',
    title: 'Approver Roles',
    description: 'Manage standard approver roles for the approval process',
    icon: <PersonTagRegular />,
  },
];

// Table column configs
const tableColumns: Record<SettingCategory, string[]> = {
  businessUnits: ['Name', 'Description', 'Actions'],
  departments: ['Name', 'Description', 'Actions'],
  approvers: ['Name', 'Email', 'Role', 'Actions'],
  approverRoles: ['Name', 'Description', 'Actions'],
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
  const [isLoading, setIsLoading] = React.useState(false);
  const [isSubmitting, setIsSubmitting] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);
  const [successMessage, setSuccessMessage] = React.useState<string | null>(null);

  // Form state
  const [formData, setFormData] = React.useState<Partial<ISettingItem>>({});

  // Approver roles for dropdown (used when adding/editing Approvers)
  const [approverRolesOptions, setApproverRolesOptions] = React.useState<IApproverRole[]>([]);

  // Get current category config
  const currentCategoryConfig = settingCards.find(c => c.key === selectedCategory);
  const currentColumns = selectedCategory ? tableColumns[selectedCategory] : [];

  // Fetch data based on selected category
  const fetchData = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    setError(null);

    try {
      switch (selectedCategory) {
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
        case 'approverRoles': {
          const approverRoles = await getApproverRoles();
          setData(
            approverRoles.map((role: IApproverRole) => ({
              id: role.Id,
              name: role.Title,
              description: role.Description,
            }))
          );
          break;
        }
        case 'approvers': {
          const approvers = await getApprovers();
          setData(
            approvers.map((approver: IApprover) => ({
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
  }, [selectedCategory]);

  // Fetch data when category changes
  React.useEffect(() => {
    if (selectedCategory && viewMode === 'table') {
      fetchData().catch(() => undefined);
    }
  }, [selectedCategory, viewMode, fetchData]);

  // Clear messages after 5 seconds
  React.useEffect(() => {
    if (successMessage) {
      const timer = setTimeout(() => setSuccessMessage(null), 5000);
      return () => clearTimeout(timer);
    }
  }, [successMessage]);

  // Fetch approver roles when opening Approvers form
  React.useEffect(() => {
    const fetchApproverRolesForDropdown = async (): Promise<void> => {
      try {
        const roles = await getApproverRoles();
        setApproverRolesOptions(roles);
      } catch (err) {
        console.error('Error fetching approver roles for dropdown:', err);
      }
    };

    if (
      selectedCategory === 'approvers' &&
      (formMode === 'add' || formMode === 'edit' || formMode === 'view')
    ) {
      fetchApproverRolesForDropdown().catch(() => undefined);
    }
  }, [selectedCategory, formMode]);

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
      switch (selectedCategory) {
        case 'businessUnits':
          await deleteBusinessUnit(item.id);
          break;
        case 'departments':
          await deleteDepartment(item.id);
          break;
        case 'approverRoles':
          await deleteApproverRole(item.id);
          break;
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
    if (!selectedCategory || !formData.name) return;

    setIsSubmitting(true);
    setError(null);

    try {
      switch (selectedCategory) {
        case 'businessUnits':
          if (formMode === 'add') {
            await createBusinessUnit({
              Title: formData.name,
              Description: formData.description || '',
            });
            setSuccessMessage('Business Unit created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateBusinessUnit(selectedItem.id, {
              Title: formData.name,
              Description: formData.description || '',
            });
            setSuccessMessage('Business Unit updated successfully.');
          }
          break;
        case 'departments':
          if (formMode === 'add') {
            await createDepartment({
              Title: formData.name,
              Description: formData.description || '',
            });
            setSuccessMessage('Department created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateDepartment(selectedItem.id, {
              Title: formData.name,
              Description: formData.description || '',
            });
            setSuccessMessage('Department updated successfully.');
          }
          break;
        case 'approverRoles':
          if (formMode === 'add') {
            await createApproverRole({
              Title: formData.name,
              Description: formData.description || '',
            });
            setSuccessMessage('Approver Role created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateApproverRole(selectedItem.id, {
              Title: formData.name,
              Description: formData.description || '',
            });
            setSuccessMessage('Approver Role updated successfully.');
          }
          break;
        case 'approvers':
          if (formMode === 'add') {
            if (!formData.roleId) {
              setError('Please select a role.');
              setIsSubmitting(false);
              return;
            }
            await createApprover({
              Title: formData.name,
              Email: formData.email || '',
              RoleId: formData.roleId, // Submit the lookup ID
            });
            setSuccessMessage('Approver created successfully.');
          } else if (formMode === 'edit' && selectedItem) {
            await updateApprover(selectedItem.id, {
              Title: formData.name,
              Email: formData.email || '',
              RoleId: formData.roleId, // Submit the lookup ID
            });
            setSuccessMessage('Approver updated successfully.');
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
    const categoryName = currentCategoryConfig?.title || 'Item';
    const singularName = categoryName.endsWith('s') ? categoryName.slice(0, -1) : categoryName;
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
                {data.map(item => (
                  <TableRow key={item.id} className={styles.tableRow}>
                    <TableCell className={styles.tableCell}>{item.name}</TableCell>
                    {selectedCategory === 'approvers' ? (
                      <>
                        <TableCell className={styles.tableCell}>{item.email || '-'}</TableCell>
                        <TableCell className={styles.tableCell}>{item.role || '-'}</TableCell>
                      </>
                    ) : (
                      <TableCell className={styles.tableCell}>{item.description || '-'}</TableCell>
                    )}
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
              <Button
                appearance="subtle"
                icon={<ChevronLeftRegular />}
                className={styles.paginationButton}
                disabled
              />
              <Button
                appearance="subtle"
                icon={<ChevronLeftRegular />}
                className={styles.paginationButton}
                disabled
              />
              <Button
                appearance="subtle"
                icon={<ChevronRightRegular />}
                className={styles.paginationButton}
              />
              <Button
                appearance="subtle"
                icon={<ChevronRightRegular />}
                className={styles.paginationButton}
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

    return (
      <div className={styles.form}>
        <Field label="Name" required={!isViewMode}>
          <Input
            value={formData.name || ''}
            onChange={(e, d) => setFormData(prev => ({ ...prev, name: d.value }))}
            placeholder="Enter name"
            readOnly={isViewMode}
          />
        </Field>

        {selectedCategory === 'approvers' ? (
          <>
            <Field label="Email" required={!isViewMode}>
              <Input
                type="email"
                value={formData.email || ''}
                onChange={(e, d) => setFormData(prev => ({ ...prev, email: d.value }))}
                placeholder="Enter email address"
                readOnly={isViewMode}
              />
            </Field>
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
          <Field label="Description">
            <Input
              value={formData.description || ''}
              onChange={(e, d) => setFormData(prev => ({ ...prev, description: d.value }))}
              placeholder="Enter description"
              readOnly={isViewMode}
            />
          </Field>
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
