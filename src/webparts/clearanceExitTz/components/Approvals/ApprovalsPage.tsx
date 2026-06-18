import {
  makeStyles,
  tokens,
  Tab,
  TabList,
  Table,
  TableHeader,
  TableRow,
  TableHeaderCell,
  TableBody,
  TableCell,
  Badge,
  Button,
  Text,
  SearchBox,
  Spinner,
  Textarea,
  Field,
} from '@fluentui/react-components';
import {
  CheckmarkRegular,
  DismissRegular,
  EyeRegular,
  ClockRegular,
  CheckmarkCircleRegular,
  DismissCircleRegular,
  ChevronLeftRegular,
  ChevronRightRegular,
} from '@fluentui/react-icons';

import '@pnp/sp/site-users';

import * as React from 'react';

import {
  getSP,
  getRequests,
  updateRequest,
  getApprovers,
  getApproverRolesByType,
  generateRequestSummaryPdf,
  uploadRequestSummaryPdf,
} from '../../services';
import type { IRequest, IApprover, IApproverRole } from '../../services';
import { Panel } from '../common';

// ─── Approval role config ─────────────────────────────────────────────────────
// Maps each approver role to its corresponding SharePoint columns on the Request list

interface IApprovalRoleConfig {
  /** Display label for the tab */
  label: string;
  /** Role title in the Approver Roles list (used to match the user) */
  roleTitle: string;
  /** Field on the Request item that stores who the approver is (by name) */
  approverField: keyof IRequest;
  /** Field for approval comments */
  commentsField: keyof IRequest;
  /** Field for approval status */
  statusField: keyof IRequest;
  /** Field on Request item that stores assigned approver email */
  emailField?: keyof IRequest;
}

const APPROVAL_ROLES: IApprovalRoleConfig[] = [
  {
    label: 'Line Manager',
    roleTitle: 'Line Manager',
    approverField: 'Line_x0020_Manager_x0020_Approve',
    commentsField: 'Line_x0020_Manager_x0020_Comment',
    statusField: 'Line_x0020_Manager_x0020_Status',
    emailField: 'Line_x0020_Manager_x0020_Email',
  },
  {
    label: 'Fleet',
    roleTitle: 'Fleet Approver',
    approverField: 'Staff_x0020_Shop_x0020_Approver',
    commentsField: 'Staff_x0020_Comments',
    statusField: 'Staff_x0020_Status',
    emailField: 'Staff_x0020_Shop_x0020_Email',
  },
  {
    label: 'Saccos',
    roleTitle: 'Saccos Approver',
    approverField: 'Sacco_x0020_Approver',
    commentsField: 'Sacco_x0020_Comments',
    statusField: 'Sacco_x0020_Status',
    emailField: 'Sacco_x0020_Email',
  },
  {
    label: 'Health & Safety',
    roleTitle: 'Health & Safety Approver',
    approverField: 'Clinic_x0020_Approver',
    commentsField: 'Clinic_x0020_Comments',
    statusField: 'Clinic_x0020_Status',
    emailField: 'Clinic_x0020_Email',
  },
  {
    label: 'Finance',
    roleTitle: 'Finance Approver',
    approverField: 'Finance_x0020_Approver',
    commentsField: 'Finance_x0020_Comments',
    statusField: 'Finance_x0020_Status',
    emailField: 'Finance_x0020_Email',
  },
  {
    label: 'Security',
    roleTitle: 'Security Approver',
    approverField: 'Security_x0020_Approver',
    commentsField: 'Security_x0020_Comments',
    statusField: 'Security_x0020_Status',
    emailField: 'Security_x0020_Email',
  },
  {
    label: 'HR Approver',
    roleTitle: 'HR Approver',
    approverField: 'HR_x0020_Business_x0020_Partner_',
    commentsField: 'HR_x0020_Comments',
    statusField: 'HR_x0020_Status',
    emailField: 'HR_x0020_Email',
  },
  {
    label: 'DBS',
    roleTitle: 'DBS Approver',
    approverField: 'DBS_x0020_Approver',
    commentsField: 'DBS_x0020_Comments',
    statusField: 'DBS_x0020_Status',
    emailField: 'DBS_x0020_Email',
  },
];

// Roles that can approve in parallel before HR
const PRE_HR_ROLE_TITLES = new Set([
  'Line Manager',
  'Fleet Approver',
  'Saccos Approver',
  'Health & Safety Approver',
  'Finance Approver',
  'Security Approver',
]);

// Only these managerial roles should be exempt and see all tabs.
const EXEMPT_MANAGERIAL_ROLE_TITLES = new Set(['Admin', 'HR Advisor', 'HR Advisors']);

const normalizePersonName = (value: string | undefined): string =>
  (value || '').trim().replace(/\s+/g, ' ').toLowerCase();

const FEEDBACK_STEP_DELAY_MS = 1800;
const FEEDBACK_FINAL_READ_DELAY_MS = 4500;
const STANDARD_SUCCESS_DELAY_MS = 3000;

const pause = (ms: number): Promise<void> => new Promise(resolve => setTimeout(resolve, ms));

type ExtraFieldType = 'yesno' | 'text' | 'date';

interface IRoleExtraFieldConfig {
  field: keyof IRequest;
  label: string;
  type: ExtraFieldType;
}

const ROLE_EXTRA_FIELDS: Record<string, IRoleExtraFieldConfig[]> = {
  'Line Manager': [
    { field: 'JML_x0020_Date', label: 'Last Date As Per JML', type: 'date' },
    { field: 'Files_x0020_Manuals', label: 'Files & Manuals', type: 'yesno' },
    { field: 'Tools_x0020_Keys', label: 'Work Tools & Office Keys', type: 'yesno' },
    { field: 'Company_x0020_Assets', label: 'Company Assets Returned', type: 'yesno' },
    {
      field: 'WhatsApp_x0020_Removal',
      label: 'Removal from all company WhatsApp groups',
      type: 'yesno',
    },
    { field: 'Hand_x0020_over_x0020_note', label: 'Hand over note', type: 'yesno' },
  ],
  'Fleet Approver': [
    { field: 'Fuel_x0020_Card_x0020_Returned', label: 'Fuel Card Returned', type: 'yesno' },
    {
      field: 'Company_x0020_Car_x0020_Keys',
      label: 'Company car/ Leased vehicle hand over/ Keys',
      type: 'yesno',
    },
  ],
  'Saccos Approver': [
    { field: 'Loan_x0020_Cleared', label: 'SACCOS loan/dues clearance', type: 'yesno' },
  ],
  'Health & Safety Approver': [
    { field: 'Uniform_x0020_PPE', label: 'Uniform/PPE/Others', type: 'yesno' },
  ],
  'Finance Approver': [
    // { field: 'Credit_x0020_Card', label: 'P/Credit Card Returned', type: 'yesno' },
    { field: 'Cash_x0020_Advances', label: 'Loans/Cash Advances (If any)', type: 'text' },
    { field: 'Deleted_x0020_Concur', label: 'Deleted From Concur/Corp card', type: 'yesno' },
  ],
  'Security Approver': [
    { field: 'Card_x0020_Deactivated', label: 'Biometric access disabled', type: 'yesno' },
  ],
  'HR Approver': [
    { field: 'Free_x0020_Issue', label: 'Free Issue/Empty Crate', type: 'yesno' },
    { field: 'Staff_x0020_ID', label: 'Staff ID', type: 'text' },
    { field: 'Medical_x0020_Cards', label: 'Medical cards', type: 'yesno' },
    { field: 'Exit_x0020_Interview', label: 'Have You Attended An Exit Interview?', type: 'yesno' },
  ],
  'DBS Approver': [
    { field: 'JML_x0020_Reference_x0020_No', label: 'JML Reference Number', type: 'text' },
    { field: 'Sap_x0020_Reference_x0020_No', label: 'Sap Reference Number', type: 'text' },
    { field: 'Software_x0020_Cleared', label: 'Software Cleared', type: 'yesno' },
    { field: 'Hardware_x0020_Cleared', label: 'Hardware Cleared', type: 'yesno' },
    { field: 'Laptop_x0020_Returned', label: 'Laptop Returned', type: 'yesno' },
    { field: 'Laptop_x0020_Accessories', label: 'Laptop accessories', type: 'yesno' },
    { field: 'Phone_x0020_Accessories', label: 'Phone/ Accessories returned', type: 'yesno' },
    { field: 'Mobile_x0020_Recharge', label: 'Mobile recharge cessation', type: 'yesno' },
  ],
};

type StatusFilter = 'Pending' | 'Approved' | 'Rejected';

// ─── Styles ───────────────────────────────────────────────────────────────────

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    padding: tokens.spacingHorizontalL,
  },
  loadingState: {
    display: 'flex',
    justifyContent: 'center',
    alignItems: 'center',
    padding: tokens.spacingVerticalXXL,
  },
  errorState: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    padding: tokens.spacingVerticalXXL,
    gap: tokens.spacingVerticalM,
    color: tokens.colorPaletteRedForeground1,
  },
  roleTabList: {
    marginBottom: tokens.spacingVerticalM,
  },
  statusTabList: {
    marginBottom: tokens.spacingVerticalM,
    justifyContent: 'center',
  },
  toolbar: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    marginBottom: tokens.spacingVerticalL,
  },
  searchBox: {
    width: '300px',
  },
  content: {
    flex: 1,
    overflow: 'auto',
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
  actions: {
    display: 'flex',
    gap: tokens.spacingHorizontalS,
  },
  // Detail panel styles
  detailSection: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalM,
    padding: tokens.spacingHorizontalM,
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  detailGrid: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: `${tokens.spacingVerticalM} ${tokens.spacingHorizontalXL}`,
  },
  detailLabel: {
    display: 'block',
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
    fontWeight: tokens.fontWeightSemibold,
    textTransform: 'uppercase' as const,
    letterSpacing: '0.5px',
  },
  detailValue: {
    display: 'block',
    marginTop: tokens.spacingVerticalXXS,
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
    fontWeight: tokens.fontWeightSemibold,
  },
  divider: {
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
    margin: `${tokens.spacingVerticalM} 0`,
  },
  approvalSection: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalM,
    marginTop: tokens.spacingVerticalM,
    padding: tokens.spacingHorizontalM,
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
  },
  approvalTitle: {
    fontSize: tokens.fontSizeBase400,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  approvalButtons: {
    display: 'flex',
    gap: tokens.spacingHorizontalM,
    marginTop: tokens.spacingVerticalS,
  },
  lineManagerFieldGrid: {
    display: 'grid',
    gridTemplateColumns: 'minmax(0, 1fr) minmax(0, 1fr)',
    gap: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    '> *': {
      minWidth: 0,
      display: 'flex',
      flexDirection: 'column',
      justifyContent: 'flex-start',
    },
    // Keep controls aligned when some labels wrap to multiple lines.
    '> * label': {
      minHeight: '44px',
      display: 'flex',
      alignItems: 'flex-end',
      lineHeight: '1.3',
    },
  },
  lineManagerSelect: {
    width: '100%',
    height: '32px',
    padding: '0 8px',
    fontSize: tokens.fontSizeBase300,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    outline: 'none',
    boxSizing: 'border-box' as const,
  },
  backButton: {
    marginBottom: tokens.spacingVerticalM,
  },
  countBadge: {
    marginLeft: tokens.spacingHorizontalXS,
    fontSize: tokens.fontSizeBase100,
  },
  noAccessState: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    padding: tokens.spacingVerticalXXL,
    gap: tokens.spacingVerticalM,
    color: tokens.colorNeutralForeground3,
    textAlign: 'center' as const,
  },
  // Status badge styles (matching MyRequestsList)
  statusBadge: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalXS,
    padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalS}`,
    borderRadius: tokens.borderRadiusMedium,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  statusPending: {
    backgroundColor: '#FFF4CE',
    color: '#835C00',
  },
  statusApproved: {
    backgroundColor: '#DFF6DD',
    color: '#0E700E',
  },
  statusRejected: {
    backgroundColor: '#FDE7E9',
    color: '#A80000',
  },
  statusIcon: {
    fontSize: '16px',
  },
  pagination: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    marginTop: tokens.spacingVerticalM,
  },
  paginationControls: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
  },
});

// ─── Status Badge Component (matching MyRequestsList style) ───────────────────

const StatusBadge: React.FC<{ status: string }> = ({ status }) => {
  const badgeStyles = useStyles();

  const getConfig = (s: string): { icon: React.ReactNode; className: string; label: string } => {
    switch (s) {
      case 'Approved':
        return {
          icon: <CheckmarkCircleRegular className={badgeStyles.statusIcon} />,
          className: badgeStyles.statusApproved,
          label: 'Approved',
        };
      case 'Rejected':
        return {
          icon: <DismissCircleRegular className={badgeStyles.statusIcon} />,
          className: badgeStyles.statusRejected,
          label: 'Rejected',
        };
      case 'Pending':
      default:
        return {
          icon: <ClockRegular className={badgeStyles.statusIcon} />,
          className: badgeStyles.statusPending,
          label: s || 'Pending',
        };
    }
  };

  const config = getConfig(status);
  return (
    <span className={`${badgeStyles.statusBadge} ${config.className}`}>
      {config.icon}
      {config.label}
    </span>
  );
};

// ─── Component ────────────────────────────────────────────────────────────────

export const ApprovalsPage: React.FC = () => {
  const styles = useStyles();

  // Loading / error
  const [isLoading, setIsLoading] = React.useState(true);
  const [error, setError] = React.useState<string | undefined>(undefined);

  // Data
  const [allRequests, setAllRequests] = React.useState<IRequest[]>([]);
  const [visibleRoles, setVisibleRoles] = React.useState<IApprovalRoleConfig[]>([]);
  const [isExemptUser, setIsExemptUser] = React.useState(false);

  // Current user
  const [currentUserName, setCurrentUserName] = React.useState('');
  const [currentUserEmail, setCurrentUserEmail] = React.useState('');

  // UI state
  const [selectedRoleIdx, setSelectedRoleIdx] = React.useState(0);
  const [statusFilter, setStatusFilter] = React.useState<StatusFilter>('Pending');
  const [searchQuery, setSearchQuery] = React.useState('');
  const [currentPage, setCurrentPage] = React.useState(1);
  const ITEMS_PER_PAGE = 6;

  // Detail panel
  const [selectedRequest, setSelectedRequest] = React.useState<IRequest | undefined>(undefined);
  const [panelOpen, setPanelOpen] = React.useState(false);
  const [approvalComment, setApprovalComment] = React.useState('');
  const [isSubmittingAction, setIsSubmittingAction] = React.useState(false);
  const [actionSuccess, setActionSuccess] = React.useState('');
  const [approvalFeedbackSteps, setApprovalFeedbackSteps] = React.useState<string[]>([]);
  const [fieldErrors, setFieldErrors] = React.useState<Record<string, string>>({});
  // Role-specific extra fields (Line Manager + other approvers)
  const [roleExtraFieldValues, setRoleExtraFieldValues] = React.useState<Record<string, string>>(
    {}
  );

  // ─── Fetch current user's roles and all requests ────────────────────────────

  const loadData = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    setError(undefined);

    try {
      const sp = getSP();
      const [currentUser, requests, allApprovers, managerialRoles] = await Promise.all([
        sp.web.currentUser(),
        getRequests(),
        getApprovers(),
        getApproverRolesByType('Managerial'),
      ]);

      setCurrentUserName(currentUser.Title);
      setCurrentUserEmail((currentUser.Email || '').toLowerCase());
      setAllRequests(requests);

      // Determine if user is exempt (Admin/HR Advisor only)
      const userApproverEntries = allApprovers.filter(
        (a: IApprover) => a.Email.toLowerCase() === currentUser.Email.toLowerCase()
      );
      const managerialRoleIds = new Set(managerialRoles.map((r: IApproverRole) => r.Id));
      const userManagerialRoleTitles = new Set(
        userApproverEntries
          .filter((a: IApprover) => managerialRoleIds.has(a.RoleId))
          .map((a: IApprover) => a.Role?.Title)
          .filter(Boolean) as string[]
      );
      const userIsExempt = Array.from(userManagerialRoleTitles).some(roleTitle =>
        EXEMPT_MANAGERIAL_ROLE_TITLES.has(roleTitle)
      );
      setIsExemptUser(userIsExempt);

      // If exempt (Admin/HR Advisor), they see ALL approval tabs
      if (userIsExempt) {
        setVisibleRoles(APPROVAL_ROLES);
      } else {
        // For non-admin users, role tabs are later narrowed by request-level assignment.
        setVisibleRoles(APPROVAL_ROLES);
      }
    } catch (err) {
      console.error('Error loading approvals data:', err);
      setError('Failed to load approvals data. Please try again.');
    } finally {
      setIsLoading(false);
    }
  }, []);

  React.useEffect(() => {
    loadData().catch(() => undefined);
  }, [loadData]);

  // ─── Derived data ──────────────────────────────────────────────────────────

  const getNormalizedRoleStatus = React.useCallback(
    (request: IRequest, role: IApprovalRoleConfig): string => {
      const rawStatus = (request[role.statusField] as string) || '';
      return rawStatus || 'Pending';
    },
    []
  );

  const isRoleAssignedOnRequest = React.useCallback(
    (request: IRequest, role: IApprovalRoleConfig): boolean => {
      const assignedApprover = (request[role.approverField] as string) || '';
      return Boolean(assignedApprover.trim());
    },
    []
  );

  const isCurrentUserAssignedToRole = React.useCallback(
    (request: IRequest, role: IApprovalRoleConfig): boolean => {
      // Approvals are limited to the actual assigned approver for each role,
      // including Admins/HR Advisors (their org-wide view lives in the HR Advisors page).
      if (!currentUserEmail) return false;

      const assignedApproverEmail = role.emailField ? String(request[role.emailField] || '') : '';
      if (assignedApproverEmail.trim()) {
        return assignedApproverEmail.trim().toLowerCase() === currentUserEmail;
      }

      // Fallback for legacy records that may not have role email populated yet.
      const assignedApproverName = String(request[role.approverField] || '');
      return normalizePersonName(assignedApproverName) === normalizePersonName(currentUserName);
    },
    [currentUserEmail, currentUserName]
  );

  // Workflow rule:
  // 1) Pre-HR approvers can act in parallel.
  // 2) HR can act only after all assigned pre-HR approvers are Approved.
  // 3) DBS can act only after HR is Approved.
  const isRoleActionAvailable = React.useCallback(
    (request: IRequest, role: IApprovalRoleConfig): boolean => {
      if (!isRoleAssignedOnRequest(request, role)) return false;

      if (role.roleTitle === 'HR Approver') {
        for (const preRole of APPROVAL_ROLES) {
          if (!PRE_HR_ROLE_TITLES.has(preRole.roleTitle)) continue;
          if (!isRoleAssignedOnRequest(request, preRole)) continue;
          if (getNormalizedRoleStatus(request, preRole) !== 'Approved') {
            return false;
          }
        }
        return true;
      }

      if (role.roleTitle === 'DBS Approver') {
        const hrRole = APPROVAL_ROLES.find(r => r.roleTitle === 'HR Approver');
        if (!hrRole) return false;
        if (!isRoleAssignedOnRequest(request, hrRole)) return false;
        return getNormalizedRoleStatus(request, hrRole) === 'Approved';
      }

      return true;
    },
    [getNormalizedRoleStatus, isRoleAssignedOnRequest]
  );

  // Keep only tabs that still have pending actionable requests.
  // Applies to every role (including HR/DBS): once a tab has no pending
  // requests assigned to the user, it disappears.
  const roleTabs = React.useMemo(() => {
    return visibleRoles.filter(role =>
      allRequests.some(req => {
        if (!isRoleActionAvailable(req, role)) return false;
        if (!isCurrentUserAssignedToRole(req, role)) return false;

        return getNormalizedRoleStatus(req, role) === 'Pending';
      })
    );
  }, [
    visibleRoles,
    allRequests,
    isRoleActionAvailable,
    isCurrentUserAssignedToRole,
    getNormalizedRoleStatus,
  ]);

  // Keep selected tab index valid when tabs are dynamically hidden.
  React.useEffect(() => {
    if (selectedRoleIdx >= roleTabs.length) {
      setSelectedRoleIdx(0);
    }
  }, [selectedRoleIdx, roleTabs.length]);

  const activeRole = roleTabs[selectedRoleIdx];

  const filteredRequests = React.useMemo(() => {
    if (!activeRole) return [];

    return allRequests
      .filter(req => {
        if (!isRoleActionAvailable(req, activeRole)) return false;

        // Non-admin users only see requests where they are the assigned approver for this role
        if (!isCurrentUserAssignedToRole(req, activeRole)) return false;

        // Filter by approval status for this specific role
        const roleStatus = getNormalizedRoleStatus(req, activeRole);

        // Regular approvers should not keep seeing already actioned requests
        if (!isExemptUser && roleStatus !== 'Pending') {
          return false;
        }

        if (statusFilter === 'Pending') {
          return roleStatus === 'Pending';
        }
        return roleStatus === statusFilter;
      })
      .filter(req => {
        // Search filter
        if (!searchQuery) return true;
        const q = searchQuery.toLowerCase();
        return (
          req.Title.toLowerCase().includes(q) ||
          (req.Department?.Title || '').toLowerCase().includes(q) ||
          (req.Business_x0020_Unit?.Title || '').toLowerCase().includes(q)
        );
      });
  }, [
    allRequests,
    activeRole,
    statusFilter,
    searchQuery,
    isExemptUser,
    isCurrentUserAssignedToRole,
    getNormalizedRoleStatus,
    isRoleActionAvailable,
  ]);

  const totalPages = Math.max(1, Math.ceil(filteredRequests.length / ITEMS_PER_PAGE));
  const paginatedRequests = React.useMemo(() => {
    const start = (currentPage - 1) * ITEMS_PER_PAGE;
    return filteredRequests.slice(start, start + ITEMS_PER_PAGE);
  }, [filteredRequests, currentPage]);

  React.useEffect(() => {
    setCurrentPage(1);
  }, [selectedRoleIdx, statusFilter, searchQuery]);

  React.useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  // Count per status for badges
  const statusCounts = React.useMemo(() => {
    if (!activeRole) return { Pending: 0, Approved: 0, Rejected: 0 };

    const counts = { Pending: 0, Approved: 0, Rejected: 0 };
    allRequests.forEach(req => {
      if (!isRoleActionAvailable(req, activeRole)) return;

      if (!isCurrentUserAssignedToRole(req, activeRole)) return;
      const roleStatus = getNormalizedRoleStatus(req, activeRole);
      if (roleStatus === 'Pending') {
        counts.Pending++;
      } else if (roleStatus === 'Approved') {
        counts.Approved++;
      } else if (roleStatus === 'Rejected') {
        counts.Rejected++;
      }
    });
    return counts;
  }, [
    allRequests,
    activeRole,
    isCurrentUserAssignedToRole,
    getNormalizedRoleStatus,
    isRoleActionAvailable,
  ]);

  const activeRoleExtraFields = React.useMemo<IRoleExtraFieldConfig[]>(() => {
    if (!activeRole) return [];
    return ROLE_EXTRA_FIELDS[activeRole.roleTitle] || [];
  }, [activeRole]);

  // ─── Handlers ──────────────────────────────────────────────────────────────

  const handleViewRequest = (request: IRequest): void => {
    setSelectedRequest(request);
    const existingComment = activeRole ? (request[activeRole.commentsField] as string) || '' : '';
    setApprovalComment(existingComment);
    const extraValues: Record<string, string> = {};
    const roleFields = activeRole ? ROLE_EXTRA_FIELDS[activeRole.roleTitle] || [] : [];
    roleFields.forEach(f => {
      extraValues[String(f.field)] = (request[f.field] as string) || '';
    });
    setRoleExtraFieldValues(extraValues);
    setActionSuccess('');
    setApprovalFeedbackSteps([]);
    setFieldErrors({});
    setPanelOpen(true);
  };

  const handleClosePanel = (): void => {
    setPanelOpen(false);
    setSelectedRequest(undefined);
    setApprovalComment('');
    setRoleExtraFieldValues({});
    setActionSuccess('');
    setApprovalFeedbackSteps([]);
    setFieldErrors({});
  };

  const validateApprovalForm = (): boolean => {
    const errors: Record<string, string> = {};

    if (!approvalComment.trim()) {
      errors.comments = 'Comments are required';
    }

    activeRoleExtraFields.forEach(f => {
      const value = (roleExtraFieldValues[String(f.field)] || '').trim();
      if (!value) {
        errors[String(f.field)] = `${f.label} is required`;
      }
    });

    setFieldErrors(errors);
    return Object.keys(errors).length === 0;
  };

  const handleApprovalAction = async (action: 'Approved' | 'Rejected'): Promise<void> => {
    if (!selectedRequest || !activeRole) return;

    if (!validateApprovalForm()) {
      return;
    }

    setIsSubmittingAction(true);
    try {
      const updatePayload: Record<string, string> = {
        [activeRole.commentsField]: approvalComment,
        [activeRole.statusField]: action,
        // Record the user who actually performed the action so the summary/PDF
        // reflect the real approver (e.g. after a reroute or an HR/Admin acting on behalf).
        [String(activeRole.approverField)]: currentUserName,
      };

      if (activeRole.emailField) {
        updatePayload[String(activeRole.emailField)] = currentUserEmail;
      }

      activeRoleExtraFields.forEach(f => {
        updatePayload[String(f.field)] = roleExtraFieldValues[String(f.field)] || '';
      });

      // Recompute the overall request status across all assigned stages so views
      // (My Requests, HR Advisors) reflect completion instead of staying "Pending".
      const norm = (v: unknown): string =>
        String(v || '')
          .trim()
          .toLowerCase();
      const assignedRoles = APPROVAL_ROLES.filter(role =>
        Boolean(String(selectedRequest[role.approverField] || '').trim())
      );
      const statusFor = (role: IApprovalRoleConfig): string =>
        role.statusField === activeRole.statusField
          ? action
          : (selectedRequest[role.statusField] as string) || '';
      if (assignedRoles.length > 0) {
        if (assignedRoles.some(role => norm(statusFor(role)) === 'rejected')) {
          updatePayload.Status = 'Rejected';
        } else if (assignedRoles.every(role => norm(statusFor(role)) === 'approved')) {
          updatePayload.Status = 'Approved';
        }
      }

      await updateRequest(selectedRequest.Id, updatePayload);

      const updatedRequest: IRequest = {
        ...selectedRequest,
        ...(updatePayload as Partial<IRequest>),
      };

      const isDbsFinalApproval =
        action === 'Approved' &&
        activeRole.roleTitle === 'DBS Approver' &&
        updatePayload.Status === 'Approved';

      if (isDbsFinalApproval) {
        setApprovalFeedbackSteps(['Request approved successfully.']);
        await pause(FEEDBACK_STEP_DELAY_MS);

        setApprovalFeedbackSteps(prev => [...prev, 'Generating PDF summary...']);
        await pause(FEEDBACK_STEP_DELAY_MS);

        try {
          const pdfBlob = await generateRequestSummaryPdf(updatedRequest);
          setApprovalFeedbackSteps(prev => [...prev, 'PDF generated successfully.']);
          await pause(FEEDBACK_STEP_DELAY_MS);

          setApprovalFeedbackSteps(prev => [...prev, 'Uploading PDF to document library...']);
          await pause(FEEDBACK_STEP_DELAY_MS);

          await uploadRequestSummaryPdf(updatedRequest, pdfBlob);
          setApprovalFeedbackSteps(prev => [...prev, 'PDF uploaded successfully.']);
        } catch (pdfErr) {
          console.error('Error generating or uploading request summary PDF:', pdfErr);
          setApprovalFeedbackSteps(prev => [
            ...prev,
            'PDF upload failed. Please contact HR to complete the summary upload.',
          ]);
        }

        await pause(FEEDBACK_FINAL_READ_DELAY_MS);
      } else {
        setActionSuccess(`Request ${action.toLowerCase()} successfully.`);
        await pause(STANDARD_SUCCESS_DELAY_MS);
      }

      await loadData();
      handleClosePanel();
    } catch (err) {
      console.error(`Error ${action.toLowerCase()} request:`, err);
      alert(`Failed to ${action.toLowerCase()} request. Please try again.`);
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const getRoleStatusDisplay = (request: IRequest): string => {
    if (!activeRole) return 'Pending';
    const status = (request[activeRole.statusField] as string) || '';
    return status || 'Pending';
  };

  // ─── Render ────────────────────────────────────────────────────────────────

  if (isLoading) {
    return (
      <div className={styles.container}>
        <div className={styles.loadingState}>
          <Spinner size="medium" label="Loading approvals..." />
        </div>
      </div>
    );
  }

  if (error) {
    return (
      <div className={styles.container}>
        <div className={styles.errorState}>
          <Text size={400}>{error}</Text>
          <Button appearance="primary" onClick={() => loadData().catch(() => undefined)}>
            Retry
          </Button>
        </div>
      </div>
    );
  }

  if (roleTabs.length === 0) {
    return (
      <div className={styles.container}>
        <div className={styles.noAccessState}>
          <Text size={500} weight="semibold">
            No Pending Approvals
          </Text>
          <Text size={300}>You have no pending requests to action right now.</Text>
        </div>
      </div>
    );
  }

  // Render request detail panel content
  const renderDetailPanel = (): React.ReactNode => {
    if (!selectedRequest || !activeRole) return undefined;

    const roleStatus = getRoleStatusDisplay(selectedRequest);
    const isPending = roleStatus === 'Pending';
    const existingComments = (selectedRequest[activeRole.commentsField] as string) || '';

    return (
      <div>
        {/* Employee Details */}
        <div className={styles.detailSection}>
          <Text className={styles.approvalTitle}>Employee Details</Text>
          <div className={styles.detailGrid}>
            <div>
              <Text className={styles.detailLabel}>Name</Text>
              <Text className={styles.detailValue}>{selectedRequest.Title}</Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Email</Text>
              <Text className={styles.detailValue}>{selectedRequest.Email}</Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Business Unit</Text>
              <Text className={styles.detailValue}>
                {selectedRequest.Business_x0020_Unit?.Title || 'N/A'}
              </Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Department</Text>
              <Text className={styles.detailValue}>
                {selectedRequest.Department?.Title || 'N/A'}
              </Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Country</Text>
              <Text className={styles.detailValue}>{selectedRequest.Country || 'N/A'}</Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Location</Text>
              <Text className={styles.detailValue}>{selectedRequest.Location || 'N/A'}</Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Gender</Text>
              <Text className={styles.detailValue}>{selectedRequest.Gender || 'N/A'}</Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Level</Text>
              <Text className={styles.detailValue}>{selectedRequest.Level || 'N/A'}</Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Reason for leaving</Text>
              <Text className={styles.detailValue}>
                {selectedRequest.Reason_x0020_of_x0020_Exit || 'N/A'}
              </Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Date of Exit</Text>
              <Text className={styles.detailValue}>
                {selectedRequest.Date ? new Date(selectedRequest.Date).toLocaleDateString() : 'N/A'}
              </Text>
            </div>
            <div>
              <Text className={styles.detailLabel}>Overall Status</Text>
              <StatusBadge status={selectedRequest.Status || 'Pending'} />
            </div>
          </div>
          {selectedRequest.Remarks && (
            <div>
              <Text className={styles.detailLabel}>Remarks</Text>
              <Text className={styles.detailValue}>{selectedRequest.Remarks}</Text>
            </div>
          )}
        </div>

        <div className={styles.divider} />

        {/* Approval Section */}
        <div className={styles.approvalSection}>
          <Text className={styles.approvalTitle}>{activeRole.label} Approval</Text>

          <div>
            <Text className={styles.detailLabel}>Current Status</Text>
            <div style={{ marginTop: '4px' }}>
              <StatusBadge status={roleStatus} />
            </div>
          </div>

          {/* Show existing comments if already acted upon */}
          {!isPending && existingComments && (
            <div>
              <Text className={styles.detailLabel}>Approver Comments</Text>
              <Text className={styles.detailValue}>{existingComments}</Text>
            </div>
          )}

          {/* Role-specific additional fields */}
          {activeRoleExtraFields.length > 0 && (
            <div className={styles.lineManagerFieldGrid}>
              {activeRoleExtraFields.map(field => (
                <Field
                  key={String(field.field)}
                  label={field.label}
                  required
                  validationMessage={fieldErrors[String(field.field)]}
                  validationState={fieldErrors[String(field.field)] ? 'error' : 'none'}
                >
                  {field.type === 'yesno' ? (
                    <select
                      value={roleExtraFieldValues[String(field.field)] || ''}
                      onChange={e => {
                        const fieldKey = String(field.field);
                        setRoleExtraFieldValues(prev => ({
                          ...prev,
                          [fieldKey]: e.target.value,
                        }));
                        if (fieldErrors[fieldKey]) {
                          setFieldErrors(prev => {
                            const next = { ...prev };
                            delete next[fieldKey];
                            return next;
                          });
                        }
                      }}
                      disabled={!isPending}
                      className={styles.lineManagerSelect}
                    >
                      <option value="">Select</option>
                      <option value="Yes">Yes</option>
                      <option value="No">No</option>
                    </select>
                  ) : (
                    <input
                      type={field.type === 'date' ? 'date' : 'text'}
                      value={roleExtraFieldValues[String(field.field)] || ''}
                      onChange={e => {
                        const fieldKey = String(field.field);
                        setRoleExtraFieldValues(prev => ({
                          ...prev,
                          [fieldKey]: e.target.value,
                        }));
                        if (fieldErrors[fieldKey]) {
                          setFieldErrors(prev => {
                            const next = { ...prev };
                            delete next[fieldKey];
                            return next;
                          });
                        }
                      }}
                      disabled={!isPending}
                      className={styles.lineManagerSelect}
                    />
                  )}
                </Field>
              ))}
            </div>
          )}

          {/* If pending, show comment box and action buttons */}
          {isPending && (
            <>
              {approvalFeedbackSteps.length > 0 || actionSuccess ? (
                <div
                  style={{
                    padding: tokens.spacingVerticalM,
                    textAlign: 'center',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: tokens.spacingVerticalXS,
                  }}
                >
                  {(approvalFeedbackSteps.length > 0 ? approvalFeedbackSteps : [actionSuccess]).map(
                    (message, index) => (
                      <Text
                        key={`${message}-${index}`}
                        size={400}
                        weight="semibold"
                        style={{ color: tokens.colorPaletteGreenForeground1 }}
                      >
                        {message}
                      </Text>
                    )
                  )}
                </div>
              ) : (
                <>
                  <Field
                    label="Comments"
                    required
                    validationMessage={fieldErrors.comments}
                    validationState={fieldErrors.comments ? 'error' : 'none'}
                  >
                    <Textarea
                      value={approvalComment}
                      onChange={(_e, data) => {
                        setApprovalComment(data.value);
                        if (fieldErrors.comments) {
                          setFieldErrors(prev => {
                            const next = { ...prev };
                            delete next.comments;
                            return next;
                          });
                        }
                      }}
                      placeholder="Enter your comments..."
                      rows={3}
                      resize="vertical"
                    />
                  </Field>

                  <div className={styles.approvalButtons}>
                    <Button
                      appearance="primary"
                      icon={<CheckmarkRegular />}
                      onClick={() => handleApprovalAction('Approved').catch(() => undefined)}
                      disabled={isSubmittingAction}
                    >
                      {isSubmittingAction ? <Spinner size="tiny" /> : 'Approve'}
                    </Button>
                    <Button
                      appearance="secondary"
                      icon={<DismissRegular />}
                      onClick={() => handleApprovalAction('Rejected').catch(() => undefined)}
                      disabled={isSubmittingAction}
                      style={{ color: tokens.colorPaletteRedForeground1 }}
                    >
                      {isSubmittingAction ? <Spinner size="tiny" /> : 'Reject'}
                    </Button>
                  </div>
                </>
              )}
            </>
          )}
        </div>
      </div>
    );
  };

  return (
    <div className={styles.container}>
      {/* Role tabs */}
      <TabList
        selectedValue={String(selectedRoleIdx)}
        onTabSelect={(_e, data) => {
          setSelectedRoleIdx(Number(data.value));
          setStatusFilter('Pending');
          setSearchQuery('');
        }}
        className={styles.roleTabList}
      >
        {roleTabs.map((role, idx) => (
          <Tab key={role.roleTitle} value={String(idx)}>
            {role.label}
          </Tab>
        ))}
      </TabList>

      {/* Status sub-tabs */}
      <TabList
        selectedValue={statusFilter}
        onTabSelect={(_e, data) => setStatusFilter(data.value as StatusFilter)}
        className={styles.statusTabList}
        size="small"
      >
        <Tab value="Pending">
          Pending
          {statusCounts.Pending > 0 && (
            <Badge className={styles.countBadge} color="warning" appearance="filled" size="small">
              {statusCounts.Pending}
            </Badge>
          )}
        </Tab>
        {isExemptUser && (
          <Tab value="Approved">
            Approved
            {statusCounts.Approved > 0 && (
              <Badge className={styles.countBadge} color="success" appearance="filled" size="small">
                {statusCounts.Approved}
              </Badge>
            )}
          </Tab>
        )}
        {isExemptUser && (
          <Tab value="Rejected">
            Rejected
            {statusCounts.Rejected > 0 && (
              <Badge className={styles.countBadge} color="danger" appearance="filled" size="small">
                {statusCounts.Rejected}
              </Badge>
            )}
          </Tab>
        )}
      </TabList>

      {/* Search bar */}
      <div className={styles.toolbar}>
        <SearchBox
          placeholder="Search by name, department, or business unit..."
          className={styles.searchBox}
          value={searchQuery}
          onChange={(_e, data) => setSearchQuery(data.value)}
        />
      </div>

      {/* Requests table */}
      <div className={styles.content}>
        {filteredRequests.length === 0 ? (
          <div className={styles.emptyState}>
            <Text size={400}>No requests found</Text>
            <Text size={300}>
              {searchQuery
                ? 'Try adjusting your search criteria'
                : `No ${statusFilter.toLowerCase()} requests for ${activeRole?.label || ''} approval`}
            </Text>
          </div>
        ) : (
          <>
            <Table className={styles.table}>
              <TableHeader className={styles.tableHeader}>
                <TableRow>
                  <TableHeaderCell className={styles.tableHeaderCell}>Employee</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Department</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>
                    Business Unit
                  </TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Date of Exit</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Submitted</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Status</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Actions</TableHeaderCell>
                </TableRow>
              </TableHeader>
              <TableBody>
                {paginatedRequests.map(request => {
                  const roleStatus = getRoleStatusDisplay(request);
                  return (
                    <TableRow key={request.Id} className={styles.tableRow}>
                      <TableCell className={styles.tableCell}>{request.Title}</TableCell>
                      <TableCell className={styles.tableCell}>
                        {request.Department?.Title || 'N/A'}
                      </TableCell>
                      <TableCell className={styles.tableCell}>
                        {request.Business_x0020_Unit?.Title || 'N/A'}
                      </TableCell>
                      <TableCell className={styles.tableCell}>
                        {request.Date ? new Date(request.Date).toLocaleDateString() : 'N/A'}
                      </TableCell>
                      <TableCell className={styles.tableCell}>
                        {request.Created ? new Date(request.Created).toLocaleDateString() : 'N/A'}
                      </TableCell>
                      <TableCell className={styles.tableCell}>
                        <StatusBadge status={roleStatus} />
                      </TableCell>
                      <TableCell className={styles.tableCell}>
                        <div className={styles.actions}>
                          <Button
                            icon={<EyeRegular />}
                            appearance="subtle"
                            size="small"
                            title="View & Act"
                            onClick={() => handleViewRequest(request)}
                          >
                            {roleStatus === 'Pending' ? 'Review' : 'View'}
                          </Button>
                        </div>
                      </TableCell>
                    </TableRow>
                  );
                })}
              </TableBody>
            </Table>
            <div className={styles.pagination}>
              <Text size={200}>
                Page {currentPage} of {totalPages}
              </Text>
              <div className={styles.paginationControls}>
                <Button
                  appearance="subtle"
                  size="small"
                  icon={<ChevronLeftRegular />}
                  disabled={currentPage === 1}
                  onClick={() => setCurrentPage(prev => Math.max(1, prev - 1))}
                >
                  Previous
                </Button>
                <Button
                  appearance="subtle"
                  size="small"
                  icon={<ChevronRightRegular />}
                  iconPosition="after"
                  disabled={currentPage === totalPages}
                  onClick={() => setCurrentPage(prev => Math.min(totalPages, prev + 1))}
                >
                  Next
                </Button>
              </div>
            </div>
          </>
        )}
      </div>

      {/* Detail / Approval Panel */}
      <Panel
        isOpen={panelOpen}
        onDismiss={handleClosePanel}
        title={`${activeRole?.label || ''} Approval - ${selectedRequest?.Title || ''}`}
        size="medium"
      >
        {renderDetailPanel()}
      </Panel>
    </div>
  );
};
