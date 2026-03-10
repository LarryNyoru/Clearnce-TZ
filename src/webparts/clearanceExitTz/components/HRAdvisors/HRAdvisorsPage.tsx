import {
  makeStyles,
  tokens,
  Tab,
  TabList,
  Card,
  CardHeader,
  Table,
  TableHeader,
  TableRow,
  TableHeaderCell,
  TableBody,
  TableCell,
  Text,
  Avatar,
  Button,
  SearchBox,
  Spinner,
  Badge,
  Field,
  Textarea,
} from '@fluentui/react-components';
import {
  MailRegular,
  EyeRegular,
  ChevronLeftRegular,
  ChevronRightRegular,
} from '@fluentui/react-icons';

import * as React from 'react';

import {
  getApprovers,
  getApproverRolesByType,
  getRequests,
  getProfilePhotoUrl,
  getSP,
  updateRequest,
} from '../../services';
import type { IApprover, IApproverRole, IRequest } from '../../services';
import { Panel } from '../common';
import { downloadRequestSummaryPdf, type ISectionSummaryField } from './RequestSummaryPdf';

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    padding: tokens.spacingHorizontalL,
    gap: tokens.spacingVerticalL,
  },
  header: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
  },
  subTabList: {
    justifyContent: 'center',
    marginTop: tokens.spacingVerticalM,
  },
  title: {
    fontSize: tokens.fontSizeBase500,
    fontWeight: tokens.fontWeightSemibold,
  },
  searchBox: {
    width: '300px',
  },
  grid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(300px, 1fr))',
    gap: tokens.spacingHorizontalL,
  },
  card: {
    padding: tokens.spacingHorizontalM,
  },
  cardContent: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalS,
    paddingTop: tokens.spacingVerticalM,
  },
  contactInfo: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    color: tokens.colorNeutralForeground2,
    fontSize: tokens.fontSizeBase200,
  },
  roleBadge: {
    display: 'inline-block',
    padding: `${tokens.spacingVerticalXXS} ${tokens.spacingHorizontalS}`,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorPaletteLavenderBackground2,
    color: tokens.colorPaletteLavenderForeground2,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  actions: {
    display: 'flex',
    gap: tokens.spacingHorizontalS,
    marginTop: tokens.spacingVerticalM,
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
  // Table styles (aligned with platform style)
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
  viewBtn: {
    minWidth: 'auto',
  },
  panelSection: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalM,
    marginBottom: tokens.spacingVerticalL,
    padding: tokens.spacingHorizontalM,
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  panelSectionTitle: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase400,
    color: tokens.colorNeutralForeground1,
  },
  panelGrid: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: `${tokens.spacingVerticalM} ${tokens.spacingHorizontalL}`,
  },
  panelGridItem: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalXXS,
  },
  panelFieldLabel: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
  },
  panelFieldValue: {
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
    fontWeight: tokens.fontWeightSemibold,
  },
  routingList: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: tokens.spacingHorizontalM,
  },
  sectionCard: {
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: tokens.spacingHorizontalM,
    backgroundColor: tokens.colorNeutralBackground2,
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalM,
  },
  sectionTitle: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase300,
  },
  sectionRow: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
  },
  badgePending: {
    backgroundColor: '#FFF4CE',
    color: '#835C00',
  },
  badgeApproved: {
    backgroundColor: '#DFF6DD',
    color: '#0E700E',
  },
  badgeRejected: {
    backgroundColor: '#FDE7E9',
    color: '#A80000',
  },
  rerouteSelect: {
    width: '100%',
    height: '36px',
    padding: '0 10px',
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
  },
  summaryActionRow: {
    display: 'flex',
    justifyContent: 'flex-end',
    gap: tokens.spacingHorizontalS,
    marginBottom: tokens.spacingVerticalM,
  },
  summaryRoot: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalM,
  },
  summaryCard: {
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    overflow: 'hidden',
    backgroundColor: tokens.colorNeutralBackground1,
  },
  summaryTitleBar: {
    display: 'block',
    backgroundColor: '#6f7984',
    color: '#ffffff',
    padding: `${tokens.spacingVerticalM} ${tokens.spacingHorizontalL}`,
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase400,
  },
  summaryBody: {
    padding: tokens.spacingHorizontalL,
  },
  summaryGrid: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: `${tokens.spacingVerticalL} ${tokens.spacingHorizontalL}`,
  },
  summaryItem: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalXXS,
    minWidth: 0,
  },
  summaryLabel: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    display: 'block',
  },
  summaryValue: {
    display: 'block',
    wordBreak: 'break-word',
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

interface IHRAdvisorDisplay {
  id: number;
  name: string;
  role: string;
  email: string;
  imageUrl: string;
}

type HRSubTab = 'requests' | 'advisors';

interface IApproverSectionConfig {
  label: string;
  roleTitle: string;
  approverField: keyof IRequest;
  emailField?: keyof IRequest;
  statusField: keyof IRequest;
  commentsField: keyof IRequest;
}

const APPROVER_SECTIONS: IApproverSectionConfig[] = [
  {
    label: 'Line Manager Approver',
    roleTitle: 'Line Manager',
    approverField: 'Line_x0020_Manager_x0020_Approve',
    emailField: 'Line_x0020_Manager_x0020_Email',
    statusField: 'Line_x0020_Manager_x0020_Status',
    commentsField: 'Line_x0020_Manager_x0020_Comment',
  },
  {
    label: 'Staff Shop Approver',
    roleTitle: 'Staff Shop Approver',
    approverField: 'Staff_x0020_Shop_x0020_Approver',
    emailField: 'Staff_x0020_Shop_x0020_Email',
    statusField: 'Staff_x0020_Status',
    commentsField: 'Staff_x0020_Comments',
  },
  {
    label: 'Sacco Approver',
    roleTitle: 'Sacco Approver',
    approverField: 'Sacco_x0020_Approver',
    emailField: 'Sacco_x0020_Email',
    statusField: 'Sacco_x0020_Status',
    commentsField: 'Sacco_x0020_Comments',
  },
  {
    label: 'Facilities Approver',
    roleTitle: 'Facilities Approver',
    approverField: 'Facilities_x0020_Approver',
    emailField: 'Facilities_x0020_Email',
    statusField: 'Facilities_x0020_Status',
    commentsField: 'Facilities_x0020_Comments',
  },
  {
    label: 'Clinic Approver',
    roleTitle: 'Clinic Approver',
    approverField: 'Clinic_x0020_Approver',
    emailField: 'Clinic_x0020_Email',
    statusField: 'Clinic_x0020_Status',
    commentsField: 'Clinic_x0020_Comments',
  },
  {
    label: 'T & E Approver',
    roleTitle: 'T & E Approver',
    approverField: 'T_x0020__x0026__x0020_E_x0020_Ap',
    emailField: 'T_x0026_E_x0020_Email',
    statusField: 'T_x0026_E_x0020_Status',
    commentsField: 'T_x0026_E_x0020_Comments',
  },
  {
    label: 'Finance Approver',
    roleTitle: 'Finance Approver',
    approverField: 'Finance_x0020_Approver',
    emailField: 'Finance_x0020_Email',
    statusField: 'Finance_x0020_Status',
    commentsField: 'Finance_x0020_Comments',
  },
  {
    label: 'Security Approver',
    roleTitle: 'Security Approver',
    approverField: 'Security_x0020_Approver',
    emailField: 'Security_x0020_Email',
    statusField: 'Security_x0020_Status',
    commentsField: 'Security_x0020_Comments',
  },
  {
    label: 'HR Business Partner Approver',
    roleTitle: 'HR Business Partner Approver',
    approverField: 'HR_x0020_Business_x0020_Partner_',
    emailField: 'HR_x0020_Email',
    statusField: 'HR_x0020_Status',
    commentsField: 'HR_x0020_Comments',
  },
  {
    label: 'DBS Approver',
    roleTitle: 'DBS Approver',
    approverField: 'DBS_x0020_Approver',
    emailField: 'DBS_x0020_Email',
    statusField: 'DBS_x0020_Status',
    commentsField: 'DBS_x0020_Comments',
  },
];

const SECTION_EXTRA_FIELDS: Record<string, ISectionSummaryField[]> = {
  'Line Manager': [
    { field: 'JML_x0020_Date', label: 'Last date as per JML' },
    { field: 'Files_x0020_Manuals', label: 'Files & manuals' },
    { field: 'Tools_x0020_Keys', label: 'Work tools & office keys' },
    { field: 'Company_x0020_Assets', label: 'Company assets returned' },
  ],
  'Staff Shop Approver': [{ field: 'Sales_x0020_Deductions', label: 'Sales deductions' }],
  'Sacco Approver': [{ field: 'Loan_x0020_Cleared', label: 'Loan cleared' }],
  'Facilities Approver': [
    { field: 'Employee_x0020_Housed', label: 'Employee housed' },
    { field: 'Car_x0020_Keys', label: 'Company car keys returned' },
    { field: 'Fuel_x0020_Card', label: 'Fuel card returned' },
  ],
  'Clinic Approver': [
    { field: 'Medical_x0020_Loan', label: 'Medical loan' },
    { field: 'Medical_x0020_Card', label: 'Medical card(s) deactivated & returned' },
  ],
  'Finance Approver': [
    { field: 'Credit_x0020_Card', label: 'P/Credit card returned' },
    { field: 'Cash_x0020_Advances', label: 'Cash advances (if applicable)' },
    { field: 'Deleted_x0020_Concur', label: 'Deleted from Concur' },
  ],
  'Security Approver': [
    { field: 'Card_x0020_Deactivated', label: 'Staff card deactivated & returned' },
  ],
  'HR Business Partner Approver': [
    { field: 'Exit_x0020_Interview_x0020_Signe', label: 'Exit interview documented & signed' },
    { field: 'Save_x0020_Option', label: 'Share save option' },
    { field: 'Exit_x0020_Interview', label: 'Have you attended an exit interview?' },
  ],
  'DBS Approver': [
    { field: 'JML_x0020_Reference_x0020_No', label: 'JML reference number' },
    { field: 'Sap_x0020_Reference_x0020_No', label: 'Sap reference number' },
    { field: 'Software_x0020_Cleared', label: 'Software cleared' },
    { field: 'Hardware_x0020_Cleared', label: 'Hardware cleared' },
    { field: 'Laptop_x0020_Returned', label: 'Laptop returned' },
    { field: 'Deactivated_x0020_Voice_x0020_Da', label: 'Deactivated voice & data bundles' },
  ],
};

export const HRAdvisorsPage: React.FC = () => {
  const styles = useStyles();
  const [subTab, setSubTab] = React.useState<HRSubTab>('requests');
  const [searchQuery, setSearchQuery] = React.useState('');
  const [currentPage, setCurrentPage] = React.useState(1);
  const ITEMS_PER_PAGE = 6;
  const [advisors, setAdvisors] = React.useState<IHRAdvisorDisplay[]>([]);
  const [requests, setRequests] = React.useState<IRequest[]>([]);
  const [allApprovers, setAllApprovers] = React.useState<IApprover[]>([]);
  const [isLoading, setIsLoading] = React.useState(true);
  const [error, setError] = React.useState<string | undefined>(undefined);
  const [selectedRequest, setSelectedRequest] = React.useState<IRequest | undefined>(undefined);
  const [isViewOpen, setIsViewOpen] = React.useState(false);
  const [showSummary, setShowSummary] = React.useState(false);

  // Reroute dialog state
  const [rerouteSection, setRerouteSection] = React.useState<IApproverSectionConfig | undefined>(
    undefined
  );
  const [rerouteTarget, setRerouteTarget] = React.useState('');
  const [rerouteReason, setRerouteReason] = React.useState('');
  const [isSubmittingReroute, setIsSubmittingReroute] = React.useState(false);

  const fetchData = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    setError(undefined);

    try {
      // Get site URL for building profile photo URLs
      const sp = getSP();
      const webInfo = await sp.web.select('Url')();
      const siteUrl = webInfo.Url;

      // Fetch managerial roles to identify HR Advisor role IDs
      const managerialRoles = await getApproverRolesByType('Managerial');
      const hrAdvisorRoleIds = new Set(
        managerialRoles
          .filter((r: IApproverRole) => r.Title.toLowerCase().includes('hr'))
          .map((r: IApproverRole) => r.Id)
      );

      // Fetch all approvers and filter by HR Advisor roles
      const allApprovers = await getApprovers();
      const hrAdvisors = allApprovers
        .filter((a: IApprover) => hrAdvisorRoleIds.has(a.RoleId))
        .map((a: IApprover) => ({
          id: a.Id,
          name: a.Title,
          role: a.Role?.Title || '',
          email: a.Email,
          imageUrl: getProfilePhotoUrl(a.Email, siteUrl),
        }));

      setAdvisors(hrAdvisors);

      setAllApprovers(allApprovers);

      // HR advisors can view requests at any stage.
      const allRequests = await getRequests();
      setRequests(allRequests);
    } catch (err) {
      console.error('Error fetching HR Advisors:', err);
      setError('Failed to load HR data. Please try again.');
    } finally {
      setIsLoading(false);
    }
  }, []);

  React.useEffect(() => {
    fetchData().catch(() => undefined);
  }, [fetchData]);

  const filteredAdvisors = advisors.filter(
    advisor =>
      advisor.name.toLowerCase().includes(searchQuery.toLowerCase()) ||
      advisor.role.toLowerCase().includes(searchQuery.toLowerCase()) ||
      advisor.email.toLowerCase().includes(searchQuery.toLowerCase())
  );

  const filteredRequests = requests.filter(
    req =>
      req.Title.toLowerCase().includes(searchQuery.toLowerCase()) ||
      req.Email.toLowerCase().includes(searchQuery.toLowerCase()) ||
      (req.Department?.Title || '').toLowerCase().includes(searchQuery.toLowerCase()) ||
      (req.Business_x0020_Unit?.Title || '').toLowerCase().includes(searchQuery.toLowerCase())
  );

  const totalPages = Math.max(1, Math.ceil(filteredRequests.length / ITEMS_PER_PAGE));
  const paginatedRequests = React.useMemo(() => {
    const start = (currentPage - 1) * ITEMS_PER_PAGE;
    return filteredRequests.slice(start, start + ITEMS_PER_PAGE);
  }, [filteredRequests, currentPage]);

  React.useEffect(() => {
    setCurrentPage(1);
  }, [searchQuery, subTab]);

  React.useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  const normalize = (v: string | undefined): string => (v || '').trim().toLowerCase();
  const getStatusValue = (request: IRequest, field: keyof IRequest): string => {
    const raw = (request[field] as string) || '';
    return raw || 'Pending';
  };
  const getStatusClass = (status: string): string => {
    const normalized = normalize(status);
    if (normalized === 'approved') return styles.badgeApproved;
    if (normalized === 'rejected') return styles.badgeRejected;
    return styles.badgePending;
  };

  const formatValue = (field: keyof IRequest, value: unknown): string => {
    const raw = (value as string) || '';
    if (!raw) return 'N/A';
    if (field === 'Date' || field === 'JML_x0020_Date') {
      const d = new Date(raw);
      if (!Number.isNaN(d.getTime())) return d.toLocaleString();
    }
    return raw;
  };

  const isRequestFullyApproved = (request: IRequest): boolean => {
    const hasAssignedSection = APPROVER_SECTIONS.some(section =>
      Boolean(((request[section.approverField] as string) || '').trim())
    );
    if (!hasAssignedSection) return false;

    return APPROVER_SECTIONS.every(section => {
      const approver = ((request[section.approverField] as string) || '').trim();
      if (!approver) return true;
      const status = normalize((request[section.statusField] as string) || 'Pending');
      return status === 'approved';
    });
  };

  const handleDownloadSummaryPdf = async (): Promise<void> => {
    if (!selectedRequest) return;
    await downloadRequestSummaryPdf(
      selectedRequest,
      APPROVER_SECTIONS,
      SECTION_EXTRA_FIELDS,
      formatValue
    );
  };

  const handleOpenView = (request: IRequest): void => {
    setSelectedRequest(request);
    setShowSummary(false);
    setIsViewOpen(true);
  };

  const handleCloseView = (): void => {
    setIsViewOpen(false);
    setSelectedRequest(undefined);
    setShowSummary(false);
  };

  const handleOpenReroute = (section: IApproverSectionConfig): void => {
    setRerouteSection(section);
    setRerouteTarget('');
    setRerouteReason('');
  };

  const handleCloseReroute = (): void => {
    setRerouteSection(undefined);
    setRerouteTarget('');
    setRerouteReason('');
  };

  const getRerouteCandidates = (): IApprover[] => {
    if (!selectedRequest || !rerouteSection) return [];
    const currentApprover = (
      (selectedRequest[rerouteSection.approverField] as string) || ''
    ).trim();
    return allApprovers.filter(a => {
      const roleMatch = normalize(a.Role?.Title) === normalize(rerouteSection.roleTitle);
      const isDifferentApprover = normalize(a.Title) !== normalize(currentApprover);
      return roleMatch && isDifferentApprover;
    });
  };

  const handleSubmitReroute = async (): Promise<void> => {
    if (!selectedRequest || !rerouteSection || !rerouteTarget) return;
    setIsSubmittingReroute(true);
    try {
      const selectedCandidate = getRerouteCandidates().find(
        a => normalize(a.Title) === normalize(rerouteTarget)
      );
      const payload: Record<string, string> = {
        [rerouteSection.approverField]: rerouteTarget,
      };
      if (rerouteSection.emailField) {
        payload[String(rerouteSection.emailField)] = selectedCandidate?.Email || '';
      }
      await updateRequest(selectedRequest.Id, payload);

      // Update local state immediately so UI reflects reroute without full refresh.
      setRequests(prev =>
        prev.map(r =>
          r.Id === selectedRequest.Id
            ? {
                ...r,
                [rerouteSection.approverField]: rerouteTarget,
                ...(rerouteSection.emailField
                  ? { [rerouteSection.emailField]: selectedCandidate?.Email || '' }
                  : {}),
              }
            : r
        )
      );
      setSelectedRequest(prev =>
        prev && prev.Id === selectedRequest.Id
          ? {
              ...prev,
              [rerouteSection.approverField]: rerouteTarget,
              ...(rerouteSection.emailField
                ? { [rerouteSection.emailField]: selectedCandidate?.Email || '' }
                : {}),
            }
          : prev
      );

      handleCloseReroute();
    } catch (err) {
      console.error('Error rerouting approver:', err);
      alert('Failed to reroute approver. Please try again.');
    } finally {
      setIsSubmittingReroute(false);
    }
  };

  if (isLoading) {
    return (
      <div className={styles.container}>
        <div className={styles.loadingState}>
          <Spinner size="medium" label="Loading HR Advisors..." />
        </div>
      </div>
    );
  }

  if (error) {
    return (
      <div className={styles.container}>
        <div className={styles.errorState}>
          <Text size={400}>{error}</Text>
          <Button appearance="primary" onClick={() => fetchData().catch(() => undefined)}>
            Retry
          </Button>
        </div>
      </div>
    );
  }

  return (
    <div className={styles.container}>
      <div className={styles.header}>
        <Text className={styles.title}>HR Advisors</Text>
        <SearchBox
          placeholder={subTab === 'requests' ? 'Search requests...' : 'Search advisors...'}
          className={styles.searchBox}
          value={searchQuery}
          onChange={(_e, data) => setSearchQuery(data.value)}
        />
      </div>

      <TabList
        selectedValue={subTab}
        onTabSelect={(_e, d) => {
          setSubTab(d.value as HRSubTab);
          setSearchQuery('');
        }}
        className={styles.subTabList}
      >
        <Tab value="requests">Requests</Tab>
        <Tab value="advisors">HR Advisors</Tab>
      </TabList>

      {subTab === 'requests' ? (
        filteredRequests.length === 0 ? (
          <div className={styles.emptyState}>
            <Text size={400}>No requests found</Text>
            <Text size={300}>
              {requests.length === 0
                ? 'No requests are waiting for HR review yet (after DBS approval).'
                : 'Try adjusting your search criteria'}
            </Text>
          </div>
        ) : (
          <>
            <Table className={styles.table}>
              <TableHeader className={styles.tableHeader}>
                <TableRow>
                  <TableHeaderCell className={styles.tableHeaderCell}>Employee</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Email</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>
                    Business Unit
                  </TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Department</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Date of Exit</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>DBS Status</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>HR Status</TableHeaderCell>
                  <TableHeaderCell className={styles.tableHeaderCell}>Actions</TableHeaderCell>
                </TableRow>
              </TableHeader>
              <TableBody>
                {paginatedRequests.map(req => (
                  <TableRow key={req.Id} className={styles.tableRow}>
                    <TableCell className={styles.tableCell}>{req.Title}</TableCell>
                    <TableCell className={styles.tableCell}>{req.Email}</TableCell>
                    <TableCell className={styles.tableCell}>
                      {req.Business_x0020_Unit?.Title || 'N/A'}
                    </TableCell>
                    <TableCell className={styles.tableCell}>
                      {req.Department?.Title || 'N/A'}
                    </TableCell>
                    <TableCell className={styles.tableCell}>
                      {req.Date ? new Date(req.Date).toLocaleDateString() : 'N/A'}
                    </TableCell>
                    <TableCell className={styles.tableCell}>
                      {req.DBS_x0020_Status || 'Pending'}
                    </TableCell>
                    <TableCell className={styles.tableCell}>
                      {req.HR_x0020_Status || 'Pending'}
                    </TableCell>
                    <TableCell className={styles.tableCell}>
                      <Button
                        className={styles.viewBtn}
                        appearance="secondary"
                        size="small"
                        icon={<EyeRegular />}
                        onClick={() => handleOpenView(req)}
                      >
                        View
                      </Button>
                    </TableCell>
                  </TableRow>
                ))}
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
        )
      ) : filteredAdvisors.length === 0 ? (
        <div className={styles.emptyState}>
          <Text size={400}>No HR Advisors found</Text>
          <Text size={300}>
            {advisors.length === 0
              ? 'No HR Advisors have been added yet. Add them via Settings > Approvers > Managers.'
              : 'Try adjusting your search criteria'}
          </Text>
        </div>
      ) : (
        <div className={styles.grid}>
          {filteredAdvisors.map(advisor => (
            <Card key={advisor.id} className={styles.card}>
              <CardHeader
                image={
                  <Avatar
                    name={advisor.name}
                    image={{ src: advisor.imageUrl }}
                    size={48}
                    color="colorful"
                  />
                }
                header={<Text weight="semibold">{advisor.name}</Text>}
                description={<span className={styles.roleBadge}>{advisor.role}</span>}
              />
              <div className={styles.cardContent}>
                <div className={styles.contactInfo}>
                  <MailRegular />
                  <Text size={200}>{advisor.email}</Text>
                </div>
                <div className={styles.actions}>
                  <Button
                    appearance="primary"
                    size="small"
                    icon={<MailRegular />}
                    onClick={() => window.open(`mailto:${advisor.email}`, '_blank')}
                  >
                    Email
                  </Button>
                </div>
              </div>
            </Card>
          ))}
        </div>
      )}

      <Panel
        isOpen={isViewOpen}
        onDismiss={handleCloseView}
        title={selectedRequest ? `Request Details - ${selectedRequest.Title}` : 'Request Details'}
        size="large"
      >
        {selectedRequest && (
          <>
            {isRequestFullyApproved(selectedRequest) && (
              <div className={styles.summaryActionRow}>
                <Button
                  appearance={showSummary ? 'primary' : 'secondary'}
                  onClick={() => setShowSummary(prev => !prev)}
                >
                  {showSummary ? 'Hide Summary' : 'Summary'}
                </Button>
                <Button
                  appearance="primary"
                  onClick={() => handleDownloadSummaryPdf().catch(() => undefined)}
                >
                  PDF
                </Button>
              </div>
            )}

            {showSummary && isRequestFullyApproved(selectedRequest) ? (
              <div className={styles.summaryRoot}>
                <div className={styles.summaryCard}>
                  <Text className={styles.summaryTitleBar}>Employee Details</Text>
                  <div className={styles.summaryBody}>
                    <div className={styles.summaryGrid}>
                      <div className={styles.summaryItem}>
                        <Text className={styles.summaryLabel}>Name</Text>
                        <Text className={styles.summaryValue}>{selectedRequest.Title}</Text>
                      </div>
                      <div className={styles.summaryItem}>
                        <Text className={styles.summaryLabel}>Personal Email</Text>
                        <Text className={styles.summaryValue}>{selectedRequest.Email}</Text>
                      </div>
                      <div className={styles.summaryItem}>
                        <Text className={styles.summaryLabel}>Business Unit</Text>
                        <Text className={styles.summaryValue}>
                          {selectedRequest.Business_x0020_Unit?.Title || 'N/A'}
                        </Text>
                      </div>
                      <div className={styles.summaryItem}>
                        <Text className={styles.summaryLabel}>Department</Text>
                        <Text className={styles.summaryValue}>
                          {selectedRequest.Department?.Title || 'N/A'}
                        </Text>
                      </div>
                      <div className={styles.summaryItem}>
                        <Text className={styles.summaryLabel}>Exit Date</Text>
                        <Text className={styles.summaryValue}>
                          {formatValue('Date', selectedRequest.Date)}
                        </Text>
                      </div>
                      <div className={styles.summaryItem}>
                        <Text className={styles.summaryLabel}>Exit Remarks</Text>
                        <Text className={styles.summaryValue}>
                          {formatValue('Remarks', selectedRequest.Remarks)}
                        </Text>
                      </div>
                    </div>
                  </div>
                </div>

                {APPROVER_SECTIONS.map(section => {
                  const assignedApprover = (
                    (selectedRequest[section.approverField] as string) || ''
                  ).trim();
                  if (!assignedApprover) return undefined;
                  const sectionStatus = getStatusValue(selectedRequest, section.statusField);
                  const sectionComments = formatValue(
                    section.commentsField,
                    selectedRequest[section.commentsField]
                  );

                  return (
                    <div key={`summary-${section.roleTitle}`} className={styles.summaryCard}>
                      <Text className={styles.summaryTitleBar}>{section.label}</Text>
                      <div className={styles.summaryBody}>
                        <div className={styles.summaryGrid}>
                          <div className={styles.summaryItem}>
                            <Text className={styles.summaryLabel}>Assigned Approver</Text>
                            <Text className={styles.summaryValue}>{assignedApprover}</Text>
                          </div>
                          <div className={styles.summaryItem}>
                            <Text className={styles.summaryLabel}>Status</Text>
                            <Text className={styles.summaryValue}>{sectionStatus}</Text>
                          </div>
                          <div className={styles.summaryItem}>
                            <Text className={styles.summaryLabel}>Comments</Text>
                            <Text className={styles.summaryValue}>{sectionComments}</Text>
                          </div>
                          {(SECTION_EXTRA_FIELDS[section.roleTitle] || []).map(extra => (
                            <div
                              className={styles.summaryItem}
                              key={`${section.roleTitle}-${extra.field as string}`}
                            >
                              <Text className={styles.summaryLabel}>{extra.label}</Text>
                              <Text className={styles.summaryValue}>
                                {formatValue(extra.field, selectedRequest[extra.field])}
                              </Text>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            ) : (
              <>
                <div className={styles.panelSection}>
                  <Text className={styles.panelSectionTitle}>Request Information</Text>
                  <div className={styles.panelGrid}>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Employee</Text>
                      <Text className={styles.panelFieldValue}>{selectedRequest.Title}</Text>
                    </div>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Email</Text>
                      <Text className={styles.panelFieldValue}>{selectedRequest.Email}</Text>
                    </div>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Business Unit</Text>
                      <Text className={styles.panelFieldValue}>
                        {selectedRequest.Business_x0020_Unit?.Title || 'N/A'}
                      </Text>
                    </div>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Department</Text>
                      <Text className={styles.panelFieldValue}>
                        {selectedRequest.Department?.Title || 'N/A'}
                      </Text>
                    </div>
                  </div>
                </div>

                <div className={styles.panelSection}>
                  <Text className={styles.panelSectionTitle}>Approver Routing</Text>
                  <div className={styles.routingList}>
                    {APPROVER_SECTIONS.map(section => {
                      const assignedApprover = (
                        (selectedRequest[section.approverField] as string) || ''
                      ).trim();
                      if (!assignedApprover) return undefined;
                      const sectionStatus = getStatusValue(selectedRequest, section.statusField);
                      const canReroute = normalize(sectionStatus) === 'pending';

                      return (
                        <div className={styles.sectionCard} key={section.roleTitle}>
                          <Text className={styles.sectionTitle}>{section.label}</Text>
                          <div className={styles.sectionRow}>
                            <Text>{assignedApprover}</Text>
                            <Badge className={getStatusClass(sectionStatus)}>{sectionStatus}</Badge>
                          </div>
                          {canReroute && (
                            <div className={styles.sectionRow}>
                              <Button
                                appearance="primary"
                                size="small"
                                onClick={() => handleOpenReroute(section)}
                              >
                                Reroute
                              </Button>
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              </>
            )}
          </>
        )}
      </Panel>

      <Panel
        isOpen={Boolean(rerouteSection)}
        onDismiss={handleCloseReroute}
        title="Reroute Approver"
        size="medium"
      >
        {rerouteSection && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: tokens.spacingVerticalM }}>
            {getRerouteCandidates().length === 0 ? (
              <>
                <Text>There are no other approvers to select in this category.</Text>
                <Text>{rerouteSection.label}</Text>
              </>
            ) : (
              <>
                <Field label={rerouteSection.label} required>
                  <select
                    className={styles.rerouteSelect}
                    value={rerouteTarget}
                    onChange={e => setRerouteTarget(e.target.value)}
                  >
                    <option value="">Select another approver</option>
                    {getRerouteCandidates().map(a => (
                      <option key={a.Id} value={a.Title}>
                        {a.Title} ({a.Email})
                      </option>
                    ))}
                  </select>
                </Field>
                <Field label="Reroute Reason" required>
                  <Textarea
                    value={rerouteReason}
                    onChange={(_e, d) => setRerouteReason(d.value)}
                    placeholder="Provide reason for rerouting..."
                  />
                </Field>
              </>
            )}

            <div
              style={{
                display: 'flex',
                justifyContent: 'flex-end',
                gap: tokens.spacingHorizontalS,
              }}
            >
              {getRerouteCandidates().length > 0 && (
                <Button
                  appearance="primary"
                  onClick={() => handleSubmitReroute().catch(() => undefined)}
                  disabled={!rerouteTarget || !rerouteReason.trim() || isSubmittingReroute}
                >
                  {isSubmittingReroute ? <Spinner size="tiny" /> : 'Submit'}
                </Button>
              )}
              <Button appearance="secondary" onClick={handleCloseReroute}>
                Cancel
              </Button>
            </div>
          </div>
        )}
      </Panel>
    </div>
  );
};
