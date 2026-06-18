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
  SearchRegular,
  DismissCircleRegular,
} from '@fluentui/react-icons';

import * as React from 'react';

import { Panel } from '../common';
import { downloadRequestSummaryPdf, type ISectionSummaryField } from './RequestSummaryPdf';
import {
  getApprovers,
  getApproverRolesByType,
  getRequests,
  getLocations,
  getDepartments,
  getProfilePhotoUrl,
  getSP,
  searchPeople,
  updateRequest,
  REQUEST_SUMMARY_EXTRA_FIELDS,
  REQUEST_SUMMARY_PDF_SECTIONS,
  formatRequestSummaryValue,
} from '../../services';
import type {
  IApprover,
  IApproverRole,
  IRequest,
  ILocation,
  IDepartment,
  IPersonResult,
} from '../../services';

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
  filtersRow: {
    display: 'flex',
    justifyContent: 'flex-end',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    flexWrap: 'wrap',
  },
  filterSelect: {
    minWidth: '180px',
    height: '32px',
    padding: '0 8px',
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    fontSize: tokens.fontSizeBase300,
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
    tableLayout: 'fixed',
    width: '100%',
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
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
  },
  tableRow: {
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  tableCell: {
    padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
    maxWidth: 0,
  },
  colEmployeeId: {
    width: '11%',
  },
  colEmployeeName: {
    width: '13%',
  },
  colLocation: {
    width: '12%',
  },
  colGender: {
    width: '9%',
  },
  colFunction: {
    width: '11%',
  },
  colLevel: {
    width: '8%',
  },
  colDate: {
    width: '10%',
  },
  colReason: {
    width: '13%',
  },
  colStatus: {
    width: '9%',
  },
  colActions: {
    width: '6%',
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
  personPickerNoResults: {
    padding: tokens.spacingVerticalM,
    textAlign: 'center' as const,
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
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
    cursor: 'pointer',
    color: tokens.colorNeutralForeground3,
    fontSize: '16px',
    flexShrink: 0,
    ':hover': {
      color: tokens.colorPaletteRedForeground1,
    },
  },
  summaryActionRow: {
    display: 'flex',
    justifyContent: 'flex-end',
    gap: tokens.spacingHorizontalS,
    marginBottom: tokens.spacingVerticalM,
  },
  summaryRoot: {
    backgroundColor: '#ffffff',
    color: '#000000',
    padding: '28px 48px 56px',
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    boxShadow: tokens.shadow4,
    fontFamily: 'Georgia, "Times New Roman", serif',
    lineHeight: 1.4,
  },
  summaryFormTitle: {
    display: 'block',
    textAlign: 'center',
    color: '#953735',
    fontWeight: tokens.fontWeightBold,
    textDecorationLine: 'underline',
    fontSize: tokens.fontSizeBase500,
    marginBottom: tokens.spacingVerticalXL,
  },
  summaryIntro: {
    display: 'block',
    fontWeight: tokens.fontWeightBold,
    marginBottom: tokens.spacingVerticalXL,
    lineHeight: 1.6,
  },
  summaryPartTitle: {
    display: 'block',
    color: '#953735',
    fontWeight: tokens.fontWeightBold,
    textDecorationLine: 'underline',
    fontSize: tokens.fontSizeBase400,
    marginBottom: tokens.spacingVerticalL,
  },
  summaryLineRow: {
    display: 'flex',
    alignItems: 'flex-end',
    gap: tokens.spacingHorizontalXXS,
    marginBottom: tokens.spacingVerticalM,
  },
  summaryLineLabel: {
    whiteSpace: 'nowrap',
    color: '#000000',
  },
  summaryDottedValue: {
    flex: 1,
    minHeight: '20px',
    borderBottom: '1px dotted #000000',
    paddingLeft: tokens.spacingHorizontalXS,
    wordBreak: 'break-word',
  },
  summaryContactTitle: {
    display: 'block',
    fontWeight: tokens.fontWeightBold,
    marginTop: tokens.spacingVerticalXXL,
    marginBottom: tokens.spacingVerticalXS,
  },
  summaryContactTable: {
    border: '1px solid #000000',
    marginBottom: tokens.spacingVerticalXL,
  },
  summaryContactRow: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    minHeight: '34px',
    borderBottom: '1px solid #000000',
    ':last-child': {
      borderBottom: 'none',
    },
  },
  summaryContactCell: {
    padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalS}`,
    borderRight: '1px solid #000000',
    ':last-child': {
      borderRight: 'none',
    },
  },
  summaryClearanceSection: {
    marginBottom: tokens.spacingVerticalXXL,
  },
  summarySectionHeading: {
    display: 'flex',
    gap: tokens.spacingHorizontalS,
    color: '#953735',
    fontWeight: tokens.fontWeightBold,
    textDecorationLine: 'underline',
    marginBottom: tokens.spacingVerticalM,
  },
  summarySectionNumber: {
    minWidth: '28px',
    textAlign: 'right',
  },
  summaryBulletRow: {
    display: 'flex',
    alignItems: 'flex-end',
    gap: tokens.spacingHorizontalS,
    marginLeft: '52px',
    marginBottom: tokens.spacingVerticalS,
  },
  summaryBullet: {
    width: '12px',
    color: '#000000',
  },
  summaryBulletLabel: {
    whiteSpace: 'nowrap',
  },
  summarySignatureRow: {
    display: 'flex',
    justifyContent: 'center',
    gap: tokens.spacingHorizontalXS,
    marginTop: tokens.spacingVerticalL,
    fontWeight: tokens.fontWeightBold,
  },
  summarySignatureField: {
    display: 'flex',
    alignItems: 'flex-end',
    gap: tokens.spacingHorizontalXXS,
  },
  summarySignatureNameField: {
    width: '240px',
  },
  summarySignatureSignField: {
    width: '210px',
  },
  summarySignatureDateField: {
    width: '130px',
  },
  summarySignatureLine: {
    flex: 1,
    minHeight: '20px',
    borderBottom: '1px dotted #000000',
    paddingLeft: tokens.spacingHorizontalXXS,
  },
  summaryESignature: {
    borderBottom: 'none',
    display: 'flex',
    alignItems: 'center',
  },
  summaryApprovedBadge: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '4px',
    backgroundColor: '#107c10',
    color: '#ffffff',
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase200,
    borderRadius: tokens.borderRadiusMedium,
    padding: `2px ${tokens.spacingHorizontalS}`,
  },
  summaryConfirmation: {
    marginTop: tokens.spacingVerticalXL,
  },
  summaryConfirmationStatement: {
    fontWeight: tokens.fontWeightSemibold,
    color: '#107c10',
  },
  summaryFooter: {
    textAlign: 'center',
    color: '#4f4f4f',
    fontWeight: tokens.fontWeightBold,
    marginTop: tokens.spacingVerticalXXL,
    lineHeight: 1.5,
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
  /** Line managers are chosen via people picker, not the Approver List */
  usesPeoplePicker?: boolean;
}

const getInitials = (name: string): string => {
  const parts = name.trim().split(/\s+/);
  if (parts.length >= 2) return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  return name.substring(0, 2).toUpperCase();
};

const SACCO_ROLE_ALIASES = new Set(['sacco approver', 'saccos approver', 'saaco approver']);

const normalizeRoleText = (value: string | undefined): string =>
  (value || '').trim().replace(/\s+/g, ' ').toLowerCase();

const normalizePersonName = (value: string | undefined): string =>
  (value || '').trim().replace(/\s+/g, ' ').toLowerCase();

const rolesMatchForReroute = (
  approverRoleTitle: string | undefined,
  sectionRoleTitle: string
): boolean => {
  const approverRole = normalizeRoleText(approverRoleTitle);
  const sectionRole = normalizeRoleText(sectionRoleTitle);
  if (approverRole === sectionRole) return true;
  return SACCO_ROLE_ALIASES.has(approverRole) && SACCO_ROLE_ALIASES.has(sectionRole);
};

const APPROVER_SECTIONS: IApproverSectionConfig[] = [
  {
    label: 'Line Manager Approver',
    roleTitle: 'Line Manager',
    approverField: 'Line_x0020_Manager_x0020_Approve',
    emailField: 'Line_x0020_Manager_x0020_Email',
    statusField: 'Line_x0020_Manager_x0020_Status',
    commentsField: 'Line_x0020_Manager_x0020_Comment',
    usesPeoplePicker: true,
  },
  {
    label: 'Fleet Approver',
    roleTitle: 'Fleet Approver',
    approverField: 'Staff_x0020_Shop_x0020_Approver',
    emailField: 'Staff_x0020_Shop_x0020_Email',
    statusField: 'Staff_x0020_Status',
    commentsField: 'Staff_x0020_Comments',
  },
  {
    label: 'Saccos Approver',
    roleTitle: 'Saccos Approver',
    approverField: 'Sacco_x0020_Approver',
    emailField: 'Sacco_x0020_Email',
    statusField: 'Sacco_x0020_Status',
    commentsField: 'Sacco_x0020_Comments',
  },
  {
    label: 'Health & Safety Approver',
    roleTitle: 'Health & Safety Approver',
    approverField: 'Clinic_x0020_Approver',
    emailField: 'Clinic_x0020_Email',
    statusField: 'Clinic_x0020_Status',
    commentsField: 'Clinic_x0020_Comments',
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
    label: 'HR Approver',
    roleTitle: 'HR Approver',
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
    { field: 'WhatsApp_x0020_Removal', label: 'Removal from all company WhatsApp groups' },
    { field: 'Hand_x0020_over_x0020_note', label: 'Hand over note' },
  ],
  'Fleet Approver': [
    { field: 'Fuel_x0020_Card_x0020_Returned', label: 'Fuel Card Returned' },
    {
      field: 'Company_x0020_Car_x0020_Keys',
      label: 'Company car/ Leased vehicle hand over/ Keys',
    },
  ],
  'Saccos Approver': [{ field: 'Loan_x0020_Cleared', label: 'SACCOS loan/dues clearance' }],
  'Health & Safety Approver': [{ field: 'Uniform_x0020_PPE', label: 'Uniform/PPE/Others' }],
  'Finance Approver': [
    { field: 'Credit_x0020_Card', label: 'P/Credit card returned' },
    { field: 'Cash_x0020_Advances', label: 'Loans/Cash advances (if any)' },
    { field: 'Deleted_x0020_Concur', label: 'Deleted from Concur/Corp card' },
  ],
  'Security Approver': [{ field: 'Card_x0020_Deactivated', label: 'Biometric access disabled' }],
  'HR Approver': [
    { field: 'Free_x0020_Issue', label: 'Free Issue/Empty Crate' },
    { field: 'Staff_x0020_ID', label: 'Staff ID' },
    { field: 'Medical_x0020_Cards', label: 'Medical cards' },
    { field: 'Exit_x0020_Interview', label: 'Have you attended an exit interview?' },
  ],
  'DBS Approver': [
    { field: 'JML_x0020_Reference_x0020_No', label: 'JML reference number' },
    { field: 'Sap_x0020_Reference_x0020_No', label: 'Sap reference number' },
    { field: 'Software_x0020_Cleared', label: 'Software cleared' },
    { field: 'Hardware_x0020_Cleared', label: 'Hardware cleared' },
    { field: 'Laptop_x0020_Returned', label: 'Laptop returned' },
    { field: 'Laptop_x0020_Accessories', label: 'Laptop accessories' },
    { field: 'Phone_x0020_Accessories', label: 'Phone/ Accessories returned' },
    { field: 'Mobile_x0020_Recharge', label: 'Mobile recharge cessation' },
  ],
};

const SUMMARY_SECTION_ORDER = [
  'Line Manager',
  'DBS Approver',
  'Security Approver',
  'Finance Approver',
  'Fleet Approver',
  'Saccos Approver',
  'Health & Safety Approver',
  'HR Approver',
];

const SUMMARY_SECTION_TITLES: Record<string, string> = {
  'Line Manager': 'HEAD OF DEPARTMENT/FUNCTIONAL',
  'DBS Approver': 'INFORMATION SYSTEM- (SERVICE DELIVERY MANAGER)',
  'Security Approver': 'SECURITY- (SECURITY MANAGER)',
  'Finance Approver': 'FINANCE',
  'Fleet Approver': 'Fleet Lead/ Demand Health and Safety Manager',
  'Saccos Approver': 'SACCOS- (SACCOS LEADERSHIP)',
  'Health & Safety Approver': 'HEALTH & SAFETY ( HEALTH & SAFETY MANAGER)',
  'HR Approver': 'HUMAN RESOURCES',
};

const SUMMARY_LABEL_OVERRIDES: Record<string, Record<string, string>> = {
  'Line Manager': {
    JML_x0020_Date: 'Last date as per JML',
    Tools_x0020_Keys: 'Tools',
    Company_x0020_Assets: 'Equipment Car/Keys (if applicable)',
    Hand_x0020_over_x0020_note: 'Hand over note',
    WhatsApp_x0020_Removal: 'Removal from all company WhatsApp groups',
  },
  'DBS Approver': {
    JML_x0020_Reference_x0020_No: 'JML Reference number',
    Sap_x0020_Reference_x0020_No: 'SAP Reference number',
    Software_x0020_Cleared: 'Software cleared',
    Hardware_x0020_Cleared: 'Hardware cleared',
    Laptop_x0020_Returned: 'Laptop returned (in good condition)',
    Laptop_x0020_Accessories: 'Laptop accessories',
    Phone_x0020_Accessories: 'Phone/ Accessories returned',
    Mobile_x0020_Recharge: 'Mobile recharge cessation',
  },
  'Security Approver': {
    Card_x0020_Deactivated: 'Biometric access disabled',
  },
  'Finance Approver': {
    Cash_x0020_Advances: 'Loans/Advances',
    Deleted_x0020_Concur: 'Concur/Corp card',
  },
  'Fleet Approver': {
    Fuel_x0020_Card_x0020_Returned: 'Fuel card',
    Company_x0020_Car_x0020_Keys: 'Company car/ Leased vehicle hand over/ Keys',
  },
  'Saccos Approver': {
    Loan_x0020_Cleared: 'SACCOS loan/dues clearance',
  },
  'Health & Safety Approver': {
    Uniform_x0020_PPE: 'Uniform/PPE/Others',
  },
  'HR Approver': {
    Exit_x0020_Interview: 'Exit interviews',
    Free_x0020_Issue: 'Free Issue/Empty Crate',
    Staff_x0020_ID: 'Staff ID',
    Medical_x0020_Cards: 'Medical cards',
  },
};

const SUMMARY_HIDDEN_FIELDS_BY_ROLE: Record<string, Set<string>> = {
  'Line Manager': new Set(['Files_x0020_Manuals']),
  'Finance Approver': new Set(['Credit_x0020_Card']),
};

const normalizeStatusValue = (v: string | undefined): string => (v || '').trim().toLowerCase();

/**
 * Derive the overall request status from the per-stage approver statuses:
 * - "Rejected" if any assigned stage was rejected
 * - "Approved" if every assigned stage is approved
 * - otherwise the stored Status (typically "Pending")
 */
const getRequestOverallStatus = (request: IRequest): string => {
  const assignedSections = APPROVER_SECTIONS.filter(section =>
    Boolean(((request[section.approverField] as string) || '').trim())
  );
  if (assignedSections.length === 0) return request.Status || 'Pending';

  const anyRejected = assignedSections.some(
    section => normalizeStatusValue(request[section.statusField] as string) === 'rejected'
  );
  if (anyRejected) return 'Rejected';

  const allApproved = assignedSections.every(
    section => normalizeStatusValue(request[section.statusField] as string) === 'approved'
  );
  if (allApproved) return 'Approved';

  return request.Status || 'Pending';
};

export const HRAdvisorsPage: React.FC = () => {
  const styles = useStyles();
  const [subTab, setSubTab] = React.useState<HRSubTab>('requests');
  const [searchQuery, setSearchQuery] = React.useState('');
  const [locationFilter, setLocationFilter] = React.useState('');
  const [statusFilter, setStatusFilter] = React.useState('');
  const [functionFilter, setFunctionFilter] = React.useState('');
  const [currentPage, setCurrentPage] = React.useState(1);
  const ITEMS_PER_PAGE = 6;
  const [advisors, setAdvisors] = React.useState<IHRAdvisorDisplay[]>([]);
  const [requests, setRequests] = React.useState<IRequest[]>([]);
  const [locations, setLocations] = React.useState<ILocation[]>([]);
  const [functions, setFunctions] = React.useState<IDepartment[]>([]);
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
  const [reroutePersonSearchQuery, setReroutePersonSearchQuery] = React.useState('');
  const [reroutePersonResults, setReroutePersonResults] = React.useState<IPersonResult[]>([]);
  const [isSearchingReroutePerson, setIsSearchingReroutePerson] = React.useState(false);
  const [showReroutePersonResults, setShowReroutePersonResults] = React.useState(false);
  const [selectedReroutePerson, setSelectedReroutePerson] = React.useState<
    IPersonResult | undefined
  >(undefined);
  const reroutePersonSearchTimeoutRef = React.useRef<ReturnType<typeof setTimeout> | undefined>(
    undefined
  );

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
      const [allRequests, locationsData, functionsData] = await Promise.all([
        getRequests(),
        getLocations(),
        getDepartments(),
      ]);
      setRequests(allRequests);
      setLocations(locationsData);
      setFunctions(functionsData);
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

  const getFunctionValue = React.useCallback(
    (request: IRequest): string =>
      request.Department?.Title || request.Business_x0020_Unit?.Title || 'N/A',
    []
  );

  const locationOptions = React.useMemo(
    () =>
      locations
        .map(location => location.Title)
        .filter(Boolean)
        .sort(),
    [locations]
  );

  const statusOptions = React.useMemo(() => ['Approved', 'Rejected', 'Pending'], []);

  const functionOptions = React.useMemo(
    () =>
      functions
        .map(func => func.Title)
        .filter(Boolean)
        .sort(),
    [functions]
  );

  const filteredRequests = requests.filter(req => {
    const q = searchQuery.toLowerCase();
    const functionValue = getFunctionValue(req);
    const overallStatus = getRequestOverallStatus(req);
    if (locationFilter && req.Location !== locationFilter) return false;
    if (statusFilter && overallStatus !== statusFilter) return false;
    if (functionFilter && functionValue !== functionFilter) return false;

    return (
      req.Title.toLowerCase().includes(q) ||
      req.Email.toLowerCase().includes(q) ||
      (req.Company_x0020_No || '').toLowerCase().includes(q) ||
      (req.Location || '').toLowerCase().includes(q) ||
      (req.Gender || '').toLowerCase().includes(q) ||
      functionValue.toLowerCase().includes(q) ||
      (req.Level || '').toLowerCase().includes(q) ||
      (req.Reason_x0020_of_x0020_Exit || '').toLowerCase().includes(q) ||
      overallStatus.toLowerCase().includes(q)
    );
  });

  const totalPages = Math.max(1, Math.ceil(filteredRequests.length / ITEMS_PER_PAGE));
  const paginatedRequests = React.useMemo(() => {
    const start = (currentPage - 1) * ITEMS_PER_PAGE;
    return filteredRequests.slice(start, start + ITEMS_PER_PAGE);
  }, [filteredRequests, currentPage]);

  React.useEffect(() => {
    setCurrentPage(1);
  }, [searchQuery, subTab, locationFilter, statusFilter, functionFilter]);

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

  const formatTableDate = (value: string | undefined): string => {
    if (!value) return 'N/A';
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) return 'N/A';
    return date.toLocaleDateString('en-GB').replace(/\//g, '.');
  };

  const escapeExcelCell = (value: string): string =>
    value
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

  const handleExportExcel = (): void => {
    const headers = [
      'Employee ID',
      'Employee Name',
      'Location',
      'Gender',
      'Function',
      'Level',
      'Date of leaving',
      'Reason for leaving',
      'Approval Status',
    ];

    const rows = filteredRequests.map(req => [
      req.Company_x0020_No || 'N/A',
      req.Title || 'N/A',
      req.Location || 'N/A',
      req.Gender || 'N/A',
      getFunctionValue(req),
      req.Level || 'N/A',
      formatTableDate(req.Date),
      req.Reason_x0020_of_x0020_Exit || 'N/A',
      getRequestOverallStatus(req),
    ]);

    const tableHtml = `
      <table border="1">
        <thead>
          <tr>${headers.map(header => `<th>${escapeExcelCell(header)}</th>`).join('')}</tr>
        </thead>
        <tbody>
          ${rows
            .map(row => `<tr>${row.map(cell => `<td>${escapeExcelCell(cell)}</td>`).join('')}</tr>`)
            .join('')}
        </tbody>
      </table>
    `;

    const workbookHtml = `
      <html>
        <head>
          <meta charset="utf-8" />
        </head>
        <body>${tableHtml}</body>
      </html>
    `;

    const blob = new Blob([workbookHtml], {
      type: 'application/vnd.ms-excel;charset=utf-8;',
    });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = `hr-clearance-report-${new Date().toISOString().slice(0, 10)}.xls`;
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
    URL.revokeObjectURL(url);
  };

  const formatSummaryValue = (field: keyof IRequest, value: unknown): string => {
    const formatted = formatValue(field, value);
    return formatted === 'N/A' ? '' : formatted;
  };

  const formatSignatureDate = (value: unknown): string => {
    const raw = (value as string) || '';
    const date = raw ? new Date(raw) : new Date();
    if (Number.isNaN(date.getTime())) {
      return new Date().toLocaleDateString();
    }
    return date.toLocaleDateString();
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
      REQUEST_SUMMARY_PDF_SECTIONS,
      REQUEST_SUMMARY_EXTRA_FIELDS,
      formatRequestSummaryValue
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
    setReroutePersonSearchQuery('');
    setReroutePersonResults([]);
    setShowReroutePersonResults(false);
    setSelectedReroutePerson(undefined);
  };

  const handleCloseReroute = (): void => {
    setRerouteSection(undefined);
    setRerouteTarget('');
    setRerouteReason('');
    setReroutePersonSearchQuery('');
    setReroutePersonResults([]);
    setShowReroutePersonResults(false);
    setSelectedReroutePerson(undefined);
  };

  const getCurrentRerouteApproverEmail = (): string => {
    if (!selectedRequest || !rerouteSection?.emailField) return '';
    return ((selectedRequest[rerouteSection.emailField] as string) || '').trim().toLowerCase();
  };

  const getCurrentRerouteApproverName = (): string => {
    if (!selectedRequest || !rerouteSection) return '';
    return ((selectedRequest[rerouteSection.approverField] as string) || '').trim();
  };

  const isSameAsCurrentReroutePerson = (person: IPersonResult): boolean => {
    const currentEmail = getCurrentRerouteApproverEmail();
    const candidateEmail = person.email.trim().toLowerCase();
    if (currentEmail && candidateEmail && currentEmail === candidateEmail) {
      return true;
    }
    return (
      normalizePersonName(person.name) === normalizePersonName(getCurrentRerouteApproverName())
    );
  };

  const handleReroutePersonSearch = (query: string): void => {
    setReroutePersonSearchQuery(query);
    if (reroutePersonSearchTimeoutRef.current) {
      clearTimeout(reroutePersonSearchTimeoutRef.current);
    }
    if (query.trim().length < 2) {
      setReroutePersonResults([]);
      setShowReroutePersonResults(false);
      return;
    }
    setIsSearchingReroutePerson(true);
    setShowReroutePersonResults(true);
    reroutePersonSearchTimeoutRef.current = setTimeout(() => {
      searchPeople(query)
        .then(results => {
          setReroutePersonResults(results.filter(person => !isSameAsCurrentReroutePerson(person)));
          setIsSearchingReroutePerson(false);
        })
        .catch(() => {
          setReroutePersonResults([]);
          setIsSearchingReroutePerson(false);
        });
    }, 300);
  };

  const handleReroutePersonSelect = (person: IPersonResult): void => {
    if (isSameAsCurrentReroutePerson(person)) {
      alert('Please select a different line manager.');
      return;
    }
    setSelectedReroutePerson(person);
    setRerouteTarget(person.name);
    setReroutePersonSearchQuery('');
    setReroutePersonResults([]);
    setShowReroutePersonResults(false);
  };

  const handleClearReroutePerson = (): void => {
    setSelectedReroutePerson(undefined);
    setRerouteTarget('');
    setReroutePersonSearchQuery('');
  };

  const getRerouteCandidates = (): IApprover[] => {
    if (!selectedRequest || !rerouteSection) return [];
    const currentApprover = (
      (selectedRequest[rerouteSection.approverField] as string) || ''
    ).trim();
    const currentApproverEmail = rerouteSection.emailField
      ? ((selectedRequest[rerouteSection.emailField] as string) || '').trim().toLowerCase()
      : '';

    return allApprovers.filter(a => {
      if (!rolesMatchForReroute(a.Role?.Title, rerouteSection.roleTitle)) {
        return false;
      }

      const candidateEmail = (a.Email || '').trim().toLowerCase();
      if (currentApproverEmail && candidateEmail && candidateEmail === currentApproverEmail) {
        return false;
      }

      if (
        currentApprover &&
        normalizePersonName(a.Title) === normalizePersonName(currentApprover) &&
        (!currentApproverEmail || !candidateEmail)
      ) {
        return false;
      }

      return true;
    });
  };

  const handleSubmitReroute = async (): Promise<void> => {
    if (!selectedRequest || !rerouteSection) return;

    const usesPeoplePicker = rerouteSection.usesPeoplePicker === true;
    if (usesPeoplePicker) {
      if (!selectedReroutePerson || !rerouteReason.trim()) return;
      if (isSameAsCurrentReroutePerson(selectedReroutePerson)) {
        alert('Please select a different line manager.');
        return;
      }
    } else if (!rerouteTarget || !rerouteReason.trim()) {
      return;
    }

    setIsSubmittingReroute(true);
    try {
      const sp = getSP();
      const currentUser = await sp.web.currentUser.select('Id', 'Title')();
      const selectedCandidate = usesPeoplePicker
        ? selectedReroutePerson
        : getRerouteCandidates().find(a => {
            if (normalize(a.Title) === normalize(rerouteTarget)) return true;
            return normalizePersonName(a.Title) === normalizePersonName(rerouteTarget);
          });
      const currentApprover = getCurrentRerouteApproverName();
      const reroutedToEmail = usesPeoplePicker
        ? (selectedReroutePerson?.email || '').trim()
        : ((selectedCandidate as IApprover | undefined)?.Email || '').trim();
      const reroutedToName = usesPeoplePicker
        ? (selectedReroutePerson?.name || '').trim()
        : ((selectedCandidate as IApprover | undefined)?.Title || rerouteTarget || '').trim();
      const rerouteApproverName = reroutedToName;
      const payload: Record<string, unknown> = {
        [rerouteSection.approverField]: rerouteApproverName,
        Rerouted: 'Yes',
        ReroutedById: currentUser.Id,
        ReroutedFrom: currentApprover,
        ReroutedTo: reroutedToEmail,
        ReroutedToName: reroutedToName,
        RerouteReason: rerouteReason.trim(),
      };
      if (rerouteSection.emailField) {
        payload[String(rerouteSection.emailField)] = reroutedToEmail;
      }
      await updateRequest(selectedRequest.Id, payload);

      // Update local state immediately so UI reflects reroute without full refresh.
      setRequests(prev =>
        prev.map(r =>
          r.Id === selectedRequest.Id
            ? {
                ...r,
                [rerouteSection.approverField]: rerouteApproverName,
                Rerouted: 'Yes',
                ReroutedBy: { Id: currentUser.Id, Title: currentUser.Title || '' },
                ReroutedFrom: currentApprover,
                ReroutedTo: reroutedToEmail,
                ReroutedToName: reroutedToName,
                RerouteReason: rerouteReason.trim(),
                ...(rerouteSection.emailField
                  ? { [rerouteSection.emailField]: reroutedToEmail }
                  : {}),
              }
            : r
        )
      );
      setSelectedRequest(prev =>
        prev && prev.Id === selectedRequest.Id
          ? {
              ...prev,
              [rerouteSection.approverField]: rerouteApproverName,
              Rerouted: 'Yes',
              ReroutedBy: { Id: currentUser.Id, Title: currentUser.Title || '' },
              ReroutedFrom: currentApprover,
              ReroutedTo: reroutedToEmail,
              ReroutedToName: reroutedToName,
              RerouteReason: rerouteReason.trim(),
              ...(rerouteSection.emailField
                ? { [rerouteSection.emailField]: reroutedToEmail }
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

  const rerouteCandidates = rerouteSection ? getRerouteCandidates() : [];
  const usesReroutePeoplePicker = rerouteSection?.usesPeoplePicker === true;
  const canSubmitReroute = usesReroutePeoplePicker
    ? Boolean(selectedReroutePerson) && Boolean(rerouteReason.trim())
    : Boolean(rerouteTarget) && Boolean(rerouteReason.trim()) && rerouteCandidates.length > 0;
  const showRerouteSubmit = usesReroutePeoplePicker || rerouteCandidates.length > 0;

  const renderReroutePeoplePicker = (): React.ReactNode => {
    if (selectedReroutePerson) {
      return (
        <div className={styles.personPickerSelected}>
          {selectedReroutePerson.imageUrl ? (
            <img
              src={selectedReroutePerson.imageUrl}
              alt={selectedReroutePerson.name}
              className={styles.personPickerSelectedAvatar}
            />
          ) : (
            <div className={styles.personPickerSelectedAvatarFallback}>
              {getInitials(selectedReroutePerson.name)}
            </div>
          )}
          <div className={styles.personPickerSelectedInfo}>
            <span className={styles.personPickerSelectedName}>{selectedReroutePerson.name}</span>
            <span className={styles.personPickerSelectedEmail}>{selectedReroutePerson.email}</span>
          </div>
          <DismissCircleRegular
            className={styles.personPickerRemoveBtn}
            onClick={handleClearReroutePerson}
            role="button"
            tabIndex={0}
          />
        </div>
      );
    }

    return (
      <div className={styles.personPickerWrapper}>
        <div className={styles.personPickerInputWrapper}>
          <SearchRegular className={styles.personPickerSearchIcon} />
          <input
            className={styles.personPickerInput}
            type="text"
            value={reroutePersonSearchQuery}
            onChange={e => handleReroutePersonSearch(e.target.value)}
            onFocus={() => {
              if (reroutePersonResults.length > 0) setShowReroutePersonResults(true);
            }}
            onBlur={() => {
              setTimeout(() => setShowReroutePersonResults(false), 200);
            }}
            placeholder="Search line manager by name or email..."
          />
          {isSearchingReroutePerson && <Spinner size="tiny" />}
        </div>
        {showReroutePersonResults && (
          <div className={styles.personPickerResults}>
            {reroutePersonResults.length === 0 ? (
              <div className={styles.personPickerNoResults}>
                {isSearchingReroutePerson
                  ? 'Searching...'
                  : reroutePersonSearchQuery.length >= 2
                    ? 'No people found'
                    : 'Type at least 2 characters to search'}
              </div>
            ) : (
              reroutePersonResults.map((person, idx) => (
                <div
                  key={`${person.email}-${idx}`}
                  className={styles.personPickerItem}
                  onClick={() => handleReroutePersonSelect(person)}
                  role="button"
                  tabIndex={0}
                  onKeyDown={e => e.key === 'Enter' && handleReroutePersonSelect(person)}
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
    );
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
          setLocationFilter('');
          setStatusFilter('');
          setFunctionFilter('');
        }}
        className={styles.subTabList}
      >
        <Tab value="requests">Requests</Tab>
        <Tab value="advisors">HR Advisors</Tab>
      </TabList>

      {subTab === 'requests' && (
        <div className={styles.filtersRow}>
          <select
            className={styles.filterSelect}
            value={locationFilter}
            onChange={e => setLocationFilter(e.target.value)}
          >
            <option value="">All Locations</option>
            {locationOptions.map(location => (
              <option key={location} value={location}>
                {location}
              </option>
            ))}
          </select>

          <select
            className={styles.filterSelect}
            value={statusFilter}
            onChange={e => setStatusFilter(e.target.value)}
          >
            <option value="">All Statuses</option>
            {statusOptions.map(status => (
              <option key={status} value={status}>
                {status}
              </option>
            ))}
          </select>

          <select
            className={styles.filterSelect}
            value={functionFilter}
            onChange={e => setFunctionFilter(e.target.value)}
          >
            <option value="">All Functions</option>
            {functionOptions.map(functionName => (
              <option key={functionName} value={functionName}>
                {functionName}
              </option>
            ))}
          </select>

          <Button
            appearance="primary"
            onClick={handleExportExcel}
            disabled={filteredRequests.length === 0}
          >
            Export Excel
          </Button>
        </div>
      )}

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
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colEmployeeId}`}>
                    Employee ID
                  </TableHeaderCell>
                  <TableHeaderCell
                    className={`${styles.tableHeaderCell} ${styles.colEmployeeName}`}
                  >
                    Employee Name
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colLocation}`}>
                    Location
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colGender}`}>
                    Gender
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colFunction}`}>
                    Function
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colLevel}`}>
                    Level
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colDate}`}>
                    Date of leaving
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colReason}`}>
                    Reason for leaving
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colStatus}`}>
                    Approval Status
                  </TableHeaderCell>
                  <TableHeaderCell className={`${styles.tableHeaderCell} ${styles.colActions}`}>
                    Actions
                  </TableHeaderCell>
                </TableRow>
              </TableHeader>
              <TableBody>
                {paginatedRequests.map(req => {
                  const functionValue = getFunctionValue(req);
                  return (
                    <TableRow key={req.Id} className={styles.tableRow}>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colEmployeeId}`}
                        title={req.Company_x0020_No || 'N/A'}
                      >
                        {req.Company_x0020_No || 'N/A'}
                      </TableCell>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colEmployeeName}`}
                        title={req.Title}
                      >
                        {req.Title}
                      </TableCell>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colLocation}`}
                        title={req.Location || 'N/A'}
                      >
                        {req.Location || 'N/A'}
                      </TableCell>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colGender}`}
                        title={req.Gender || 'N/A'}
                      >
                        {req.Gender || 'N/A'}
                      </TableCell>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colFunction}`}
                        title={functionValue}
                      >
                        {functionValue}
                      </TableCell>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colLevel}`}
                        title={req.Level || 'N/A'}
                      >
                        {req.Level || 'N/A'}
                      </TableCell>
                      <TableCell className={`${styles.tableCell} ${styles.colDate}`}>
                        {formatTableDate(req.Date)}
                      </TableCell>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colReason}`}
                        title={req.Reason_x0020_of_x0020_Exit || 'N/A'}
                      >
                        {req.Reason_x0020_of_x0020_Exit || 'N/A'}
                      </TableCell>
                      <TableCell
                        className={`${styles.tableCell} ${styles.colStatus}`}
                        title={getRequestOverallStatus(req)}
                      >
                        <Badge
                          className={getStatusClass(getRequestOverallStatus(req))}
                          appearance="filled"
                        >
                          {getRequestOverallStatus(req)}
                        </Badge>
                      </TableCell>
                      <TableCell className={`${styles.tableCell} ${styles.colActions}`}>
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
                <Text className={styles.summaryFormTitle}>EXIT CLEARANCE FORM</Text>

                <Text className={styles.summaryIntro}>
                  This form is to be completed by exiting employee, duly signed off by all relevant
                  line managers and submitted to the HR department. An employee will receive his/her
                  final dues on satisfactory completion and submission of the clearance form to the
                  HR department. Final dues will be paid 21 working days after submission of
                  completed exit clearance during payroll run.
                </Text>

                <Text className={styles.summaryPartTitle}>PART A: EMPLOYEE DETAILS</Text>

                <div className={styles.summaryLineRow}>
                  <Text className={styles.summaryLineLabel}>Employee&apos;s Name:</Text>
                  <Text className={styles.summaryDottedValue}>{selectedRequest.Title}</Text>
                  <Text className={styles.summaryLineLabel}>Employee no.</Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue('Company_x0020_No', selectedRequest.Company_x0020_No)}
                  </Text>
                </div>

                <div className={styles.summaryLineRow}>
                  <Text className={styles.summaryLineLabel}>Job Title:</Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue('Job_x0020_Title', selectedRequest.Job_x0020_Title)}
                  </Text>
                  <Text className={styles.summaryLineLabel}>Department</Text>
                  <Text className={styles.summaryDottedValue}>
                    {selectedRequest.Department?.Title || ''}
                  </Text>
                </div>

                <div className={styles.summaryLineRow}>
                  <Text className={styles.summaryLineLabel}>
                    Reason for Separation (Resignation/ Termination/Contract End etc.,)
                  </Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue(
                      'Reason_x0020_of_x0020_Exit',
                      selectedRequest.Reason_x0020_of_x0020_Exit
                    )}
                  </Text>
                </div>

                <div className={styles.summaryLineRow}>
                  <Text className={styles.summaryLineLabel}>Last date on duty:</Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue('Date', selectedRequest.Date)}
                  </Text>
                </div>

                <div className={styles.summaryLineRow}>
                  <Text className={styles.summaryLineLabel}>Country:</Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue('Country', selectedRequest.Country)}
                  </Text>
                  <Text className={styles.summaryLineLabel}>Location:</Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue('Location', selectedRequest.Location)}
                  </Text>
                </div>

                <div className={styles.summaryLineRow}>
                  <Text className={styles.summaryLineLabel}>Gender:</Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue('Gender', selectedRequest.Gender)}
                  </Text>
                  <Text className={styles.summaryLineLabel}>Level:</Text>
                  <Text className={styles.summaryDottedValue}>
                    {formatSummaryValue('Level', selectedRequest.Level)}
                  </Text>
                </div>

                <Text className={styles.summaryContactTitle}>Employee contacts :</Text>
                <div className={styles.summaryContactTable}>
                  <div className={styles.summaryContactRow}>
                    <div className={styles.summaryContactCell}>
                      Mobile No:{' '}
                      {formatSummaryValue(
                        'Mobile_x0020_Number',
                        selectedRequest.Mobile_x0020_Number
                      )}
                    </div>
                    <div className={styles.summaryContactCell}>
                      Personal Email: {formatSummaryValue('Email', selectedRequest.Email)}
                    </div>
                  </div>
                  <div className={styles.summaryContactRow}>
                    <div className={styles.summaryContactCell}>
                      P. O. Box: {formatSummaryValue('POBOX', selectedRequest.POBOX)}
                    </div>
                    <div className={styles.summaryContactCell}>
                      Physical Address: {formatSummaryValue('Address', selectedRequest.Address)}
                    </div>
                  </div>
                </div>

                <Text className={styles.summaryPartTitle}>PART B: FUNCTIONAL CLEARANCE</Text>

                {SUMMARY_SECTION_ORDER.map((roleTitle, index) => {
                  const section = APPROVER_SECTIONS.find(s => s.roleTitle === roleTitle);
                  if (!section) return undefined;

                  const hiddenFields =
                    SUMMARY_HIDDEN_FIELDS_BY_ROLE[roleTitle] || new Set<string>();
                  const extraFields = (SECTION_EXTRA_FIELDS[roleTitle] || []).filter(
                    extra => !hiddenFields.has(extra.field as string)
                  );
                  const sectionComments = formatSummaryValue(
                    section.commentsField,
                    selectedRequest[section.commentsField]
                  );
                  const assignedApprover = (
                    (selectedRequest[section.approverField] as string) || ''
                  ).trim();
                  const sectionStatus = (
                    (selectedRequest[section.statusField] as string) || ''
                  ).trim();
                  const approvalDate =
                    normalize(sectionStatus) === 'approved'
                      ? formatSignatureDate(selectedRequest.Modified)
                      : '';

                  return (
                    <div
                      key={`summary-form-${roleTitle}`}
                      className={styles.summaryClearanceSection}
                    >
                      <div className={styles.summarySectionHeading}>
                        <span className={styles.summarySectionNumber}>{index + 1}.</span>
                        <span>{SUMMARY_SECTION_TITLES[roleTitle] || section.label}</span>
                      </div>

                      {extraFields.map(extra => {
                        const label =
                          SUMMARY_LABEL_OVERRIDES[roleTitle]?.[extra.field as string] ||
                          extra.label.replace(/\.$/, '');
                        return (
                          <div
                            className={styles.summaryBulletRow}
                            key={`${roleTitle}-${extra.field as string}`}
                          >
                            <span className={styles.summaryBullet}>&bull;</span>
                            <span className={styles.summaryBulletLabel}>{label}</span>
                            <span className={styles.summaryDottedValue}>
                              {formatSummaryValue(extra.field, selectedRequest[extra.field])}
                            </span>
                          </div>
                        );
                      })}

                      <div className={styles.summaryBulletRow}>
                        <span className={styles.summaryBullet}>&bull;</span>
                        <span className={styles.summaryBulletLabel}>Remarks</span>
                        <span className={styles.summaryDottedValue}>{sectionComments}</span>
                      </div>

                      <div className={styles.summarySignatureRow}>
                        <span
                          className={`${styles.summarySignatureField} ${styles.summarySignatureNameField}`}
                        >
                          <span>Name:</span>
                          <span className={styles.summarySignatureLine}>{assignedApprover}</span>
                        </span>
                        <span
                          className={`${styles.summarySignatureField} ${styles.summarySignatureSignField}`}
                        >
                          <span>E-Signature:</span>
                          <span
                            className={`${styles.summarySignatureLine} ${styles.summaryESignature}`}
                          >
                            {normalize(sectionStatus) === 'approved' ? (
                              <span className={styles.summaryApprovedBadge}>
                                {'\u2713'} Approved
                              </span>
                            ) : (
                              ''
                            )}
                          </span>
                        </span>
                        <span
                          className={`${styles.summarySignatureField} ${styles.summarySignatureDateField}`}
                        >
                          <span>Date:</span>
                          <span className={styles.summarySignatureLine}>{approvalDate}</span>
                        </span>
                      </div>
                    </div>
                  );
                })}

                <div className={styles.summaryConfirmation}>
                  <Text className={styles.summaryPartTitle}>
                    PART C: CONFIRMATION &amp; SIGNATURES
                  </Text>
                  <Text className={styles.summaryConfirmationStatement}>
                    This document has been electronically signed by all parties
                  </Text>
                </div>

                <div className={styles.summaryFooter}>
                  Serengeti Breweries Ltd | Plot 117/2 Access Road, Nelson Mandela Expressway,
                  <br />
                  Chang&apos;ombe Industrial area | P.O.Box 41080, Dar es Salaam, Tanzania | Email:
                  info.SBL@diageo.com
                  <br />
                  Telephone: 0699 114 343
                </div>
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
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Country</Text>
                      <Text className={styles.panelFieldValue}>
                        {selectedRequest.Country || 'N/A'}
                      </Text>
                    </div>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Location</Text>
                      <Text className={styles.panelFieldValue}>
                        {selectedRequest.Location || 'N/A'}
                      </Text>
                    </div>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Gender</Text>
                      <Text className={styles.panelFieldValue}>
                        {selectedRequest.Gender || 'N/A'}
                      </Text>
                    </div>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Level</Text>
                      <Text className={styles.panelFieldValue}>
                        {selectedRequest.Level || 'N/A'}
                      </Text>
                    </div>
                    <div className={styles.panelGridItem}>
                      <Text className={styles.panelFieldLabel}>Reason for leaving</Text>
                      <Text className={styles.panelFieldValue}>
                        {selectedRequest.Reason_x0020_of_x0020_Exit || 'N/A'}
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
            {usesReroutePeoplePicker ? (
              <>
                <Text>
                  Line managers are selected from the organization directory, not the Approver List.
                </Text>
                <Field label={rerouteSection.label} required>
                  {renderReroutePeoplePicker()}
                </Field>
                <Field label="Reroute Reason" required>
                  <Textarea
                    value={rerouteReason}
                    onChange={(_e, d) => setRerouteReason(d.value)}
                    placeholder="Provide reason for rerouting..."
                  />
                </Field>
              </>
            ) : rerouteCandidates.length === 0 ? (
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
                    {rerouteCandidates.map(a => (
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
              {showRerouteSubmit && (
                <Button
                  appearance="primary"
                  onClick={() => handleSubmitReroute().catch(() => undefined)}
                  disabled={!canSubmitReroute || isSubmittingReroute}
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
