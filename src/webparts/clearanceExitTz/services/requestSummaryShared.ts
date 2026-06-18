import type { IRequest } from './requestsService';
import type {
  IApproverPdfSection,
  ISectionSummaryField,
} from '../components/HRAdvisors/RequestSummaryPdf';

export const REQUEST_SUMMARY_LIBRARY_NAME = 'Request Summary';

export const REQUEST_SUMMARY_PDF_SECTIONS: IApproverPdfSection[] = [
  {
    label: 'Line Manager Approver',
    roleTitle: 'Line Manager',
    approverField: 'Line_x0020_Manager_x0020_Approve',
    statusField: 'Line_x0020_Manager_x0020_Status',
    commentsField: 'Line_x0020_Manager_x0020_Comment',
  },
  {
    label: 'Fleet Approver',
    roleTitle: 'Fleet Approver',
    approverField: 'Staff_x0020_Shop_x0020_Approver',
    statusField: 'Staff_x0020_Status',
    commentsField: 'Staff_x0020_Comments',
  },
  {
    label: 'Saccos Approver',
    roleTitle: 'Saccos Approver',
    approverField: 'Sacco_x0020_Approver',
    statusField: 'Sacco_x0020_Status',
    commentsField: 'Sacco_x0020_Comments',
  },
  {
    label: 'Health & Safety Approver',
    roleTitle: 'Health & Safety Approver',
    approverField: 'Clinic_x0020_Approver',
    statusField: 'Clinic_x0020_Status',
    commentsField: 'Clinic_x0020_Comments',
  },
  {
    label: 'Finance Approver',
    roleTitle: 'Finance Approver',
    approverField: 'Finance_x0020_Approver',
    statusField: 'Finance_x0020_Status',
    commentsField: 'Finance_x0020_Comments',
  },
  {
    label: 'Security Approver',
    roleTitle: 'Security Approver',
    approverField: 'Security_x0020_Approver',
    statusField: 'Security_x0020_Status',
    commentsField: 'Security_x0020_Comments',
  },
  {
    label: 'HR Approver',
    roleTitle: 'HR Approver',
    approverField: 'HR_x0020_Business_x0020_Partner_',
    statusField: 'HR_x0020_Status',
    commentsField: 'HR_x0020_Comments',
  },
  {
    label: 'DBS Approver',
    roleTitle: 'DBS Approver',
    approverField: 'DBS_x0020_Approver',
    statusField: 'DBS_x0020_Status',
    commentsField: 'DBS_x0020_Comments',
  },
];

export const REQUEST_SUMMARY_EXTRA_FIELDS: Record<string, ISectionSummaryField[]> = {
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

export const formatRequestSummaryValue = (field: keyof IRequest, value: unknown): string => {
  const raw = (value as string) || '';
  if (!raw) return 'N/A';
  if (field === 'Date' || field === 'JML_x0020_Date') {
    const d = new Date(raw);
    if (!Number.isNaN(d.getTime())) return d.toLocaleString();
  }
  return raw;
};

export const getEmployeeSummaryEmail = (request: IRequest): string =>
  (request.Employee_x0020_Email || request.Email || '').trim();

export const buildRequestSummaryFileName = (request: IRequest): string => {
  const safeName = (request.Title || 'employee')
    .replace(/[^a-zA-Z0-9-_]+/g, '-')
    .replace(/-+/g, '-')
    .replace(/^-|-$/g, '')
    .substring(0, 80);
  return `clearance-summary-${request.Id}-${safeName || 'request'}.pdf`;
};
