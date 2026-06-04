import { Document, Page, Text, View, StyleSheet, Svg, Path, pdf } from '@react-pdf/renderer';
import * as React from 'react';

import type { IRequest } from '../../services';

export interface ISectionSummaryField {
  field: keyof IRequest;
  label: string;
}

export interface IApproverPdfSection {
  label: string;
  roleTitle: string;
  approverField: keyof IRequest;
  statusField: keyof IRequest;
  commentsField: keyof IRequest;
}

interface IRequestSummaryPdfDocumentProps {
  request: IRequest;
  sections: IApproverPdfSection[];
  sectionExtraFields: Record<string, ISectionSummaryField[]>;
  formatValue: (field: keyof IRequest, value: unknown) => string;
}

const styles = StyleSheet.create({
  page: {
    paddingTop: 24,
    paddingRight: 58,
    paddingBottom: 72,
    paddingLeft: 58,
    fontSize: 10.5,
    fontFamily: 'Helvetica',
    color: '#000000',
  },
  pageTitle: {
    fontSize: 12,
    fontWeight: 700,
    textAlign: 'center',
    color: '#953735',
    textDecoration: 'underline',
    marginBottom: 24,
  },
  intro: {
    fontSize: 10.5,
    fontWeight: 700,
    lineHeight: 1.45,
    textAlign: 'justify',
    marginBottom: 20,
  },
  partTitle: {
    fontSize: 12,
    fontWeight: 700,
    color: '#953735',
    textDecoration: 'underline',
    marginBottom: 18,
  },
  employeeBlock: {
    marginBottom: 26,
  },
  inlineRow: {
    display: 'flex',
    flexDirection: 'row',
    alignItems: 'flex-end',
    marginBottom: 12,
  },
  inlineLabel: {
    fontSize: 10.5,
  },
  inlineValue: {
    flexGrow: 1,
    borderBottom: '1 dotted #000000',
    minHeight: 13,
    paddingLeft: 4,
    paddingBottom: 1,
    fontSize: 10,
  },
  contactsTitle: {
    fontWeight: 700,
    marginBottom: 6,
  },
  contactTable: {
    border: '1 solid #000000',
    marginBottom: 22,
  },
  contactRow: {
    display: 'flex',
    flexDirection: 'row',
    minHeight: 26,
  },
  contactCell: {
    width: '50%',
    borderRight: '1 solid #000000',
    paddingTop: 6,
    paddingRight: 8,
    paddingBottom: 4,
    paddingLeft: 8,
  },
  contactCellLast: {
    width: '50%',
    paddingTop: 6,
    paddingRight: 8,
    paddingBottom: 4,
    paddingLeft: 8,
  },
  contactRowDivider: {
    borderBottom: '1 solid #000000',
  },
  partBTitle: {
    fontSize: 12,
    fontWeight: 700,
    color: '#953735',
    textDecoration: 'underline',
    marginBottom: 4,
  },
  clearanceSection: {
    marginBottom: 28,
  },
  sectionHeadingRow: {
    display: 'flex',
    flexDirection: 'row',
    marginBottom: 12,
  },
  sectionNumber: {
    width: 22,
    fontSize: 11,
    fontWeight: 700,
    color: '#953735',
    textAlign: 'right',
    marginRight: 10,
  },
  sectionHeading: {
    fontSize: 11,
    fontWeight: 700,
    color: '#953735',
    textDecoration: 'underline',
  },
  bulletRow: {
    display: 'flex',
    flexDirection: 'row',
    alignItems: 'flex-end',
    marginLeft: 44,
    marginBottom: 9,
  },
  bullet: {
    width: 14,
    fontSize: 9,
  },
  bulletLabel: {
    fontSize: 10.5,
  },
  dottedValue: {
    flexGrow: 1,
    borderBottom: '1 dotted #000000',
    minHeight: 12,
    paddingLeft: 3,
    paddingBottom: 1,
    fontSize: 10,
  },
  signatureRow: {
    display: 'flex',
    flexDirection: 'row',
    justifyContent: 'center',
    marginTop: 20,
    gap: 8,
  },
  signatureField: {
    display: 'flex',
    flexDirection: 'row',
    alignItems: 'flex-end',
  },
  signatureLabel: {
    fontSize: 10,
    fontWeight: 700,
  },
  signatureValue: {
    flexGrow: 1,
    borderBottom: '1 dotted #000000',
    minHeight: 14,
    paddingLeft: 3,
    paddingBottom: 1,
    fontSize: 10,
    fontWeight: 700,
  },
  approvedBadge: {
    display: 'flex',
    flexDirection: 'row',
    alignItems: 'center',
    backgroundColor: '#107c10',
    borderRadius: 8,
    paddingTop: 2,
    paddingBottom: 2,
    paddingLeft: 6,
    paddingRight: 8,
  },
  approvedBadgeText: {
    color: '#ffffff',
    fontFamily: 'Helvetica-Bold',
    fontWeight: 700,
    fontSize: 9,
    marginLeft: 3,
  },
  confirmationBlock: {
    marginTop: 10,
  },
  confirmationRow: {
    display: 'flex',
    flexDirection: 'row',
    alignItems: 'flex-end',
    marginBottom: 34,
  },
  confirmationNumber: {
    width: 28,
  },
  footer: {
    position: 'absolute',
    left: 58,
    right: 58,
    bottom: 24,
    textAlign: 'center',
    color: '#4f4f4f',
    fontSize: 9,
    fontWeight: 700,
    lineHeight: 1.35,
  },
  pageNumber: {
    position: 'absolute',
    left: 0,
    right: 0,
    bottom: 53,
    textAlign: 'center',
    color: '#c0504d',
    fontSize: 10,
  },
});

const footerText =
  'Serengeti Breweries Ltd  |  Plot 117/2 Access Road, Nelson Mandela Expressway,\n' +
  "Chang'ombe Industrial area  |  P.O.Box 41080, Dar es Salaam, Tanzania  |  Email: info.SBL@diageo.com\n" +
  'Telephone: 0699 114 343';

const sectionTitleByRole: Record<string, string> = {
  'Line Manager': 'HEAD OF DEPARTMENT/FUNCTIONAL',
  'DBS Approver': 'INFORMATION SYSTEM- (SERVICE DELIVERY MANAGER)',
  'Security Approver': 'SECURITY- (SECURITY MANAGER)',
  'Finance Approver': 'FINANCE',
  'Fleet Approver': 'Fleet Lead/ Demand Health and Safety Manager',
  'Sacco Approver': 'SACCOS- (SACCOS LEADERSHIP)',
  'Health & Safety Approver': 'HEALTH & SAFETY ( HEALTH & SAFETY MANAGER)',
  'HR Approver': 'HUMAN RESOURCES',
};

const sectionOrder = [
  'Line Manager',
  'DBS Approver',
  'Security Approver',
  'Finance Approver',
  'Fleet Approver',
  'Sacco Approver',
  'Health & Safety Approver',
  'HR Approver',
];

const labelOverrides: Record<string, Record<string, string>> = {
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
  'Sacco Approver': {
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

const hiddenFieldsByRole: Record<string, Set<string>> = {
  'Line Manager': new Set(['Files_x0020_Manuals']),
  'Finance Approver': new Set(['Credit_x0020_Card']),
};

const formatPdfValue = (
  field: keyof IRequest,
  value: unknown,
  formatValue: (field: keyof IRequest, value: unknown) => string
): string => {
  const formatted = formatValue(field, value);
  return formatted === 'N/A' ? '' : formatted;
};

const DottedLine: React.FC<{ label: string; value?: string }> = ({ label, value = '' }) => (
  <View style={styles.inlineRow}>
    <Text style={styles.inlineLabel}>{label}</Text>
    <Text style={styles.inlineValue}>{value}</Text>
  </View>
);

const BulletLine: React.FC<{ label: string; value?: string }> = ({ label, value = '' }) => (
  <View style={styles.bulletRow}>
    <Text style={styles.bullet}>▪</Text>
    <Text style={styles.bulletLabel}>{label}</Text>
    <Text style={styles.dottedValue}>{value}</Text>
  </View>
);

const SignatureField: React.FC<{
  label: string;
  value?: string;
  width: number;
}> = ({ label, value = '', width }) => (
  <View style={[styles.signatureField, { width }]}>
    <Text style={styles.signatureLabel}>{label}: </Text>
    <Text style={styles.signatureValue}>{value}</Text>
  </View>
);

const ApprovedBadge: React.FC = () => (
  <View style={styles.approvedBadge}>
    <Svg width={9} height={9} viewBox="0 0 24 24">
      <Path d="M4 12 l5 5 L20 5" stroke="#ffffff" strokeWidth={3.5} fill="none" />
    </Svg>
    <Text style={styles.approvedBadgeText}>Approved</Text>
  </View>
);

const ESignatureField: React.FC<{ width: number; signed: boolean }> = ({ width, signed }) => (
  <View style={[styles.signatureField, { width }]}>
    <Text style={styles.signatureLabel}>E-Signature: </Text>
    {signed ? <ApprovedBadge /> : <Text style={styles.signatureValue} />}
  </View>
);

const SignatureRow: React.FC<{ name?: string; date?: string; signed?: boolean }> = ({
  name = '',
  date = '',
  signed = false,
}) => (
  <View style={styles.signatureRow} wrap={false}>
    <SignatureField label="Name" value={name} width={170} />
    <ESignatureField width={170} signed={signed} />
    <SignatureField label="Date" value={date} width={90} />
  </View>
);

const formatSignatureDate = (value: unknown): string => {
  const raw = (value as string) || '';
  const date = raw ? new Date(raw) : new Date();
  if (Number.isNaN(date.getTime())) {
    return new Date().toLocaleDateString();
  }
  return date.toLocaleDateString();
};

const PdfFooter: React.FC = () => (
  <>
    <Text
      fixed
      style={styles.pageNumber}
      render={({ pageNumber, totalPages }) => `${pageNumber}/${totalPages}`}
    />
    <Text fixed style={styles.footer}>
      {footerText}
    </Text>
  </>
);

export const RequestSummaryPdfDocument: React.FC<IRequestSummaryPdfDocumentProps> = ({
  request,
  sections,
  sectionExtraFields,
  formatValue,
}) => (
  <Document>
    <Page size="A4" style={styles.page}>
      <PdfFooter />
      <Text style={styles.pageTitle}>EXIT CLEARANCE FORM</Text>

      <Text style={styles.intro}>
        This form is to be completed by exiting employee, duly signed off by all relevant line
        managers and submitted to the HR department. An employee will receive his/her final dues on
        satisfactory completion and submission of the clearance form to the HR department. Final
        dues will be paid 21 working days after submission of completed exit clearance during
        payroll run.
      </Text>

      <View style={styles.employeeBlock}>
        <Text style={styles.partTitle}>PART A: EMPLOYEE DETAILS</Text>

        <DottedLine label="Employee's Name: " value={request.Title} />
        <DottedLine
          label="Employee no."
          value={formatPdfValue('Company_x0020_No', request.Company_x0020_No, formatValue)}
        />
        <View style={styles.inlineRow}>
          <Text style={styles.inlineLabel}>Job Title: </Text>
          <Text style={styles.inlineValue}>
            {formatPdfValue('Job_x0020_Title', request.Job_x0020_Title, formatValue)}
          </Text>
          <Text style={styles.inlineLabel}> Department</Text>
          <Text style={styles.inlineValue}>{request.Department?.Title || ''}</Text>
        </View>
        <DottedLine
          label="Reason for Separation (Resignation/ Termination/Contract End etc.,) "
          value={formatPdfValue(
            'Reason_x0020_of_x0020_Exit',
            request.Reason_x0020_of_x0020_Exit,
            formatValue
          )}
        />
        <DottedLine
          label="Last date on duty: "
          value={formatPdfValue('Date', request.Date, formatValue)}
        />
        <View style={styles.inlineRow}>
          <Text style={styles.inlineLabel}>Country: </Text>
          <Text style={styles.inlineValue}>
            {formatPdfValue('Country', request.Country, formatValue)}
          </Text>
          <Text style={styles.inlineLabel}> Location: </Text>
          <Text style={styles.inlineValue}>
            {formatPdfValue('Location', request.Location, formatValue)}
          </Text>
        </View>
        <View style={styles.inlineRow}>
          <Text style={styles.inlineLabel}>Gender: </Text>
          <Text style={styles.inlineValue}>
            {formatPdfValue('Gender', request.Gender, formatValue)}
          </Text>
          <Text style={styles.inlineLabel}> Level: </Text>
          <Text style={styles.inlineValue}>
            {formatPdfValue('Level', request.Level, formatValue)}
          </Text>
        </View>

        <Text style={styles.contactsTitle}>Employee contacts :</Text>
        <View style={styles.contactTable}>
          <View style={[styles.contactRow, styles.contactRowDivider]}>
            <Text style={styles.contactCell}>
              Mobile No:{' '}
              {formatPdfValue('Mobile_x0020_Number', request.Mobile_x0020_Number, formatValue)}
            </Text>
            <Text style={styles.contactCellLast}>
              Personal Email: {formatPdfValue('Email', request.Email, formatValue)}
            </Text>
          </View>
          <View style={styles.contactRow}>
            <Text style={styles.contactCell}>
              P. O. Box: {formatPdfValue('Address', request.Address, formatValue)}
            </Text>
            <Text style={styles.contactCellLast}>Physical Address:</Text>
          </View>
        </View>
      </View>

      <Text style={styles.partBTitle}>PART B: FUNCTIONAL CLEARANCE</Text>

      {sectionOrder.map((roleTitle, index) => {
        const section = sections.find(s => s.roleTitle === roleTitle);
        if (!section) return undefined;

        const hiddenFields = hiddenFieldsByRole[roleTitle] || new Set<string>();
        const extraFields = (sectionExtraFields[roleTitle] || []).filter(
          extra => !hiddenFields.has(extra.field as string)
        );
        const comments = formatPdfValue(
          section.commentsField,
          request[section.commentsField],
          formatValue
        );
        const assignedApprover = ((request[section.approverField] as string) || '').trim();
        const sectionStatus = ((request[section.statusField] as string) || '').trim();
        const approvalDate =
          sectionStatus.toLowerCase() === 'approved' ? formatSignatureDate(request.Modified) : '';

        return (
          <View key={`form-section-${roleTitle}`} style={styles.clearanceSection}>
            <View style={styles.sectionHeadingRow}>
              <Text style={styles.sectionNumber}>{index + 1}.</Text>
              <Text style={styles.sectionHeading}>
                {sectionTitleByRole[roleTitle] || section.label}
              </Text>
            </View>

            {extraFields.map(extra => {
              const label =
                labelOverrides[roleTitle]?.[extra.field as string] ||
                extra.label.replace(/\.$/, '');
              return (
                <BulletLine
                  key={`form-line-${roleTitle}-${extra.field as string}`}
                  label={label}
                  value={formatPdfValue(extra.field, request[extra.field], formatValue)}
                />
              );
            })}
            <BulletLine label="Remarks" value={comments} />
            <SignatureRow
              name={assignedApprover}
              date={approvalDate}
              signed={sectionStatus.toLowerCase() === 'approved'}
            />
          </View>
        );
      })}

      <View style={styles.confirmationBlock}>
        <Text style={styles.partTitle}>PART C: CONFIRMATION &amp; SIGNATURES</Text>
        <View style={styles.confirmationRow}>
          <Text style={styles.confirmationNumber}>i.</Text>
          <Text style={styles.inlineLabel}>Employee Name</Text>
          <Text style={styles.inlineValue}>{request.Title}</Text>
          <Text style={styles.inlineLabel}>Signature/Date</Text>
          <Text style={styles.inlineValue} />
        </View>
        <View style={styles.confirmationRow}>
          <Text style={styles.confirmationNumber}>ii.</Text>
          <Text style={styles.inlineLabel}>HR Data Clerk (Records)</Text>
          <Text style={styles.inlineValue} />
          <Text style={styles.inlineLabel}>Signature/ Date</Text>
          <Text style={styles.inlineValue} />
        </View>
      </View>
    </Page>
  </Document>
);

export const downloadRequestSummaryPdf = async (
  request: IRequest,
  sections: IApproverPdfSection[],
  sectionExtraFields: Record<string, ISectionSummaryField[]>,
  formatValue: (field: keyof IRequest, value: unknown) => string
): Promise<void> => {
  const report = (
    <RequestSummaryPdfDocument
      request={request}
      sections={sections}
      sectionExtraFields={sectionExtraFields}
      formatValue={formatValue}
    />
  );

  const blob = await pdf(report).toBlob();
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = `request-summary-${request.Id}.pdf`;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
};
