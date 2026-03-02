import { Document, Page, Text, View, StyleSheet, pdf } from '@react-pdf/renderer';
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
    padding: 24,
    fontSize: 10,
    color: '#1f2328',
  },
  pageTitle: {
    fontSize: 18,
    fontWeight: 700,
    marginBottom: 12,
  },
  card: {
    border: '1 solid #d0d7de',
    borderRadius: 6,
    marginBottom: 12,
    overflow: 'hidden',
  },
  cardTitle: {
    backgroundColor: '#6f7984',
    color: '#ffffff',
    fontSize: 12,
    fontWeight: 700,
    paddingTop: 8,
    paddingBottom: 8,
    paddingLeft: 12,
    paddingRight: 12,
  },
  cardBody: {
    padding: 12,
  },
  grid: {
    display: 'flex',
    flexDirection: 'row',
    flexWrap: 'wrap',
    rowGap: 10,
  },
  gridItem: {
    width: '50%',
    paddingRight: 8,
    marginBottom: 6,
  },
  label: {
    fontSize: 10,
    fontWeight: 700,
    marginBottom: 2,
  },
  value: {
    fontSize: 10,
    color: '#3d444d',
  },
});

export const RequestSummaryPdfDocument: React.FC<IRequestSummaryPdfDocumentProps> = ({
  request,
  sections,
  sectionExtraFields,
  formatValue,
}) => (
  <Document>
    <Page size="A4" style={styles.page}>
      <Text style={styles.pageTitle}>Request Summary</Text>

      <View style={styles.card}>
        <Text style={styles.cardTitle}>Employee Details</Text>
        <View style={styles.cardBody}>
          <View style={styles.grid}>
            <View style={styles.gridItem}>
              <Text style={styles.label}>Name</Text>
              <Text style={styles.value}>{request.Title}</Text>
            </View>
            <View style={styles.gridItem}>
              <Text style={styles.label}>Personal Email</Text>
              <Text style={styles.value}>{request.Email}</Text>
            </View>
            <View style={styles.gridItem}>
              <Text style={styles.label}>Business Unit</Text>
              <Text style={styles.value}>{request.Business_x0020_Unit?.Title || 'N/A'}</Text>
            </View>
            <View style={styles.gridItem}>
              <Text style={styles.label}>Department</Text>
              <Text style={styles.value}>{request.Department?.Title || 'N/A'}</Text>
            </View>
            <View style={styles.gridItem}>
              <Text style={styles.label}>Exit Date</Text>
              <Text style={styles.value}>{formatValue('Date', request.Date)}</Text>
            </View>
            <View style={styles.gridItem}>
              <Text style={styles.label}>Exit Remarks</Text>
              <Text style={styles.value}>{formatValue('Remarks', request.Remarks)}</Text>
            </View>
          </View>
        </View>
      </View>

      {sections.map(section => {
        const assignedApprover = ((request[section.approverField] as string) || '').trim();
        if (!assignedApprover) return undefined;

        return (
          <View key={`pdf-${section.roleTitle}`} style={styles.card}>
            <Text style={styles.cardTitle}>{section.label}</Text>
            <View style={styles.cardBody}>
              <View style={styles.grid}>
                <View style={styles.gridItem}>
                  <Text style={styles.label}>Assigned Approver</Text>
                  <Text style={styles.value}>{assignedApprover}</Text>
                </View>
                <View style={styles.gridItem}>
                  <Text style={styles.label}>Status</Text>
                  <Text style={styles.value}>
                    {formatValue(section.statusField, request[section.statusField])}
                  </Text>
                </View>
                <View style={styles.gridItem}>
                  <Text style={styles.label}>Comments</Text>
                  <Text style={styles.value}>
                    {formatValue(section.commentsField, request[section.commentsField])}
                  </Text>
                </View>
                {(sectionExtraFields[section.roleTitle] || []).map(extra => (
                  <View
                    key={`pdf-${section.roleTitle}-${extra.field as string}`}
                    style={styles.gridItem}
                  >
                    <Text style={styles.label}>{extra.label}</Text>
                    <Text style={styles.value}>
                      {formatValue(extra.field, request[extra.field])}
                    </Text>
                  </View>
                ))}
              </View>
            </View>
          </View>
        );
      })}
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
