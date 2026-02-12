import {
  makeStyles,
  tokens,
  Button,
  Text,
  MessageBar,
  MessageBarBody,
} from '@fluentui/react-components';
import { AddRegular, DeleteRegular } from '@fluentui/react-icons';

import * as React from 'react';

import { MyRequestsList, IRequest } from './MyRequestsList';
import { NewRequestForm, IClearanceFormValues } from './NewRequestForm';
import { getMyRequests, deleteRequest, IRequest as ISharePointRequest } from '../../services';
import { Panel } from '../common';

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    padding: tokens.spacingHorizontalL,
  },
  header: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: tokens.spacingVerticalL,
  },
  pageTitle: {
    fontSize: tokens.fontSizeBase500,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  content: {
    flex: 1,
    overflow: 'auto',
  },
});

export interface IMyRequestsPageProps {
  userName?: string;
  userEmail?: string;
  userCountry?: string;
}

type PanelMode = 'closed' | 'create' | 'view';

export const MyRequestsPage: React.FC<IMyRequestsPageProps> = ({
  userName,
  userEmail,
  userCountry,
}) => {
  const styles = useStyles();

  // Panel state
  const [panelMode, setPanelMode] = React.useState<PanelMode>('closed');
  const [selectedRequest, setSelectedRequest] = React.useState<IRequest | null>(null);

  // Data state
  const [requests, setRequests] = React.useState<IRequest[]>([]);
  const [isLoading, setIsLoading] = React.useState(true);
  const [error, setError] = React.useState<string | null>(null);

  // Transform SharePoint data to IRequest format
  const transformRequest = (spRequest: ISharePointRequest): IRequest => ({
    id: String(spRequest.Id),
    dateSubmitted: spRequest.Created ? new Date(spRequest.Created).toISOString().split('T')[0] : '',
    status: (spRequest.Status as IRequest['status']) || 'Pending',
    // Employee Details
    name: spRequest.Title,
    personalEmail: spRequest.Email,
    businessUnit: spRequest.Business_x0020_Unit?.Title || '',
    businessUnitId: spRequest.Business_x0020_UnitId,
    companyNo: spRequest.Company_x0020_No || '',
    department: spRequest.Department?.Title || '',
    departmentId: spRequest.DepartmentId,
    mobileNumber: spRequest.Mobile_x0020_Number || '',
    country: spRequest.Country || '',
    // Request Details
    dateOfExit: spRequest.Date || '',
    remarks: spRequest.Remarks || '',
    // Approvers
    lineManagerApprover: spRequest.Line_x0020_Manager_x0020_Approve || '',
    staffShopApprover: spRequest.Staff_x0020_Shop_x0020_Approver || '',
    saccoApprover: spRequest.Sacco_x0020_Approver || '',
    facilitiesApprover: spRequest.Facilities_x0020_Approver || '',
    clinicApprover: spRequest.Clinic_x0020_Approver || '',
    teApprover: spRequest.T_x0020__x0026__x0020_E_x0020_Ap || '',
    financeApprover: spRequest.Finance_x0020_Approver || '',
    securityApprover: spRequest.Security_x0020_Approver || '',
    hrBusinessPartnerApprover: spRequest.HR_x0020_Business_x0020_Partner_ || '',
    dbsApprover: spRequest.DBS_x0020_Approver || '',
  });

  // Fetch requests from SharePoint
  const fetchRequests = async (): Promise<void> => {
    if (!userEmail) {
      setError('User email is required to fetch requests');
      setIsLoading(false);
      return;
    }

    setIsLoading(true);
    setError(null);

    try {
      const spRequests = await getMyRequests(userEmail);
      const transformedRequests = spRequests.map(transformRequest);
      setRequests(transformedRequests);
    } catch (err) {
      console.error('Error fetching requests:', err);
      setError('Failed to load requests. Please try again.');
    } finally {
      setIsLoading(false);
    }
  };

  // Fetch data on mount
  React.useEffect(() => {
    fetchRequests().catch(() => undefined);
  }, [userEmail]);

  // Open panel for new request
  const handleNewRequest = (): void => {
    setSelectedRequest(null);
    setPanelMode('create');
  };

  // Open panel to view existing request
  const handleViewRequest = (request: IRequest): void => {
    setSelectedRequest(request);
    setPanelMode('view');
  };

  // Close panel
  const handleClosePanel = (): void => {
    setPanelMode('closed');
    setSelectedRequest(null);
  };

  // Handle form submission - refresh list after successful creation
  const handleFormSubmit = async (_values: IClearanceFormValues): Promise<void> => {
    // The NewRequestForm already handles the SharePoint submission
    // Just close the panel and refresh the list
    handleClosePanel();
    await fetchRequests();
  };

  // Handle delete request
  const handleDeleteRequest = async (id: string): Promise<void> => {
    if (!confirm('Are you sure you want to delete this request?')) {
      return;
    }

    try {
      await deleteRequest(Number(id));
      // Close the panel and refresh the list after deletion
      handleClosePanel();
      await fetchRequests();
    } catch (err) {
      console.error('Error deleting request:', err);
      setError('Failed to delete request. Please try again.');
    }
  };

  // Get panel title based on mode
  const getPanelTitle = (): string => {
    switch (panelMode) {
      case 'create':
        return 'New Clearance Request';
      case 'view':
        return 'View Request Details';
      default:
        return '';
    }
  };

  return (
    <div className={styles.container}>
      {/* Page Header */}
      <div className={styles.header}>
        <Text className={styles.pageTitle}>My Requests</Text>
        <Button appearance="primary" icon={<AddRegular />} onClick={handleNewRequest}>
          New Request
        </Button>
      </div>

      {/* Error Message */}
      {error && (
        <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalM }}>
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}

      {/* Requests List */}
      <div className={styles.content}>
        <MyRequestsList
          requests={requests}
          isLoading={isLoading}
          onViewRequest={handleViewRequest}
        />
      </div>

      {/* Panel for New Request / View Request */}
      <Panel
        isOpen={panelMode !== 'closed'}
        onDismiss={handleClosePanel}
        title={getPanelTitle()}
        size="large"
      >
        {panelMode === 'create' && (
          <NewRequestForm
            mode="create"
            initialData={{
              name: userName || '',
              personalEmail: userEmail || '',
              country: userCountry || 'KENYA',
            }}
            onSubmit={handleFormSubmit}
            onCancel={handleClosePanel}
          />
        )}

        {panelMode === 'view' && selectedRequest && (
          <>
            <NewRequestForm mode="view" initialData={selectedRequest} onCancel={handleClosePanel} />
            {selectedRequest.status === 'Pending' && (
              <div
                style={{
                  marginTop: tokens.spacingVerticalL,
                  paddingTop: tokens.spacingVerticalL,
                  borderTop: `1px solid ${tokens.colorNeutralStroke1}`,
                  display: 'flex',
                  justifyContent: 'flex-end',
                }}
              >
                <Button
                  appearance="secondary"
                  icon={<DeleteRegular />}
                  onClick={() => handleDeleteRequest(selectedRequest.id)}
                  style={{
                    color: tokens.colorPaletteRedForeground1,
                    borderColor: tokens.colorPaletteRedBorder1,
                  }}
                >
                  Delete Request
                </Button>
              </div>
            )}
          </>
        )}
      </Panel>
    </div>
  );
};
