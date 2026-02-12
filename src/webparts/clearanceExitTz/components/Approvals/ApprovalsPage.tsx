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
  SelectTabEvent,
  SelectTabData,
} from '@fluentui/react-components';
import { CheckmarkRegular, DismissRegular, EyeRegular } from '@fluentui/react-icons';

import * as React from 'react';

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    padding: tokens.spacingHorizontalL,
  },
  tabList: {
    marginBottom: tokens.spacingVerticalL,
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
  actions: {
    display: 'flex',
    gap: tokens.spacingHorizontalS,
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
});

interface IApprovalRequest {
  id: string;
  employeeName: string;
  department: string;
  dateOfExit: string;
  dateSubmitted: string;
  status: 'Pending' | 'Approved' | 'Rejected';
}

type TabValue = 'pending' | 'history';

export const ApprovalsPage: React.FC = () => {
  const styles = useStyles();
  const [selectedTab, setSelectedTab] = React.useState<TabValue>('pending');
  const [searchQuery, setSearchQuery] = React.useState('');

  // Sample data
  const pendingRequests: IApprovalRequest[] = [
    {
      id: '1',
      employeeName: 'John Doe',
      department: 'Technology',
      dateOfExit: '2024-02-15',
      dateSubmitted: '2024-01-20',
      status: 'Pending',
    },
  ];

  const historyRequests: IApprovalRequest[] = [
    {
      id: '2',
      employeeName: 'Jane Smith',
      department: 'HR',
      dateOfExit: '2024-01-10',
      dateSubmitted: '2024-01-01',
      status: 'Approved',
    },
  ];

  const handleTabSelect = (event: SelectTabEvent, data: SelectTabData): void => {
    setSelectedTab(data.value as TabValue);
  };

  const requests = selectedTab === 'pending' ? pendingRequests : historyRequests;
  const filteredRequests = requests.filter(
    req =>
      req.employeeName.toLowerCase().includes(searchQuery.toLowerCase()) ||
      req.department.toLowerCase().includes(searchQuery.toLowerCase())
  );

  const getStatusBadgeColor = (
    status: IApprovalRequest['status']
  ): 'warning' | 'success' | 'danger' => {
    switch (status) {
      case 'Pending':
        return 'warning';
      case 'Approved':
        return 'success';
      case 'Rejected':
        return 'danger';
      default:
        return 'warning';
    }
  };

  return (
    <div className={styles.container}>
      <TabList selectedValue={selectedTab} onTabSelect={handleTabSelect} className={styles.tabList}>
        <Tab value="pending">Pending Approvals</Tab>
        <Tab value="history">Approval History</Tab>
      </TabList>

      <div className={styles.toolbar}>
        <SearchBox
          placeholder="Search by name or department..."
          className={styles.searchBox}
          value={searchQuery}
          onChange={(e, data) => setSearchQuery(data.value)}
        />
      </div>

      <div className={styles.content}>
        {filteredRequests.length === 0 ? (
          <div className={styles.emptyState}>
            <Text size={400}>No requests found</Text>
            <Text size={300}>
              {searchQuery
                ? 'Try adjusting your search criteria'
                : selectedTab === 'pending'
                  ? 'No pending approvals at the moment'
                  : 'No approval history available'}
            </Text>
          </div>
        ) : (
          <Table className={styles.table}>
            <TableHeader className={styles.tableHeader}>
              <TableRow>
                <TableHeaderCell className={styles.tableHeaderCell}>Employee Name</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Department</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Date of Exit</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Date Submitted</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Status</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Actions</TableHeaderCell>
              </TableRow>
            </TableHeader>
            <TableBody>
              {filteredRequests.map(request => (
                <TableRow key={request.id} className={styles.tableRow}>
                  <TableCell className={styles.tableCell}>{request.employeeName}</TableCell>
                  <TableCell className={styles.tableCell}>{request.department}</TableCell>
                  <TableCell className={styles.tableCell}>{request.dateOfExit}</TableCell>
                  <TableCell className={styles.tableCell}>{request.dateSubmitted}</TableCell>
                  <TableCell className={styles.tableCell}>
                    <Badge color={getStatusBadgeColor(request.status)} appearance="filled">
                      {request.status}
                    </Badge>
                  </TableCell>
                  <TableCell className={styles.tableCell}>
                    <div className={styles.actions}>
                      <Button
                        icon={<EyeRegular />}
                        appearance="subtle"
                        size="small"
                        title="View details"
                      />
                      {request.status === 'Pending' && (
                        <>
                          <Button
                            icon={<CheckmarkRegular />}
                            appearance="subtle"
                            size="small"
                            title="Approve"
                          />
                          <Button
                            icon={<DismissRegular />}
                            appearance="subtle"
                            size="small"
                            title="Reject"
                          />
                        </>
                      )}
                    </div>
                  </TableCell>
                </TableRow>
              ))}
            </TableBody>
          </Table>
        )}
      </div>
    </div>
  );
};
