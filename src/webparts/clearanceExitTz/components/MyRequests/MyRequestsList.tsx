import {
  makeStyles,
  tokens,
  Table,
  TableHeader,
  TableRow,
  TableHeaderCell,
  TableBody,
  TableCell,
  Text,
  Button,
  SearchBox,
  Spinner,
} from '@fluentui/react-components';
import {
  EyeRegular,
  ClockRegular,
  CheckmarkCircleRegular,
  DismissCircleRegular,
  ArrowSyncCircleRegular,
  ChevronLeftRegular,
  ChevronRightRegular,
} from '@fluentui/react-icons';

import * as React from 'react';

import type { IClearanceFormValues } from './NewRequestForm';

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalL,
  },
  toolbar: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
  },
  searchBox: {
    width: '300px',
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
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
  },
  tableCell: {
    padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
  },
  // Status badge styles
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
  statusInProgress: {
    backgroundColor: '#E8F1FB',
    color: '#0078D4',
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

export type RequestStatus = 'Pending' | 'Approved' | 'Rejected' | 'In Progress';

// Extended request interface that includes all form data
export interface IRequest extends IClearanceFormValues {
  id: string;
  dateSubmitted: string;
  status: RequestStatus;
}

export interface IMyRequestsListProps {
  requests?: IRequest[];
  isLoading?: boolean;
  onViewRequest?: (request: IRequest) => void;
}

// Status badge component with icon
interface IStatusBadgeProps {
  status: RequestStatus;
}

const StatusBadge: React.FC<IStatusBadgeProps> = ({ status }) => {
  const styles = useStyles();

  const getStatusConfig = (
    s: RequestStatus
  ): { icon: React.ReactNode; className: string; label: string } => {
    switch (s) {
      case 'Pending':
        return {
          icon: <ClockRegular className={styles.statusIcon} />,
          className: styles.statusPending,
          label: 'Pending',
        };
      case 'Approved':
        return {
          icon: <CheckmarkCircleRegular className={styles.statusIcon} />,
          className: styles.statusApproved,
          label: 'Approved',
        };
      case 'Rejected':
        return {
          icon: <DismissCircleRegular className={styles.statusIcon} />,
          className: styles.statusRejected,
          label: 'Rejected',
        };
      case 'In Progress':
        return {
          icon: <ArrowSyncCircleRegular className={styles.statusIcon} />,
          className: styles.statusInProgress,
          label: 'In Progress',
        };
      default:
        return {
          icon: <ClockRegular className={styles.statusIcon} />,
          className: styles.statusPending,
          label: status,
        };
    }
  };

  const config = getStatusConfig(status);

  return (
    <span className={`${styles.statusBadge} ${config.className}`}>
      {config.icon}
      {config.label}
    </span>
  );
};

export const MyRequestsList: React.FC<IMyRequestsListProps> = ({
  requests = [],
  isLoading = false,
  onViewRequest,
}) => {
  const styles = useStyles();
  const [searchQuery, setSearchQuery] = React.useState('');
  const [currentPage, setCurrentPage] = React.useState(1);
  const ITEMS_PER_PAGE = 6;

  const filteredRequests = requests.filter(
    req =>
      req.department.toLowerCase().includes(searchQuery.toLowerCase()) ||
      req.status.toLowerCase().includes(searchQuery.toLowerCase()) ||
      req.name.toLowerCase().includes(searchQuery.toLowerCase())
  );

  const totalPages = Math.max(1, Math.ceil(filteredRequests.length / ITEMS_PER_PAGE));
  const paginatedRequests = React.useMemo(() => {
    const start = (currentPage - 1) * ITEMS_PER_PAGE;
    return filteredRequests.slice(start, start + ITEMS_PER_PAGE);
  }, [filteredRequests, currentPage]);

  React.useEffect(() => {
    setCurrentPage(1);
  }, [searchQuery, requests.length]);

  React.useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  if (isLoading) {
    return (
      <div className={styles.emptyState}>
        <Spinner size="large" label="Loading requests..." />
      </div>
    );
  }

  return (
    <div className={styles.container}>
      <div className={styles.toolbar}>
        <SearchBox
          placeholder="Search requests..."
          className={styles.searchBox}
          value={searchQuery}
          onChange={(e, data) => setSearchQuery(data.value)}
        />
      </div>

      {filteredRequests.length === 0 ? (
        <div className={styles.emptyState}>
          <Text size={400}>No requests found</Text>
          <Text size={300}>
            {searchQuery
              ? 'Try adjusting your search criteria'
              : "You haven't submitted any clearance requests yet"}
          </Text>
        </div>
      ) : (
        <>
          <Table className={styles.table}>
            <TableHeader className={styles.tableHeader}>
              <TableRow>
                <TableHeaderCell className={styles.tableHeaderCell}>Date Submitted</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Date of Exit</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Department</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Status</TableHeaderCell>
                <TableHeaderCell className={styles.tableHeaderCell}>Actions</TableHeaderCell>
              </TableRow>
            </TableHeader>
            <TableBody>
              {paginatedRequests.map(request => (
                <TableRow key={request.id} className={styles.tableRow}>
                  <TableCell className={styles.tableCell}>{request.dateSubmitted}</TableCell>
                  <TableCell className={styles.tableCell}>{request.dateOfExit}</TableCell>
                  <TableCell className={styles.tableCell}>{request.department}</TableCell>
                  <TableCell className={styles.tableCell}>
                    <StatusBadge status={request.status} />
                  </TableCell>
                  <TableCell className={styles.tableCell}>
                    <Button
                      icon={<EyeRegular />}
                      appearance="subtle"
                      size="small"
                      onClick={() => onViewRequest?.(request)}
                      title="View details"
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
      )}
    </div>
  );
};
