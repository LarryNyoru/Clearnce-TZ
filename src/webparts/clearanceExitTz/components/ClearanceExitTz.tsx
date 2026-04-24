import { FluentProvider, webLightTheme, makeStyles, tokens } from '@fluentui/react-components';

import * as React from 'react';

import { ApprovalsPage } from './Approvals';
import { HRAdvisorsPage } from './HRAdvisors';
import type { IClearanceExitTzProps } from './IClearanceExitTzProps';
import { MyRequestsPage } from './MyRequests';
import { Navigation, NavItem } from './Navigation';
import { SettingsPage } from './Settings';
import { getApprovers, getApproverRolesByType } from '../services';
import type { IApprover, IApproverRole } from '../services';

const useStyles = makeStyles({
  root: {
    display: 'flex',
    height: '100vh',
    width: '100%',
    backgroundColor: tokens.colorNeutralBackground2,
  },
  mainContent: {
    flex: 1,
    display: 'flex',
    flexDirection: 'column',
    overflow: 'hidden',
    backgroundColor: tokens.colorNeutralBackground1,
  },
  contentArea: {
    flex: 1,
    overflow: 'auto',
  },
});

const ClearanceExitTzContent: React.FC<IClearanceExitTzProps> = props => {
  const styles = useStyles();
  const [selectedNav, setSelectedNav] = React.useState<NavItem>('myRequests');
  const [visibleNavItems, setVisibleNavItems] = React.useState<NavItem[]>(['myRequests']);

  const EXEMPT_MANAGERIAL_ROLE_TITLES = React.useMemo(
    () => new Set(['Admin', 'HR Advisor', 'HR Advisors']),
    []
  );

  React.useEffect(() => {
    const loadNavAccess = async (): Promise<void> => {
      try {
        const [allApprovers, managerialRoles] = await Promise.all([
          getApprovers(),
          getApproverRolesByType('Managerial'),
        ]);

        const userEntries = allApprovers.filter(
          (a: IApprover) => a.Email.toLowerCase() === props.userEmail.toLowerCase()
        );
        const managerialRoleIds = new Set(managerialRoles.map((r: IApproverRole) => r.Id));
        const userManagerialRoleTitles = new Set(
          userEntries
            .filter((a: IApprover) => managerialRoleIds.has(a.RoleId))
            .map((a: IApprover) => a.Role?.Title)
            .filter(Boolean) as string[]
        );

        const isAdmin = userManagerialRoleTitles.has('Admin');
        const isAdminOrHrAdvisor = Array.from(userManagerialRoleTitles).some(roleTitle =>
          EXEMPT_MANAGERIAL_ROLE_TITLES.has(roleTitle)
        );
        const isApprover = userEntries.some((a: IApprover) => a.Role?.Title);

        const allowed: NavItem[] = ['myRequests'];
        if (isApprover || isAdminOrHrAdvisor) {
          allowed.push('approvals');
        }
        if (isAdminOrHrAdvisor) {
          allowed.push('hrAdvisors');
        }
        if (isAdmin) {
          allowed.push('settings');
        }

        setVisibleNavItems(allowed);
      } catch (error) {
        console.error('Error loading navigation access:', error);
        // Fail-safe: keep only My Requests visible.
        setVisibleNavItems(['myRequests']);
      }
    };

    loadNavAccess().catch(() => undefined);
  }, [props.userEmail, EXEMPT_MANAGERIAL_ROLE_TITLES]);

  React.useEffect(() => {
    if (visibleNavItems.indexOf(selectedNav) === -1) {
      setSelectedNav('myRequests');
    }
  }, [visibleNavItems, selectedNav]);

  // Get approval count - in real app this would come from SharePoint

  const handleNavChange = (nav: NavItem): void => {
    setSelectedNav(nav);
  };

  const renderContent = (): React.ReactNode => {
    switch (selectedNav) {
      case 'myRequests':
        return (
          <MyRequestsPage
            userName={props.userDisplayName}
            userEmail={props.userEmail}
            userCountry=""
          />
        );
      case 'approvals':
        return <ApprovalsPage />;
      case 'hrAdvisors':
        return <HRAdvisorsPage />;
      case 'settings':
        return <SettingsPage />;
      default:
        return <MyRequestsPage userEmail={props.userEmail} />;
    }
  };

  return (
    <div className={styles.root}>
      <Navigation
        selectedNav={selectedNav}
        onNavChange={handleNavChange}
        approvalCount={0} // TODO: Get approval count from SharePoint
        visibleNavItems={visibleNavItems}
      />
      <main className={styles.mainContent}>
        <div className={styles.contentArea}>{renderContent()}</div>
      </main>
    </div>
  );
};

export default class ClearanceExitTz extends React.Component<IClearanceExitTzProps> {
  public render(): React.ReactElement<IClearanceExitTzProps> {
    return (
      <FluentProvider theme={webLightTheme}>
        <ClearanceExitTzContent {...this.props} />
      </FluentProvider>
    );
  }
}
