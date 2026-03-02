import { FluentProvider, webLightTheme, makeStyles, tokens } from '@fluentui/react-components';

import * as React from 'react';

import { ApprovalsPage } from './Approvals';
import { HRAdvisorsPage } from './HRAdvisors';
import type { IClearanceExitTzProps } from './IClearanceExitTzProps';
import { MyRequestsPage } from './MyRequests';
import { Navigation, NavItem } from './Navigation';
import { SettingsPage } from './Settings';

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
            userCountry="KENYA"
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
