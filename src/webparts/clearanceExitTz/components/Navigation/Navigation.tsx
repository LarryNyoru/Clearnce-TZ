import { makeStyles, tokens, CounterBadge } from '@fluentui/react-components';
import {
  PersonRegular,
  PersonFilled,
  CheckmarkCircleRegular,
  CheckmarkCircleFilled,
  PeopleTeamRegular,
  PeopleTeamFilled,
  SettingsRegular,
  SettingsFilled,
  bundleIcon,
} from '@fluentui/react-icons';

import * as React from 'react';

// Bundle icons for filled/regular variants
const PersonIcon = bundleIcon(PersonFilled, PersonRegular);
const ApprovalsIcon = bundleIcon(CheckmarkCircleFilled, CheckmarkCircleRegular);
const HRAdvisorsIcon = bundleIcon(PeopleTeamFilled, PeopleTeamRegular);
const SettingsIcon = bundleIcon(SettingsFilled, SettingsRegular);

export type NavItem = 'myRequests' | 'approvals' | 'hrAdvisors' | 'settings';

export interface INavigationProps {
  selectedNav: NavItem;
  onNavChange: (nav: NavItem) => void;
  approvalCount?: number;
  visibleNavItems?: NavItem[];
}

const useStyles = makeStyles({
  nav: {
    display: 'flex',
    flexDirection: 'column',
    width: '220px',
    backgroundColor: tokens.colorNeutralBackground1,
    borderRight: `1px solid ${tokens.colorNeutralStroke1}`,
    height: '100%',
    paddingTop: tokens.spacingVerticalM,
  },
  navItem: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    padding: `${tokens.spacingVerticalM} ${tokens.spacingHorizontalL}`,
    cursor: 'pointer',
    border: 'none',
    backgroundColor: 'transparent',
    width: '100%',
    textAlign: 'left',
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
    transition: 'background-color 0.1s ease',
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
  },
  navItemActive: {
    color: tokens.colorBrandForeground1,
    borderLeft: `3px solid ${tokens.colorBrandForeground1}`,
    backgroundColor: tokens.colorNeutralBackground1Selected,
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground1Selected,
    },
  },
  navIcon: {
    fontSize: '20px',
  },
  navLabel: {
    flex: 1,
  },
});

export const Navigation: React.FC<INavigationProps> = ({
  selectedNav,
  onNavChange,
  approvalCount = 0,
  visibleNavItems,
}) => {
  const styles = useStyles();

  const navItems: Array<{
    key: NavItem;
    label: string;
    icon: React.ReactElement;
    badge?: number;
  }> = [
    { key: 'myRequests', label: 'My Requests', icon: <PersonIcon className={styles.navIcon} /> },
    {
      key: 'approvals',
      label: 'Approvals',
      icon: <ApprovalsIcon className={styles.navIcon} />,
      badge: approvalCount,
    },
    {
      key: 'hrAdvisors',
      label: 'HR Advisors',
      icon: <HRAdvisorsIcon className={styles.navIcon} />,
    },
    { key: 'settings', label: 'Settings', icon: <SettingsIcon className={styles.navIcon} /> },
  ];

  const allowedItems = new Set<NavItem>(
    visibleNavItems && visibleNavItems.length > 0 ? visibleNavItems : ['myRequests']
  );
  const filteredNavItems = navItems.filter(item => allowedItems.has(item.key));

  return (
    <nav className={styles.nav}>
      {filteredNavItems.map(item => (
        <button
          key={item.key}
          className={`${styles.navItem} ${selectedNav === item.key ? styles.navItemActive : ''}`}
          onClick={() => onNavChange(item.key)}
          type="button"
        >
          {item.icon}
          <span className={styles.navLabel}>{item.label}</span>
          {item.badge !== undefined && item.badge > 0 && (
            <CounterBadge count={item.badge} color="brand" size="small" />
          )}
        </button>
      ))}
    </nav>
  );
};
