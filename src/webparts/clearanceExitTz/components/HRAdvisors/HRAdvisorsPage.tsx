import {
  makeStyles,
  tokens,
  Card,
  CardHeader,
  Text,
  Avatar,
  Button,
  SearchBox,
} from '@fluentui/react-components';
import { MailRegular, CallRegular } from '@fluentui/react-icons';

import * as React from 'react';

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
  title: {
    fontSize: tokens.fontSizeBase500,
    fontWeight: tokens.fontWeightSemibold,
  },
  searchBox: {
    width: '300px',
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
});

interface IHRAdvisor {
  id: string;
  name: string;
  role: string;
  department: string;
  email: string;
  phone: string;
  avatarUrl?: string;
}

export const HRAdvisorsPage: React.FC = () => {
  const styles = useStyles();
  const [searchQuery, setSearchQuery] = React.useState('');

  // Sample data
  const advisors: IHRAdvisor[] = [
    {
      id: '1',
      name: 'Sarah Johnson',
      role: 'Senior HR Advisor',
      department: 'Human Resources',
      email: 'sarah.johnson@company.com',
      phone: '+254 700 123 456',
    },
    {
      id: '2',
      name: 'Michael Ochieng',
      role: 'HR Business Partner',
      department: 'Human Resources',
      email: 'michael.ochieng@company.com',
      phone: '+254 711 234 567',
    },
    {
      id: '3',
      name: 'Grace Wanjiku',
      role: 'HR Coordinator',
      department: 'Human Resources',
      email: 'grace.wanjiku@company.com',
      phone: '+254 722 345 678',
    },
  ];

  const filteredAdvisors = advisors.filter(
    advisor =>
      advisor.name.toLowerCase().includes(searchQuery.toLowerCase()) ||
      advisor.role.toLowerCase().includes(searchQuery.toLowerCase())
  );

  return (
    <div className={styles.container}>
      <div className={styles.header}>
        <Text className={styles.title}>HR Advisors</Text>
        <SearchBox
          placeholder="Search advisors..."
          className={styles.searchBox}
          value={searchQuery}
          onChange={(e, data) => setSearchQuery(data.value)}
        />
      </div>

      {filteredAdvisors.length === 0 ? (
        <div className={styles.emptyState}>
          <Text size={400}>No advisors found</Text>
          <Text size={300}>Try adjusting your search criteria</Text>
        </div>
      ) : (
        <div className={styles.grid}>
          {filteredAdvisors.map(advisor => (
            <Card key={advisor.id} className={styles.card}>
              <CardHeader
                image={<Avatar name={advisor.name} size={48} color="colorful" />}
                header={<Text weight="semibold">{advisor.name}</Text>}
                description={<Text size={200}>{advisor.role}</Text>}
              />
              <div className={styles.cardContent}>
                <div className={styles.contactInfo}>
                  <MailRegular />
                  <Text size={200}>{advisor.email}</Text>
                </div>
                <div className={styles.contactInfo}>
                  <CallRegular />
                  <Text size={200}>{advisor.phone}</Text>
                </div>
                <div className={styles.actions}>
                  <Button appearance="primary" size="small" icon={<MailRegular />}>
                    Email
                  </Button>
                  <Button appearance="secondary" size="small" icon={<CallRegular />}>
                    Call
                  </Button>
                </div>
              </div>
            </Card>
          ))}
        </div>
      )}
    </div>
  );
};
