import { Button, Text } from '@fluentui/react-components';
import { DismissRegular } from '@fluentui/react-icons';

import * as React from 'react';

import 'react-modern-drawer/dist/index.css';
import styles from './Panel.module.scss';

// Use require to avoid import-x parser issues with package modern entrypoint.
// eslint-disable-next-line @typescript-eslint/no-var-requires
const Drawer = require('react-modern-drawer').default as React.ComponentType<
  Record<string, unknown>
>;

export interface IPanelProps {
  isOpen: boolean;
  onDismiss: () => void;
  title: string;
  size?: 'medium' | 'large';
  children: React.ReactNode;
}

export const Panel: React.FC<IPanelProps> = ({
  isOpen,
  onDismiss,
  title,
  size = 'medium',
  children,
}) => {
  // Calculate width based on size
  const getWidth = (): number => {
    switch (size) {
      case 'large':
        return 800;
      case 'medium':
      default:
        return 600;
    }
  };

  // Custom styles for the drawer container
  const customStyles: React.CSSProperties = {
    backgroundColor: '#ffffff',
    boxShadow: '-4px 0 16px rgba(0, 0, 0, 0.14)',
  };

  return (
    <Drawer
      open={isOpen}
      onClose={onDismiss}
      direction="right"
      size={getWidth()}
      lockBackgroundScroll
      overlayOpacity={0.4}
      overlayColor="#000000"
      style={customStyles}
      zIndex={10000}
    >
      <div className={styles.drawerContent}>
        <div className={styles.header}>
          <Text as="h2" className={styles.headerTitle}>
            {title}
          </Text>
          <Button
            appearance="subtle"
            icon={<DismissRegular />}
            onClick={onDismiss}
            className={styles.closeButton}
            aria-label="Close panel"
          />
        </div>
        <div className={styles.body}>{children}</div>
      </div>
    </Drawer>
  );
};
