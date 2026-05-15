import * as React from 'react';
import { Stack, PrimaryButton, Icon, Text } from '@fluentui/react';
import styles from './ConfigurePrompt.module.scss';

export interface IConfigurePromptProps {
  onConfigure: () => void;
}

const ConfigurePrompt: React.FC<IConfigurePromptProps> = ({ onConfigure }) => {
  return (
    <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 12 }} className={styles.container}>
      <Icon iconName="People" className={styles.icon} />
      <div className={styles.content}>
        <Text className={styles.heading}>No group configured</Text>
        <Text className={styles.subText}>
          There are currently no SharePoint groups selected. Click the button below to configure the web part.
        </Text>
        <div className={styles.buttonWrapper}>
          <PrimaryButton onClick={onConfigure} text="Configure web part" />
        </div>
      </div>
    </Stack>
  );
};

export default ConfigurePrompt;
