import * as React from "react";
import { Panel } from "@fluentui/react/lib/Panel";
import { Spinner, SpinnerSize } from "@fluentui/react/lib/Spinner";

export interface IExportLoaderProps {
  visible: boolean;
}

const ExportLoader: React.FC<IExportLoaderProps> = ({ visible }) => {
  return (
    <Panel
      isOpen={visible}
      isLightDismiss={false}
      headerText="Exporting..."
    >
      <Spinner size={SpinnerSize.large} label="Preparing Excel file..." />
    </Panel>
  );
};

export default ExportLoader;
