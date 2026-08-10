import * as React from "react";
import { ContactMatchGrid, IGridColumn } from "./ContactMatchGrid";

interface IPlatformViewProps {
    records: ComponentFramework.WebApi.Entity[];
    isLoading: boolean;
    onAccountSelected: (platformAccountId: string) => void;
}

// Field names match what PlatformService's mock data actually returns today
// (adviserFirm / fcaNumber / phoenixAgencyCode). The models/index.ts PlatformAccountModel
// currently uses different names (accountName, abdn_fcanumber) - those two are out of
// sync; align them together once PlatformService is updated to match the model.
const COLUMNS: IGridColumn[] = [
    { key: "abdn_newcolumn", label: "Platform Account Number" },
    { key: "abdn_platformaccountname", label: "Platform Account Name" },
    { key: "abdn_platformaccounttype", label: "Platform Account Type" },
    { key: "abdn_platformaccountproposition", label: "Platform Account Proposition" },
    { key: "abdn_platformaccountstatus", label: "Platform Account Status" },
    { key: "adviserFirm", label: "Adviser Firm" },
    { key: "fcaNumber", label: "FCA Number" },
    { key: "phoenixAgencyCode", label: "Phoenix Agency Code" },
];

// Purely presentational - MainPCF owns the search box, the PlatformService call, and the
// records/loading state. This just renders whatever it's handed and reports selection up.
export const PlatformView: React.FC<IPlatformViewProps> = React.memo(({ records, isLoading, onAccountSelected }) => {
    return (
        <ContactMatchGrid
            columns={COLUMNS}
            records={records}
            isLoading={isLoading}
            idField="abdn_platformaccountid"
            onSelect={onAccountSelected}
        />
    );
});

PlatformView.displayName = "PlatformView";
