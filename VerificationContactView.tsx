import * as React from "react";
import { Text } from "@fluentui/react/lib/Text";
import { ContactMatchGrid, IGridColumn } from "./ContactMatchGrid";
import { VerificationService } from "../services/VerificationService";
import { IInputs } from "../generated/ManifestTypes";

interface IVerificationContactViewProps {
    context: ComponentFramework.Context<IInputs>;
    platformAccountId: string;
    contactId: string;
}

const COLUMNS: IGridColumn[] = [
    { key: "platformAccountNumber", label: "Platform Account" },
    { key: "customerName", label: "Customer" },
    { key: "verificationOutcome", label: "Verification Outcome" },
];

export const VerificationContactView: React.FC<IVerificationContactViewProps> = React.memo(
    ({ context, platformAccountId, contactId }) => {
        const service = React.useMemo(() => new VerificationService(context), [context]);

        const [records, setRecords] = React.useState<ComponentFramework.WebApi.Entity[]>([]);
        const [isLoading, setIsLoading] = React.useState(false);

        // Only reloads when the confirmed contact (or its platform account) changes.
        React.useEffect(() => {
            let cancelled = false;

            if (!contactId || !platformAccountId) {
                setRecords([]);
                return;
            }

            setIsLoading(true);
            service.getVerificationOutcomes(platformAccountId, contactId).then((result) => {
                if (!cancelled) {
                    setRecords(result);
                    setIsLoading(false);
                }
            });

            return () => {
                cancelled = true;
            };
        }, [platformAccountId, contactId, service]);

        return (
            <div className="pcf-verification-view">
                <Text variant="large" styles={{ root: { fontWeight: 600, marginBottom: 8, display: "block" } }}>
                    Verification Outcomes
                </Text>

                <ContactMatchGrid
                    columns={COLUMNS}
                    records={records}
                    isLoading={isLoading}
                    idField="verificationid"
                    selectable={false}
                    emptyMessage="Confirm a contact to see verification outcomes"
                />
            </div>
        );
    }
);

VerificationContactView.displayName = "VerificationContactView";
