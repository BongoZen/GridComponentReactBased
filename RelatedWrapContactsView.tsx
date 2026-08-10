import * as React from "react";
import { PrimaryButton } from "@fluentui/react/lib/Button";
import { Icon } from "@fluentui/react/lib/Icon";
import { Stack } from "@fluentui/react/lib/Stack";
import { Text } from "@fluentui/react/lib/Text";
import { ContactMatchGrid, IGridColumn } from "./ContactMatchGrid";
import { ContactService } from "../services/ContactService";
import { IInputs } from "../generated/ManifestTypes";

interface IRelatedWrapContactsViewProps {
    context: ComponentFramework.Context<IInputs>;
    platformAccountId: string;
    onConfirm: (contactId: string) => void;
}

const DOB_COLUMN_KEY = "birthdate";

const COLUMNS: IGridColumn[] = [
    { key: "fullname", label: "Full Name" },
    { key: "contactType", label: "Contact Type" },
    { key: "mobilephone", label: "Mobile Phone" },
    { key: "telephone1", label: "Phone" },
    { key: "emailaddress1", label: "Email Address" },
    { key: "birthdate", label: "DOB" },
    { key: "address1_line1", label: "Address line 1" },
    { key: "address1_postalcode", label: "Postcode" },
    { key: "statuscode", label: "Contact Status" },
    { key: "abdn_fcareference", label: "FCA Reference" },
];

export const RelatedWrapContactsView: React.FC<IRelatedWrapContactsViewProps> = React.memo(
    ({ context, platformAccountId, onConfirm }) => {
        const service = React.useMemo(() => new ContactService(context), [context]);

        const [records, setRecords] = React.useState<ComponentFramework.WebApi.Entity[]>([]);
        const [isLoading, setIsLoading] = React.useState(false);
        const [isConfirmed, setIsConfirmed] = React.useState(false);
        const [selectedContactId, setSelectedContactId] = React.useState("");

        // Only this view reloads when platformAccountId changes - resets its own local
        // confirm/selection state too, since a new account means a fresh pick.
        React.useEffect(() => {
            let cancelled = false;
            setIsConfirmed(false);
            setSelectedContactId("");

            if (!platformAccountId) {
                setRecords([]);
                return;
            }

            setIsLoading(true);
            service.getRelatedWrapContacts(platformAccountId).then((result) => {
                if (!cancelled) {
                    setRecords(result);
                    setIsLoading(false);
                }
            });

            return () => {
                cancelled = true;
            };
        }, [platformAccountId, service]);

        const handleConfirm = () => {
            if (!selectedContactId) {
                return;
            }
            setIsConfirmed(true);
            onConfirm(selectedContactId);
        };

        return (
            <div className="pcf-related-contacts-view">
                <Text variant="large" styles={{ root: { fontWeight: 600, marginBottom: 8, display: "block" } }}>
                    Related Wrap Platform Contacts (across all branches sharing the same FCA Number)
                </Text>

                {/* Title + lock + Confirm row, separate from the grid's own toolbar - matches
                    the reference layout. ContactMatchGrid gets onSelect (not onConfirm) below,
                    so its own internal Confirm button never renders here. */}
                <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 8 }} styles={{ root: { marginBottom: 8 } }}>
                    {isConfirmed && <Icon iconName="Lock" aria-label="Locked" />}
                    <PrimaryButton text="Confirm" disabled={isConfirmed || !selectedContactId} onClick={handleConfirm} />
                </Stack>

                <ContactMatchGrid
                    columns={COLUMNS}
                    records={records}
                    isLoading={isLoading}
                    idField="contactid"
                    dateColumnKey={DOB_COLUMN_KEY}
                    isConfirmed={isConfirmed}
                    onSelect={setSelectedContactId}
                    emptyMessage={
                        platformAccountId
                            ? "We didn't find anything to show here"
                            : "Select a platform account to see related contacts"
                    }
                />
            </div>
        );
    }
);

RelatedWrapContactsView.displayName = "RelatedWrapContactsView";
