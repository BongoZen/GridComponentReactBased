import * as React from "react";
import { TextField } from "@fluentui/react/lib/TextField";
import { Text } from "@fluentui/react/lib/Text";
import { PlatformView } from "./PlatformView";
import { RelatedWrapContactsView } from "./RelatedWrapContactsView";
import { VerificationContactView } from "./VerificationContactView";
import { PlatformService } from "../services/PlatformService";
import { IInputs } from "../generated/ManifestTypes";
import "./MainPCF.css";

interface IMainPCFProps {
    context: ComponentFramework.Context<IInputs>;
    onContactConfirmed: (contactId: string) => void;
}

export const MainPCF: React.FC<IMainPCFProps> = ({ context, onContactConfirmed }) => {
    const platformService = React.useMemo(() => new PlatformService(context), [context]);

    // Search functionality lives here now - PlatformView is purely presentational and
    // just renders whatever records/isLoading this component hands it.
    const [searchText, setSearchText] = React.useState("");
    const [platformAccounts, setPlatformAccounts] = React.useState<ComponentFramework.WebApi.Entity[]>([]);
    const [isPlatformLoading, setIsPlatformLoading] = React.useState(false);

    const [selectedPlatformAccountId, setSelectedPlatformAccountId] = React.useState("");
    const [confirmedContactId, setConfirmedContactId] = React.useState("");

    const loadPlatformAccounts = React.useCallback(
        async (text: string) => {
            setIsPlatformLoading(true);
            const result = await platformService.getPlatformAccounts(text);
            setPlatformAccounts(result);
            setIsPlatformLoading(false);
        },
        [platformService]
    );

    // Load Case -> Load Platform Accounts, once on mount. Deliberately not depending on
    // loadPlatformAccounts here - context (and therefore platformService, and therefore
    // this callback) gets a new identity on every updateView, so including it would
    // reload on every render instead of just once.
    React.useEffect(() => {
        void loadPlatformAccounts("");
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);

    const handleSearchKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
        if (e.key === "Enter") {
            void loadPlatformAccounts(searchText);
        }
    };

    const handleAccountSelected = React.useCallback((platformAccountId: string) => {
        setSelectedPlatformAccountId(platformAccountId);
        // Switching accounts invalidates whatever was previously confirmed below it.
        setConfirmedContactId("");
    }, []);

    const handleConfirm = React.useCallback(
        (contactId: string) => {
            setConfirmedContactId(contactId);
            onContactConfirmed(contactId);
        },
        [onContactConfirmed]
    );

    return (
        <div className="pcf-main">
            <div className="pcf-main-section">
                <Text variant="large" styles={{ root: { fontWeight: 600, marginBottom: 8, display: "block" } }}>
                    Search Platform Account
                </Text>
                <TextField
                    placeholder="Enter Platform Account number"
                    value={searchText}
                    onChange={(_, v) => setSearchText(v ?? "")}
                    onKeyDown={handleSearchKeyDown}
                    iconProps={{ iconName: "Search" }}
                    styles={{ root: { marginBottom: 12 } }}
                />
                <PlatformView
                    records={platformAccounts}
                    isLoading={isPlatformLoading}
                    onAccountSelected={handleAccountSelected}
                />
            </div>

            <div className="pcf-main-section">
                <RelatedWrapContactsView
                    context={context}
                    platformAccountId={selectedPlatformAccountId}
                    onConfirm={handleConfirm}
                />
            </div>

            <div className="pcf-main-section">
                <VerificationContactView
                    context={context}
                    platformAccountId={selectedPlatformAccountId}
                    contactId={confirmedContactId}
                />
            </div>
        </div>
    );
};
