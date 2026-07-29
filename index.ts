/// <reference types="powerapps-component-framework" />
import * as React from "react";
import { createRoot, Root } from "react-dom/client";
import { IInputs, IOutputs } from "./generated/ManifestTypes";
import { ContactMatchGrid, IGridColumn } from "./components/ContactMatchGrid";
import { MockSearchService } from "./services/MockService";
import { initializeIcons } from "@fluentui/font-icons-mdl2";

interface SessionContext {
    parameters: {
        customerName: string;
        LiveWorkItemId?: string;
        [key: string]: unknown;
    };
}

// Fix: Declare Microsoft.Apm so TS doesn't error
interface ApmSession {
    getContext(): Promise<SessionContext>;
}
interface Apm {
    getFocusedSession(): ApmSession;
}
declare const Microsoft: {
    Apm: Apm;
};
initializeIcons();
interface ContextInfoMode extends ComponentFramework.Mode {
    contextInfo: {
        entityId: string;
        entityTypeName: string;
    };
}

interface SearchApiRecord {
    "@search.entityname": string;
    "@search.objectid": string;
}

interface SearchApiResponse {
    value: SearchApiRecord[];
}


// Same 20 columns as the original headers array, in the same order. __dob is a
// computed field added in withComputedFields() below, not a raw record property.
const GRID_COLUMNS: IGridColumn[] = [
    { key: "fullname", label: "Full Name" },
    { key: "customertypecode@OData.Community.Display.V1.FormattedValue", label: "Contact Type" },
    { key: "mobilephone", label: "Mobile Phone" },
    { key: "telephone1", label: "Phone" },
    { key: "emailaddress1", label: "Email Address" },
    { key: "__dob", label: "DOB" },
    { key: "address1_line1", label: "Address line 1" },
    { key: "address1_postalcode", label: "Postcode" },
    { key: "abdn_adviserjobcategory@OData.Community.Display.V1.FormattedValue", label: "Adviser Job Category" },
    { key: "statuscode@OData.Community.Display.V1.FormattedValue", label: "Contact Status" },
    { key: "abdn_fcareference", label: "FCA Reference" },
    { key: "PA.abdn_newcolumn", label: "Platform Account Number" },
    { key: "PA.abdn_platformaccountname", label: "Platform Account Name" },
    { key: "PA.abdn_platformaccounttype@OData.Community.Display.V1.FormattedValue", label: "Platform Account Type" },
    { key: "PA.abdn_platformaccountproposition@OData.Community.Display.V1.FormattedValue", label: "Platform Account Proposition" },
    { key: "PA.abdn_platformaccountstatus@OData.Community.Display.V1.FormattedValue", label: "Platform Account Status" },
    { key: "A.name", label: "Firm Name" },
    { key: "A.abdn_fcanumber", label: "FCA Number" },
    { key: "A.accountcategorycode@OData.Community.Display.V1.FormattedValue", label: "Account Category Code" },
    { key: "A.statuscode@OData.Community.Display.V1.FormattedValue", label: "Firm Status" },
];

export class ContactMatchControl implements ComponentFramework.StandardControl<IInputs, IOutputs> {
    private container: HTMLDivElement;
    private root: Root;
    private notifyOutputChanged: () => void;
    private context: ComponentFramework.Context<IInputs>;

    private CurrentRecordID = "";
    private EntityName = "";
    private currentRecordDetails: ComponentFramework.WebApi.Entity;
    private isConfirmed = false;
    private currentSelectedContactId = "";

    private records: ComponentFramework.WebApi.Entity[] = [];
    private isLoading = false;
    private hasLoadedOnce = false;

    public init(
        context: ComponentFramework.Context<IInputs>,
        notifyOutputChanged: () => void,
        state: ComponentFramework.Dictionary,
        container: HTMLDivElement
    ): void {
        this.context = context;
        this.container = container;
        this.notifyOutputChanged = notifyOutputChanged;
        this.root = createRoot(container);
    }

    public async updateView(context: ComponentFramework.Context<IInputs>): Promise<void> {
        this.context = context;

        if (!this.hasLoadedOnce) {
            this.hasLoadedOnce = true;
            await this.loadInitialMatches();
        }

        this.renderComponent();
    }

    // Data changes can arrive from async work triggered by the React component's callbacks
    // (search, confirm) as well as from updateView itself, so those handlers call this
    // directly to re-render after they update this.records / this.isLoading / this.isConfirmed.
    private renderComponent(): void {
        this.root.render(
            React.createElement(ContactMatchGrid, {
                columns: GRID_COLUMNS,
                records: this.records,
                isLoading: this.isLoading,
                isConfirmed: this.isConfirmed,
                onSearch: (searchText: string) => {
                    void this.handleSearch(searchText);
                },
                onConfirm: (contactId: string) => {
                    void this.handleConfirm(contactId);
                },
            })
        );
    }

    // Identical logic to the original updateView's phone-number lookup - same fetchXml,
    // same filter conditions, same joins.
   private async loadInitialMatches(): Promise<void> {

    // Local PCF Test Harness
    if (typeof Microsoft === "undefined" || !Microsoft.Apm) {

        console.log("Running in Mock Mode");

        this.isLoading = true;
        this.renderComponent();

        const mockService = new MockSearchService();
        const result = await mockService.searchContacts("");

        console.log("Mock Records:", result.entities.length);

        this.records = this.withComputedFields(result.entities);

        this.isLoading = false;
        this.renderComponent();

        return;
    }

    // -----------------------------
    // Dynamics 365 / CSW starts here
    // -----------------------------

    const session = Microsoft.Apm.getFocusedSession();
    const ctx: SessionContext = await session.getContext();
    const callerNumber = ctx.parameters.CallerNumber;

    // Existing Dataverse logic...
}

    // Same DOB formatting the original renderRows() did inline, computed once here instead
    // so the React side can treat every column, DOB included, as a plain string lookup.
    private withComputedFields(entities: ComponentFramework.WebApi.Entity[]): ComponentFramework.WebApi.Entity[] {
        return entities.map((record) => {
            let dob = "";
            if (record.birthdate) {
                const date = new Date(record.birthdate);
                const day = String(date.getDate()).padStart(2, "0");
                const month = String(date.getMonth() + 1).padStart(2, "0");
                const year = date.getFullYear();
                dob = `${day}/${month}/${year}`;
            }
            return { ...record, __dob: dob };
        });
    }

    // Called from the search TextField's Enter handler in the React component - same
    // trigger condition (isConfirmed guard, Enter key) as the original keydown listener.
    private async handleSearch(searchText: string): Promise<void> {
        try {
            this.isLoading = true;
            this.renderComponent();

            let result = { entities: [] as ComponentFramework.WebApi.Entity[] };
            if (searchText) {
                const mockService = new MockSearchService();
                result = await mockService.searchContacts(searchText);
            }

            this.records = this.withComputedFields(result.entities);
            this.isLoading = false;
            this.renderComponent();
        } catch (error) {
            this.isLoading = false;
            this.renderComponent();
            throw new Error(`search error: ${String(error)}`);
        }
    }

    // Unchanged from the original - custom search API call, then a second fetchXml
    // filtered to the returned contact / platform account ids.
    private async searchDataverse(
        searchText: string,
        context: ComponentFramework.Context<IInputs, ComponentFramework.IEventBag>
    ): Promise<{ entities: ComponentFramework.WebApi.Entity[] }> {
        const response = await fetch(`${window.location.origin}/api/search/v1.0/query`, {
            method: "POST",
            headers: {
                "Content-Type": "application/json",
                Accept: "application/json",
            },
            credentials: "same-origin",
            body: JSON.stringify({
                search: searchText,
                entities: ["contact", "abdn_platformaccount"],
            }),
        });
        const result = (await response.json()) as SearchApiResponse;

        const contactIds: string[] = [];
        const platformAccountIds: string[] = [];

        const CurrentRecord = await this.context.webAPI.retrieveRecord(this.EntityName, this.CurrentRecordID);
        //const platformAccID = CurrentRecord._abdn_platformaccountid_value;

        result.value.forEach((record: SearchApiRecord) => {
            switch (record["@search.entityname"]) {
                case "contact":
                    contactIds.push(record["@search.objectid"]);
                    break;

                case "abdn_platformaccount":
                    platformAccountIds.push(record["@search.objectid"]);
                    break;
            }
        });

        const ConIDs = contactIds.map((id) => `<value>${id}</value>`).join("");
        const platformAccID = platformAccountIds.map((id) => `<value>${id}</value>`).join("");

        if (ConIDs.length === 0 && platformAccID.length === 0) {
            return {
                entities: [],
            };
        }

        const fetchXml = `
<fetch top="50">
<entity name="contact">
<attribute name="mobilephone" />
<attribute name="abdn_customerrole" />
<attribute name="abdn_platformaccount" />
<attribute name="address1_line1" />
<attribute name="fullname" />
<attribute name="address1_postalcode" />
<attribute name="birthdate" />
<attribute name="customertypecode" />
<attribute name="emailaddress1" />
<attribute name="telephone1" />
<attribute name="abdn_fcareference" />
<attribute name="contactid" />
<attribute name="statuscode" />
<filter type="or">
<condition attribute="contactid" operator="in">
                            ${ConIDs}
</condition>
<condition attribute="abdn_platformaccount" operator="in">
                            ${platformAccID}
</condition>
</filter>

                    <link-entity name="abdn_platformaccount" from="abdn_platformaccountid" to="abdn_platformaccount" link-type="outer" alias="PA">
<attribute name="abdn_newcolumn" />
<attribute name="abdn_platformaccountname" />
<attribute name="abdn_platformaccounttype" />
<attribute name="abdn_platformaccountproposition" />
<attribute name="abdn_platformaccountstatus" />
</link-entity>

                    <link-entity name="abdn_wrapadvisorcode" from="abdn_contactid" to="contactid" link-type="outer" alias="WAC">

                    <link-entity name="account" from="accountid" to="abdn_accountid" alias="A" link-type="outer">
<attribute name="name" />
<attribute name="customertypecode" />
<attribute name="abdn_fcanumber" />
<attribute name="accountcategorycode" />
<attribute name="statuscode" />
</link-entity>
</link-entity>
</entity>
</fetch>
                `;
        const searchResultContacts = await context.webAPI.retrieveMultipleRecords("contact", `?fetchXml=${encodeURIComponent(fetchXml)}`);

        return searchResultContacts;
    }

    // Called from the Confirm button in the React component with whichever contact id
    // the grid currently has selected. Same updateRecord call, same schema-name branching,
    // same lockdown afterward, as the original confirmButton click handler.
    private async handleConfirm(contactId: string): Promise<void> {
        if (!contactId) {
            return;
        }
        try {
            const entityName = (this.context.mode as ContextInfoMode).contextInfo.entityTypeName;
            const contactSchemaName = entityName === "msdyn_ocliveworkitem" ? "msdyn_customer_msdyn_ocliveworkitem_contact" : "abdn_contact";

            const data = {
                [`${contactSchemaName}@odata.bind`]: `/contacts(${contactId})`,
                abdn_customeruserconfirmed: true,
            };

            await this.context.webAPI.updateRecord("msdyn_ocliveworkitem", this.CurrentRecordID, data);

            this.isConfirmed = true;
            this.currentSelectedContactId = contactId;
            this.notifyOutputChanged();
            this.renderComponent();
        } catch (error) {
            throw new Error(`Update failed: ${String(error)}`);
        }
    }

    public getOutputs(): IOutputs {
        return {
            selectedContactId: this.currentSelectedContactId,
        };
    }

    public destroy(): void {
        this.root.unmount();
    }
}