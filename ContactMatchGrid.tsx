import * as React from "react";
import { useEffect, useMemo, useRef, useState } from "react";
import {
    DetailsList,
    IColumn as IFluentColumn,
    SelectionMode,
    Selection,
} from "@fluentui/react/lib/DetailsList";
import { TextField } from "@fluentui/react/lib/TextField";
import { DatePicker } from "@fluentui/react/lib/DatePicker";
import { PrimaryButton, DefaultButton, IconButton, ActionButton } from "@fluentui/react/lib/Button";
import { Callout, DirectionalHint } from "@fluentui/react/lib/Callout";
import { Spinner, SpinnerSize } from "@fluentui/react/lib/Spinner";
import { MessageBar, MessageBarType } from "@fluentui/react/lib/MessageBar";
import { Stack } from "@fluentui/react/lib/Stack";
import { Text } from "@fluentui/react/lib/Text";
import "./ContactMatchGrid.css";

export interface IGridColumn {
    key: string;
    label: string;
}

type SortDirection = "asc" | "desc";

interface ContactMatchGridProps {
    columns: IGridColumn[];
    records: ComponentFramework.WebApi.Entity[];
    isLoading: boolean;
    isConfirmed: boolean;
    onSearch?: (searchText: string) => void;
    onConfirm: (contactId: string) => void;
}

const PAGE_SIZE = 10;

function getCellValue(record: ComponentFramework.WebApi.Entity, key: string): string {
    const value = record[key];
    return value === undefined || value === null ? "" : String(value);
}

// Only operator left is contains - a column filter is now just its committed text.
function matchesFilter(record: ComponentFramework.WebApi.Entity, key: string, filterValue: string): boolean {
    const cellValue = getCellValue(record, key).toLowerCase();
    return cellValue.includes(filterValue.trim().toLowerCase());
}

const DOB_COLUMN_KEY = "__dob";

// Matches the DD/MM/YYYY format index.ts's withComputedFields() already writes onto __dob,
// so a date picked here still matches correctly against matchesFilter above.
function formatDateForFilter(date: Date | null | undefined): string {
    if (!date) {
        return "";
    }
    const day = String(date.getDate()).padStart(2, "0");
    const month = String(date.getMonth() + 1).padStart(2, "0");
    const year = date.getFullYear();
    return `${day}/${month}/${year}`;
}

// Reverse of the above - lets the DatePicker show the currently applied filter when
// reopening a column that already has one.
function parseDobFilterValue(value: string): Date | undefined {
    const match = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(value);
    if (!match) {
        return undefined;
    }
    const [, day, month, year] = match;
    return new Date(Number(year), Number(month) - 1, Number(day));
}


export const ContactMatchGrid: React.FC<ContactMatchGridProps> = ({
    columns,
    records,
    isLoading,
    isConfirmed,
    onConfirm,
}) => {
    console.log("Records received:", records.length);
    console.log(records);

    // column key -> applied filter text (contains, case-insensitive). Only updated on Apply.
    const [columnFilters, setColumnFilters] = useState<Record<string, string>>({});
    const [sortColumn, setSortColumn] = useState<string>("");
    const [sortDirection, setSortDirection] = useState<SortDirection>("asc");

    const [openFilterColumnKey, setOpenFilterColumnKey] = useState<string | null>(null);
    const [draftValue, setDraftValue] = useState("");
    const calloutTargetRef = useRef<HTMLElement | null>(null);

    const [currentPage, setCurrentPage] = useState(1);
    const [selectedContactId, setSelectedContactId] = useState("");

    const openFilter = (columnKey: string, target: HTMLElement | null) => {
        if (openFilterColumnKey === columnKey) {
            setOpenFilterColumnKey(null);
            return;
        }
        setDraftValue(columnFilters[columnKey] || "");
        calloutTargetRef.current = target;
        setOpenFilterColumnKey(columnKey);
    };

    const closeFilter = () => setOpenFilterColumnKey(null);

    const applySort = (columnKey: string, direction: SortDirection) => {
        setSortColumn(columnKey);
        setSortDirection(direction);
        closeFilter();
    };

    // Commits the draft text into columnFilters - this is the only thing that changes what
    // the table shows, so typing alone no longer filters anything until Apply is clicked.
    const applyFilter = (columnKey: string) => {
        setColumnFilters((prev) => {
            const next = { ...prev };
            if (draftValue.trim() === "") {
                delete next[columnKey];
            } else {
                next[columnKey] = draftValue;
            }
            return next;
        });
        closeFilter();
    };

    // Removes the applied filter for this column - the table goes back to how it looked
    // before that filter was ever applied.
    const clearFilter = (columnKey: string) => {
        setColumnFilters((prev) => {
            const next = { ...prev };
            delete next[columnKey];
            return next;
        });
        setDraftValue("");
        closeFilter();
    };

    const filteredRecords = useMemo(() => {
        const entries = Object.entries(columnFilters);
        if (entries.length === 0) {
            return records;
        }
        return records.filter((record) => entries.every(([key, value]) => matchesFilter(record, key, value)));
    }, [records, columnFilters]);

    const sortedRecords = useMemo(() => {
        if (!sortColumn) {
            return filteredRecords;
        }
        return [...filteredRecords].sort((a, b) => {
            const aValue = getCellValue(a, sortColumn);
            const bValue = getCellValue(b, sortColumn);
            const aNum = parseFloat(aValue);
            const bNum = parseFloat(bValue);

            let comparison: number;
            if (!isNaN(aNum) && !isNaN(bNum)) {
                comparison = aNum - bNum;
            } else {
                comparison = aValue.localeCompare(bValue, undefined, { numeric: true, sensitivity: "base" });
            }
            return sortDirection === "asc" ? comparison : -comparison;
        });
    }, [filteredRecords, sortColumn, sortDirection]);

    const totalPages = Math.max(1, Math.ceil(sortedRecords.length / PAGE_SIZE));

    useEffect(() => {
        setCurrentPage(1);
    }, [filteredRecords]);

    const pagedItems = useMemo(() => {
        const start = (currentPage - 1) * PAGE_SIZE;
        return sortedRecords.slice(start, start + PAGE_SIZE).map((record) => ({
            ...record,
            key: String(record.contactid ?? "").replace("{", "").replace("}", ""),
        }));
    }, [sortedRecords, currentPage]);

    const selection = useRef(
        new Selection({
            selectionMode: SelectionMode.single,
            getKey: (item) => (item as { key: string }).key,
            onSelectionChanged: () => {
                const selected = selection.getSelection();
                setSelectedContactId(selected.length > 0 ? String((selected[0] as { key: string }).key) : "");
            },
        })
    ).current;

    useEffect(() => {
        selection.setItems(pagedItems, false);
    }, [pagedItems, selection]);

    const fluentColumns: IFluentColumn[] = useMemo(
        () =>
            columns.map((col) => ({
                key: col.key,
                name: col.label,
                fieldName: col.key,
                minWidth: 110,
                maxWidth: 200,
                isResizable: true,
                isSorted: sortColumn === col.key,
                isSortedDescending: sortColumn === col.key && sortDirection === "desc",
                iconName: columnFilters[col.key] ? "FilterSolid" : undefined,
                onColumnClick: (ev: React.MouseEvent<HTMLElement>, column: IFluentColumn) => {
                    openFilter(column.key, ev.currentTarget as HTMLElement);
                },
            })),
        [columns, sortColumn, sortDirection, columnFilters]
    );

    return (
        <div className="pcf-cmg">
            <Stack horizontal tokens={{ childrenGap: 10 }} verticalAlign="center" className="pcf-cmg-toolbar">
                {Object.keys(columnFilters).length > 0 && (
                    <DefaultButton
                        text="Clear Filters"
                        onClick={() => {
                            setColumnFilters({});
                            closeFilter();
                        }}
                    />
                )}
                <PrimaryButton
                    text="Confirm"
                    disabled={isConfirmed || !selectedContactId}
                    onClick={() => onConfirm(selectedContactId)}
                />
            </Stack>

            {isLoading && (
                <Stack horizontalAlign="center" className="pcf-cmg-loading">
                    <Spinner size={SpinnerSize.medium} label="Loading..." />
                </Stack>
            )}

            {!isLoading && sortedRecords.length === 0 && (
                <MessageBar messageBarType={MessageBarType.info}>We didn't find anything to show here</MessageBar>
            )}

            {!isLoading && sortedRecords.length > 0 && (
                <div className={isConfirmed ? "pcf-cmg-readonly" : ""}>
                    <DetailsList
                        items={pagedItems}
                        columns={fluentColumns}
                        selection={selection}
                        selectionMode={isConfirmed ? SelectionMode.none : SelectionMode.single}
                        onRenderItemColumn={(item, _index, column) => getCellValue(item, column?.fieldName ?? "")}
                    />

                    <Stack
                        horizontal
                        horizontalAlign="space-between"
                        verticalAlign="center"
                        className="pcf-cmg-pagination"
                    >
                        <Text variant="small">
                            Page {currentPage} of {totalPages} ({sortedRecords.length} results)
                        </Text>
                        <Stack horizontal tokens={{ childrenGap: 4 }}>
                            <IconButton
                                iconProps={{ iconName: "ChevronLeft" }}
                                disabled={currentPage === 1}
                                onClick={() => setCurrentPage((p) => p - 1)}
                                ariaLabel="Previous page"
                            />
                            <IconButton
                                iconProps={{ iconName: "ChevronRight" }}
                                disabled={currentPage === totalPages}
                                onClick={() => setCurrentPage((p) => p + 1)}
                                ariaLabel="Next page"
                            />
                        </Stack>
                    </Stack>
                </div>
            )}

            {openFilterColumnKey && calloutTargetRef.current && (
                <Callout
                    target={calloutTargetRef.current}
                    onDismiss={closeFilter}
                    setInitialFocus
                    directionalHint={DirectionalHint.bottomLeftEdge}
                >
                    <div className="pcf-cmg-callout">
                        <ActionButton
                            iconProps={{ iconName: "SortUp" }}
                            onClick={() => applySort(openFilterColumnKey, "asc")}
                        >
                            Sort A to Z
                        </ActionButton>
                        <ActionButton
                            iconProps={{ iconName: "SortDown" }}
                            onClick={() => applySort(openFilterColumnKey, "desc")}
                        >
                            Sort Z to A
                        </ActionButton>

                        <div className="pcf-cmg-divider" />

                        <Stack
                            horizontal
                            horizontalAlign="space-between"
                            verticalAlign="center"
                            className="pcf-cmg-callout-title"
                        >
                            <Text variant="mediumPlus" styles={{ root: { fontWeight: 600 } }}>
                                Filter by
                            </Text>
                            <IconButton iconProps={{ iconName: "Cancel" }} ariaLabel="Close" onClick={closeFilter} />
                        </Stack>

                        <TextField
                            value={openFilterColumnKey === DOB_COLUMN_KEY ? "Equals" : "Contains"}
                            readOnly
                            disabled
                            styles={{ root: { marginBottom: 10 } }}
                        />

                        {openFilterColumnKey === DOB_COLUMN_KEY ? (
                            <DatePicker
                                placeholder="Select a date..."
                                value={parseDobFilterValue(draftValue)}
                                onSelectDate={(date) => setDraftValue(formatDateForFilter(date))}
                                formatDate={(date) => (date ? formatDateForFilter(date) : "")}
                                styles={{ root: { marginBottom: 12 } }}
                            />
                        ) : (
                            <TextField
                                value={draftValue}
                                onChange={(_, v) => setDraftValue(v ?? "")}
                                styles={{ root: { marginBottom: 12 } }}
                                autoFocus
                            />
                        )}

                        <Stack horizontal horizontalAlign="end" tokens={{ childrenGap: 8 }}>
                            <DefaultButton
                                text="Clear"
                                disabled={!columnFilters[openFilterColumnKey]}
                                onClick={() => clearFilter(openFilterColumnKey)}
                            />
                            <PrimaryButton text="Apply" onClick={() => applyFilter(openFilterColumnKey)} />
                        </Stack>
                    </div>
                </Callout>
            )}
        </div>
    );
};
