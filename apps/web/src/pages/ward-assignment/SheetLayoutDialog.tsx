import { Trans, useLingui } from "@lingui/react/macro";
import {
  Button,
  Checkbox,
  Dialog,
  DialogContent,
  DialogTitle,
  Field,
  FieldGroup,
  FieldLabel,
  Input,
  OptionSelect,
} from "@rakazo/ui-web";
import { ArrowDown, ArrowUp, ChevronDown, ChevronRight } from "lucide-react";
import { useId, useState } from "react";
import type { SheetLayout } from "./workbook-layout";

interface LayoutColumn {
  key: string;
  label: string;
  ariaLabel?: string;
}

interface ColumnDraft extends LayoutColumn {
  heading: string;
  visible: boolean;
}

interface SheetLayoutDialogProps {
  columns: LayoutColumn[];
  groupFields: { id: string; label: string }[];
  layout?: SheetLayout;
  sheetName?: string;
  onApply: (layout: SheetLayout, sheetName?: string) => string | undefined;
  onClose: () => void;
}

const ungrouped = "no-grouping";

export function SheetLayoutDialog({
  columns,
  groupFields,
  layout,
  sheetName,
  onApply,
  onClose,
}: SheetLayoutDialogProps) {
  const { t } = useLingui();
  const fieldId = useId();
  const [groupBy, setGroupBy] = useState(
    groupFields.some(({ id }) => id === layout?.groupBy)
      ? (layout?.groupBy ?? ungrouped)
      : ungrouped,
  );
  const [name, setName] = useState(sheetName ?? "");
  const [draft, setDraft] = useState<ColumnDraft[]>(() => {
    const byKey = new Map(columns.map((column) => [column.key, column]));
    const keys = new Set([...(layout?.columnOrder ?? []), ...byKey.keys()]);
    const hidden = new Set(layout?.hiddenColumns);
    return [...keys].flatMap((key) => {
      const column = byKey.get(key);
      if (!column) return [];
      return [
        {
          ...column,
          heading: layout?.columnLabels?.[key] ?? "",
          visible: !hidden.has(key),
        },
      ];
    });
  });
  const [expanded, setExpanded] = useState<string | null>(null);
  const [error, setError] = useState("");

  function updateColumn(key: string, change: Partial<ColumnDraft>) {
    setDraft((previous) =>
      previous.map((column) => (column.key === key ? { ...column, ...change } : column)),
    );
    setError("");
  }

  function moveColumn(index: number, direction: -1 | 1) {
    const other = index + direction;
    const current = draft[index];
    const adjacent = draft[other];
    if (!current || !adjacent) return;
    const next = [...draft];
    next[index] = adjacent;
    next[other] = current;
    setDraft(next);
  }

  function apply() {
    if (!draft.some(({ visible }) => visible)) {
      setError(t`Show at least one column.`);
      return;
    }
    const columnLabels = { ...layout?.columnLabels };
    for (const { key, heading } of draft) {
      const trimmed = heading.trim();
      if (trimmed) columnLabels[key] = trimmed;
      else delete columnLabels[key];
    }
    const nextName = sheetName === undefined ? undefined : name.trim();
    if (nextName === "") {
      setError(t`Enter a sheet name.`);
      return;
    }
    const message = onApply(
      {
        ...layout,
        groupBy: groupBy === ungrouped ? undefined : groupBy,
        columnOrder: draft.map(({ key }) => key),
        hiddenColumns: draft.filter(({ visible }) => !visible).map(({ key }) => key),
        columnLabels,
      },
      nextName,
    );
    if (message) setError(message);
    else onClose();
  }

  return (
    <Dialog open onOpenChange={(open) => !open && onClose()}>
      <DialogContent className="max-h-[calc(100dvh-2rem)] overflow-y-auto sm:max-w-lg">
        <DialogTitle>
          <Trans>Sheet layout</Trans>
        </DialogTitle>
        <form
          className="grid min-h-0 gap-4"
          onSubmit={(event) => {
            event.preventDefault();
            apply();
          }}
        >
          <FieldGroup className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            {sheetName !== undefined && (
              <Field>
                <FieldLabel htmlFor={`${fieldId}-name`}>
                  <Trans>Sheet name</Trans>
                </FieldLabel>
                <Input
                  id={`${fieldId}-name`}
                  value={name}
                  maxLength={42}
                  size="sm"
                  onChange={(event) => {
                    setName(event.target.value);
                    setError("");
                  }}
                />
              </Field>
            )}
            {groupFields.length > 0 && (
              <Field>
                <FieldLabel htmlFor={`${fieldId}-group`}>
                  <Trans>Group by</Trans>
                </FieldLabel>
                <OptionSelect
                  id={`${fieldId}-group`}
                  size="sm"
                  value={groupBy}
                  options={[
                    { value: ungrouped, label: t`None` },
                    ...groupFields.map(({ id, label }) => ({ value: id, label })),
                  ]}
                  onValueChange={setGroupBy}
                />
              </Field>
            )}
          </FieldGroup>
          <fieldset className="grid min-w-0 gap-1">
            <legend className="text-label font-medium">
              <Trans>Columns</Trans>
            </legend>
            <ul className="max-h-[min(45vh,24rem)] divide-y divide-border overflow-y-auto rounded-md border border-border">
              {draft.map(({ key, label, ariaLabel, heading, visible }, index) => {
                const columnName = heading.trim() || ariaLabel || label;
                const editing = expanded === key;
                return (
                  <li key={key} className="group/layout-column px-2.5 py-1">
                    <div className="flex min-w-0 items-center gap-2.5">
                      <Checkbox
                        aria-label={t`Show ${columnName}`}
                        checked={visible}
                        onCheckedChange={(checked) => updateColumn(key, { visible: checked })}
                      />
                      <Button
                        type="button"
                        variant="ghost"
                        size="sm"
                        className="min-w-0 flex-1 justify-start gap-1.5"
                        aria-expanded={editing}
                        onClick={() => setExpanded(editing ? null : key)}
                      >
                        {editing ? (
                          <ChevronDown aria-hidden="true" />
                        ) : (
                          <ChevronRight aria-hidden="true" />
                        )}
                        <span className="truncate">{columnName}</span>
                      </Button>
                      <div className="flex gap-0.5 pointer-fine:opacity-0 group-hover/layout-column:opacity-100 group-focus-within/layout-column:opacity-100">
                        <Button
                          type="button"
                          variant="ghost"
                          size="icon-sm"
                          aria-label={t`Move ${columnName} up`}
                          title={t`Move ${columnName} up`}
                          disabled={index === 0}
                          onClick={() => moveColumn(index, -1)}
                        >
                          <ArrowUp aria-hidden="true" />
                        </Button>
                        <Button
                          type="button"
                          variant="ghost"
                          size="icon-sm"
                          aria-label={t`Move ${columnName} down`}
                          title={t`Move ${columnName} down`}
                          disabled={index === draft.length - 1}
                          onClick={() => moveColumn(index, 1)}
                        >
                          <ArrowDown aria-hidden="true" />
                        </Button>
                      </div>
                    </div>
                    {editing && (
                      <FieldGroup className="pb-2 ps-8">
                        <Field>
                          <FieldLabel htmlFor={`${fieldId}-heading`}>
                            <Trans>Heading</Trans>
                          </FieldLabel>
                          <Input
                            id={`${fieldId}-heading`}
                            size="sm"
                            maxLength={60}
                            value={heading}
                            placeholder={label}
                            onChange={(event) => updateColumn(key, { heading: event.target.value })}
                          />
                        </Field>
                      </FieldGroup>
                    )}
                  </li>
                );
              })}
            </ul>
          </fieldset>
          {error && (
            <p role="alert" className="text-body-sm text-destructive">
              {error}
            </p>
          )}
          <div className="flex justify-end gap-2">
            <Button type="button" variant="outline" size="sm" onClick={onClose}>
              <Trans>Cancel</Trans>
            </Button>
            <Button type="submit" size="sm">
              <Trans>Apply</Trans>
            </Button>
          </div>
        </form>
      </DialogContent>
    </Dialog>
  );
}
