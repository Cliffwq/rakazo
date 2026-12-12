import { Trans, useLingui } from "@lingui/react/macro";
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
  Button,
  Dialog,
  DialogContent,
  DialogTitle,
  Field,
  FieldGroup,
  FieldLabel,
  Input,
  OptionSelect,
} from "@rakazo/ui-web";
import { Plus, Trash2 } from "lucide-react";
import { useState } from "react";
import type { WardField } from "./model";
import { getGroupLeadTitle } from "./model";

interface WardAttributesProps {
  fields: WardField[];
  onChange: (fields: WardField[]) => void;
  onDelete: (id: string) => void;
  onClose: () => void;
}

export function WardAttributes({ fields, onChange, onDelete, onClose }: WardAttributesProps) {
  const { t } = useLingui();
  const [editing, setEditing] = useState<WardField | null>(null);
  const [deleting, setDeleting] = useState<WardField | null>(null);
  const [label, setLabel] = useState("");
  const [kind, setKind] = useState<WardField["kind"]>("group");
  const [options, setOptions] = useState("");
  const [groupLeadTitle, setGroupLeadTitle] = useState("");
  const [cellColor, setCellColor] = useState("");
  const [message, setMessage] = useState("");

  function openEditor(field?: WardField) {
    setEditing(field ?? { id: "", label: "", kind: "group", options: [] });
    setLabel(field?.label ?? "");
    setKind(field?.kind ?? "group");
    setOptions(field?.options.join(", ") ?? "");
    setGroupLeadTitle(field ? getGroupLeadTitle(field) : "");
    setCellColor(field?.cellColor ?? "");
    setMessage("");
  }

  // biome-ignore lint/plugin: The browser color input needs a hex value for its swatch.
  const colorInputValue = cellColor || "#ffffff";

  function submit() {
    const name = label.trim();
    if (!editing || !name) return;
    if (
      fields.some(
        (field) => field.id !== editing.id && field.label.toLowerCase() === name.toLowerCase(),
      )
    ) {
      setMessage(t`A field with this name already exists.`);
      return;
    }
    const values: string[] = [];
    for (const value of options
      .split(",")
      .map((entry) => entry.trim())
      .filter(Boolean)) {
      if (!values.some((entry) => entry.toLowerCase() === value.toLowerCase())) values.push(value);
    }
    if (kind === "group" && !values.length) {
      setMessage(t`Enter at least one option.`);
      return;
    }
    const field: WardField = {
      id: editing.id || `field-${crypto.randomUUID()}`,
      label: name,
      kind,
      options: kind === "group" ? values : [],
      ...(kind === "group" && { groupLeadTitle: groupLeadTitle.trim() }),
      ...(editing.columnWidth !== undefined && { columnWidth: editing.columnWidth }),
      ...(cellColor && { cellColor }),
    };
    onChange(
      editing.id
        ? fields.map((current) => (current.id === editing.id ? field : current))
        : [...fields, field],
    );
    setEditing(null);
    setMessage("");
  }

  return (
    <Dialog
      open
      onOpenChange={(open) => {
        if (!open) onClose();
      }}
    >
      <DialogContent className="sm:max-w-lg">
        <DialogTitle>
          {editing ? (
            editing.id ? (
              <Trans>Edit field</Trans>
            ) : (
              <Trans>Add field</Trans>
            )
          ) : (
            <Trans>Assignment fields</Trans>
          )}
        </DialogTitle>
        {editing ? (
          <form
            onSubmit={(event) => {
              event.preventDefault();
              submit();
            }}
            className="space-y-4"
          >
            <FieldGroup>
              <Field>
                <FieldLabel htmlFor="ward-field-label">
                  <Trans>Field name</Trans>
                </FieldLabel>
                <Input
                  id="ward-field-label"
                  value={label}
                  onChange={(event) => setLabel(event.target.value)}
                  required
                  maxLength={48}
                  placeholder={t`e.g. Color or Priority`}
                />
              </Field>
              <Field>
                <FieldLabel htmlFor="ward-field-kind">
                  <Trans>Field type</Trans>
                </FieldLabel>
                <OptionSelect
                  id="ward-field-kind"
                  value={kind}
                  disabled={Boolean(editing.id)}
                  onValueChange={setKind}
                  options={[
                    { value: "group", label: t`Group with options` },
                    { value: "text", label: t`Text attribute` },
                    { value: "number", label: t`Number attribute` },
                  ]}
                />
              </Field>
              {kind === "group" && (
                <Field>
                  <FieldLabel htmlFor="ward-field-options">
                    <Trans>Options</Trans>
                  </FieldLabel>
                  <Input
                    id="ward-field-options"
                    value={options}
                    onChange={(event) => setOptions(event.target.value)}
                    placeholder={t`e.g. Red, Blue, Green`}
                    required
                  />
                  <p className="text-body-sm text-muted-foreground">
                    <Trans>Separate options with commas.</Trans>
                  </p>
                </Field>
              )}
              {kind === "group" && (
                <Field>
                  <FieldLabel htmlFor="ward-field-lead-title">
                    <Trans>Group lead title</Trans>
                  </FieldLabel>
                  <Input
                    id="ward-field-lead-title"
                    value={groupLeadTitle}
                    maxLength={48}
                    onChange={(event) => setGroupLeadTitle(event.target.value)}
                  />
                </Field>
              )}
              <Field>
                <FieldLabel htmlFor="ward-field-color">
                  <Trans>Cell background</Trans>
                </FieldLabel>
                <div className="flex items-center gap-2">
                  <Input
                    id="ward-field-color"
                    type="color"
                    className="w-12 cursor-pointer px-1"
                    value={colorInputValue}
                    onChange={(event) => setCellColor(event.target.value)}
                  />
                  {cellColor ? (
                    <Button
                      type="button"
                      variant="ghost"
                      size="sm"
                      onClick={() => setCellColor("")}
                    >
                      <Trans>Reset</Trans>
                    </Button>
                  ) : (
                    <span className="text-caption text-muted-foreground">
                      <Trans>Default</Trans>
                    </span>
                  )}
                </div>
              </Field>
            </FieldGroup>
            {message && (
              <p role="alert" className="text-body-sm text-destructive">
                {message}
              </p>
            )}
            <div className="flex justify-end gap-2">
              <Button type="button" variant="outline" onClick={() => setEditing(null)}>
                <Trans>Back</Trans>
              </Button>
              <Button type="submit">
                {editing.id ? <Trans>Save field</Trans> : <Trans>Add field</Trans>}
              </Button>
            </div>
          </form>
        ) : (
          <>
            <ul className="max-h-[50vh] divide-y divide-border overflow-y-auto">
              {fields
                .filter(({ id }) => id !== "rank")
                .map((field) => (
                  <li key={field.id} className="flex items-center gap-3 py-2">
                    <div className="min-w-0 flex-1">
                      <p className="text-body-sm font-medium">{field.label}</p>
                      <p className="truncate text-caption text-muted-foreground">
                        {field.kind === "group" ? (
                          field.options.join(", ")
                        ) : field.kind === "number" ? (
                          <Trans>Number</Trans>
                        ) : (
                          <Trans>Text</Trans>
                        )}
                      </p>
                    </div>
                    <Button
                      size="sm"
                      variant="ghost"
                      onClick={() => openEditor(field)}
                      aria-label={t`Edit ${field.label}`}
                    >
                      <Trans>Edit</Trans>
                    </Button>
                    <Button
                      size="icon-sm"
                      variant="ghost"
                      onClick={() => setDeleting(field)}
                      aria-label={t`Delete ${field.label}`}
                      title={t`Delete ${field.label}`}
                    >
                      <Trash2 aria-hidden="true" />
                    </Button>
                  </li>
                ))}
            </ul>
            <div className="flex justify-end">
              <Button onClick={() => openEditor()}>
                <Plus aria-hidden="true" data-icon="inline-start" />
                <Trans>Add field</Trans>
              </Button>
            </div>
          </>
        )}
        <AlertDialog
          open={deleting !== null}
          onOpenChange={(open) => {
            if (!open) setDeleting(null);
          }}
        >
          {deleting && (
            <AlertDialogContent>
              <AlertDialogHeader>
                <AlertDialogTitle>
                  <Trans>Delete {deleting.label}?</Trans>
                </AlertDialogTitle>
                <AlertDialogDescription>
                  <Trans>This deletes the field and its values from all months and sheets.</Trans>
                </AlertDialogDescription>
              </AlertDialogHeader>
              <AlertDialogFooter>
                <AlertDialogCancel>
                  <Trans>Cancel</Trans>
                </AlertDialogCancel>
                <AlertDialogAction
                  variant="destructive"
                  onClick={() => {
                    onDelete(deleting.id);
                    setDeleting(null);
                  }}
                >
                  <Trans>Delete field</Trans>
                </AlertDialogAction>
              </AlertDialogFooter>
            </AlertDialogContent>
          )}
        </AlertDialog>
      </DialogContent>
    </Dialog>
  );
}
