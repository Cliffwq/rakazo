import { Trans, useLingui } from "@lingui/react/macro";
import {
  Button,
  Dialog,
  DialogContent,
  DialogTitle,
  Field,
  FieldLabel,
  Input,
} from "@rakazo/ui-web";
import type { ReactNode } from "react";
import { useState } from "react";
import type { WardXlsxCellFormat } from "./ward-xlsx-cell-style";
import { wardFormatPickerDefaults } from "./ward-xlsx-cell-style";

function ColorField({
  name,
  label,
  resetLabel,
  defaultColor,
}: {
  name: "color" | "backgroundColor";
  label: string;
  resetLabel: string;
  defaultColor: string;
}) {
  const { t } = useLingui();
  const [mode, setMode] = useState("");
  const id = `ward-format-${name}`;
  return (
    <Field>
      <FieldLabel htmlFor={id}>{label}</FieldLabel>
      <div className="flex gap-2">
        <select
          className="ward-cell-format-select min-w-0 flex-1"
          id={id}
          name={`${name}Mode`}
          value={mode}
          onChange={(event) => setMode(event.target.value)}
        >
          <option value="">
            <Trans>Keep current</Trans>
          </option>
          <option value="custom">
            <Trans>Custom color</Trans>
          </option>
          <option value="reset">{resetLabel}</option>
        </select>
        {mode === "custom" && (
          <Input
            type="color"
            size="sm"
            className="w-12 px-1"
            aria-label={t`Choose ${label}`}
            name={name}
            defaultValue={defaultColor}
          />
        )}
      </div>
    </Field>
  );
}

function TextStyleField({
  name,
  children,
}: {
  name: "bold" | "italic" | "underline" | "strike";
  children: ReactNode;
}) {
  const id = `ward-format-${name}`;
  return (
    <Field>
      <FieldLabel htmlFor={id}>{children}</FieldLabel>
      <select id={id} name={name} className="ward-cell-format-select">
        <option value="">
          <Trans>Keep current</Trans>
        </option>
        <option value="on">
          <Trans>On</Trans>
        </option>
        <option value="off">
          <Trans>Off</Trans>
        </option>
      </select>
    </Field>
  );
}

export function WardCellFormatDialog({
  rangeLabel,
  onApply,
  onClose,
}: {
  rangeLabel?: string;
  onApply: (format: WardXlsxCellFormat) => string | undefined;
  onClose: () => void;
}) {
  const { t } = useLingui();
  const [error, setError] = useState("");
  return (
    <Dialog open onOpenChange={(open) => !open && onClose()}>
      <DialogContent>
        <DialogTitle>
          {rangeLabel ? <Trans>Format cells {rangeLabel}</Trans> : <Trans>Format cells</Trans>}
        </DialogTitle>
        <form
          className="grid grid-cols-2 gap-4"
          onSubmit={(event) => {
            event.preventDefault();
            const values = new FormData(event.currentTarget);
            const size = Number(values.get("fontSize"));
            const align = values.get("align");
            const format: WardXlsxCellFormat = {
              ...(size && { fontSize: (size * 4) / 3 }),
              ...((align === "general" ||
                align === "left" ||
                align === "center" ||
                align === "right") && { align }),
            };
            for (const property of ["bold", "italic", "underline", "strike"] as const) {
              const value = values.get(property);
              if (value) format[property] = value === "on";
            }
            for (const property of ["color", "backgroundColor"] as const) {
              const mode = values.get(`${property}Mode`);
              if (mode === "custom") format[property] = String(values.get(property));
              else if (mode === "reset") format[property] = null;
            }
            const issue = onApply(format);
            if (issue) setError(issue);
            else onClose();
          }}
        >
          <ColorField
            name="color"
            label={t`Text color`}
            resetLabel={t`Automatic`}
            defaultColor={wardFormatPickerDefaults.color}
          />
          <ColorField
            name="backgroundColor"
            label={t`Cell fill`}
            resetLabel={t`No fill`}
            defaultColor={wardFormatPickerDefaults.backgroundColor}
          />
          <TextStyleField name="bold">
            <Trans>Bold</Trans>
          </TextStyleField>
          <TextStyleField name="italic">
            <Trans>Italic</Trans>
          </TextStyleField>
          <TextStyleField name="underline">
            <Trans>Underline</Trans>
          </TextStyleField>
          <TextStyleField name="strike">
            <Trans>Strikethrough</Trans>
          </TextStyleField>
          <Field>
            <FieldLabel htmlFor="ward-format-size">
              <Trans>Font size (pt)</Trans>
            </FieldLabel>
            <Input
              size="sm"
              id="ward-format-size"
              type="number"
              name="fontSize"
              min={1}
              max={409}
              step="any"
            />
          </Field>
          <Field>
            <FieldLabel htmlFor="ward-format-align">
              <Trans>Alignment</Trans>
            </FieldLabel>
            <select id="ward-format-align" name="align" className="ward-cell-format-select">
              <option value="">
                <Trans>Keep current</Trans>
              </option>
              <option value="general">
                <Trans>General</Trans>
              </option>
              <option value="left">
                <Trans>Left</Trans>
              </option>
              <option value="center">
                <Trans>Center</Trans>
              </option>
              <option value="right">
                <Trans>Right</Trans>
              </option>
            </select>
          </Field>
          {error && (
            <p className="col-span-2 text-body-sm text-destructive" role="alert">
              {error}
            </p>
          )}
          <div className="col-span-2 flex justify-end gap-2">
            <Button type="button" variant="ghost" onClick={onClose}>
              <Trans>Cancel</Trans>
            </Button>
            <Button type="submit">
              <Trans>Apply</Trans>
            </Button>
          </div>
        </form>
      </DialogContent>
    </Dialog>
  );
}
