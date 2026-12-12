import { Trans, useLingui } from "@lingui/react/macro";
import { Button, Combobox, Input, OptionSelect } from "@rakazo/ui-web";
import { ArrowLeft, ArrowUpRight, Check, ChevronDown } from "lucide-react";
import type { ReactNode } from "react";
import { useState } from "react";
import { normalizeAssignmentName } from "../assignment-label";
import { excelColumnName } from "../ward-xlsx";
import type {
  ReviewAttribute,
  ReviewCell,
  ReviewDoctor,
  ReviewIssue,
  ReviewNameDecision,
  ReviewNameEntry,
  ReviewValueEntry,
} from "./review-types";
import { isPlannedLeave, reviewCellKey } from "./review-types";
import { comparableReviewValue } from "./review-values";

type NameIssue = Extract<ReviewIssue, { kind: "name" }>;
type ValueIssue = Extract<
  ReviewIssue,
  { kind: "value-conflict" | "value-blank" | "value-invalid" }
>;
type AttributeIssue = Extract<ReviewIssue, { kind: "attribute-missing" | "attribute-owner" }>;

export function issueCells(issue: ReviewIssue): ReviewCell[] {
  return "entries" in issue
    ? issue.entries.map(({ cell }) => cell)
    : issue.cell
      ? [issue.cell]
      : [];
}

export function issueSignature(issue: ReviewIssue) {
  return JSON.stringify(issue);
}

function useIssueTitle(issue: ReviewIssue, attributes: readonly ReviewAttribute[]) {
  const { t } = useLingui();
  const attribute =
    "attributeId" in issue
      ? (attributes.find(({ id }) => id === issue.attributeId)?.label ?? t`Attribute`)
      : "";
  if (issue.kind === "attribute-missing") return t`${attribute} column not found`;
  if (issue.kind === "attribute-owner") return t`${attribute} owner is unclear`;
  if (issue.kind === "value-conflict" && issue.approvedValue !== undefined)
    return t`Excel differs from approved leave`;
  if (issue.kind === "value-conflict") return t`${attribute} values differ`;
  if (issue.kind === "value-blank") return t`${attribute} is blank in some cells`;
  if (issue.kind === "value-invalid") return t`Check the ${attribute} value`;
  if (issue.kind !== "name") return attribute;
  switch (issue.reason) {
    case "multiple":
      return t`Two doctors in one cell`;
    case "ambiguous":
      return t`Several possible matches`;
    case "spelling":
      return t`Different spellings`;
    case "unmatched":
      return t`Doctor name not matched`;
  }
}

type IssueProps = {
  doctors: readonly ReviewDoctor[];
  primaryKeyLabel: string;
  attributes: readonly ReviewAttribute[];
  sheetName: (sheetIndex: number) => string;
  onLocate: (cell: ReviewCell, issueId?: string) => void;
};

function LocationButton({
  cell,
  children,
  sheetName,
  onLocate,
}: Pick<IssueProps, "sheetName" | "onLocate"> & { cell: ReviewCell; children?: ReactNode }) {
  return (
    <button
      type="button"
      onClick={() => onLocate(cell)}
      className="group grid w-full min-w-0 gap-1 rounded px-2 py-1.5 text-start hover:bg-muted focus-visible:ring-2 focus-visible:ring-ring"
    >
      {children && <span className="break-words text-body-sm">{children}</span>}
      <span className="flex items-center gap-1 text-caption font-medium text-muted-foreground group-hover:underline">
        <span className="truncate">
          {sheetName(cell.sheetIndex)}!{excelColumnName(cell.column)}
          {cell.row + 1}
        </span>
        <ArrowUpRight aria-hidden="true" size={13} className="shrink-0" />
      </span>
    </button>
  );
}

function IssueListItem({
  issue,
  attributes,
  doctors,
  sheetName,
  onLocate,
  onSelect,
}: IssueProps & {
  issue: ReviewIssue;
  onSelect: () => void;
}) {
  const title = useIssueTitle(issue, attributes);
  const cells = issueCells(issue);
  const subtitle =
    issue.kind === "name"
      ? [...new Set(issue.entries.map(({ raw }) => raw.trim()))].join(" / ")
      : "corpId" in issue
        ? doctors.find(({ corpId }) => corpId === issue.corpId)?.name
        : undefined;
  return (
    <button
      type="button"
      className="grid w-full gap-1 border-b border-border px-4 py-3 text-start hover:bg-muted focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-ring"
      onClick={() => {
        onSelect();
        if (cells[0]) onLocate(cells[0], issue.id);
      }}
    >
      <span className="flex items-center gap-2 text-body-sm font-semibold">
        <span className="size-2 shrink-0 rounded-full bg-destructive" />
        {title}
      </span>
      {subtitle && <span className="line-clamp-2 break-words text-body-sm">{subtitle}</span>}
      {cells[0] && (
        <span className="truncate text-caption text-muted-foreground">
          {sheetName(cells[0].sheetIndex)}!{excelColumnName(cells[0].column)}
          {cells[0].row + 1}
          {cells.length > 1 ? ` +${cells.length - 1}` : ""}
        </span>
      )}
    </button>
  );
}

export function ReviewIssues({
  issues,
  active,
  onSelect,
  onName,
  onValue,
  onAcknowledge,
  ...props
}: IssueProps & {
  issues: readonly ReviewIssue[];
  active?: ReviewIssue;
  onSelect: (id?: string) => void;
  onName: (entries: readonly ReviewNameEntry[], decision: ReviewNameDecision) => void;
  onValue: (
    issue: ValueIssue,
    entries: readonly ReviewValueEntry[],
    text: string,
  ) => string | undefined;
  onAcknowledge: (issue: AttributeIssue | ValueIssue) => void;
}) {
  const { t } = useLingui();
  return (
    <aside
      className="flex min-h-0 flex-col border-border md:border-s"
      aria-label={t`Review issues`}
    >
      <header className="flex shrink-0 items-center gap-2 border-b border-border px-3 py-2">
        {active && (
          <Button
            variant="ghost"
            size="icon-sm"
            aria-label={t`Back to review list`}
            onClick={() => onSelect()}
          >
            <ArrowLeft aria-hidden="true" />
          </Button>
        )}
        <h2 className="text-heading3 font-semibold">
          <Trans>To review</Trans>
        </h2>
        <span className="ms-auto tabular-nums text-body-sm text-muted-foreground">
          {issues.length}
        </span>
      </header>
      <div className="min-h-0 flex-1 overflow-y-auto">
        {active ? (
          <IssueDetail
            key={active.id}
            issue={active}
            {...props}
            onName={onName}
            onValue={onValue}
            onAcknowledge={onAcknowledge}
          />
        ) : issues.length ? (
          issues.map((issue) => (
            <IssueListItem
              key={issue.id}
              issue={issue}
              {...props}
              onSelect={() => onSelect(issue.id)}
            />
          ))
        ) : (
          <p className="px-4 py-3 text-body-sm text-muted-foreground">
            <Trans>No items to review.</Trans>
          </p>
        )}
      </div>
    </aside>
  );
}

function IssueDetail({
  issue,
  onName,
  onValue,
  onAcknowledge,
  ...props
}: IssueProps & {
  issue: ReviewIssue;
  onName: (entries: readonly ReviewNameEntry[], decision: ReviewNameDecision) => void;
  onValue: (
    issue: ValueIssue,
    entries: readonly ReviewValueEntry[],
    value: string,
  ) => string | undefined;
  onAcknowledge: (issue: AttributeIssue | ValueIssue) => void;
}) {
  const title = useIssueTitle(issue, props.attributes);
  return (
    <div className="grid gap-3 p-4">
      <h3 className="text-heading3 font-semibold">{title}</h3>
      {issue.kind === "name" ? (
        <NameReview issue={issue} {...props} onApply={onName} />
      ) : "corpId" in issue ? (
        <ValueReview issue={issue} {...props} onApply={onValue} onAcknowledge={onAcknowledge} />
      ) : (
        <>
          {issue.cell && <LocationButton cell={issue.cell} {...props} />}
          <p className="text-body-sm text-muted-foreground">
            <Trans>
              Right-click the column header in the worksheet to assign the attribute and its doctor
              column.
            </Trans>
          </p>
          <Button
            variant="outline"
            className="justify-self-start"
            onClick={() => onAcknowledge(issue)}
          >
            {issue.kind === "attribute-missing" ? (
              <Trans>Not in this workbook</Trans>
            ) : (
              <Trans>Leave as worksheet text</Trans>
            )}
          </Button>
        </>
      )}
    </div>
  );
}

function NameReview({
  issue,
  doctors,
  primaryKeyLabel,
  sheetName,
  onLocate,
  onApply,
}: IssueProps & {
  issue: NameIssue;
  onApply: (entries: readonly ReviewNameEntry[], decision: ReviewNameDecision) => void;
}) {
  const { t } = useLingui();
  const [picked, setPicked] = useState(
    () =>
      new Set(
        (issue.reason === "ambiguous" ? issue.entries.slice(0, 1) : issue.entries).map(({ cell }) =>
          reviewCellKey(cell),
        ),
      ),
  );
  const [doctorId, setDoctorId] = useState<string>();
  const [doctorPickerOpen, setDoctorPickerOpen] = useState(false);
  const doctor = doctors.find(({ corpId }) => corpId === doctorId) ?? null;
  const suggestion = doctors.find(({ corpId }) => corpId === issue.suggestedCorpId);
  const suggestionSelected = suggestion?.corpId === doctor?.corpId;
  const candidates = new Set(issue.entries.flatMap(({ candidates }) => candidates));
  const ordered = [...doctors].sort(
    (a, b) =>
      Number(candidates.has(b.corpId)) - Number(candidates.has(a.corpId)) ||
      a.name.localeCompare(b.name),
  );
  const selected = issue.entries.filter(({ cell }) => picked.has(reviewCellKey(cell)));
  return (
    <>
      {suggestion && (
        <section
          aria-label={t`Suggested doctor`}
          className="grid gap-1 rounded-md border border-border bg-muted/40 px-2.5 py-2"
        >
          <h4 className="text-caption font-medium text-muted-foreground">
            <Trans>Suggested doctor</Trans>
          </h4>
          <div className="flex items-center justify-between gap-2">
            <div className="grid min-w-0 gap-0.5 text-body-sm">
              <span className="break-words font-semibold">{suggestion.name}</span>
              <span className="break-all text-caption text-muted-foreground">
                {primaryKeyLabel} {suggestion.corpId}
              </span>
            </div>
            <Button
              variant="outline"
              size="sm"
              disabled={suggestionSelected}
              onClick={() => setDoctorId(suggestion.corpId)}
            >
              {suggestionSelected ? <Trans>Selected</Trans> : <Trans>Select</Trans>}
            </Button>
          </div>
        </section>
      )}
      <ul className="max-h-48 divide-y divide-border overflow-auto rounded-md border border-border">
        {issue.entries.map((entry) => {
          const key = reviewCellKey(entry.cell);
          return (
            <li key={key} className="flex items-stretch">
              <input
                type="checkbox"
                className="mx-2 mt-2 self-start"
                aria-label={t`Select ${entry.raw} at ${excelColumnName(entry.cell.column)}${entry.cell.row + 1}`}
                checked={picked.has(key)}
                onChange={(event) => {
                  const next = new Set(picked);
                  if (event.target.checked) next.add(key);
                  else next.delete(key);
                  setPicked(next);
                }}
              />
              <LocationButton cell={entry.cell} sheetName={sheetName} onLocate={onLocate}>
                {entry.raw}
              </LocationButton>
            </li>
          );
        })}
      </ul>
      {issue.references?.length ? (
        <section aria-label={t`Matching names in the workbook`} className="grid gap-1.5">
          <h4 className="text-body-sm font-medium">
            <Trans>Matching names in the workbook</Trans>
          </h4>
          <div className="grid grid-cols-2 gap-2">
            {issue.references.map(({ cell, raw }) => (
              <div key={reviewCellKey(cell)} className="min-w-0 rounded-md border border-border">
                <LocationButton cell={cell} sheetName={sheetName} onLocate={onLocate}>
                  {raw}
                </LocationButton>
              </div>
            ))}
          </div>
        </section>
      ) : null}
      {selected.some(({ inSheetEditable }) => inSheetEditable) && (
        <p className="text-caption text-muted-foreground">
          <Trans>Double-click the name in the worksheet to edit it directly.</Trans>
        </p>
      )}
      {selected.some(({ editable, inSheetEditable }) => !editable && !inSheetEditable) && (
        <p className="text-caption text-muted-foreground">
          <Trans>Some selected cells can only be corrected in Excel.</Trans>
        </p>
      )}
      <div className="grid gap-1.5">
        <label htmlFor="ward-review-doctor" className="text-body-sm font-medium">
          <Trans>Doctor to confirm</Trans>
        </label>
        <Combobox.Root<ReviewDoctor>
          items={ordered}
          value={doctor}
          onValueChange={(value) => setDoctorId(value?.corpId)}
          openOnInputClick
          onOpenChange={setDoctorPickerOpen}
          itemToStringLabel={(item) => item.name}
          itemToStringValue={(item) => item.corpId}
          isItemEqualToValue={(left, right) => left.corpId === right.corpId}
          filter={(item, query) => {
            const searchable = normalizeAssignmentName(
              [item.name, item.corpId, ...(item.aliases ?? [])].join(" "),
            );
            return normalizeAssignmentName(query)
              .split(" ")
              .every((term) => searchable.includes(term));
          }}
        >
          <div className="relative">
            <Combobox.Input
              id="ward-review-doctor"
              render={<Input className="pe-9" />}
              placeholder={
                doctorPickerOpen ? t`Enter a name or ${primaryKeyLabel}` : t`Choose a doctor`
              }
            />
            <Combobox.Trigger
              className="absolute inset-y-0 end-0 grid w-9 place-items-center rounded-e-md text-muted-foreground hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring"
              aria-label={t`Show doctor choices`}
            >
              <ChevronDown size={16} aria-hidden="true" />
            </Combobox.Trigger>
          </div>
          <Combobox.Portal>
            <Combobox.Positioner side="bottom" sideOffset={4} className="z-50 outline-none">
              <Combobox.Popup className="w-(--anchor-width) min-w-48 overflow-hidden rounded-md border border-border bg-popover text-popover-foreground shadow-md">
                <Combobox.Empty className="px-3 py-2 text-body-sm text-muted-foreground empty:hidden">
                  <Trans>No matching doctors</Trans>
                </Combobox.Empty>
                <Combobox.List className="max-h-[min(16rem,var(--available-height))] overflow-auto p-1 empty:hidden">
                  {(item: ReviewDoctor) => (
                    <Combobox.Item
                      key={item.corpId}
                      value={item}
                      className="flex cursor-default items-center gap-2 rounded px-2 py-1.5 text-body-sm outline-none data-highlighted:bg-muted"
                    >
                      <span className="min-w-0 flex-1">
                        <span className="block truncate">{item.name}</span>
                        <span className="block truncate text-caption text-muted-foreground">
                          {item.corpId}
                        </span>
                      </span>
                      <Combobox.ItemIndicator>
                        <Check size={14} aria-hidden="true" />
                      </Combobox.ItemIndicator>
                    </Combobox.Item>
                  )}
                </Combobox.List>
              </Combobox.Popup>
            </Combobox.Positioner>
          </Combobox.Portal>
        </Combobox.Root>
      </div>
      <div className="flex flex-wrap gap-2">
        <Button
          disabled={!doctor || !selected.length || selected.some(({ editable }) => !editable)}
          onClick={() => doctor && onApply(selected, { corpId: doctor.corpId, replace: true })}
        >
          <Trans>Correct selected names</Trans>
        </Button>
        {issue.reason !== "multiple" && (
          <Button
            variant="outline"
            disabled={!doctor || !selected.length}
            onClick={() => doctor && onApply(selected, { corpId: doctor.corpId, replace: false })}
          >
            <Trans>Link doctor, keep Excel name</Trans>
          </Button>
        )}
        <Button
          variant="ghost"
          disabled={!selected.length}
          onClick={() => onApply(selected, { corpId: null })}
        >
          <Trans>Keep as ordinary text</Trans>
        </Button>
      </div>
      {doctor && issue.reason !== "multiple" && (
        <p className="text-caption text-muted-foreground">
          <Trans>
            Linking lets Rakazo compare this doctor’s data across sheets while keeping the name as
            written in Excel.
          </Trans>
        </p>
      )}
    </>
  );
}

function ValueReview({
  issue,
  doctors,
  attributes,
  sheetName,
  onLocate,
  onApply,
  onAcknowledge,
}: IssueProps & {
  issue: ValueIssue;
  onApply: (
    issue: ValueIssue,
    entries: readonly ReviewValueEntry[],
    value: string,
  ) => string | undefined;
  onAcknowledge: (issue: ValueIssue) => void;
}) {
  const { t } = useLingui();
  const [value, setValue] = useState("");
  const [error, setError] = useState("");
  const [picked, setPicked] = useState(
    () =>
      new Set(
        issue.entries
          .filter(
            ({ editable, value }) => editable && (issue.kind !== "value-blank" || !value.trim()),
          )
          .map(({ cell }) => reviewCellKey(cell)),
      ),
  );
  const attribute = attributes.find(({ id }) => id === issue.attributeId);
  const plannedLeave = isPlannedLeave(attribute);
  const approved = issue.approvedValue;
  const choices =
    attribute?.type === "single-select"
      ? (attribute.choices ?? []).map((choice) => ({ value: choice, label: choice }))
      : attribute?.type === "boolean"
        ? [
            { value: "TRUE", label: t`True` },
            { value: "FALSE", label: t`False` },
          ]
        : undefined;
  return (
    <>
      <p className="text-body-sm font-medium">
        {doctors.find(({ corpId }) => corpId === issue.corpId)?.name}{" "}
        <span className="text-muted-foreground">{issue.corpId}</span>
      </p>
      {approved !== undefined && (
        <p className="text-body-sm">
          {approved ? (
            <Trans>Approved leave: {approved}</Trans>
          ) : (
            <Trans>No approved leave this month.</Trans>
          )}
        </p>
      )}
      <fieldset className="grid max-h-72 grid-cols-2 gap-2 overflow-auto">
        <legend className="sr-only">
          <Trans>Worksheet values</Trans>
        </legend>
        {issue.entries.map((entry) => {
          const key = reviewCellKey(entry.cell);
          const selectable =
            choices && attribute
              ? comparableReviewValue(attribute, entry.value, "")
              : entry.value.trim();
          return (
            <div
              key={key}
              className="grid content-start gap-1.5 rounded-md border border-border pb-2"
            >
              <LocationButton cell={entry.cell} sheetName={sheetName} onLocate={onLocate}>
                {entry.value.trim() ? (
                  entry.value
                ) : (
                  <span className="text-muted-foreground">
                    <Trans>Blank</Trans>
                  </span>
                )}
              </LocationButton>
              {approved === undefined && selectable && (
                <button
                  type="button"
                  className="mx-2 justify-self-start rounded text-caption font-medium underline"
                  onClick={() => setValue(selectable)}
                >
                  <Trans>Use this value</Trans>
                </button>
              )}
              <label className="mx-2 flex items-center gap-1.5 text-caption">
                <input
                  type="checkbox"
                  disabled={!entry.editable}
                  checked={picked.has(key)}
                  onChange={(event) => {
                    const selection = new Set(picked);
                    if (event.target.checked) selection.add(key);
                    else selection.delete(key);
                    setPicked(selection);
                  }}
                />
                <Trans>Update this cell</Trans>
              </label>
            </div>
          );
        })}
      </fieldset>
      <form
        className="grid gap-2"
        onSubmit={(event) => {
          event.preventDefault();
          const problem = onApply(
            issue,
            issue.entries.filter(
              ({ cell, editable }) => editable && picked.has(reviewCellKey(cell)),
            ),
            approved ?? value,
          );
          setError(problem ?? "");
        }}
      >
        {approved === undefined && (
          <label htmlFor="ward-review-value" className="grid gap-1 text-body-sm font-medium">
            <Trans>Correct value</Trans>
            {choices ? (
              <OptionSelect
                id="ward-review-value"
                options={choices}
                value={value || null}
                onValueChange={setValue}
              />
            ) : (
              <Input
                id="ward-review-value"
                value={value}
                placeholder={
                  plannedLeave
                    ? "2–7, 12AM, 18PM"
                    : attribute?.type === "date"
                      ? "YYYY-MM-DD"
                      : attribute?.type === "time"
                        ? "HH:MM"
                        : undefined
                }
                onChange={(event) => setValue(event.target.value)}
              />
            )}
          </label>
        )}
        {approved !== undefined && issue.entries.some(({ editable }) => !editable) && (
          <p className="text-body-sm text-muted-foreground">
            <Trans>Correct read-only cells in the original workbook and upload it again.</Trans>
          </p>
        )}
        {error && (
          <p role="alert" className="text-caption text-destructive">
            {error}
          </p>
        )}
        <div className="flex flex-wrap gap-2">
          <Button
            type="submit"
            disabled={!picked.size || (approved === undefined && !value.trim())}
          >
            {approved !== undefined ? (
              approved ? (
                <Trans>Use approved leave in selected cells</Trans>
              ) : (
                <Trans>Clear selected cells</Trans>
              )
            ) : issue.kind === "value-blank" ? (
              <Trans>Fill selected cells</Trans>
            ) : (
              <Trans>Update selected cells</Trans>
            )}
          </Button>
          {approved === undefined && (
            <Button type="button" variant="outline" onClick={() => onAcknowledge(issue)}>
              {issue.kind === "value-blank" ? (
                <Trans>Keep blank</Trans>
              ) : (
                <Trans>Keep as written</Trans>
              )}
            </Button>
          )}
          {approved === undefined && issue.kind !== "value-blank" && (
            <Button
              type="button"
              variant="ghost"
              disabled={!picked.size}
              onClick={() => {
                const problem = onApply(
                  issue,
                  issue.entries.filter(
                    ({ cell, editable }) => editable && picked.has(reviewCellKey(cell)),
                  ),
                  "",
                );
                setError(problem ?? "");
              }}
            >
              <Trans>Clear selected values</Trans>
            </Button>
          )}
        </div>
      </form>
    </>
  );
}
