import type { LeaveSettings } from "@rakazo/contracts";
import { leaveCategories, leaveCategoryCodes, leaveSettingsSchema } from "@rakazo/contracts";
import {
  Button,
  Field,
  FieldGroup,
  FieldLabel,
  Input,
  SectionHeading,
  Textarea,
} from "@rakazo/ui-web";
import { useId, useState } from "react";
import { useManagedOperation } from "../../../lib/query/use-managed-operation";
import { hospitalApi } from "../api";
import { Failure } from "./Requests";

function dates(value: string) {
  return [...new Set(value.split(/[\s,;]+/).filter(Boolean))].sort();
}
export function Policy({ settings, onSaved }: { settings: LeaveSettings; onSaved: () => void }) {
  const id = useId();
  const [saved, setSaved] = useState(false);
  const [holidays, setHolidays] = useState(settings.holidays.join(", "));
  const [major, setMajor] = useState(settings.majorHolidays.join(", "));
  const save = useManagedOperation();
  const calendar = { holidays: dates(holidays), majorHolidays: dates(major) };
  const valid = leaveSettingsSchema.safeParse({ ...settings, ...calendar }).success;
  return (
    <form
      className="max-w-3xl space-y-6"
      onChange={() => setSaved(false)}
      onSubmit={(event) => {
        event.preventDefault();
        const form = new FormData(event.currentTarget);
        const input = {
          ...calendar,
          dailyJunior: Number(form.get("dailyJunior")),
          dailySenior: Number(form.get("dailySenior")),
          totalDays: Number(form.get("totalDays")),
          limits: Object.fromEntries(
            leaveCategoryCodes.map((type) => [type, Number(form.get(type))]),
          ),
        };
        save.run(async (scope) => {
          await hospitalApi("settings", { settings: input });
          if (scope.isCurrent()) {
            setSaved(true);
            onSaved();
          }
        });
      }}
    >
      <div className="space-y-2">
        <SectionHeading as="h2">Recommendation rules</SectionHeading>
        <p className="text-body-sm text-muted-foreground">
          These limits apply across all months. A half day counts as 0.5 day toward personal limits
          and one person toward daily limits.
        </p>
      </div>
      <FieldGroup>
        <div className="grid gap-3 sm:grid-cols-3">
          {(
            [
              ["dailyJunior", "Juniors per day"],
              ["dailySenior", "Seniors per day"],
              ["totalDays", "Total days per person"],
            ] as const
          ).map(([key, label]) => (
            <Field key={key}>
              <FieldLabel htmlFor={id + key}>{label}</FieldLabel>
              <Input
                type="number"
                name={key}
                min={0}
                max={key === "totalDays" ? 366 : 10000}
                step={key === "totalDays" ? 0.5 : 1}
                id={id + key}
                defaultValue={settings[key]}
                required
              />
            </Field>
          ))}
        </div>
        <div className="grid gap-3 sm:grid-cols-2">
          <Field>
            <FieldLabel htmlFor={`${id}holidays`}>Public holidays excluded from counts</FieldLabel>
            <Textarea
              id={`${id}holidays`}
              value={holidays}
              placeholder="YYYY-MM-DD, YYYY-MM-DD"
              onChange={(event) => setHolidays(event.target.value)}
            />
          </Field>
          <Field>
            <FieldLabel htmlFor={`${id}major`}>Major holidays for span checks</FieldLabel>
            <Textarea
              id={`${id}major`}
              value={major}
              placeholder="YYYY-MM-DD, YYYY-MM-DD"
              onChange={(event) => setMajor(event.target.value)}
            />
          </Field>
        </div>
        {!valid && (
          <p role="alert" className="text-body-sm text-destructive">
            Use valid dates in YYYY-MM-DD format, separated by commas or spaces.
          </p>
        )}
        <details>
          <summary className="cursor-pointer text-body font-medium">
            Day limits by leave type
          </summary>
          <div className="mt-4 grid gap-3 sm:grid-cols-2">
            {leaveCategoryCodes.map((code) => (
              <Field key={code}>
                <FieldLabel htmlFor={id + code}>
                  {code} / {leaveCategories[code].name}
                </FieldLabel>
                <Input
                  type="number"
                  name={code}
                  min={0}
                  max={366}
                  step={0.5}
                  id={id + code}
                  defaultValue={settings.limits[code]}
                  required
                />
              </Field>
            ))}
          </div>
        </details>
      </FieldGroup>
      <details className="space-y-2 text-body-sm text-muted-foreground">
        <summary className="cursor-pointer text-foreground">How requests are ranked</summary>
        <p>
          Approved dates stay reserved until the new version is approved. Remaining slots follow
          leave type from L1 to L12, then submission time. L1 is always kept for daily limits.
        </p>
        <p>
          Each specialty may have up to half of its junior or senior staff away, rounded down with a
          minimum of one. Personal caps count the full period against its starting month.
        </p>
        <p>
          Contiguous leave covering a weekend needs a full Friday or Monday, except L1. Spanning a
          major holiday needs review except for L1 and L2.
        </p>
      </details>
      <Failure error={save.error} />
      <div className="flex items-center gap-3">
        <Button type="submit" disabled={save.pending || !valid}>
          Save rules
        </Button>
        {saved && (
          <span role="status" className="text-body-sm text-success">
            Rules saved
          </span>
        )}
      </div>
    </form>
  );
}
