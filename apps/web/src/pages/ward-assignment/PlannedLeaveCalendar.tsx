import { Trans, useLingui } from "@lingui/react/macro";
import { Button, PopoverContent, PopoverTitle } from "@rakazo/ui-web";
import { useRef, useState } from "react";
import type { LeaveDays, LeavePeriod } from "./planned-leave";
import { daysInMonth, formatPlannedLeave } from "./planned-leave";

export function PlannedLeaveCalendar({
  month,
  initialDays,
  previousText,
  onApply,
  onCancel,
}: {
  month: string;
  initialDays: LeaveDays;
  previousText?: string;
  onApply: (days: LeaveDays) => void;
  onCancel: () => void;
}) {
  const { i18n, t } = useLingui();
  const [days, setDays] = useState(initialDays);
  const firstSelected = Number(Object.keys(initialDays)[0]) || null;
  const [activeDay, setActiveDay] = useState<number | null>(firstSelected);
  const [focusDay, setFocusDay] = useState(firstSelected ?? 1);
  const grid = useRef<HTMLDivElement>(null);
  const count = daysInMonth(month);
  const first = new Date(`${month}-01T00:00:00Z`);
  const monthLabel = new Intl.DateTimeFormat(i18n.locale, {
    month: "long",
    year: "numeric",
    timeZone: "UTC",
  }).format(first);
  const weekday = new Intl.DateTimeFormat(i18n.locale, { weekday: "short", timeZone: "UTC" });
  const selectedPeriod = activeDay ? days[activeDay] : undefined;
  const periodOptions: { value: LeavePeriod; label: string }[] = [
    { value: "full", label: t`Full day` },
    { value: "AM", label: t`AM` },
    { value: "PM", label: t`PM` },
  ];

  function toggleDay(day: number) {
    const next = { ...days };
    if (next[day]) {
      delete next[day];
      if (activeDay === day) setActiveDay(null);
    } else {
      next[day] = "full";
      setActiveDay(day);
    }
    setDays(next);
    setFocusDay(day);
  }

  function changePeriod(period: LeavePeriod) {
    if (activeDay) setDays({ ...days, [activeDay]: period });
  }

  return (
    <PopoverContent
      align="start"
      className="w-72 max-w-[calc(100vw-1rem)]"
      initialFocus={() =>
        grid.current?.querySelector<HTMLButtonElement>(`[data-day="${focusDay}"]`) ?? false
      }
    >
      <PopoverTitle>
        <Trans>Planned Leave</Trans> · {monthLabel}
      </PopoverTitle>
      {previousText && (
        <p className="text-caption text-destructive">
          <Trans>Review previous dates before applying: {previousText}</Trans>
        </p>
      )}
      <div className="grid grid-cols-7 gap-1" ref={grid}>
        {Array.from({ length: 7 }, (_, index) => (
          <span key={index} className="text-center text-caption text-muted-foreground">
            {weekday.format(new Date(Date.UTC(2026, 0, 4 + index)))}
          </span>
        ))}
        {Array.from({ length: first.getUTCDay() }, (_, index) => (
          <span aria-hidden="true" key={`empty-${index}`} />
        ))}
        {Array.from({ length: count }, (_, index) => {
          const day = index + 1;
          const period = days[day];
          return (
            <Button
              key={day}
              type="button"
              size="icon-sm"
              variant={period ? "default" : "ghost"}
              className="relative w-full aria-pressed:font-bold data-[current=true]:outline-2 data-[current=true]:outline-offset-1 data-[current=true]:outline-primary"
              data-day={day}
              data-current={activeDay === day || undefined}
              aria-label={
                period
                  ? t`Day ${day}, ${periodOptions.find((item) => item.value === period)?.label}`
                  : t`Day ${day}`
              }
              aria-pressed={!!period}
              tabIndex={focusDay === day ? 0 : -1}
              onFocus={() => setFocusDay(day)}
              onClick={() => toggleDay(day)}
              onKeyDown={(event) => {
                const steps: Record<string, number> = {
                  ArrowLeft: -1,
                  ArrowRight: 1,
                  ArrowUp: -7,
                  ArrowDown: 7,
                };
                const step = steps[event.key];
                if (!step) return;
                event.preventDefault();
                const next = Math.min(count, Math.max(1, day + step));
                grid.current?.querySelector<HTMLButtonElement>(`[data-day="${next}"]`)?.focus();
              }}
            >
              {day}
              {period && period !== "full" && (
                <span
                  aria-hidden="true"
                  className="absolute end-0 bottom-0 font-medium text-[8px] leading-none"
                >
                  {period}
                </span>
              )}
            </Button>
          );
        })}
      </div>
      {activeDay && selectedPeriod && (
        <fieldset className="flex items-center gap-1">
          <legend className="sr-only">
            <Trans>Day {activeDay} duration</Trans>
          </legend>
          <span className="me-auto text-caption text-muted-foreground">
            <Trans>Day {activeDay}</Trans>
          </span>
          {periodOptions.map(({ value, label }) => (
            <Button
              key={value}
              type="button"
              size="sm"
              variant={selectedPeriod === value ? "default" : "ghost"}
              aria-pressed={selectedPeriod === value}
              onClick={() => changePeriod(value)}
            >
              {label}
            </Button>
          ))}
        </fieldset>
      )}
      <div className="flex items-center justify-between gap-2 border-t border-border pt-2">
        <output className="grow text-caption text-muted-foreground">
          {formatPlannedLeave(days)}
        </output>
        <Button type="button" size="sm" variant="ghost" onClick={onCancel}>
          <Trans>Cancel</Trans>
        </Button>
        <Button type="button" size="sm" onClick={() => onApply(days)}>
          <Trans>Apply</Trans>
        </Button>
      </div>
    </PopoverContent>
  );
}
