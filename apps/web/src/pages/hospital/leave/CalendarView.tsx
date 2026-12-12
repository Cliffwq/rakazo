import type { HospitalDoctor, LeaveRequest } from "@rakazo/contracts";
import { Button, OptionSelect, SectionHeading } from "@rakazo/ui-web";
import { Download } from "lucide-react";
import { useMemo, useState } from "react";
import { buildLeaveCalendar, leaveWeekday } from "./calendar";
import { downloadLeaveWorkbook } from "./workbook";

export function CalendarView({
  month,
  doctors,
  requests,
}: {
  month: string;
  doctors: HospitalDoctor[];
  requests: LeaveRequest[];
}) {
  const [filter, setFilter] = useState("all");
  const calendar = useMemo(
    () => buildLeaveCalendar(month, doctors, requests, filter === "annual"),
    [month, doctors, requests, filter],
  );
  const [selected, setSelected] = useState<string>();
  const interval = calendar.bands
    .flatMap((b) => b.lanes.flat())
    .find((item) => item.id === selected);
  const gridTemplateColumns = `9rem repeat(${calendar.dates.length}, minmax(4.5rem,1fr))`;
  return (
    <section className="space-y-4">
      <div className="flex flex-wrap items-center gap-3">
        <SectionHeading as="h2" className="mr-auto">
          Approved leave
        </SectionHeading>
        <OptionSelect
          aria-label="Show leave"
          className="w-auto"
          value={filter}
          options={[
            { value: "all", label: "All types" },
            { value: "annual", label: "Annual leave only" },
          ]}
          onValueChange={setFilter}
        />
        <Button variant="outline" onClick={() => downloadLeaveWorkbook(calendar)}>
          <Download />
          Export Excel
        </Button>
      </div>
      <section
        className="max-h-[62vh] overflow-auto rounded-xl border"
        aria-label="Approved leave calendar"
      >
        <div className="w-max min-w-full text-body-sm">
          <div style={{ gridTemplateColumns }} className="sticky top-0 z-20 grid border-b bg-muted">
            <div className="sticky left-0 z-10 flex items-center bg-muted px-3 font-medium">
              {month}
            </div>
            {calendar.dates.map((date) => (
              <div className="border-l px-1 py-2 text-center tabular-nums" key={date}>
                <div className="text-label text-muted-foreground">{leaveWeekday(date)}</div>
                {date.slice(-2)}
              </div>
            ))}
          </div>
          {calendar.bands.map((band, i) => (
            <div key={`${i}-${band.title}`} className="border-b last:border-b-0">
              {band.lanes.map((lane, index) => (
                <div
                  key={lane[0]?.id ?? band.title}
                  className="grid min-h-11"
                  style={{ gridTemplateColumns }}
                >
                  <div
                    className={
                      "sticky left-0 z-10 flex items-center bg-background px-3 font-medium " +
                      (band.misc ? "text-muted-foreground" : "")
                    }
                    style={{ gridRow: 1, gridColumn: 1 }}
                  >
                    {index === 0 ? band.title : ""}
                  </div>
                  {calendar.dates.map((date, j) => (
                    <div
                      key={date}
                      style={{ gridRow: 1, gridColumn: j + 2 }}
                      className={
                        "border-l " +
                        ([0, 6].includes(new Date(date).getUTCDay()) ? "bg-muted/70" : "")
                      }
                    />
                  ))}
                  {lane.map((item) => (
                    <button
                      type="button"
                      key={item.id}
                      className="relative mx-0.5 my-1 rounded-md border border-foreground/20 bg-secondary px-1 py-1 text-center text-label font-medium break-words hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring aria-pressed:bg-primary aria-pressed:text-primary-foreground"
                      title={item.description}
                      aria-label={item.description}
                      aria-pressed={selected === item.id}
                      style={{ gridRow: 1, gridColumn: `${item.start + 2} / ${item.end + 3}` }}
                      onClick={() => setSelected(selected === item.id ? undefined : item.id)}
                    >
                      {item.label}
                    </button>
                  ))}
                </div>
              ))}
            </div>
          ))}
        </div>
      </section>
      {interval && (
        <p role="status" className="text-body-sm">
          {interval.description}
        </p>
      )}
    </section>
  );
}
