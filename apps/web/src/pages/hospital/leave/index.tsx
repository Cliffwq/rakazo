import type { HospitalResult, LeaveRequest } from "@rakazo/contracts";
import { checkLeaveRequests, latestLeave } from "@rakazo/contracts";
import {
  Button,
  Field,
  FieldLabel,
  Input,
  OptionSelect,
  Tabs,
  TabsContent,
  TabsList,
  TabsTrigger,
} from "@rakazo/ui-web";
import { useQuery } from "@tanstack/react-query";
import { ArrowLeft, Copy, Plus } from "lucide-react";
import { useId, useMemo, useState } from "react";
import { Link } from "react-router-dom";
import { useQueryUserId } from "../../../lib/query/query";
import { selectedSpaceId } from "../../../lib/query/rpc";
import { useManagedOperation } from "../../../lib/query/use-managed-operation";
import { hospitalApi } from "../api";
import { CalendarView } from "./CalendarView";
import { Policy } from "./Policy";
import { currentMonth, Failure, RequestForm, RequestRow } from "./Requests";

export { LeaveDoctorPage } from "./Doctor";

function PortalLink({ spaceId }: { spaceId: string }) {
  const [copied, setCopied] = useState(false);
  const copy = useManagedOperation();
  const link = new URL(`/leave/${encodeURIComponent(spaceId)}`, window.location.origin).href;
  return (
    <div className="flex flex-wrap items-center gap-2">
      <Button
        variant="outline"
        onClick={() =>
          copy.run(async (scope) => {
            await navigator.clipboard.writeText(link);
            if (scope.isCurrent()) setCopied(true);
          })
        }
      >
        <Copy />
        {copied ? "Link copied" : "Copy doctor link"}
      </Button>
      {copy.error && (
        <a href={link} className="text-link underline" target="_blank" rel="noreferrer">
          Open doctor portal
        </a>
      )}
    </div>
  );
}

function ReviewList({
  month,
  data,
  onSaved,
}: {
  month: string;
  data: HospitalResult<"leave">;
  onSaved: () => void;
}) {
  const [editing, setEditing] = useState<"new" | LeaveRequest | null>(null);
  const [filter, setFilter] = useState("all");
  const [query, setQuery] = useState("");
  const [notice, setNotice] = useState("");
  const { doctors, requests, settings } = data;
  const lookup = useMemo(() => new Map(doctors.map((doctor) => [doctor.id, doctor])), [doctors]);
  const checks = useMemo(
    () => checkLeaveRequests(doctors, requests, settings),
    [doctors, requests, settings],
  );
  const rows = requests
    .filter((request) => {
      const doctor = lookup.get(request.doctorId);
      const entry = latestLeave(request);
      if (!entry || (filter !== "all" && entry.status !== filter)) return false;
      if (
        ![entry, latestLeave(request, true)].some(
          (version) =>
            version && version.start.slice(0, 7) <= month && version.end.slice(0, 7) >= month,
        )
      )
        return false;
      return [doctor?.name, doctor?.corpId, ...(doctor?.aliases ?? [])]
        .join(" ")
        .toLowerCase()
        .includes(query.toLowerCase().trim());
    })
    .sort((a, b) => {
      const first = latestLeave(a);
      const second = latestLeave(b);
      return (
        Number(second?.status === "pending") - Number(first?.status === "pending") ||
        (first?.start ?? "").localeCompare(second?.start ?? "")
      );
    });
  if (editing)
    return (
      <RequestForm
        key={editing === "new" ? editing : editing.id}
        month={month}
        doctors={doctors}
        holidays={settings.holidays}
        request={editing === "new" ? undefined : editing}
        onCancel={() => setEditing(null)}
        onSaved={() => {
          setEditing(null);
          setFilter("all");
          setQuery("");
          setNotice("Submitted for review.");
          onSaved();
        }}
      />
    );
  return (
    <section>
      <div className="flex flex-wrap items-center gap-2">
        <Input
          className="min-w-40 flex-1 sm:max-w-xs"
          type="search"
          placeholder="Doctor or Corp ID"
          aria-label="Find a doctor"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
        />
        <OptionSelect
          aria-label="Request status"
          className="w-auto"
          value={filter}
          options={[
            { value: "all", label: "All requests" },
            { value: "pending", label: "Pending" },
            { value: "approved", label: "Approved" },
            { value: "declined", label: "Declined" },
          ]}
          onValueChange={setFilter}
        />
        <Button
          className="sm:ml-auto"
          disabled={!doctors.some((d) => d.active && d.verified)}
          onClick={() => {
            setNotice("");
            setEditing("new");
          }}
        >
          <Plus />
          Enter leave
        </Button>
      </div>
      {notice && (
        <p role="status" className="mt-3 text-body-sm text-success">
          {notice}
        </p>
      )}
      {!rows.length && (
        <p className="py-8 text-body-sm text-muted-foreground">
          {doctors.some((d) => d.active && d.verified)
            ? "No matching requests this month."
            : "Verify an active doctor in the directory first."}
        </p>
      )}
      <div className="divide-y">
        {rows.map((request) => (
          <RequestRow
            key={request.id}
            request={request}
            doctor={lookup.get(request.doctorId)}
            canReview
            issues={checks.get(request.id)}
            holidays={settings.holidays}
            onSaved={() => {
              setNotice("Decision saved.");
              onSaved();
            }}
            onEdit={() => {
              setNotice("");
              setEditing(request);
            }}
          />
        ))}
      </div>
    </section>
  );
}

export function LeaveManagerPage() {
  const [month, setMonth] = useState(currentMonth);
  const [tab, setTab] = useState("requests");
  const id = useId();
  const userId = useQueryUserId();
  const spaceId = selectedSpaceId();
  const result = useQuery({
    queryKey: ["hospital-leave", userId, spaceId, month],
    queryFn: () => hospitalApi("leave", { month }),
    gcTime: 0,
    refetchOnWindowFocus: true,
    retry: false,
  });
  const data = result.data;
  const refresh = () => void result.refetch();
  return (
    <main className="h-full min-h-0 overflow-y-auto bg-background text-foreground">
      <div className="mx-auto w-full max-w-6xl space-y-6 px-4 py-6 sm:px-8 sm:py-9">
        <header className="flex flex-wrap items-center gap-3">
          <Link
            to="/app"
            aria-label="Back to workspace"
            className="rounded-lg p-2 text-muted-foreground hover:bg-accent"
          >
            <ArrowLeft className="size-4" />
          </Link>
          <h1 className="mr-auto text-heading2 font-medium">Leave management</h1>
          {data && !result.isError && <PortalLink spaceId={data.spaceId} />}
        </header>
        {data && !result.isError && data.duplicateCount > 0 && (
          <p className="mb-4 text-body-sm">
            {data.duplicateCount} possible duplicate registration(s).{" "}
            {data.canEdit ? (
              <Link className="underline" to="/app/doctor-directory">
                Review in doctor directory
              </Link>
            ) : (
              "Ask the doctor directory maintainer to review."
            )}
          </p>
        )}
        <Tabs value={tab} onValueChange={(next) => setTab(String(next))} className="min-w-0 gap-5">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <TabsList aria-label="Leave management">
              <TabsTrigger value="requests">Requests</TabsTrigger>
              <TabsTrigger value="calendar">Calendar</TabsTrigger>
              <TabsTrigger value="rules">Rules</TabsTrigger>
            </TabsList>
            {tab !== "rules" && (
              <Field orientation="horizontal" className="w-auto">
                <FieldLabel htmlFor={id}>Month</FieldLabel>
                <Input
                  id={id}
                  type="month"
                  value={month}
                  min="2000-01"
                  max="2099-12"
                  onChange={(event) => {
                    if (event.target.value && event.target.validity.valid)
                      setMonth(event.target.value);
                  }}
                />
              </Field>
            )}
          </div>
          {result.isPending && <p role="status">Loading leave…</p>}
          {result.isError && (
            <div className="space-y-3">
              <Failure error={result.error} />
              <Button variant="outline" onClick={refresh}>
                Retry
              </Button>
            </div>
          )}
          {data && !result.isError && (
            <>
              <TabsContent value="requests">
                <ReviewList
                  key={month + data.spaceId}
                  month={month}
                  data={data}
                  onSaved={refresh}
                />
              </TabsContent>
              <TabsContent value="calendar" className="min-w-0">
                <CalendarView month={month} doctors={data.doctors} requests={data.requests} />
              </TabsContent>
              <TabsContent value="rules">
                <Policy key={data.spaceId} settings={data.settings} onSaved={refresh} />
              </TabsContent>
            </>
          )}
        </Tabs>
      </div>
    </main>
  );
}
