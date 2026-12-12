import type { LeaveRequest } from "@rakazo/contracts";
import {
  Button,
  Field,
  FieldGroup,
  FieldLabel,
  Input,
  OptionSelect,
  SectionHeading,
} from "@rakazo/ui-web";
import { useQuery } from "@tanstack/react-query";
import { useId, useState } from "react";
import { useManagedOperation } from "../../../lib/query/use-managed-operation";
import { useEventListener } from "../../../lib/use-event-listener";
import { hospitalApi } from "../api";
import { currentMonth, Failure, RequestForm, RequestRow } from "./Requests";

function DoctorSignIn({ spaceId, onSignedIn }: { spaceId: string; onSignedIn: () => void }) {
  const id = useId();
  const [step, setStep] = useState<"email" | "code" | "register">("email");
  const [email, setEmail] = useState("");
  const [corpId, setCorpId] = useState("");
  const [alias, setAlias] = useState("");
  const [employee, setEmployee] = useState<"yes" | "no" | null>(null);
  const [code, setCode] = useState("");
  const operation = useManagedOperation();
  return (
    <form
      className="mx-auto mt-12 max-w-sm space-y-6"
      onSubmit={(event) => {
        event.preventDefault();
        operation.run(async (scope) => {
          if (step === "email") {
            await hospitalApi("sendCode", {
              spaceId,
              email: email.trim(),
              corpId: corpId.trim() || undefined,
            });
            if (scope.isCurrent()) setStep("code");
          } else if (step === "code") {
            const result = await hospitalApi("verifyCode", { spaceId, email: email.trim(), code });
            if (!scope.isCurrent()) return;
            setCode("");
            if (result.needsRegistration) setStep("register");
            else onSignedIn();
          } else {
            await hospitalApi("register", {
              spaceId,
              corpId: corpId.trim(),
              alias: alias.trim(),
              employee: employee === "yes",
            });
            if (scope.isCurrent()) onSignedIn();
          }
        });
      }}
    >
      <SectionHeading as="h2" variant="heading">
        {step === "email"
          ? "Sign in with HA email"
          : step === "code"
            ? "Check your email"
            : "Complete your profile"}
      </SectionHeading>
      <FieldGroup>
        {step === "email" && (
          <>
            <Field>
              <FieldLabel htmlFor={`${id}email`}>HA email</FieldLabel>
              <Input
                required
                id={`${id}email`}
                type="email"
                autoComplete="email"
                maxLength={254}
                value={email}
                onChange={(event) => setEmail(event.target.value)}
              />
            </Field>
            <Field>
              <FieldLabel htmlFor={`${id}corpId`}>Corp ID (first sign-in)</FieldLabel>
              <Input
                id={`${id}corpId`}
                maxLength={48}
                pattern="[A-Za-z0-9_.\-]+"
                value={corpId}
                onChange={(event) => setCorpId(event.target.value)}
              />
            </Field>
          </>
        )}
        {step === "code" && (
          <Field>
            <FieldLabel htmlFor={`${id}code`}>Six-digit code sent to {email}</FieldLabel>
            <Input
              id={`${id}code`}
              value={code}
              autoComplete="one-time-code"
              inputMode="numeric"
              required
              maxLength={6}
              pattern="[0-9]{6}"
              onChange={(event) => setCode(event.target.value.trim())}
            />
          </Field>
        )}
        {step === "register" && (
          <>
            <Field>
              <FieldLabel htmlFor={`${id}confirmed`}>Corp ID</FieldLabel>
              <Input
                id={`${id}confirmed`}
                maxLength={48}
                required
                value={corpId}
                onChange={(event) => setCorpId(event.target.value)}
              />
            </Field>
            <Field>
              <FieldLabel htmlFor={`${id}alias`}>Name used on the roster</FieldLabel>
              <Input
                id={`${id}alias`}
                maxLength={120}
                required
                value={alias}
                onChange={(event) => setAlias(event.target.value)}
              />
            </Field>
            <Field>
              <FieldLabel htmlFor={`${id}employee`}>Employed by this hospital?</FieldLabel>
              <OptionSelect
                id={`${id}employee`}
                value={employee}
                options={[
                  { value: "yes", label: "Yes" },
                  { value: "no", label: "No" },
                ]}
                required
                onValueChange={setEmployee}
              />
            </Field>
          </>
        )}
      </FieldGroup>
      <Failure error={operation.error} />
      <div className="flex flex-wrap gap-2">
        <Button
          type="submit"
          disabled={
            operation.pending ||
            (step === "register" && (!employee || !alias.trim() || !corpId.trim()))
          }
        >
          {step === "email" ? "Send code" : step === "code" ? "Verify code" : "Save profile"}
        </Button>
        {step !== "email" && (
          <Button
            type="button"
            variant="ghost"
            disabled={operation.pending}
            onClick={() => {
              operation.reset();
              setCode("");
              setStep("email");
            }}
          >
            Use another email
          </Button>
        )}
      </div>
    </form>
  );
}

function MyLeave({ spaceId, onSignedOut }: { spaceId: string; onSignedOut: () => void }) {
  const [editing, setEditing] = useState<"new" | LeaveRequest | null>(null);
  const [notice, setNotice] = useState("");
  const session = useId();
  const mine = useQuery({
    queryKey: ["doctor-leave", spaceId, session],
    queryFn: () => hospitalApi("mine", { spaceId }),
    refetchOnWindowFocus: true,
    retry: false,
    gcTime: 0,
  });
  const logout = useManagedOperation();
  const data = mine.data;
  return (
    <section className="space-y-6">
      <div className="flex flex-wrap items-center gap-2">
        <div className="mr-auto">
          {data && (
            <>
              <p className="font-medium">
                {data.doctor.name} / {data.doctor.corpId}
              </p>
              {!data.doctor.verified && (
                <p className="text-body-sm text-muted-foreground">
                  Your profile needs verification before a manager can approve leave.
                </p>
              )}
            </>
          )}
        </div>
        <Button
          variant="ghost"
          size="sm"
          disabled={logout.pending}
          onClick={() =>
            logout.run(async (scope) => {
              await hospitalApi("logout", { spaceId });
              if (scope.isCurrent()) onSignedOut();
            })
          }
        >
          Sign out
        </Button>
      </div>
      <Failure error={logout.error ?? mine.error} />
      {mine.isPending && <p role="status">Loading your requests…</p>}
      {mine.isError && (
        <Button variant="outline" onClick={onSignedOut}>
          Sign in again
        </Button>
      )}
      {data && !mine.isError && (
        <>
          {editing ? (
            <RequestForm
              key={editing === "new" ? editing : editing.id}
              month={currentMonth()}
              doctors={[data.doctor]}
              spaceId={spaceId}
              request={editing === "new" ? undefined : editing}
              onCancel={() => setEditing(null)}
              onSaved={() => {
                setEditing(null);
                setNotice("Submitted for review.");
                void mine.refetch();
              }}
            />
          ) : (
            <Button
              onClick={() => {
                setNotice("");
                setEditing("new");
              }}
            >
              Apply for leave
            </Button>
          )}
          {notice && (
            <p role="status" className="text-body-sm text-success">
              {notice}
            </p>
          )}
          <div>
            <SectionHeading as="h2">My requests</SectionHeading>
            {!data.requests.length && (
              <p className="mt-3 text-body-sm text-muted-foreground">No requests yet.</p>
            )}
            <div className="divide-y">
              {data.requests.map((request) => (
                <RequestRow
                  key={request.id}
                  request={request}
                  onSaved={() => void mine.refetch()}
                  onEdit={
                    editing
                      ? undefined
                      : () => {
                          setNotice("");
                          setEditing(request);
                        }
                  }
                />
              ))}
            </div>
          </div>
        </>
      )}
    </section>
  );
}

export function LeaveDoctorPage({ spaceId }: { spaceId: string }) {
  const [authenticated, setAuthenticated] = useState(false);
  useEventListener(window, "pagehide", () => setAuthenticated(false));
  return (
    <main className="h-full min-h-0 overflow-y-auto bg-background text-foreground">
      <div className="mx-auto w-full max-w-2xl space-y-6 px-4 py-8 sm:px-8">
        <h1 className="text-heading2 font-medium">Leave requests</h1>
        {authenticated ? (
          <MyLeave spaceId={spaceId} key={spaceId} onSignedOut={() => setAuthenticated(false)} />
        ) : (
          <DoctorSignIn spaceId={spaceId} key={spaceId} onSignedIn={() => setAuthenticated(true)} />
        )}
      </div>
    </main>
  );
}
