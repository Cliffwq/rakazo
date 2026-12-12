import type { ComponentType, Ref } from "react";
import { useSidebarScroll } from "./sidebar/use-sidebar-scroll";
import { useSpaceEpoch } from "./space-switch";
export function withRosterShell(
  SpaceShell: ComponentType<{ sidebarScrollRef: Ref<HTMLDivElement> }>,
) {
  return function ShellPage() {
    // Reset the Space's shell while keeping the scroll position of the shared roster.
    const spaceEpoch = useSpaceEpoch();
    const sidebarScrollRef = useSidebarScroll();
    return <SpaceShell key={spaceEpoch} sidebarScrollRef={sidebarScrollRef} />;
  };
}
