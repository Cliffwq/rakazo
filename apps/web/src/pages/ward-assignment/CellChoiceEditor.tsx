import { Trans, useLingui } from "@lingui/react/macro";
import { useId, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import { splitAssignmentLabel } from "./assignment-label";

export interface CellChoice {
  value: string;
  label: string;
  detail?: string;
  keywords?: string[];
}

export function CellChoiceEditor({
  label,
  initialQuery,
  choices,
  suggestDoctors,
  canMove,
  onFinish,
}: {
  label: string;
  initialQuery: string;
  choices: CellChoice[];
  suggestDoctors?: (name: string) => string[];
  canMove: (key: string, backwards: boolean) => boolean;
  onFinish: (value: string | undefined, key?: string, backwards?: boolean, query?: string) => void;
}) {
  const { t } = useLingui();
  const listId = useId();
  const input = useRef<HTMLInputElement>(null);
  const list = useRef<HTMLDivElement>(null);
  const tabExit = useRef<{ value: string } | null>(null);
  const [query, setQuery] = useState(initialQuery);
  const [highlight, setHighlight] = useState(-1);
  const searchText = suggestDoctors ? splitAssignmentLabel(query).name : query;
  const terms = searchText.normalize("NFKC").toLowerCase().trim().split(/\s+/u);
  const matches = choices.filter((choice) => {
    const text = [choice.label, choice.detail, ...(choice.keywords ?? [])]
      .join(" ")
      .normalize("NFKC")
      .toLowerCase();
    return terms.every((term) => text.includes(term));
  });
  const results =
    matches.length || !suggestDoctors || searchText.length < 3
      ? matches
      : suggestDoctors(searchText).flatMap((id) => {
          const choice = choices.find(({ value }) => value === id);
          return choice ? [choice] : [];
        });

  useLayoutEffect(() => {
    input.current?.focus();
    if (input.current && initialQuery.length > 1) input.current.select();
  }, [initialQuery]);

  useLayoutEffect(() => {
    const anchor = input.current;
    const menu = list.current;
    if (!anchor || !menu) return;
    const grid = anchor.closest(".ward-grid-scroll");
    function positionMenu() {
      if (!anchor || !menu) return;
      const box = anchor.getBoundingClientRect();
      const clip = grid?.getBoundingClientRect();
      const viewportWidth = document.documentElement.clientWidth;
      const viewportHeight = document.documentElement.clientHeight;
      const width = Math.min(Math.max(box.width, 240), viewportWidth - 16);
      const below = viewportHeight - box.bottom - 8;
      const above = box.top - 8;
      const needed = Math.min(menu.scrollHeight, 224);
      const placeAbove = below < needed && above > below;
      const maxHeight = Math.max(0, Math.min(224, placeAbove ? above : below));
      menu.style.left = `${Math.max(8, Math.min(box.left, viewportWidth - width - 8))}px`;
      menu.style.width = `${width}px`;
      menu.style.maxHeight = `${maxHeight}px`;
      menu.style.top = placeAbove ? "auto" : `${box.bottom}px`;
      menu.style.bottom = placeAbove ? `${viewportHeight - box.top}px` : "auto";
      menu.style.visibility =
        clip &&
        (box.bottom <= clip.top ||
          box.top >= clip.bottom ||
          box.right <= clip.left ||
          box.left >= clip.right)
          ? "hidden"
          : "visible";
    }
    positionMenu();
    window.addEventListener("scroll", positionMenu, true);
    window.addEventListener("resize", positionMenu);
    return () => {
      window.removeEventListener("scroll", positionMenu, true);
      window.removeEventListener("resize", positionMenu);
    };
  }, [results.length]);

  useLayoutEffect(() => {
    list.current?.querySelector('[aria-selected="true"]')?.scrollIntoView({ block: "nearest" });
  }, [highlight]);

  return (
    <>
      <input
        ref={input}
        className="ward-grid-cell ward-grid-edit"
        role="combobox"
        aria-label={label}
        aria-autocomplete="list"
        aria-controls={listId}
        aria-expanded="true"
        aria-activedescendant={results[highlight] ? `${listId}-${highlight}` : undefined}
        placeholder={t`Search choices`}
        autoComplete="off"
        value={query}
        onChange={(event) => {
          setQuery(event.target.value);
          setHighlight(-1);
          list.current?.scrollTo({ top: 0 });
        }}
        onBlur={() => onFinish(tabExit.current?.value, "Blur", false, query)}
        onKeyDown={(event) => {
          if (event.nativeEvent.isComposing || event.keyCode === 229) return;
          switch (event.key) {
            case "ArrowDown":
            case "ArrowUp":
              event.preventDefault();
              if (results.length) {
                setHighlight((previous) =>
                  event.key === "ArrowDown"
                    ? Math.min(previous + 1, results.length - 1)
                    : previous < 0
                      ? results.length - 1
                      : Math.max(previous - 1, 0),
                );
              }
              break;
            case "Escape":
              event.preventDefault();
              onFinish(undefined);
              break;
            case "Enter":
            case "Tab": {
              const value = results[highlight]?.value ?? "";
              if (event.key === "Tab" && !canMove(event.key, event.shiftKey)) {
                tabExit.current = { value };
                return;
              }
              event.preventDefault();
              onFinish(value, event.key, event.shiftKey, query);
              break;
            }
          }
        }}
      />
      {createPortal(
        <div
          id={listId}
          ref={list}
          role="listbox"
          aria-label={label}
          className="ward-grid-choice-list"
        >
          {results.map((choice, index) => (
            <button
              type="button"
              role="option"
              key={choice.value}
              id={`${listId}-${index}`}
              tabIndex={-1}
              aria-selected={highlight === index}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => onFinish(choice.value, undefined, false, query)}
              className="flex w-full items-center justify-between gap-2 rounded-sm px-2 py-1.5 text-start text-body-sm hover:bg-accent aria-selected:bg-accent"
            >
              <span>{choice.label}</span>
              {choice.detail && (
                <span className="shrink-0 font-mono text-caption text-muted-foreground">
                  {choice.detail}
                </span>
              )}
            </button>
          ))}
          {!results.length && (
            <p className="px-2 py-1.5 text-body-sm text-muted-foreground">
              <Trans>No matching choices.</Trans>
            </p>
          )}
        </div>,
        document.body,
      )}
    </>
  );
}
