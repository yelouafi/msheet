import {useState, type ReactNode} from "react";
import {Button, IconButton, type ButtonVariant} from "./Button";
import {Checkbox} from "./Checkbox";
import {Field} from "./Field";
import {InlineError} from "./InlineError";
import {NumberInput, Select, TextInput} from "./inputs";
import {RadioGroup} from "./RadioGroup";
import {CopyIcon} from "../icons";

// Dev-only page (`?kit` in `npm run dev`); main.tsx loads it behind import.meta.env.DEV, so production emits no chunk
// for it, and index.css excludes it from Tailwind scanning. Use only kit components and classes the scanned app already emits (this file is not scanned).

export type KitGalleryState = "default" | "focus" | "disabled" | "error";
export const kitGalleryStates: readonly KitGalleryState[] = ["default", "focus", "disabled", "error"];
const variants: readonly ButtonVariant[] = ["primary", "secondary", "danger", "ghost"];

function Row({state, children}: {state: KitGalleryState; children: ReactNode}) {
  return <section aria-label={state} data-testid={`kit-gallery-${state}`} className="flex flex-col gap-3 border-b border-border-strong p-4">
    <h2 className="text-control font-semibold text-fg">{state}</h2>
    <div className="flex flex-wrap items-start gap-4">{children}</div>
  </section>;
}

function StateRow({state}: {state: KitGalleryState}) {
  const [radio, setRadio] = useState<"left" | "right">("left");
  const disabled = state === "disabled", error = state === "error" ? "Enter a value" : undefined, focus = state === "focus";
  return <Row state={state}>
    {variants.map(variant => <Button key={variant} variant={variant} disabled={disabled}>{variant}</Button>)}
    <Button size="sm" disabled={disabled}>small</Button>
    <IconButton label="Copy" disabled={disabled}><CopyIcon /></IconButton>
    <Field label="Text" hint="Hint line" error={error}><TextInput autoFocus={focus} disabled={disabled} defaultValue="Sales" /></Field>
    <Field label="Number" error={error}><NumberInput disabled={disabled} defaultValue="1.5" /></Field>
    <Field label="Select" error={error}><Select disabled={disabled} defaultValue="b"><option value="a">Alpha</option><option value="b">Beta</option></Select></Field>
    <Checkbox label="Checkbox" disabled={disabled} defaultChecked />
    <RadioGroup legend="Radio group" value={radio} onChange={setRadio} disabled={disabled} error={error}
      options={[{value: "left", label: "Left"}, {value: "right", label: "Right"}]} />
    {error ? <InlineError>Inline error</InlineError> : null}
  </Row>;
}

/** Every kit component in default, focus, disabled and error states, for review screenshots. */
export function KitGallery() {
  return <main aria-label="Kit gallery" className="h-full overflow-auto bg-surface text-fg">
    <h1 className="p-4 text-control font-semibold">Kit gallery</h1>
    {kitGalleryStates.map(state => <StateRow key={state} state={state} />)}
  </main>;
}
