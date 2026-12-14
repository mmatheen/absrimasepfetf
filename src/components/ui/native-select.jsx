import * as React from "react";
import { ChevronDownIcon } from "lucide-react";
import { cn } from "@/lib/utils";
// shadcn/ui NativeSelect
function NativeSelect({ className, children, ...props }) {
  return <div className={cn("group/native-select relative w-full has-[select:disabled]:opacity-50", className)} data-slot="native-select-wrapper">
    <select data-slot="native-select" className="border-input placeholder:text-muted-foreground selection:bg-primary h-9 w-full min-w-0 appearance-none rounded-md border bg-transparent px-3 py-2 pr-9 text-sm shadow-xs transition-[color,box-shadow] outline-none disabled:cursor-not-allowed focus-visible:border-ring focus-visible:ring-ring/50 focus-visible:ring-[3px] dark:bg-input/30" {...props}>{children}</select>
    <ChevronDownIcon className="text-muted-foreground pointer-events-none absolute top-1/2 right-3 size-4 -translate-y-1/2 select-none" aria-hidden="true" />
  </div>;
}
export { NativeSelect };
