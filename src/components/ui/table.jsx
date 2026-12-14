import * as React from "react";
import { cn } from "@/lib/utils";
function Table({ className, wrapClassName, ...props }) {
  return <div data-slot="table-container" className={cn("relative w-full overflow-x-auto", wrapClassName)}><table data-slot="table" className={cn("w-full caption-bottom text-sm", className)} {...props} /></div>;
}
function TableHeader({ className, ...props }) { return <thead data-slot="table-header" className={cn("[&_tr]:border-b bg-muted/50", className)} {...props} />; }
function TableBody({ className, ...props }) { return <tbody data-slot="table-body" className={cn("[&_tr:last-child]:border-0", className)} {...props} />; }
function TableFooter({ className, ...props }) { return <tfoot data-slot="table-footer" className={cn("bg-muted/50 border-t font-semibold [&>tr]:last:border-b-0", className)} {...props} />; }
function TableRow({ className, ...props }) { return <tr data-slot="table-row" className={cn("hover:bg-muted/40 data-[state=selected]:bg-muted border-b transition-colors", className)} {...props} />; }
function TableHead({ className, ...props }) { return <th data-slot="table-head" className={cn("text-muted-foreground h-10 px-3 text-left align-middle text-xs font-medium whitespace-nowrap", className)} {...props} />; }
function TableCell({ className, ...props }) { return <td data-slot="table-cell" className={cn("px-3 py-2 align-middle", className)} {...props} />; }
export { Table, TableHeader, TableBody, TableFooter, TableHead, TableRow, TableCell };
