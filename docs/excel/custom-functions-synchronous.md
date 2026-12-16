---
title: Synchronous custom functions
description: Use synchronous custom functions to support formula evaluation processes in Excel.
ms.date: 12/16/2026
ms.topic: how-to
ms.localizationpriority: medium
---

# Synchronous custom functions

Some Excel operations require a custom function result before they can continue. Synchronous support lets an eligible custom function opt in to complete during those operations.

A custom function that doesn't support synchronous execution can return an error such as `#CALC!` or `#VALUE!` when Excel requires a synchronous result. Enable synchronous support for functions used in the [evaluation processes](#excel-processes-supported-by-synchronous-custom-functions) listed in this article.

> [!WARNING]
> Synchronous custom functions don't support write operations with Office JavaScript APIs, such as using `Range.values` to set a cell value. Calling a write operation in a synchronous custom function may cause Excel to freeze.

## Availability and licensing

Synchronous custom functions are available with an active Microsoft 365 subscription and in perpetual versions of Excel released after Office LTSC 2024. Office LTSC 2024 and earlier perpetual versions don't support this feature.

For platform and minimum-version information, see [Custom functions requirement sets](/javascript/api/requirement-sets/excel/custom-functions-requirement-sets).

## Excel processes supported by synchronous custom functions

The following actions and processes work with synchronous custom functions.

### Supported evaluation actions

- Selecting Formulas and then Evaluate Formula in Excel.
- Selecting Formulas and then Insert Function in Excel.
- In cell edit mode, selecting part of a formula and using F9 to see partial calculation results.
- The `Application.Calculate` method in VBA.

Custom functions aren't supported inside conditional-formatting rules. Enabling synchronous support doesn't remove this limitation.

> [!NOTE]
> When a synchronous custom function takes a significant amount of time to complete, Excel might temporarily block the user interface while waiting for the result. To avoid prolonged interruptions, users can cancel the function execution at any time by using the <kbd>Esc</kbd> key or selecting anywhere outside the cell or dialog.

## Enable synchronous support in your add-in

Enable synchronous support separately for each eligible custom function.

- If you [autogenerate JSON metadata](custom-functions-json-autogeneration.md#supportsync), add the `@supportSync` JSDoc tag.
- If you [manually create JSON metadata](custom-functions-json.md#options), add `"supportSync": true` to the function's `options` object in **functions.json**.
- If the function uses `Excel.RequestContext`, call its `setInvocation` method and pass the `CustomFunctions.Invocation` object supplied to the function. For an example, see the [code sample](#code-sample).

> [!IMPORTANT]
> Synchronous custom functions can't be **streaming** or **volatile** functions. If you use the `@supportSync` tag with `@volatile` or `@streaming` tags, Excel ignores the synchronous support. Volatile or streaming support takes precedence.

### Metadata examples

The [code sample](#code-sample) uses the `@supportSync` JSDoc tag to opt the function into synchronous support. If you maintain **functions.json** manually, add the following option to the function's metadata object.

```json
{
  "options": {
    "supportSync": true
  }
}
```

### Code sample

The following sample reads a cell value from a synchronous custom function. To call Excel JavaScript APIs, your add-in must use a [shared runtime](call-excel-apis-from-custom-function.md#before-you-begin).

```typescript
/**
 * Reads the value of a cell during a supported synchronous Excel process.
 * @customfunction
 * @supportSync
 * @param address The address of the cell to read.
 * @param invocation Invocation object supplied by Excel.
 * @returns The value of the requested cell.
 */
export async function getCellValue(
  address: string,
  invocation: CustomFunctions.Invocation
) {
  const context = new Excel.RequestContext();
  context.setInvocation(invocation);

  const range = context.workbook.worksheets.getActiveWorksheet().getRange(address);
  range.load("values");

  await context.sync();
  return range.values[0][0];
}
```

## Avoid write operations

The sample reads workbook data and returns a result. Don't modify the workbook from a synchronous custom function. For example, the following assignment to `Range.values` queues an unsupported write operation.

```typescript
const range = context.workbook.worksheets.getActiveWorksheet().getRange("A1");
range.values = [["Updated by the custom function"]];
// Don't call context.sync() with this queued write operation.
```

Calling `context.sync()` with a queued write operation from a synchronous custom function may cause Excel to freeze. Instead, [make workbook changes from a ribbon button or task pane](call-excel-apis-from-custom-function.md#limitations-of-calling-excel-javascript-apis-through-a-custom-function).

> [!TIP]
> To explore synchronous custom functions in a complete add-in, see [Create Synchronous Custom Functions in Excel](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-custom-functions-sync) in our Office Add-ins code samples repository.

## See also

- [Custom functions overview](custom-functions-overview.md)
- [Custom functions requirement sets](/javascript/api/requirement-sets/excel/custom-functions-requirement-sets)
- [Autogenerate JSON metadata for custom functions](custom-functions-json-autogeneration.md)
- [Manually create JSON metadata for custom functions](custom-functions-json.md)
