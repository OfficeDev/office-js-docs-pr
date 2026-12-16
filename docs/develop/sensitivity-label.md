---
title: Manage sensitivity labels in Office Add-ins
description: Learn how to manage sensitivity labels in Excel, Outlook, PowerPoint, and Word add-ins.
ms.date: 12/03/2026
ms.topic: how-to
ms.localizationpriority: medium
ai-usage: ai-assisted
---

# Manage sensitivity labels in Office Add-ins

Workplace collaboration often extends beyond an organization to external partners. Sharing information outside an organization's network requires measures to prevent data loss and enforce compliance policies. [Microsoft Purview Information Protection](/microsoft-365/compliance/information-protection) provides solutions for classifying and protecting sensitive information. Sensitivity labels apply this protection to data in Excel, Outlook, PowerPoint, and Word.

Use the Office JavaScript API to implement sensitivity label solutions in your Office Add-in projects and support the following scenarios.

- Apply sensitivity labels to documents, messages, or appointments to comply with business and legal policies.
- Restrict additional actions if a certain sensitivity label is applied, such as preventing users from adding external recipients to a message.
- Classify data based on its sensitivity label to support auditing and reporting.

> [!NOTE]
> In Excel, PowerPoint, and Word, the sensitivity label APIs are in preview. In Outlook, support for the sensitivity label feature was introduced in [requirement set 1.13](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-13). For information about client support, see [Supported clients and platforms](#supported-clients-and-platforms).

## Prerequisites

The sensitivity label feature requires a Microsoft 365 E5 subscription. Check whether you qualify for a Microsoft 365 E5 developer subscription through the [Microsoft 365 Developer Program](https://aka.ms/m365devprogram) in the [program FAQ](/office/developer-program/microsoft-365-developer-program-faq#who-qualifies-for-a-microsoft-365-e5-developer-subscription-). Otherwise, [start a 1-month free trial](https://www.microsoft.com/microsoft-365/try) or [purchase a Microsoft 365 plan](https://www.microsoft.com/microsoft-365/business/compare-all-microsoft-365-business-products-g).

### Supported clients and platforms

Sensitivity label API support varies by Office application and platform. Outlook support requires Exchange Online. The following table lists supported combinations.

|Application|Web|Windows|Mac|
|---|---|---|---|
|Excel|Not supported|Preview|Not supported|
|Outlook|Supported|Supported<br>(new and classic (Version 2304 (Build 16327.20248) or later))|Supported<br>(Version 16.77 (23081600) or later)|
|PowerPoint|Not supported|Preview|Not supported|
|Word|Not supported|Preview|Not supported|

## Configure sensitivity label support

# [Excel, PowerPoint, and Word](#tab/excel-powerpoint-word)

[!INCLUDE [Information about using preview APIs](../includes/using-preview-apis-host.md)]

The Excel, PowerPoint, and Word sensitivity label APIs follow a similar programming pattern. In each host, the request context provides access to the sensitivity label catalog, while the host-specific file object provides methods to get or update its label.

The following table lists the API members used to access the sensitivity label catalog and the label applied to a file in each Office host application.

|Application|Sensitivity label catalog|Sensitivity label on the file|
|---|---|---|
|Excel|[`context.sensitivityLabelsCatalog`](/javascript/api/excel/excel.requestcontext#excel-excel-requestcontext-sensitivitylabelscatalog-member)|[`context.workbook.sensitivityLabel`](/javascript/api/excel/excel.workbook#excel-excel-workbook-sensitivitylabel-member)|
|PowerPoint|[`context.sensitivityLabelsCatalog`](/javascript/api/powerpoint/powerpoint.requestcontext#powerpoint-powerpoint-requestcontext-sensitivitylabelscatalog-member)|[`context.presentation.sensitivityLabel`](/javascript/api/powerpoint/powerpoint.presentation#powerpoint-powerpoint-presentation-sensitivitylabel-member)|
|Word|[`context.sensitivityLabelsCatalog`](/javascript/api/word/word.requestcontext#word-word-requestcontext-sensitivitylabelscatalog-member)|[`context.document.sensitivityLabel`](/javascript/api/word/word.document#word-word-document-sensitivitylabel-member)|

The examples in the following sections use Word. To use Excel or PowerPoint, substitute the corresponding host namespace and file-level sensitivity label object.

# [Outlook](#tab/outlook)

To use the sensitivity label feature in an Outlook add-in, you must configure the **read/write item** permission in the manifest of your add-in.

- **Unified manifest for Microsoft 365**: In the [`"authorization.permissions.resourceSpecific"`](/microsoft-365/extensibility/schema/root-authorization-permissions#resourcespecific) array, set the `"name"` property of an object to `"MailboxItem.ReadWrite.User"`.
- **Add-in only manifest**: Set the [\<Permissions\> element](/javascript/api/manifest/permissions) to **ReadWriteItem**.

[!INCLUDE [outlook-unified-manifest-mac](../includes/outlook-unified-manifest-mac.md)]

Add-ins that handle the `OnSensitivityLabelChanged` event require additional manifest configuration for event-based activation. For details, see [Detect sensitivity label changes with the OnSensitivityLabelChanged event](#detect-sensitivity-label-changes-with-the-onsensitivitylabelchanged-event).

---

## Try out the APIs in Script Lab

# [Excel, PowerPoint, and Word](#tab/excel-powerpoint-word)

Get the [Script Lab add-in](https://appsource.microsoft.com/product/office/WA104380862) and try the **Manage sensitivity labels** sample for your Office application.

- [Excel: Manage sensitivity labels](https://raw.githubusercontent.com/OfficeDev/office-js-snippets/main/samples/excel/98-preview-apis/manage-sensitivity-labels.yaml)
- [PowerPoint: Manage sensitivity labels](https://raw.githubusercontent.com/OfficeDev/office-js-snippets/main/samples/powerpoint/preview-apis/manage-sensitivity-labels.yaml)
- [Word: Manage sensitivity labels](https://raw.githubusercontent.com/OfficeDev/office-js-snippets/main/samples/word/99-preview-apis/manage-sensitivity-labels.yaml)

The samples show how to check labeling capabilities, list labels and sublabels, retrieve ABAC attributes, get the current label, and apply a label with or without ABAC attributes.

# [Outlook](#tab/outlook)

Get the [Script Lab for Outlook add-in](https://appsource.microsoft.com/product/office/wa200001603) and try the following samples.

- [Work with the sensitivity labels catalog](https://raw.githubusercontent.com/OfficeDev/office-js-snippets/main/samples/outlook/60-sensitivity-label/sensitivity-labels-catalog.yaml): Check whether sensitivity labels are enabled on the mailbox and retrieve the available labels.
- [Work with sensitivity labels (Compose)](https://raw.githubusercontent.com/OfficeDev/office-js-snippets/main/samples/outlook/60-sensitivity-label/sensitivity-label.yaml): Get or set the sensitivity label on a message or appointment in compose mode.

---

To learn more about Script Lab, see [Explore Office JavaScript API using Script Lab](../overview/explore-with-script-lab.md).

## Verify sensitivity labeling is available

Sensitivity labels and policies are configured by an organization's administrator through the [Microsoft Purview compliance portal](/microsoft-365/compliance/microsoft-365-compliance-center). For guidance on how to configure sensitivity labels in your tenant, see [Create and configure sensitivity labels and their policies](/microsoft-365/compliance/create-sensitivity-labels).

# [Excel, PowerPoint, and Word](#tab/excel-powerpoint-word)

To determine whether sensitivity labeling is available to the current user, load `getLabelingCapability` ([Excel](/javascript/api/excel/excel.sensitivitylabelscatalog#excel-excel-sensitivitylabelscatalog-getlabelingcapability-member), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelscatalog#powerpoint-powerpoint-sensitivitylabelscatalog-getlabelingcapability-member), [Word](/javascript/api/word/word.sensitivitylabelscatalog#word-word-sensitivitylabelscatalog-getlabelingcapability-member)) from the sensitivity label catalog.

The status is a `LabelingCapability` value ([Excel](/javascript/api/excel/excel.labelingcapability), [PowerPoint](/javascript/api/powerpoint/powerpoint.labelingcapability), [Word](/javascript/api/word/word.labelingcapability)), such as `labelingEnabled`, `labelingDisabled`, `labelingPolicyNotFound`, or `noLicense`. To check for additional capabilities, load the `getLabelingCapabilities` array ([Excel](/javascript/api/excel/excel.sensitivitylabelscatalog#excel-excel-sensitivitylabelscatalog-getlabelingcapabilities-member), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelscatalog#powerpoint-powerpoint-sensitivitylabelscatalog-getlabelingcapabilities-member), [Word](/javascript/api/word/word.sensitivitylabelscatalog#word-word-sensitivitylabelscatalog-getlabelingcapabilities-member)). For example, check for `attributeBasedAccessControlEnabled` before retrieving attribute-based access control (ABAC) attributes.

```typescript
await Word.run(async (context) => {
    // Access the sensitivity label catalog for the current user.
    const labelCatalog = context.sensitivityLabelsCatalog;
    if (!labelCatalog) {
        console.warn("The sensitivity label catalog isn't available.");
        return;
    }

    // Load the labeling capability status before reading it.
    labelCatalog.load("getLabelingCapability,getLabelingCapabilities");
    await context.sync();

    // Display whether sensitivity labeling is enabled and available.
    console.log(`Sensitivity labeling capability: ${labelCatalog.getLabelingCapability}`);
    console.log("Available labeling capabilities:", labelCatalog.getLabelingCapabilities);
});
```

# [Outlook](#tab/outlook)

Before getting or setting the sensitivity label on a message or appointment, verify that the sensitivity label catalog is enabled on the mailbox where the add-in is installed. Call [context.sensitivityLabelsCatalog.getIsEnabledAsync](/javascript/api/outlook/office.sensitivitylabelscatalog#outlook-office-sensitivitylabelscatalog-getisenabledasync-member(1)) in compose mode.

```javascript
// Check whether the catalog of sensitivity labels is enabled.
Office.context.sensitivityLabelsCatalog.getIsEnabledAsync((asyncResult) => {
    if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
        console.log(asyncResult.value);
    } else {
        console.log("Action failed with error: " + asyncResult.error.message);
    }
});
```

---

## Identify available sensitivity labels

# [Excel, PowerPoint, and Word](#tab/excel-powerpoint-word)

To retrieve the labels published to the current user, call `getLabels()` ([Excel](/javascript/api/excel/excel.sensitivitylabelscatalog#excel-excel-sensitivitylabelscatalog-getlabels-member(1)), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelscatalog#powerpoint-powerpoint-sensitivitylabelscatalog-getlabels-member(1)), [Word](/javascript/api/word/word.sensitivitylabelscatalog#word-word-sensitivitylabelscatalog-getlabels-member(1))) on the catalog.

The method returns a collection whose items and properties aren't available until you explicitly load them and call `context.sync()`. For guidance, see [Load from a collection](application-specific-api-model.md#load-from-a-collection). Load `items` and the label properties your add-in needs. The `SensitivityLabelDetails` object ([Excel](/javascript/api/excel/excel.sensitivitylabeldetails), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabeldetails), [Word](/javascript/api/word/word.sensitivitylabeldetails)) provides the following information.

- The label's ID, name, description (`tooltip`), color, order, and tenant ID (`siteId`).
- Whether the label is enabled (`isEnabled`) and its protection type (`protectionType`).
- Sublabels in the `children` collection. Explicitly load the properties of sublabels that your add-in needs.
- Whether the label supports ABAC (`isAbacEnabled`) and requires attribute selections (`isAbacAttributesRequired`).

```typescript
await Word.run(async (context) => {
    // Access the sensitivity label catalog for the current user.
    const labelCatalog = context.sensitivityLabelsCatalog;
    if (!labelCatalog) {
        console.warn("The sensitivity label catalog isn't available.");
        return;
    }

    // Get the available labels and load the properties used by the add-in.
    const availableLabels = labelCatalog.getLabels();
    availableLabels.load(
        "items/id,items/name,items/isEnabled,items/isAbacEnabled,items/isAbacAttributesRequired," +
        "items/children/items/id,items/children/items/name,items/children/items/isEnabled"
    );
    await context.sync();

    // Display the available labels.
    console.log("Available sensitivity labels:");
    availableLabels.items.forEach((label) => {
        console.log(`${label.name} (${label.id}) - ${label.isEnabled ? "Enabled" : "Disabled"}`);
        console.log(`ABAC enabled: ${label.isAbacEnabled}; attributes required: ${label.isAbacAttributesRequired}`);
        if (label.children) {
            label.children.items.forEach((sublabel) => {
                console.log(`  ${sublabel.name} (${sublabel.id}) - ${sublabel.isEnabled ? "Enabled" : "Disabled"}`);
            });
        }
    });
});
```

# [Outlook](#tab/outlook)

To determine the sensitivity labels available for use on a message or appointment in compose mode, use [context.sensitivityLabelsCatalog.getAsync](/javascript/api/outlook/office.sensitivitylabelscatalog#outlook-office-sensitivitylabelscatalog-getasync-member(1)). The available labels are returned in the form of [SensitivityLabelDetails](/javascript/api/outlook/office.sensitivitylabeldetails) objects, which provide the following details.

- The name of the label.
- The unique identifier (GUID) of the label.
- A description of the label.
- The color assigned to the label.
- The configured [sublabels](/microsoft-365/compliance/sensitivity-labels#sublabels-grouping-labels), if any.

The following example shows how to identify the sensitivity labels available in the catalog.

```javascript
// Check the sensitivity label catalog status before calling other label methods.
Office.context.sensitivityLabelsCatalog.getIsEnabledAsync((asyncResult) => {
    if (asyncResult.status === Office.AsyncResultStatus.Succeeded && asyncResult.value == true) {
        // Identify available sensitivity labels in the catalog.
        Office.context.sensitivityLabelsCatalog.getAsync((asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                const catalog = asyncResult.value;
                console.log("Sensitivity Labels Catalog:");
                catalog.forEach((sensitivityLabel) => {
                    console.log(`Name: ${sensitivityLabel.name}`);
                    console.log(`ID: ${sensitivityLabel.id}`);
                    console.log(`Tooltip: ${sensitivityLabel.tooltip}`);
                    console.log(`Color: ${sensitivityLabel.color}`);
                    console.log(`Sublabels: ${JSON.stringify(sensitivityLabel.children)}`);
                });
            } else {
                console.log("Action failed with error: " + asyncResult.error.message);
            }
        });
    } else {
        console.log("Action failed with error: " + asyncResult.error.message);
    }
});
```

---

## Get the sensitivity label

# [Excel, PowerPoint, and Word](#tab/excel-powerpoint-word)

To retrieve the current label, if one is applied, call `getCurrentOrNullObject()` ([Excel](/javascript/api/excel/excel.sensitivitylabel#excel-excel-sensitivitylabel-getcurrentornullobject-member(1)), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabel#powerpoint-powerpoint-sensitivitylabel-getcurrentornullobject-member(1)), [Word](/javascript/api/word/word.sensitivitylabel#word-word-sensitivitylabel-getcurrentornullobject-member(1))) on the file's sensitivity label object.

```typescript
await Word.run(async (context) => {
    // Access the sensitivity label applied to the current document.
    const documentLabel = context.document.sensitivityLabel;

    // Get the current label, if one is applied.
    const currentLabel = documentLabel.getCurrentOrNullObject();
    currentLabel.load("id,name,isAbacEnabled");
    await context.sync();

    // Display the current label or report that the document isn't labeled.
    if (currentLabel.isNullObject) {
        console.log("The document doesn't have a sensitivity label.");
    } else {
        console.log(`Current label: ${currentLabel.name} (${currentLabel.id})`);
        if (currentLabel.isAbacEnabled) {
            currentLabel.load("abacAttributeValues");
            await context.sync();
            console.log("Applied ABAC attribute values:", currentLabel.abacAttributeValues);
        }
    }
});
```

# [Outlook](#tab/outlook)

To get the sensitivity label currently applied to a message or appointment in compose mode, call [item.sensitivityLabel.getAsync](/javascript/api/outlook/office.sensitivitylabel#outlook-office-sensitivitylabel-getasync-member(1)) as shown in the following example. This returns the GUID of the sensitivity label.

```javascript
// Check the sensitivity label catalog status before calling other label methods.
Office.context.sensitivityLabelsCatalog.getIsEnabledAsync((asyncResult) => {
    if (asyncResult.status === Office.AsyncResultStatus.Succeeded && asyncResult.value == true) {
        // Get the current sensitivity label of a message or appointment.
        Office.context.mailbox.item.sensitivityLabel.getAsync((asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                console.log(asyncResult.value);
            } else {
                console.log("Action failed with error: " + asyncResult.error.message);
            }
        });
    } else {
        console.log("Action failed with error: " + asyncResult.error.message);
    }
});
```

---

## Set the sensitivity label

# [Excel, PowerPoint, and Word](#tab/excel-powerpoint-word)

Before applying a label, call `getLabels()` ([Excel](/javascript/api/excel/excel.sensitivitylabelscatalog#excel-excel-sensitivitylabelscatalog-getlabels-member(1)), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelscatalog#powerpoint-powerpoint-sensitivitylabelscatalog-getlabels-member(1)), [Word](/javascript/api/word/word.sensitivitylabelscatalog#word-word-sensitivitylabelscatalog-getlabels-member(1))) and select an enabled label or sublabel from the returned collection. The `tryToUpdate()` method ([Excel](/javascript/api/excel/excel.sensitivitylabel#excel-excel-sensitivitylabel-trytoupdate-member(1)), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabel#powerpoint-powerpoint-sensitivitylabel-trytoupdate-member(1)), [Word](/javascript/api/word/word.sensitivitylabel#word-word-sensitivitylabel-trytoupdate-member(1))) requires the selected label's ID as its first parameter and accepts an optional `SensitivityLabelTryUpdateOptions` object ([Excel](/javascript/api/excel/excel.sensitivitylabeltryupdateoptions), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabeltryupdateoptions), [Word](/javascript/api/word/word.sensitivitylabeltryupdateoptions)) for ABAC attribute selections. Calling `getLabels()` first lets you retrieve the required ID and verify that the label is available to the current user.

After calling `context.sync()`, read `updateResult.value.status` from the returned `SensitivityLabelUpdateResult` object ([Excel](/javascript/api/excel/excel.sensitivitylabelupdateresult), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelupdateresult), [Word](/javascript/api/word/word.sensitivitylabelupdateresult)). Compare it with `SensitivityLabelUpdateStatus.success` ([Excel](/javascript/api/excel/excel.sensitivitylabelupdatestatus), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelupdatestatus), [Word](/javascript/api/word/word.sensitivitylabelupdatestatus)) to determine whether the update succeeded.

> [!NOTE]
> A parent label that has sublabels can't be applied directly. Select one of its enabled sublabels instead.

```typescript
async function setDocumentSensitivityLabel(labelId: string, options?: Word.SensitivityLabelTryUpdateOptions) {
    await Word.run(async (context) => {
        // Access the sensitivity label applied to the current document.
        const documentLabel = context.document.sensitivityLabel;

        // Apply the selected label.
        const updateResult = documentLabel.tryToUpdate(labelId, options);
        await context.sync();

        // Check whether the label update succeeded.
        if (updateResult.value.status === Word.SensitivityLabelUpdateStatus.success) {
            console.log("Applied the sensitivity label to the document.");
        } else {
            console.error(`The sensitivity label wasn't applied. Status: ${updateResult.value.status}`);
        }
    });
}
```

### Apply a label with ABAC attributes

For ABAC-enabled labels, retrieve the available attributes through `SensitivityLabelsCatalog.getAttributes()` ([Excel](/javascript/api/excel/excel.sensitivitylabelscatalog#excel-excel-sensitivitylabelscatalog-getattributes-member(1)), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelscatalog#powerpoint-powerpoint-sensitivitylabelscatalog-getattributes-member(1)), [Word](/javascript/api/word/word.sensitivitylabelscatalog#word-word-sensitivitylabelscatalog-getattributes-member(1))). First, load `getLabelingCapabilities` and verify that it includes `LabelingCapability.attributeBasedAccessControlEnabled`. The method returns a `ClientResult` whose `value` property contains an array of `SensitivityLabelAbacAttribute` objects ([Excel](/javascript/api/excel/excel.sensitivitylabelabacattribute), [PowerPoint](/javascript/api/powerpoint/powerpoint.sensitivitylabelabacattribute), [Word](/javascript/api/word/word.sensitivitylabelabacattribute)). Call `context.sync()` before reading this property.

Each attribute has a display name, display order, data type, active status, an `isMultiValued` flag, and a `values` array.

```typescript
await Word.run(async (context) => {
    const labelCatalog = context.sensitivityLabelsCatalog;
    if (!labelCatalog) {
        console.warn("The sensitivity label catalog isn't available.");
        return;
    }

    labelCatalog.load("getLabelingCapabilities");
    await context.sync();

    if (!labelCatalog.getLabelingCapabilities.includes(Word.LabelingCapability.attributeBasedAccessControlEnabled)) {
        console.warn("ABAC attributes aren't enabled or available for the current user.");
        return;
    }

    const catalogAttributes: OfficeExtension.ClientResult<Word.SensitivityLabelAbacAttribute[]> =
        labelCatalog.getAttributes();
    await context.sync();

    console.log("Available ABAC attributes:", catalogAttributes.value);
});
```

To apply a label with ABAC attributes, use attributes from the catalog and include only the user-selected values in each attribute's `values` array. Use only active attributes and active values, and allow multiple values only when `isMultiValued` is `true`. Validate the selections against the current policy before applying the label.

Pass the selected attributes through the `abacAttributes` property of the options object supplied to `tryToUpdate()`. The following rules apply.

- If `isAbacEnabled` is `false`, omit `abacAttributes` or pass an empty array. Otherwise, the update status is `abacAttributesNotAllowed`.
- If `isAbacEnabled` and `isAbacAttributesRequired` are both `true`, supply attribute selections. Otherwise, the update status is `abacAttributesRequired`.
- Check the update status for other failures, such as `unsupportedAbac`, `labelDisabled`, or `insufficientPermission`. A completed `context.sync()` doesn't by itself mean the label was applied.

To read the ABAC values currently applied to a file, load `abacAttributeValues` on the object returned by `getCurrentOrNullObject()`, as shown in [Get the sensitivity label](#get-the-sensitivity-label). Check `isNullObject` and `isAbacEnabled` before loading the values.

# [Outlook](#tab/outlook)

Outlook supports one sensitivity label on a message or appointment in compose mode. Before setting the label, call [context.sensitivityLabelsCatalog.getAsync](/javascript/api/outlook/office.sensitivitylabelscatalog#outlook-office-sensitivitylabelscatalog-getasync-member(1)) to verify that the label is available and retrieve its GUID. Then, pass the GUID to [item.sensitivityLabel.setAsync](/javascript/api/outlook/office.sensitivitylabel#outlook-office-sensitivitylabel-setasync-member(1)), as shown in the following example.

```javascript
// Check the sensitivity label catalog status before calling other label methods.
Office.context.sensitivityLabelsCatalog.getIsEnabledAsync((asyncResult) => {
    if (asyncResult.status === Office.AsyncResultStatus.Succeeded && asyncResult.value == true) {
        // Identify available sensitivity labels in the catalog.
        Office.context.sensitivityLabelsCatalog.getAsync((asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                const catalog = asyncResult.value;
                if (catalog.length > 0) {
                    // Get the GUID of the sensitivity label.
                    var id = catalog[0].id;
                    // Set the mail item's sensitivity label using the label's GUID.
                    Office.context.mailbox.item.sensitivityLabel.setAsync(id, (asyncResult) => {
                        if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                            console.log(asyncResult.status);
                        } else {
                            console.log("Action failed with error: " + asyncResult.error.message);
                        }
                    });
                } else {
                    console.log("Catalog list is empty");
                }
            } else {
                console.log("Action failed with error: " + asyncResult.error.message);
            }
        });
    } else {
        console.log("Action failed with error: " + asyncResult.error.message);
    }
});
```

Alternatively, pass the [SensitivityLabelDetails](/javascript/api/outlook/office.sensitivitylabeldetails) object returned by the catalog call, as shown in the following example.

```javascript
// Check the sensitivity label catalog status before calling other label methods.
Office.context.sensitivityLabelsCatalog.getIsEnabledAsync((asyncResult) => {
    if (asyncResult.status === Office.AsyncResultStatus.Succeeded && asyncResult.value == true) {
        // Identify available sensitivity labels in the catalog.
        Office.context.sensitivityLabelsCatalog.getAsync((asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                const catalog = asyncResult.value;
                if (catalog.length > 0) {
                    // Set the mail item's sensitivity label using the SensitivityLabelDetails object.
                    Office.context.mailbox.item.sensitivityLabel.setAsync(catalog[0], (asyncResult) => {
                        if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                            console.log(asyncResult.status);
                        } else {
                            console.log("Action failed with error: " + asyncResult.error.message);
                        }
                    });
                } else {
                    console.log("Catalog list is empty");
                }
            } else {
                console.log("Action failed with error: " + asyncResult.error.message);
            }
        });
    } else {
        console.log("Action failed with error: " + asyncResult.error.message);
    }
});
```

---

## Detect sensitivity label changes with the OnSensitivityLabelChanged event

> [!NOTE]
> The `OnSensitivityLabelChanged` event is only available in Outlook.

Use the `OnSensitivityLabelChanged` event to run add-in logic when the sensitivity label changes on a message or appointment. For example, prevent users from downgrading the label of a mail item that contains certain attachments.

The `OnSensitivityLabelChanged` event uses event-based activation. For configuration, debugging, and deployment guidance, see [Activate add-ins with events](event-based-activation.md).

## See also

- [Learn about sensitivity labels](/microsoft-365/compliance/sensitivity-labels)
- [Get started with sensitivity labels](/microsoft-365/compliance/get-started-with-sensitivity-labels)
- [Create and configure sensitivity labels and their policies](/microsoft-365/compliance/create-sensitivity-labels)
- [Activate add-ins with events](event-based-activation.md)
- [Office Add-ins code sample: Verify the sensitivity label of a message](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-verify-sensitivity-label)
