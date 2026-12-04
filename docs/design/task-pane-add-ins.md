---
title: Task panes in Office Add-ins
description: Task panes give users access to interface controls that run code to modify documents or emails, or display data from a data source.
ms.date: 12/04/2026
ms.topic: overview
ms.localizationpriority: medium
---


# Task panes in Office Add-ins

Task panes are interface surfaces that typically appear on the right side of the window within Word, PowerPoint, Excel, and Outlook. Task panes give users access to interface controls that run code to modify documents or emails, or display data from a data source. Use task panes when you don't need to embed functionality directly into the document.

*Figure 1. Typical task pane layout*

:::image type="content" source="../images/overview-with-app-task-pane.png" alt-text="A typical task pane layout with section tabs at the top, company logo and company name in the bottom left, and a settings icon in the bottom right.":::

## Best practices

|Do|Don't|
|:-----|:--------|
|Include the name of your add-in in the title.|Don't append your company name to the title.|
|Use short descriptive names in the title.|Don't append strings such as "add-in," "for Word," or "for Office" to the title of your add-in.|
|Include a navigational or commanding element at the top of your add-in, such as a command bar or tab bar. For guidance, see [Task pane navigation patterns](navigation-patterns.md#task-pane-navigation-patterns).|*None*|
|Include a branding element such as the BrandBar at the bottom of your add-in unless your add-in is to be used within Outlook.|*None*|

## Variants

The following images show the various task pane sizes with the Office app ribbon at a 1366x768 resolution. For Excel, additional vertical space is required to accommodate the formula bar.  

*Figure 2. Office task pane sizes*

:::image type="content" source="../images/office-365-taskpane-sizes.png" alt-text="Task pane sizes at 1366x768 resolution.":::

- Excel - 350x378 pixels
- PowerPoint - 348x391 pixels
- Word - 329x445 pixels
- Outlook (on the web) - 320x570 pixels

## Personality menu

Personality menus can obstruct navigational and commanding elements located near the top right of the add-in. The following are the current dimensions of the personality menu on Windows and Mac. (The personality menu isn't supported in Outlook.)

For Windows, the personality menu measures 12x32 pixels, as shown.

*Figure 3. Personality menu on Windows*

:::image type="content" source="../images/personality-menu-win.png" alt-text="The personality menu on Windows desktop.":::

For Mac, the personality menu measures 26x26 pixels, but floats 8 pixels in from the right and 6 pixels from the top, which increases the space to 34x32 pixels, as shown.

*Figure 4. Personality menu on Mac*

:::image type="content" source="../images/personality-menu-mac.png" alt-text="The personality menu on Mac desktop.":::

## Implementation

For examples of task pane implementations in different Office applications and scenarios, see [Office Add-in code samples](../overview/office-add-in-code-samples.md).

## See also

- [Fabric Core in Office Add-ins](fabric-core.md)
- [UX design patterns for Office Add-ins](../design/ux-design-pattern-templates.md)
