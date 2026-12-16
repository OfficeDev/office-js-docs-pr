---
title: Office Add-in code samples
description: A list of Office Add-in code samples to help you learn and build your own add-ins.
ms.date: 12/16/2026
ms.localizationpriority: high
---

# Office Add-in code samples

These code samples are written to help you learn how to use various features when developing Office Add-ins.

## Getting started

The following samples show how to build the simplest Office Add-in with only a manifest, HTML web page, and a logo. These components are the fundamental parts of an Office Add-in. For additional getting started information, see our [quick starts](../quickstarts/excel-quickstart-jquery.md) and [tutorials](/search/?terms=tutorial&scope=Office%20Add-ins).

### Task pane add-ins

- [Excel "Hello world" add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/hello-world/excel-hello-world)
- [Outlook "Hello world" add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/hello-world/outlook-hello-world)
- [PowerPoint "Hello world" add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/hello-world/powerpoint-hello-world)
- [Word "Hello world" add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/hello-world/word-hello-world)

### Content add-ins

- [Excel "Hello world" content add-in](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/hello-world/excel-content-hello-world)
- [PowerPoint "Hello world" content add-in](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/hello-world/powerpoint-content-hello-world)

### Completed tutorials

| Name | Description |
| :--- | :---------- |
| [Excel tutorial](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/tutorials/excel-tutorial) | This sample is the completed version of [Tutorial: Create an Excel task pane add-in](../tutorials/excel-tutorial.md) that shows how to create an Excel add-in with a task pane and command ribbon buttons. The add-in demonstrates how to create and sort a table, make a chart, freeze a row, protect a worksheet, and display a dialog box. |
| [Outlook tutorial](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/tutorials/outlook-tutorial) | This sample is the completed version of [Tutorial: Build a message compose Outlook add-in](../tutorials/outlook-tutorial.md) that shows how to build an Outlook add-in for the message compose surface. The add-in demonstrates how to collect information from the user, fetch data from an external service, implement a function command, implement a task pane, insert content into the body of a message, and display a dialog box. |
| [PowerPoint tutorial (yo office)](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/tutorials/powerpoint-tutorial-yo) | This sample is the completed version of [Tutorial: Create a PowerPoint task pane add-in](../tutorials/powerpoint-tutorial-yo.md) that shows how to create a PowerPoint add-in with a task pane. The add-in demonstrates how to add an image to a slide, add text to a slide, get slide metadata, and navigate between slides. |
| [PowerPoint tutorial (Visual Studio)](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/tutorials/powerpoint-tutorial) | This sample is the completed version of [Tutorial: Create a PowerPoint task pane add-in](../tutorials/powerpoint-tutorial-vs.md) that shows how to create a PowerPoint add-in with a task pane. The add-in demonstrates how to add the Bing photo of the day to a slide, add text to a slide, get slide metadata, and navigate between slides. |
| [Word tutorial](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/tutorials/word-tutorial) | This sample is the completed version of [Tutorial: Create a Word task pane add-in](../tutorials/word-tutorial.md) that shows how to create a Word add-in with a task pane. The add-in demonstrates how to insert and replace text ranges, paragraphs, images, HTML, tables, and content controls. |
| [Office Add-in first-run experience tutorial](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/tutorials/first-run-experience-tutorial) | This sample is the completed version of [Build an Office Add-in with a basic first-run experience](../tutorials/first-run-experience-tutorial.md) that shows the basics of implementing a first-run experience (FRE). Excel is used in this sample, but the pattern can be applied to other Office applications where Office Web Add-ins are supported. |

## Blazor WebAssembly

If your development background is in building VSTO Add-ins, the following samples show how to build Office Web Add-ins using .NET Blazor WebAssembly. You can keep much of your code in C# and Visual Studio.

- [Create a Blazor WebAssembly Excel add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/blazor-add-in/Blazor.Excel.AddIn)
- [Create a Blazor WebAssembly PowerPoint add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/blazor-add-in/Blazor.PowerPoint.AddIn)
- [Create a Blazor WebAssembly Word add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/blazor-add-in/Blazor.Word.AddIn)

## Excel

| Name                | Description         |
|:--------------------|:--------------------|
| [Create an Excel workbook from a web site with an auto-open task pane](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/excel-create-worksheet-from-web-site) | Create an Excel workbook from web site data using Node.js, and configure it so that a custom Office Add-in task pane automatically opens when the document is opened. |
| [Data types explorer](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-data-types-explorer) | Create and explore data types in your workbooks. Data types enable add-in developers to organize complex data structures as objects, such as formatted number values, web images, and entity values. |
| [Open in Teams](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-open-in-teams) | Create a new Excel spreadsheet in Microsoft Teams containing data you define. |
| [Insert an external Excel file and populate it with JSON data](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-insert-file) | Insert an existing template from an external Excel file into the currently open Excel workbook. Then, populate the template with data from a JSON web service. |
| [Mail merge with an Excel add-in](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/excel-add-in-mail-merge) | Create an Excel add-in that uses Microsoft Graph and Excel data to send bulk emails. |
| [Import and visualize sales data in Excel](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-track-sales) | Use a React task pane with Fluent UI React v9 controls to import demo sales data filtered by product and date range, customize table styles and column visibility, and create and customize native Excel charts using the Excel JavaScript API. |
| [Create custom contextual tabs on the ribbon](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-contextual-tabs) | Create a custom contextual tab on the ribbon in the Office UI. The sample creates a table, and when the user moves the focus inside the table, the custom tab is displayed. When the user moves outside the table, the custom tab is hidden. |
| [Custom function sample using web worker](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/Excel-custom-functions/web-worker) | Use web workers in custom functions to prevent blocking the UI of your Office Add-in. |
| [Use storage techniques to access data from an Office Add-in when offline](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/Excel.OfflineStorageAddin) | Implement localStorage to enable limited functionality for your Office Add-in when a user experiences lost connection. |
| [Custom function batching pattern](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/Excel-custom-functions/Batching) | Batch multiple calls into a single call to reduce the number of network calls to a remote service. |
| [Share data between custom functions and a task pane without a shared runtime](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/Excel-custom-functions/Storage) | Use `OfficeRuntime.storage` to share key-value pairs between Excel custom functions and a task pane running in separate runtimes. |
| [Excel content add-in](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/excel-content-add-in) | Embed a content add-in in the Excel grid. |
| [Data visualization in a content add-in](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/excel-content-data-visualization) | Create an Excel content add-in that includes data visualization. |
| [Synchronous custom function sample](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/excel-custom-functions-sync) | Use `@supportSync` to create a [synchronous custom function](../excel/custom-functions-synchronous.md) that reads a cell value during Excel processes that require the function's result before they can continue. |
| [Skill for Copilot in Excel](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/excel-copilot-skill) (preview) | Create a custom skill for Copilot in Excel that uses the Excel-specific APIs in the Office JavaScript library. This feature is in public preview. |
| [Skill for custom functions](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/Excel-custom-functions/CopilotExtensions/custom-functions-skill) (preview) | Create a custom skill for Copilot in Excel that inserts custom functions into cells in a table to compare purchasing quotes. This feature is in public preview. |

## Outlook

| Name                | Description         |
|:--------------------|:--------------------|
| [Encrypt and decrypt messages in Outlook](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/outlook-encrypt-decrypt-messages) | Use Outlook Smart Alerts and the `OnMessageDecrypt` event to encrypt and decrypt messages. |
| [Report spam or phishing emails in Outlook](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-spam-reporting) | Build an integrated spam-reporting solution that's easily discoverable in the Outlook client ribbon. The solution provides the user with a dialog to report an email. It also saves a copy of the reported email to a file for further processing in your backend system. |
| [Manage attachments and meeting details while composing in Outlook with event-based activation](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-encrypt-attachments) | Use event-based activation to encrypt attachments when added by the user. Also use event handling for recipients changed in a meeting request, and changes to the start or end date or time in a meeting request. |
| [Identify and tag external recipients using Outlook event-based activation](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-tag-external) | Use event-based activation to update the subject and display a notification when the user adds external recipients while composing a message. |
| [Set your signature using Outlook event-based activation](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-set-signature) | Use event-based activation to run an Outlook add-in when the user creates a new message or appointment. The add-in can respond to events, even when the task pane isn't open. It also uses the `setSignatureAsync` API. |
| [Verify the color categories of a message or appointment before it's sent using Smart Alerts](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-check-item-categories) | Use Outlook Smart Alerts to verify that required color categories are applied to a new message or appointment before it's sent. |
| [Verify the sensitivity label of a message](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-verify-sensitivity-label) | Use the sensitivity label API in an event-based add-in to verify and apply the **Highly Confidential** sensitivity label to applicable outgoing messages. |
| [Invoke an Outlook add-in from an actionable message](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/outlook-actionable-message) | Use an Adaptive Card in an actionable message to activate an add-in and display initialization context data. |

## PowerPoint

| Name | Description |
|:-----|:------------|
| [Insert Excel chart images from OneDrive into PowerPoint](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/powerpoint-insert-chart) | Use MSAL.js nested app authentication (NAA) and Microsoft Graph to find Excel workbooks in OneDrive for Business, preview their charts, and insert a chart image into the selected slide with Office.js. |

## Word

| Name                | Description         |
|:--------------------|:--------------------|
| [Automatically add labels with an add-in when a Word document opens](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/word-add-label-on-open) | Configure a Word add-in to activate when a document opens. |
| [Auto-open a task pane with a document](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-add-in-commands/auto-open-task-pane) | Configure a Word document to automatically open an add-in's task pane when the document opens, and turn that behavior on or off. |
| [Convert between Word and Markdown](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/word-markdown-conversion) | Import Markdown as editable Word content and export document content to Markdown using paragraphs, ranges, lists, and tables. |
| [Get, edit, and set OOXML content in a Word document with a Word add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/word-add-in-get-set-edit-openxml) | Get, edit, and set OOXML content in a Word document. The sample add-in provides a scratch pad to get Office Open XML for your own content and test your own edited Office Open XML snippets. |
| [Import a Word document template with a Word add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/word-import-template) | Import templates in a Word document. |
| [Load and write Open XML in your Word add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/word-add-in-load-and-write-open-xml) | Add a variety of rich content types to a Word document using the setSelectedDataAsync method with ooxml coercion type. The add-in also gives you the ability to show the Office Open XML markup for each sample content type right on the page. |
| [Manage citations with your Word add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/word-citation-management) | Manage citations in a Word document. |
| [Assemble a Statement of Work in Word](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/word-document-assembly) | Assemble a Statement of Work using reusable OOXML content, customer content controls, a bundled project-costs document, and a configurable project team table. |

## Authentication, authorization, and single sign-on (SSO)

| Name                | Description         |
|:--------------------|:--------------------|
| [Office Add-in with SSO using nested app authentication](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Office-Add-in-SSO-NAA) | Use MSAL.js nested app authentication (NAA) in an Office Add-in to access Microsoft Graph APIs for the signed-in user. The sample displays the signed-in user's name and email. It also inserts the names of files from the user's Microsoft OneDrive account into the document. |
| [Outlook add-in with SSO using nested app authentication](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Add-in-SSO-NAA) | Use MSAL.js nested app authentication (NAA) in an Outlook Add-in to access Microsoft Graph APIs for the signed-in user. The sample displays the signed-in user's name and email. It also inserts the names of files from the user's Microsoft OneDrive account into a new message body. |
| [Use nested app authentication with an Internet Explorer fallback in Outlook](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Add-in-SSO-NAA-IE) | Use MSAL.js nested app authentication to retrieve the signed-in user's profile and OneDrive file names through Microsoft Graph. Include an authentication fallback for Outlook versions that use Internet Explorer 11. |
| [Send identity claims to resources using nested app authentication and SSO](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Add-in-SSO-NAA-Identity) | Pass Microsoft Entra access tokens from an Outlook add-in to a protected web API to identify users and manage a per-user to-do list. |
| [Use nested app authentication with event-based activation in Outlook](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Event-SSO-NAA) | Use MSAL.js nested app authentication and Microsoft Graph during event-based activation to add the signed-in user's name as a signature to new messages and meeting invitations. |
| [Use SSO with event-based activation in an Outlook add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Add-in-SSO-events) | Use SSO to access a user's Microsoft Graph data from an event fired in an Outlook add-in. |
| [Single Sign-on (SSO) Sample Outlook Add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Add-in-SSO) | Use Office's SSO feature to give the add-in access to Microsoft Graph data. |
| [Get OneDrive data using Microsoft Graph and msal.js in an Office Add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Office-Add-in-Microsoft-Graph-React) | Build an Office Add-in, as a single-page application (SPA) with no backend, that connects to Microsoft Graph to access workbooks stored in OneDrive for Business and update a spreadsheet. |
| [Office Add-in auth to Microsoft Graph](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Office-Add-in-Microsoft-Graph-ASPNET) | Build a Microsoft Office Add-in that connects to Microsoft Graph to access workbooks stored in OneDrive for Business and update a spreadsheet. |
| [Outlook Add-in auth to Microsoft Graph](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Add-in-Microsoft-Graph-ASPNET) | Build an Outlook add-in that connects to Microsoft Graph to access workbooks stored in OneDrive for Business and compose a new email message. |
| [Single Sign-on (SSO) Office Add-in with ASP.NET](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Office-Add-in-ASPNET-SSO) | Use the `getAccessToken` API in Office.js to give the add-in access to Microsoft Graph data. This sample is built on ASP.NET. |
| [Single Sign-on (SSO) Office Add-in with Node.js](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Office-Add-in-NodeJS-SSO) | Use the `getAccessToken` API in Office.js to give the add-in access to Microsoft Graph data. This sample is built on Node.js.|

## Office

| Name                | Description         |
|:--------------------|:--------------------|
| [Add ribbon buttons and menus to Office Add-ins](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-add-in-commands) | Add ribbon buttons and dropdown menus to Excel, PowerPoint, and Word add-ins to open a task pane or retrieve data. |
| [Open dialogs in Office Add-ins](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-dialog-api) | Open dialogs from a task pane or function command in Excel, Outlook, PowerPoint, and Word. Return data to the add-in and handle dialog errors and closure. |
| [Save custom settings in your Office Add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-add-in-save-custom-settings) | Save custom settings inside an Office Add-in. The add-in stores data as key-value pairs, using the JavaScript API for Office property bag, browser cookies, web storage (localStorage and sessionStorage), or by storing the data in a hidden div in the document. |
| [Use keyboard shortcuts for Office Add-in actions](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-keyboard-shortcuts) | Create custom keyboard shortcuts to invoke certain actions for your Office Add-in. |
| [Define KeyTips for the ribbon controls of an Office Add-in](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/office-keytips) | Define KeyTips for ribbon controls of an Office Add-in. |
| [Show or hide controls on a custom ribbon tab](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-visibility) | Set the initial visibility of groups and controls in a custom Office Add-in tab and change their visibility at runtime. |

## Shared runtime

| Name                | Description         |
|:--------------------|:--------------------|
| [Share global data with a shared runtime](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-shared-runtime-global-state) | Set up a basic project that uses the shared runtime to run code for ribbon buttons, task pane, and custom functions in a single browser runtime. |
| [Manage ribbon and task pane UI, and run code on doc open](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-shared-runtime-scenario) | Create contextual ribbon buttons that are enabled based on the state of your add-in. |

## Additional samples

| Name                | Description         |
|:--------------------|:--------------------|
| [Use a shared library to migrate your Visual Studio Tools for Office add-in to an Office web add-in](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/VSTO-shared-code-migration) | Use a shared library to reuse code when migrating from VSTO Add-ins to Office Add-ins. |
| [Integrate an Azure function with your Excel custom function](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/Excel-custom-functions/AzureFunction) | Integrate Azure functions with custom functions to move to the cloud or integrate additional services. |
| [Dynamic DPI code samples](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/dynamic-dpi) | Explore a collection of samples for handling DPI changes in COM, VSTO, and Office Add-ins. |
| [Rubric grader task pane add-in for OneNote on the web](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/onenote-add-in-rubric-grader) | Explore the basics of OneNote add-ins with a sample tool for teachers. |

## Next steps

Join the [Microsoft 365 Developer Program](https://aka.ms/m365devprogram) to get resources and information to help you build solutions for the Microsoft 365 platform, including recommendations tailored to your areas of interest.

You might also qualify for a free developer subscription that's renewable for 90 days and comes configured with sample data; for details, see the [FAQ](/office/developer-program/microsoft-365-developer-program-faq#who-qualifies-for-a-microsoft-365-e5-developer-subscription-).
