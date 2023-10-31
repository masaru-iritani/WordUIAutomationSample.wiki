This document shares the basic information about UIA I have. Please feel free to correct me by [creating a new issue](https://github.com/masaru-iritani/WordUIAutomationSample/issues). This document is published under [CC0](https://github.com/masaru-iritani/WordUIAutomationSample/blob/main/LICENSE.txt).

## UI Automation (UIA)

[UI Automation](https://learn.microsoft.com/en-us/windows/win32/winauto/entry-uiauto-win32) (UIA) is a set of APIs to access UI elements in Windows applications. UIA is used by screen readers and other assistive technologies to provide information about UI elements to users with disabilities. It can be also used by other applications to access UI elements programmatically.

This sample project (`WordUIAutomationSample`) demonstrates how to utilize UIA APIs to extract texts from a Word window.

## Provider and Client

UI Automation APIs are used by two roles, provider and client. A provider provides UI elements. UIA client consumes UI elements. In this sample project, Word is a provider and this sample program is a client.

## Accessibility Insights for Windows

[Accessibility Insights for Windows](https://accessibilityinsights.io/docs/windows/overview) is a powerful tool to check how UI Automation represents UI elements in a target application.

##  UIA Versions

There are two versions of UI Automation APIs available in C#, UIA2 and UIA3.

|UIA Version|UIA2|UIA3|
|---|---|---|
|Type|Managed|COM|
|.NET Framework|Available|Available|
|.NET (5 and later)|Unavailable|Available|
|Namespace|`System.Windows.Automation`|`UIAutomationClient`|
|Annotation Types|Not supported|Supported|

### UI Automation 2 (UIA2)

UIA2 is a managed API in .NET Framework. It's unavailable in .NET 5 and later. A .NET Framework project can use it by adding references to framework assemblies, `UIAutomationClient` (and `UIAutomationTypes` as necessary).

### UI Automation 3 (UIA3)

UIA3 is a COM-based API for .NET as well as .NET Framework. A project can use it by adding a COM reference. It enables accessing the "annotation types" attribute to get objects inside texts such as comments, deletion changes, footnotes.

## Patterns

A UI element in UIA may have multiple patterns. A pattern represents a specific functionality that the element provides. For example, if an element provides a functionality to display text, it has a text pattern.

## Pitfalls

Here are pitfalls I found when I tried UIA APIs. They are common in UIA2 and UIA3.

### GetText Length Limit

`GetText(-1)` seems to have a cap of approx. 65,000 characters. Even if a range contains more than 65,000 characters, only the first 65,000 characters are retrieved.

### Different Range Unit

Ranges returned by `GetVisibleRanges()` don't necessarily match with any `TextUnit`. For example, it returns a single range for a whole table. Expanding the returned range by `ExpandToEnclosingUnit(Paragraph)` shrinks it to the first cell. In other words, `GetVisibleRanges()` may return a single range for multiple UI paragraphs.

### Different Paragraph Segmentation

UI paragraphs might be split differently from Word paragraphs retrieved by [`_Document.Paragraphs`](https://docs.microsoft.com/en-us/dotnet/api/microsoft.office.interop.word._document.paragraphs). A UI paragraph can contain multiple Word paragraphs, and vice versa.

### Differences between UI Text and Word Internal Text

The text retrieved by `GetText(-1)` (UI text) may be different from the text retrieved by [`Microsoft.Office.Interop.Word._Document.Content.Text`](https://docs.microsoft.com/en-us/dotnet/api/microsoft.office.interop.word._document.content?view=word-pia#microsoft_office_interop_word__document_content) (Word internal text).