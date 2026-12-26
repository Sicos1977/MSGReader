# MSGReader

**Read Outlook MSG and MIME EML files in .NET, without installing Outlook.**

[![NuGet version](https://img.shields.io/nuget/v/MsgReader?logo=nuget&label=NuGet)](https://www.nuget.org/packages/MsgReader)
[![NuGet downloads](https://img.shields.io/nuget/dt/MsgReader?label=downloads)](https://www.nuget.org/packages/MsgReader)
[![Build](https://github.com/Sicos1977/MSGReader/actions/workflows/test.yml/badge.svg?branch=master)](https://github.com/Sicos1977/MSGReader/actions/workflows/test.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](https://github.com/Sicos1977/MSGReader/blob/master/license.txt)

[Installation](#installation) | [Quick start](#quick-start) | [Configuration](#configuration) | [Documentation](#documentation) | [API documentation](https://sicos1977.github.io/MSGReader/) | [Support](#support)

---

MSGReader is a C# library for applications that need to inspect messages and Outlook items. Read message properties, bodies and attachments from MSG and EML files, or remove an attachment from an MSG file and save the result.

## Features

- **Outlook items:** Read MSG emails, appointments, tasks, contacts and sticky notes.
- **Email content:** Access headers, recipients, text and HTML bodies, and attachments from MSG and MIME 1.0 EML files.
- **Rich content:** Read MSG bodies stored as plain text, HTML, RTF or HTML embedded in RTF.
- **Attachment removal:** Remove an attachment from an MSG file and save the modified message.
- **COM integration:** Use the COM-visible reader from clients such as VBScript and VB6.

MSGReader is primarily a reader. To create or write MSG files, see [MsgKit](https://github.com/Sicos1977/MsgKit).

## Installation

Add the [MsgReader NuGet package](https://www.nuget.org/packages/MsgReader) to your project:

```sh
dotnet add package MsgReader
```

Or use the Visual Studio Package Manager Console:

```powershell
Install-Package MsgReader
```

### Supported frameworks

| Target | Versions |
| --- | --- |
| .NET Framework | 4.6.2 |
| .NET Standard | 2.0, 2.1 |
| .NET | 8, 9, 10 |

MSGReader assemblies are strong-name signed with public key token `3ba01cf3434959fa`. Their identity differs from earlier unsigned versions, so applications upgrading may need to rebuild their references.

## Quick start

### Read an MSG file

```csharp
using MsgReader.Outlook;

using var message = new Storage.Message("message.msg");

var sender = message.Sender;
var sentOn = message.SentOn;
var recipients = message.GetEmailRecipients(RecipientType.To, false, false);
var subject = message.Subject;
var htmlBody = message.BodyHtml;
```

### Read an EML file

```csharp
using System.IO;
using MsgReader.Mime;

var message = Message.Load(new FileInfo("message.eml"));

var subject = message.Headers?.Subject;
var recipients = message.Headers?.To;
var textBody = message.TextBody?.GetBodyAsText();
var htmlBody = message.HtmlBody?.GetBodyAsText();
```

`GetBodyAsText()` uses the body part's character encoding rather than assuming UTF-8.

### Remove an attachment from an MSG file

```csharp
using System.IO;
using MsgReader.Outlook;

using var message = new Storage.Message("message.msg", FileAccess.ReadWrite);

if (message.Attachments.Count > 0)
{
    message.DeleteAttachment(message.Attachments[0]);
    message.Save("message-without-attachment.msg");
}
```

## Configuration

### Signed MSG files

Certificate-chain verification is enabled by default. To skip it when reading content from a file or stream:

```csharp
using var message = new MsgReader.Outlook.Storage.Message("message.msg", verifySignature: false);
```

This setting also applies to embedded messages. When verification is skipped, `SignatureIsValid` is `null` and signer information is unverified.

> **Important:** The existing verification checks certificate chains, not the cryptographic validity of the message signature. Do not rely on it to authenticate message content.

### Character detection in HTML embedded in RTF

When MSG content contains [HTML embedded in RTF](https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxrtfex/4f09a809-9910-43f3-a67c-3506b09ca5ac), fonts can use different encodings. MSGReader uses [UTF.Unknown](https://www.nuget.org/packages/UTF.Unknown/) to help detect the encoding of characters.

Use `CharsetDetectionEncodingConfidenceLevel` on `Reader` or `Storage.Message` to adjust the detection threshold. The defaults are `0.90` for `Reader` and `0.80` for `Storage.Message`. Lower thresholds may increase false detections; values below `0.70` are generally not recommended.

### COM integration

To call the library from VBScript or VB6, build the COM-visible assembly and register it with `Regasm.exe`:

```text
Regasm.exe /codebase MsgReader.dll
```

```vb
Dim msgReader
Set msgReader = CreateObject("MsgReader.Reader")
msgReader.ExtractToFolderFromCom "message.msg", "output-folder"
```

## Documentation

The API documentation is automatically built and published to [GitHub Pages](https://sicos1977.github.io/MSGReader/) on pushes to `master`. The workflow can also be started manually from the Actions tab.

To build the documentation locally, install DocFX and the .NET 10 SDK, then run the following from the repository root on Windows:

```powershell
.\Docs\metadata.bat
.\Docs\build.bat
.\Docs\serve.bat
```

Generate metadata before building the site. `serve.bat` serves the generated site from `Docs\_site`.

## MSG Viewer

A basic Outlook MSG viewer is available from the [GitHub Releases](https://github.com/Sicos1977/MSGReader/releases) page. It requires the [.NET 10 Desktop Runtime](https://dotnet.microsoft.com/en-us/download/dotnet/10.0).

## Translations

| Language | Contributor |
| --- | --- |
| English (US), Dutch | Kees van Spelde |
| German | Ronald Kohl |
| French | [Yan Grenier](https://github.com/ygrenier) |
| Simplified Chinese | xupefei |

## Support

For questions, bug reports and feature requests, [open an issue](https://github.com/Sicos1977/MSGReader/issues). You can also [support the project](https://github.com/sponsors/Sicos1977).

## License

MSGReader is licensed under the [MIT License](https://github.com/Sicos1977/MSGReader/blob/master/license.txt). Copyright (c) 2013-2026 Kees van Spelde / Magic-Sessions.
