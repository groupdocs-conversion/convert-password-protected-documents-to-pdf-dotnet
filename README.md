# Convert Password-Protected Documents to PDF in .NET

[![Product Page](https://img.shields.io/badge/Product%20Page-2865E0?style=for-the-badge&logo=appveyor&logoColor=white)](https://products.groupdocs.com/conversion/net/)
[![Docs](https://img.shields.io/badge/Docs-2865E0?style=for-the-badge&logo=Hugo&logoColor=white)](https://docs.groupdocs.com/conversion/net/)
[![Blog](https://img.shields.io/badge/Blog-2865E0?style=for-the-badge&logo=WordPress&logoColor=white)](https://blog.groupdocs.com/categories/groupdocs.conversion-product-family/)
[![Free Support](https://img.shields.io/badge/Free%20Support-2865E0?style=for-the-badge&logo=Discourse&logoColor=white)](https://forum.groupdocs.com/c/conversion/)
[![Temporary License](https://img.shields.io/badge/Temporary%20License-2865E0?style=for-the-badge&logo=rocket&logoColor=white)](https://purchase.groupdocs.com/temporary-license)

## Introduction

`convert-password-protected-documents-to-pdf-dotnet` is a runnable .NET console project that converts Word and PDF documents to PDF and supplies a password only to the documents that ask for one. It uses GroupDocs.Conversion for .NET 26.11, where the load options delegate is called once per load attempt, so a batch converts without a list of which files are protected. The four examples cover a single file, a folder, the entries of a ZIP archive and a ZIP archive with no passwords at all.

## When should I use this project?

Use it when a batch mixes plain and password-protected documents and nothing tells you which is which. Every document is opened as it is first. Only a document that fails because it needs a password is asked again, and the code supplies the password stored for that file name. A document with no stored password is reported by name, and the rest of the batch carries on.

## Use Case Scenarios

This repository addresses the following use cases:

- **Mixed upload folder**: Convert every DOCX and PDF in one folder to PDF when some of the files are protected and the others are not.
- **Passwords keyed by file name**: Look the password up in a dictionary, or in whatever store already holds your passwords, by the file name that `LoadContext.SourceFileName` reports.
- **ZIP archive intake**: Convert each document inside a ZIP archive to its own PDF, including a protected Word document that sits among plain ones.
- **Archive without passwords**: Convert a ZIP archive when no passwords are known, and keep each protected entry exactly as it arrived.

## The Problem

A protected file looks like any other file in a folder. Nothing in its name says that it needs a password, so a loop that converts a whole inbox has to know every password in advance, or it meets a `PasswordRequiredException` at the first protected file. Without any load options delegate, a protected document fails with that exception, and the message names the format: "Password is required to convert password protected docx document".

Setting a password before the document is opened does not fit a batch either, because the right password depends on a file you have not opened yet. A ZIP archive adds one more layer: the protected file is an entry inside the archive and has to be asked about on its own. I ran the folder example from this repository against three documents, and it converted 2 of them and reported the third by name, because the password stored for it was wrong.

### Common Challenges

- A batch has to open every file before it can tell which ones are protected.
- A wrong stored password must be reported for that one file instead of ending the whole run.
- A protected entry inside a ZIP archive needs its own password lookup.
- A protected entry with no password must not be saved under a `.pdf` name while it is still the original Word document.

## The Solution

GroupDocs.Conversion for .NET 26.11 asks for the password at the moment a document asks for it. The load options delegate, a `Func<LoadContext, LoadOptions>`, runs on the first attempt as usual. When that attempt fails because a password is required, it runs once more with `LoadContext.Attempt` set to 2, and your code answers with the password. Key capabilities include:

**Open first** - on attempt 1 the delegate returns `null`, so every document is opened as it is.

**Ask once, on demand** - the second call carries the evidence: `LoadContext.LoadFailure` is the exception that stopped the first attempt, and `LoadContext.FailedLoadOptions` is a copy of the options it used. Set `Password` on that copy, if it implements `IPasswordLoadOptions`, and return it to load the document again.

**Stop after one retry** - the delegate is never called a third time. A wrong password ends in `IncorrectPasswordException` with the message "The document password is incorrect".

**Look up by name** - `LoadContext.SourceFileName` carries the file name, or the entry name inside an archive, so one lookup serves both.

**Keep what cannot convert** - in a ZIP archive without passwords, a protected entry reaches `SaveContext` with `TargetFormat` equal to `FileType.Unknown` and is handed back unchanged.

`IPasswordLoadOptions` is implemented by `WordProcessingLoadOptions`, `PdfLoadOptions`, `SpreadsheetLoadOptions`, `PresentationLoadOptions`, `NoteLoadOptions` and `CompressionLoadOptions`. In this sample the failed copy is `WordProcessingLoadOptions` for the DOCX and `PdfLoadOptions` for the PDF.

## Implementation Workflow

Here is the workflow the four examples share:

1. **Open every document as it is**: return `null` from the delegate on attempt 1, so a plain document converts after a single call.
2. **Let a protected document fail**: the failure is a `PasswordRequiredException`, and the delegate is called again with `Attempt` equal to 2.
3. **Check the failed options**: test `context.FailedLoadOptions is IPasswordLoadOptions` before touching `Password`.
4. **Supply the password**: look it up by `context.SourceFileName`, set `Password` on the copy and return it, or return `null` to give up on that document.
5. **Handle the outcome**: catch `PasswordRequiredException` and `IncorrectPasswordException` per file, and for a ZIP archive compare `SaveContext.TargetFormat` with `FileType.Unknown`.

## Requirements

To use these examples, you'll need:

- **.NET SDK 8.0**: the project targets `net8.0`.
- **GroupDocs.Conversion for .NET 26.11.0**: the project references this NuGet package.
- **License (optional)**: without one the sample runs in evaluation mode and evaluation limits apply. Request a [temporary license](https://purchase.groupdocs.com/temporary-license) to remove them.

## Project Structure

```
convert-password-protected-documents-to-pdf-dotnet/
│
├── Program.cs
├── ProtectedToPdfDemo.csproj
└── resources/
    ├── bundle.zip
    └── inbox/
        ├── password_protected.docx
        ├── sample.docx
        └── sample_with_password.pdf
```

**File Organization:**
- **Program.cs** - the four examples below and the console output that reports each result.
- **ProtectedToPdfDemo.csproj** - the `net8.0` project that references GroupDocs.Conversion 26.11.0.
- **resources/inbox/sample.docx** - a plain Word document, 49,455 bytes.
- **resources/inbox/password_protected.docx** - a protected Word document, 51,712 bytes, with the same content as `sample.docx`.
- **resources/inbox/sample_with_password.pdf** - a protected PDF, 36,706 bytes, whose stored password in the sample is deliberately wrong.
- **resources/bundle.zip** - a ZIP archive holding `password_protected.docx` and `sample.docx`.

## Practical Examples

### Use Case: Supply a Password Only If the Document Needs One

**When to Use:** You convert single files and cannot tell in advance whether a given file is protected.

The delegate returns `null` on attempt 1, so the document is opened as it is. If that fails because a password is required, the delegate runs again, prints the failure message, sets `Password` on the failed options and returns them. The method returns the number of attempts, which makes the difference between a plain and a protected document visible. `inputPath`, `outputPath` and `password` are the method parameters.

```csharp
int attempts = 0;
Func<LoadContext, LoadOptions?> loadOptions = context =>
{
    attempts = context.Attempt;
    if (context.Attempt < 2
        || context.FailedLoadOptions is not IPasswordLoadOptions failed)
    {
        return null;
    }

    Console.WriteLine($"   asked again: {context.LoadFailure?.Message}");
    failed.Password = password;
    return (LoadOptions)failed;
};

using (var converter = new Converter(inputPath, loadOptions))
{
    converter.Convert(outputPath, new PdfConvertOptions());
}

Console.WriteLine($"   {Path.GetFileName(inputPath)}: attempts {attempts}");
return attempts;
```

**What This Solves:** One call handles both kinds of file. The plain `sample.docx` ends with "attempts 1". The protected `password_protected.docx` ends with "attempts 2", after the message "Password is required to convert password protected docx document", and produces a 3-page PDF of 239,493 bytes in the sample run.

**Real-World Application:** Any single-file entry point, such as an upload handler, that receives a document and a password the user may or may not have typed.

 

### Use Case: Convert a Folder with Passwords Looked Up by File Name

**When to Use:** A folder holds a mix of plain and protected documents, and you keep the known passwords by file name.

Only protected documents reach the lookup. A document with no stored password fails with `PasswordRequiredException`. A stored password that is wrong fails with `IncorrectPasswordException`, and the delegate is not called a third time. Both exceptions are reported per file and the loop continues. The lookup table is a dictionary in `Program.cs`; the wrong value for the PDF is intentional, to show the second exception.

```csharp
private static readonly Dictionary<string, string> Passwords = new()
{
    ["password_protected.docx"] = "12345",
    ["sample_with_password.pdf"] = "not-the-password"
};
```

The method opens each file in the inbox and builds a delegate that answers only when the failed options accept a password and the file name has an entry. `inboxFolder`, `outputFolder` and `passwords` are the method parameters; `passwords` receives the `Passwords` dictionary above.

```csharp
int converted = 0;

foreach (string inputPath in Directory.GetFiles(inboxFolder).OrderBy(path => path))
{
    string name = Path.GetFileName(inputPath);
    Func<LoadContext, LoadOptions?> loadOptions = context =>
    {
        if (context.FailedLoadOptions is not IPasswordLoadOptions failed
            || !passwords.TryGetValue(context.SourceFileName, out string? password))
        {
            return null;
        }

        failed.Password = password;
        return (LoadOptions)failed;
    };
```

The conversion and both catch blocks complete the loop body.

```csharp
    try
    {
        using (var converter = new Converter(inputPath, loadOptions))
        {
            converter.Convert(Path.Combine(outputFolder, name + ".pdf"),
                new PdfConvertOptions());
        }

        converted++;
        Console.WriteLine($"   converted: {name}");
    }
    catch (PasswordRequiredException e)
    {
        Console.WriteLine($"   no password on file for {name}: {e.Message}");
    }
    catch (IncorrectPasswordException e)
    {
        Console.WriteLine($"   wrong password on file for {name}: {e.Message}");
    }
}

return converted;
```

**What This Solves:** The inbox of three files ends with 2 documents converted: `sample.docx` and `password_protected.docx`. `sample_with_password.pdf` is reported with the message "The document password is incorrect", and the loop moves on.

**Real-World Application:** A scheduled import of a shared folder, where a failed file must be named in the log without stopping the others.

 

### Use Case: Convert Each Document Inside a ZIP Archive

**When to Use:** Documents arrive as a ZIP archive and one or more of the entries are protected.

The delegate is called for the archive and for every entry in it. A protected Word document inside the archive is asked again on its own, with its own file name in `SourceFileName`, so the dictionary that serves loose files serves archive entries too. `SaveContext` names each PDF after its entry. `archivePath`, `outputFolder` and `passwords` are the method parameters.

```csharp
int written = 0;
Func<LoadContext, LoadOptions?> loadOptions = context =>
{
    if (context.FailedLoadOptions is not IPasswordLoadOptions failed
        || !passwords.TryGetValue(context.SourceFileName, out string? password))
    {
        return null;
    }

    Console.WriteLine($"   password supplied for entry {context.SourceFileName}");
    failed.Password = password;
    return (LoadOptions)failed;
};
```

The save callback receives one `SaveContext` per entry and builds the output name from the entry name and the target extension.

```csharp
using (var converter = new Converter(archivePath, loadOptions))
{
    converter.Convert((SaveContext entry) =>
    {
        written++;
        string name = $"{entry.SourceFileName}.{entry.TargetFormat.Extension}";
        Console.WriteLine($"   written: {name}");
        return File.Create(Path.Combine(outputFolder, name));
    }, new PdfConvertOptions());
}

return written;
```

**What This Solves:** `bundle.zip` produces 2 PDF files, `password_protected.docx.pdf` and `sample.docx.pdf`, each 239,493 bytes in the sample run. The protected entry is asked again under its own name and converts.

**Real-World Application:** A drop box that accepts archives from outside, where the sender protected some of the documents and sent the passwords separately.

 

### Use Case: Keep Protected Archive Entries That Have No Password

**When to Use:** You convert a ZIP archive and have no passwords, but you still want the readable entries as PDF and nothing lost.

Without a delegate the archive still converts. The plain entries become PDF files, and the protected entry is handed back unchanged with `TargetFormat` equal to `FileType.Unknown`. Checking that value keeps the entry under its own name. Without the check it would be saved under a `.pdf` name while still being the protected DOCX. `archivePath` and `outputFolder` are the method parameters.

```csharp
int kept = 0;

using (var converter = new Converter(archivePath))
{
    converter.Convert((SaveContext entry) =>
    {
        bool unchanged = entry.TargetFormat == FileType.Unknown;
        string name = unchanged
            ? entry.SourceFileName
            : $"{entry.SourceFileName}.{entry.TargetFormat.Extension}";
        kept += unchanged ? 1 : 0;
        string action = unchanged ? "kept as is" : "converted ";
        Console.WriteLine($"   {action}: {name}");
        return File.Create(Path.Combine(outputFolder, name));
    }, new PdfConvertOptions());
}

return kept;
```

**What This Solves:** `sample.docx` becomes `sample.docx.pdf`, and `password_protected.docx` is saved as `password_protected.docx`, byte-identical to the original at 51,712 bytes.

**Real-World Application:** An archive intake step that converts what it can today and keeps the protected files for a later pass, once their passwords are known.

## Benefits

By using GroupDocs.Conversion for .NET for converting password-protected documents to PDF, you gain:

- **No list of protected files**: the code never has to know in advance which documents need a password.
- **One lookup for loose files and archive entries**: `SourceFileName` carries the file name in both cases.
- **A bounded retry**: at most one retry per document, so a wrong password fails once instead of looping.
- **Named failures**: `PasswordRequiredException` and `IncorrectPasswordException` can be caught per file, with the exact messages quoted above.
- **No silent mislabeling**: a protected archive entry that could not convert is saved under its own name.

## Related Use Cases and Resources

If you're implementing conversion of password-protected documents or working on similar batch scenarios, these resources will help you:

* **Step-by-step use case guide in the documentation** - the same four methods compared, with a decision table and common pitfalls: [Read the guide](https://docs.groupdocs.com/conversion/net/use-cases/convert-password-protected-documents-to-pdf/)

* **In-depth blog article about this project** - why a batch should not need a list of protected files, with the code walked through step by step: [Read the article](https://blog.groupdocs.com/conversion/convert-password-protected-documents-to-pdf-net/)

* **Load password-protected document** - the documentation page on passwords, including the section on supplying the password only when a document needs it: [Read the page](https://docs.groupdocs.com/conversion/net/load-password-protected-document/#supply-the-password-only-when-a-document-needs-it)

* **Context objects: complete guide** - the members of `LoadContext` in the documentation: [Read the page](https://docs.groupdocs.com/conversion/net/context-objects-complete-guide/)

API reference: [`IPasswordLoadOptions`](https://reference.groupdocs.com/conversion/net/groupdocs.conversion.options.load/ipasswordloadoptions/) and [`LoadContext`](https://reference.groupdocs.com/conversion/net/groupdocs.conversion/loadcontext/).

## Keywords

`GroupDocs.Conversion`, `.NET`, `C#`, `convert password-protected documents to PDF`, `password-protected DOCX to PDF`, `password-protected PDF`, `IPasswordLoadOptions`, `LoadContext`, `batch conversion`, `ZIP archive`, `PasswordRequiredException`, `IncorrectPasswordException`, `SaveContext`, `FileType.Unknown`, `PdfConvertOptions`, `LoadContext.SourceFileName`

 

**Ready to get started?** [View Documentation](https://docs.groupdocs.com/conversion/net/) | [Get Support](https://forum.groupdocs.com/c/conversion/) | [Request License](https://purchase.groupdocs.com/temporary-license)
