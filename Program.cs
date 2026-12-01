// Topic: Convert password-protected Word and PDF documents to PDF without knowing in
// advance which files are protected - a password is looked up only when a document asks.
// Uses GroupDocs.Conversion for .NET 26.11: LoadContext.Attempt,
// LoadContext.FailedLoadOptions and IPasswordLoadOptions.

using GroupDocs.Conversion;
using GroupDocs.Conversion.Exceptions;
using GroupDocs.Conversion.FileTypes;
using GroupDocs.Conversion.Options.Convert;
using GroupDocs.Conversion.Options.Load;

namespace Demo.ProtectedToPdf;

internal static class Program
{
    private const string InputFolder = "resources";
    private const string OutputFolder = "output";

    private static readonly string Inbox = Path.Combine(InputFolder, "inbox");
    private static readonly string Bundle = Path.Combine(InputFolder, "bundle.zip");
    private static readonly string PlainDocument = Path.Combine(Inbox, "sample.docx");
    private static readonly string ProtectedDocument =
        Path.Combine(Inbox, "password_protected.docx");

    private static readonly Dictionary<string, string> Passwords = new()
    {
        ["password_protected.docx"] = "12345",
        ["sample_with_password.pdf"] = "not-the-password"
    };

    private static int Main()
    {
        ApplyLicense();

        foreach (string input in new[] { PlainDocument, ProtectedDocument, Bundle })
        {
            if (!File.Exists(input))
            {
                Console.Error.WriteLine($"Missing input: {Path.GetFullPath(input)}");
                return 1;
            }
        }

        Directory.CreateDirectory(OutputFolder);

        Console.WriteLine("1. A plain and a protected document, password only when asked:");
        int plainAttempts = ConvertWithPasswordWhenAsked(
            PlainDocument, Path.Combine(OutputFolder, "plain.pdf"), "12345");
        int protectedAttempts = ConvertWithPasswordWhenAsked(
            ProtectedDocument, Path.Combine(OutputFolder, "protected.pdf"), "12345");

        string inboxOutput = Path.Combine(OutputFolder, "inbox");
        Directory.CreateDirectory(inboxOutput);
        Console.WriteLine("2. A folder of documents, passwords looked up by file name:");
        int converted = ConvertInbox(Inbox, inboxOutput, Passwords);

        string bundleOutput = Path.Combine(OutputFolder, "bundle");
        Directory.CreateDirectory(bundleOutput);
        Console.WriteLine("3. A ZIP archive with a protected document inside:");
        int entries = ConvertArchiveEntries(Bundle, bundleOutput, Passwords);

        string keptOutput = Path.Combine(OutputFolder, "bundle-no-passwords");
        Directory.CreateDirectory(keptOutput);
        Console.WriteLine("4. The same ZIP archive with no passwords at all:");
        int kept = KeepEntriesThatNeedAPassword(Bundle, keptOutput);

        Console.WriteLine($"Output folder: {Path.GetFullPath(OutputFolder)}");
        bool attempts = plainAttempts == 1 && protectedAttempts == 2;
        return attempts && converted == 2 && entries == 2 && kept == 1 ? 0 : 2;
    }

    private static void ApplyLicense()
    {
        // Point this at your .lic file to remove evaluation limits.
        // Get a free temporary licence:
        // https://purchase.groupdocs.com/temporary-license
        const string licensePath = "REPLACE_WITH_YOUR_LICENSE_PATH";
        if (File.Exists(licensePath))
        {
            new License().SetLicense(licensePath);
            Console.WriteLine("[license] applied");
        }
        else
        {
            Console.WriteLine("[license] no licence set - running in evaluation mode");
        }
    }

    /// <summary>
    /// Converts a document to PDF and supplies a password only if the document needs one.
    /// </summary>
    /// <remarks>
    /// The load options delegate is called once per load attempt. On attempt 1 it returns
    /// null, so every document is first opened as it is. When opening fails because a
    /// password is required, the delegate is called again with Attempt 2, the failure in
    /// LoadFailure and a copy of the failed options in FailedLoadOptions; setting Password
    /// on that copy and returning it opens the document again. Returns the attempts made.
    /// </remarks>
    private static int ConvertWithPasswordWhenAsked(
        string inputPath, string outputPath, string password)
    {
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
    }

    /// <summary>
    /// Converts every document in a folder to PDF, looking passwords up by file name.
    /// </summary>
    /// <remarks>
    /// Only protected documents reach the lookup. A document with no stored password fails
    /// with PasswordRequiredException; a stored password that is wrong fails with
    /// IncorrectPasswordException, and the delegate is not called a third time. Both are
    /// reported and the folder carries on. Returns the number of documents converted.
    /// </remarks>
    private static int ConvertInbox(string inboxFolder, string outputFolder,
        IReadOnlyDictionary<string, string> passwords)
    {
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
    }

    /// <summary>
    /// Converts each document inside a ZIP archive to its own PDF, passwords on demand.
    /// </summary>
    /// <remarks>
    /// The delegate is called for the archive and for every entry in it. A protected Word
    /// document inside the archive is asked again on its own, with its own file name in
    /// SourceFileName, so one lookup serves loose files and archive entries alike.
    /// SaveContext names each PDF after its entry. Returns the number of PDF files written.
    /// </remarks>
    private static int ConvertArchiveEntries(string archivePath, string outputFolder,
        IReadOnlyDictionary<string, string> passwords)
    {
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
    }

    /// <summary>
    /// Converts a ZIP archive without passwords and keeps the protected entry as it was.
    /// </summary>
    /// <remarks>
    /// Without a password a protected entry cannot become a PDF, yet the archive still
    /// converts: the other entries become PDF files, and the protected entry is handed back
    /// unchanged with TargetFormat FileType.Unknown. Checking TargetFormat keeps that entry
    /// under its own name instead of a .pdf name. Returns the number of entries kept as is.
    /// </remarks>
    private static int KeepEntriesThatNeedAPassword(string archivePath, string outputFolder)
    {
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
    }
}
