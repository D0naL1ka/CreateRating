using System.IO.Compression;
using System.Reflection;
using System.Xml.Linq;

namespace CreateRating;

internal static class VbaEmbedder
{
    private const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string RelsNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string VbaRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vbaProject";
    private const string MacroWorkbookContentType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
    private const string VbaContentType = "application/vnd.ms-office.vbaProject";

    // codeName об'єкта ThisWorkbook, з яким був записаний вбудований макрос за замовчуванням.
    // Має точно збігатись із тим, що всередині Resources/DefaultMacro.bin, інакше
    // Workbook_SheetChange не прив'яжеться до аркуша "ЦяКнига" в новому файлі.
    private const string DefaultWorkbookCodeName = "ЦяКнига";

    /// <summary>Стандартний англійський codeName, який Excel використовує, якщо кодне ім'я не вказане явно.</summary>
    public static string GetFallbackEnglishCodeName() => "ThisWorkbook";

    /// <summary>codeName, з яким узгоджений вбудований у застосунок макрос за замовчуванням.</summary>
    public static string GetDefaultWorkbookCodeName() => DefaultWorkbookCodeName;

    /// <summary>
    /// Зчитує вбудований у застосунок макрос за замовчуванням
    /// (файл Resources/DefaultMacro.bin, підключений як Embedded Resource).
    /// </summary>
    public static byte[] GetDefaultVbaProject()
    {
        var asm = Assembly.GetExecutingAssembly();
        string resourceName = asm.GetManifestResourceNames()
            .FirstOrDefault(n => n.EndsWith("DefaultMacro.bin", StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidOperationException(
                "Не знайдено вбудований ресурс DefaultMacro.bin. " +
                "Перевірте, що файл доданий у проєкт і для нього обрано Build Action = Embedded Resource.");

        using var stream = asm.GetManifestResourceStream(resourceName)!;
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ms.ToArray();
    }

    /// <summary>
    /// Намагається витягнути xl/vbaProject.bin із уже наявного xlsm-файлу.
    /// Повертає null, якщо файл не xlsm або макросу в ньому немає.
    /// </summary>
    public static byte[]? TryExtractVbaProject(string path)
    {
        try
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var ms = new MemoryStream();
            fs.CopyTo(ms);
            ms.Position = 0;

            using var archive = new ZipArchive(ms, ZipArchiveMode.Read);
            var entry = archive.GetEntry("xl/vbaProject.bin");
            if (entry == null) return null;

            using var entryStream = entry.Open();
            using var outMs = new MemoryStream();
            entryStream.CopyTo(outMs);
            return outMs.ToArray();
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Намагається прочитати codeName аркуша ThisWorkbook (атрибут workbookPr/@codeName)
    /// із уже наявного xlsm-файлу. Повертає null, якщо файл не xlsm або атрибут відсутній.
    /// </summary>
    public static string? TryExtractWorkbookCodeName(string path)
    {
        try
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var ms = new MemoryStream();
            fs.CopyTo(ms);
            ms.Position = 0;

            using var archive = new ZipArchive(ms, ZipArchiveMode.Read);
            var entry = archive.GetEntry("xl/workbook.xml");
            if (entry == null) return null;

            using var entryStream = entry.Open();
            var doc = XDocument.Load(entryStream);
            var workbookPr = doc.Root?.Element(XName.Get("workbookPr", MainNs));
            string? codeName = (string?)workbookPr?.Attribute("codeName");
            return string.IsNullOrWhiteSpace(codeName) ? null : codeName;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Бере готовий xlsx (як масив байтів) і дописує в нього vbaProject.bin разом з правильним
    /// codeName для ThisWorkbook — результат є повноцінним xlsm-файлом з робочим макросом.
    /// </summary>
    public static byte[] AddVbaProject(byte[] xlsxBytes, byte[] vbaProjectBytes, string workbookCodeName)
    {
        using var sourceMs = new MemoryStream(xlsxBytes);
        using var outputMs = new MemoryStream();

        using (var sourceArchive = new ZipArchive(sourceMs, ZipArchiveMode.Read))
        using (var destArchive = new ZipArchive(outputMs, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in sourceArchive.Entries)
            {
                if (entry.FullName.Equals("[Content_Types].xml", StringComparison.OrdinalIgnoreCase))
                {
                    string xml = ReadEntryText(entry);
                    xml = UpdateContentTypes(xml);
                    WriteEntryText(destArchive, entry.FullName, xml);
                }
                else if (entry.FullName.Equals("xl/_rels/workbook.xml.rels", StringComparison.OrdinalIgnoreCase))
                {
                    string xml = ReadEntryText(entry);
                    xml = AddVbaRelationship(xml);
                    WriteEntryText(destArchive, entry.FullName, xml);
                }
                else if (entry.FullName.Equals("xl/workbook.xml", StringComparison.OrdinalIgnoreCase))
                {
                    string xml = ReadEntryText(entry);
                    xml = SetWorkbookCodeName(xml, workbookCodeName);
                    WriteEntryText(destArchive, entry.FullName, xml);
                }
                else
                {
                    CopyEntry(entry, destArchive);
                }
            }

            var vbaEntry = destArchive.CreateEntry("xl/vbaProject.bin", CompressionLevel.Optimal);
            using var vbaStream = vbaEntry.Open();
            vbaStream.Write(vbaProjectBytes, 0, vbaProjectBytes.Length);
        }

        return outputMs.ToArray();
    }

    /// <summary>Перевантаження без явного codeName — використовує вбудований за замовчуванням.</summary>
    public static byte[] AddVbaProject(byte[] xlsxBytes, byte[] vbaProjectBytes) =>
        AddVbaProject(xlsxBytes, vbaProjectBytes, DefaultWorkbookCodeName);

    private static string ReadEntryText(ZipArchiveEntry entry)
    {
        using var stream = entry.Open();
        using var reader = new StreamReader(stream, System.Text.Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static void WriteEntryText(ZipArchive archive, string entryName, string content)
    {
        var entry = archive.CreateEntry(entryName, CompressionLevel.Optimal);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, new System.Text.UTF8Encoding(false));
        writer.Write(content);
    }

    private static void CopyEntry(ZipArchiveEntry sourceEntry, ZipArchive destArchive)
    {
        var destEntry = destArchive.CreateEntry(sourceEntry.FullName, CompressionLevel.Optimal);
        using var sourceStream = sourceEntry.Open();
        using var destStream = destEntry.Open();
        sourceStream.CopyTo(destStream);
    }

    private static string SetWorkbookCodeName(string xml, string codeName)
    {
        var doc = XDocument.Parse(xml);
        var root = doc.Root!;
        XName workbookPrName = XName.Get("workbookPr", MainNs);

        var workbookPr = root.Element(workbookPrName);
        if (workbookPr == null)
        {
            workbookPr = new XElement(workbookPrName);
            root.AddFirst(workbookPr);
        }

        workbookPr.SetAttributeValue("codeName", codeName);

        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + doc.Root!.ToString(SaveOptions.DisableFormatting);
    }

    private static string UpdateContentTypes(string xml)
    {
        var doc = XDocument.Parse(xml);
        var root = doc.Root!;
        XName overrideName = XName.Get("Override", ContentTypesNs);

        root.Elements(overrideName)
            .Where(e => (string?)e.Attribute("PartName") == "/xl/workbook.xml")
            .ToList()
            .ForEach(e => e.Remove());

        root.Add(new XElement(overrideName,
            new XAttribute("PartName", "/xl/workbook.xml"),
            new XAttribute("ContentType", MacroWorkbookContentType)));

        bool hasVbaDeclared = root.Elements(overrideName)
            .Any(e => (string?)e.Attribute("PartName") == "/xl/vbaProject.bin");

        if (!hasVbaDeclared)
        {
            root.Add(new XElement(overrideName,
                new XAttribute("PartName", "/xl/vbaProject.bin"),
                new XAttribute("ContentType", VbaContentType)));
        }

        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + doc.Root!.ToString(SaveOptions.DisableFormatting);
    }

    private static string AddVbaRelationship(string xml)
    {
        var doc = XDocument.Parse(xml);
        var root = doc.Root!;
        XName relName = XName.Get("Relationship", RelsNs);

        bool exists = root.Elements(relName).Any(e => (string?)e.Attribute("Type") == VbaRelType);
        if (!exists)
        {
            var existingIds = root.Elements(relName)
                .Select(e => (string?)e.Attribute("Id"))
                .Where(id => id != null)
                .ToHashSet();

            int n = 1000;
            string newId;
            do { newId = "rIdVba" + n; n++; } while (existingIds.Contains(newId));

            root.Add(new XElement(relName,
                new XAttribute("Id", newId),
                new XAttribute("Type", VbaRelType),
                new XAttribute("Target", "vbaProject.bin")));
        }

        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + doc.Root!.ToString(SaveOptions.DisableFormatting);
    }
}