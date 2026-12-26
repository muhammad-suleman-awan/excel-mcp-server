using ClosedXML.Excel;
using ModelContextProtocol;

namespace ExcelMcpServer;

/// <summary>Opens workbooks from one allowed folder, and keeps the last one in memory.</summary>
public sealed class WorkbookStore(string rootFolder) : IDisposable
{
    private static readonly string[] Extensions = [".xlsx", ".xlsm"];

    private readonly string _root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(rootFolder));
    private readonly Lock _lock = new();
    private XLWorkbook? _workbook;
    private (string Path, DateTime Modified, long Size) _key;

    public IReadOnlyList<string> List() =>
        Directory.EnumerateFiles(_root, "*", new EnumerationOptions
            {
                RecurseSubdirectories = true,
                IgnoreInaccessible = true,
                AttributesToSkip = FileAttributes.Hidden | FileAttributes.System | FileAttributes.ReparsePoint
            })
            .Where(file => IsWorkbook(file) && !Path.GetFileName(file).StartsWith("~$"))
            .Select(file => Path.GetRelativePath(_root, file))
            .Order(StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>Runs <paramref name="read"/> on a workbook. ClosedXML is not thread-safe, so calls take turns.</summary>
    public T Read<T>(string path, Func<IXLWorkbook, T> read)
    {
        var fullPath = Resolve(path);
        lock (_lock)
        {
            return read(Open(fullPath));
        }
    }

    private XLWorkbook Open(string fullPath)
    {
        var info = new FileInfo(fullPath);
        var key = (fullPath, info.LastWriteTimeUtc, info.Length);
        if (_workbook is not null && _key == key) return _workbook;

        _workbook?.Dispose();
        _workbook = null;
        try
        {
            // ReadWrite sharing lets the file be read while it is open in Excel.
            using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            _workbook = new XLWorkbook(stream);
        }
        catch (Exception e)
        {
            throw new McpException($"Could not open '{Path.GetFileName(fullPath)}': {e.Message}", e);
        }
        _key = key;
        return _workbook;
    }

    private string Resolve(string path)
    {
        var fullPath = Path.GetFullPath(Path.Combine(_root, path));
        if (!IsInsideRoot(fullPath)) throw new McpException("That path is outside the allowed folder.");
        if (!IsWorkbook(fullPath)) throw new McpException("Only .xlsx and .xlsm files are supported.");
        if (!File.Exists(fullPath)) throw new McpException($"Workbook '{path}' was not found. Use list_workbooks to see what is available.");
        if (HasLink(fullPath)) throw new McpException("Linked files and folders are not allowed.");
        return fullPath;
    }

    private bool IsInsideRoot(string fullPath) =>
        fullPath.StartsWith(Path.EndsInDirectorySeparator(_root) ? _root : _root + Path.DirectorySeparatorChar,
            OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);

    // A link inside the folder could point outside it, so check the file and each folder up to the root.
    private bool HasLink(string fullPath)
    {
        for (var current = fullPath; current is not null && IsInsideRoot(current); current = Path.GetDirectoryName(current))
        {
            if (File.GetAttributes(current).HasFlag(FileAttributes.ReparsePoint)) return true;
        }
        return false;
    }

    private static bool IsWorkbook(string path) =>
        Extensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase);

    public void Dispose() => _workbook?.Dispose();
}
