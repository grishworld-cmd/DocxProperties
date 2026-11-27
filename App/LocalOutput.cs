using System;
using System.IO;

namespace DocxProperties;

/// <summary>Publishes a finished local copy without replacing an existing path.</summary>
internal static class LocalOutput
{
    /// <summary>Moves same-directory staging into place, trying a new name after a collision.</summary>
    internal static string PublishUnique(string stage, string folder, string stem, string label, string extension)
    {
        if (stem.Length > 150)
        {
            int limit = char.IsHighSurrogate(stem[149]) ? 149 : 150;
            stem = stem.Substring(0, limit).TrimEnd();
        }
        for (int i = 1; i < 10000; i++)
        {
            string suffix = i == 1 ? "" : $" ({i})";
            string path = Path.Combine(folder, $"{stem}{label}{suffix}{extension}");
            try
            {
                File.Move(stage, path);
                return path;
            }
            catch (IOException) when (File.Exists(path) || Directory.Exists(path)) { }
        }
        throw new IOException("同名输出文件过多，请选择其他目录。");
    }

    /// <summary>Best-effort cleanup of a file owned by this processing operation.</summary>
    internal static void RemoveCreatedFile(string path)
    {
        try { File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
