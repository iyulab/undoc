using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Undoc;

/// <summary>
/// Exception thrown when an undoc operation fails.
/// </summary>
public class UndocException : Exception
{
    /// <summary>
    /// Why the call failed — lets a caller branch on the reason (report a damaged file
    /// on <see cref="UndocErrorKind.ZipArchive"/>, an unsupported input on
    /// <see cref="UndocErrorKind.UnsupportedFormat"/>) without matching on
    /// <see cref="Exception.Message"/>.
    /// </summary>
    /// <remarks>
    /// <see cref="UndocErrorKind.Other"/> when the failure did not come from the native
    /// library and so carries no classification. Never
    /// <see cref="UndocErrorKind.None"/>, which means success — a thrown exception is
    /// not a success.
    /// </remarks>
    public UndocErrorKind Kind { get; }

    /// <summary>
    /// Initialize an undoc exception with a native or wrapper error message.
    /// </summary>
    /// <param name="message">The error message.</param>
    public UndocException(string message) : this(message, UndocErrorKind.Other) { }

    /// <summary>
    /// Initialize an undoc exception with a message and the reason the call failed.
    /// </summary>
    /// <param name="message">The error message.</param>
    /// <param name="kind">Why the call failed.</param>
    public UndocException(string message, UndocErrorKind kind) : base(message)
    {
        Kind = kind;
    }

    /// <summary>
    /// Initialize an undoc exception with a message and an inner exception.
    /// </summary>
    /// <param name="message">The error message.</param>
    /// <param name="innerException">The underlying exception.</param>
    public UndocException(string message, Exception innerException) : base(message, innerException)
    {
        Kind = UndocErrorKind.Other;
    }
}

/// <summary>
/// How a table with merged cells, which Markdown cannot express, is written.
/// </summary>
public enum TableFallback
{
    /// <summary>A Markdown table with the merges flattened (the default).</summary>
    Markdown,

    /// <summary>An HTML table that keeps rowspan and colspan.</summary>
    Html,

    /// <summary>A Markdown table with a merged cell's text in every cell it spans.</summary>
    Repeat,
}

/// <summary>
/// The configurations of the cleanup pipeline run over the rendered Markdown.
/// </summary>
public enum CleanupPreset
{
    /// <summary>Normalization only.</summary>
    Minimal,

    /// <summary>Every stage.</summary>
    Standard,

    /// <summary>Every stage, removing headers and footers more eagerly.</summary>
    Aggressive,
}

/// <summary>
/// How tracked changes (insertions and deletions) are rendered.
/// </summary>
public enum RevisionHandling
{
    /// <summary>The final text, every change accepted (the default).</summary>
    AcceptAll,

    /// <summary>The original text, every change rejected.</summary>
    RejectAll,

    /// <summary>Insertions and deletions both shown, with markup.</summary>
    ShowMarkup,
}

/// <summary>
/// Markers written at slide and sheet boundaries.
/// </summary>
public enum SectionMarkerStyle
{
    /// <summary>No markers (the default).</summary>
    None,

    /// <summary>A <c>&lt;!-- slide N: Name --&gt;</c> / <c>&lt;!-- sheet N: Name --&gt;</c> comment.</summary>
    Comment,
}

/// <summary>
/// Options for markdown rendering. Every property reaches the native library, and the
/// defaults are the library's own.
/// </summary>
/// <remarks>
/// A value the library cannot honour — a <see cref="MaxHeadingLevel"/> outside 1-6, a
/// <see cref="ListMarker"/> it cannot write — throws <see cref="UndocException"/> with
/// <see cref="UndocErrorKind.InvalidArgument"/>.
/// </remarks>
public class MarkdownOptions
{
    /// <summary>
    /// Include YAML frontmatter with document metadata.
    /// </summary>
    public bool IncludeFrontmatter { get; set; } = false;

    /// <summary>
    /// Escape special markdown characters, so text that reads as Markdown syntax stays text.
    /// Default: <see langword="true"/>, as in the Rust API.
    /// </summary>
    public bool EscapeSpecialChars { get; set; } = true;

    /// <summary>
    /// A blank line after each paragraph. Default: <see langword="true"/>.
    /// </summary>
    public bool ParagraphSpacing { get; set; } = true;

    /// <summary>
    /// Apply the lossless, idempotent markdown shape-refinement pass (table
    /// shape, ordered-list numbering, link/image paths, frontmatter, section
    /// anchors) after rendering. Default: <see langword="false"/>.
    /// </summary>
    public bool Refine { get; set; } = false;

    /// <summary>Prefix of the image paths written. Default: empty.</summary>
    public string ImagePathPrefix { get; set; } = "";

    /// <summary>Write <c>![alt](path)</c> references for the images. Default: <see langword="true"/>.</summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>How a table with merged cells is written. Default: <see cref="Undoc.TableFallback.Markdown"/>.</summary>
    public TableFallback TableFallback { get; set; } = TableFallback.Markdown;

    /// <summary>The deepest heading level written (1-6); deeper headings take this level. Default: 4.</summary>
    public int MaxHeadingLevel { get; set; } = 4;

    /// <summary>Keep line breaks inside paragraphs. Default: <see langword="false"/>.</summary>
    public bool PreserveLineBreaks { get; set; } = false;

    /// <summary>Keep empty paragraphs as blank lines. Default: <see langword="false"/>.</summary>
    public bool IncludeEmptyParagraphs { get; set; } = false;

    /// <summary>The character that marks an unordered list item. Default: <c>'-'</c>.</summary>
    public char ListMarker { get; set; } = '-';

    /// <summary>The cleanup run over the output, or <see langword="null"/> for none (the default).</summary>
    public CleanupPreset? Cleanup { get; set; }

    /// <summary>How tracked changes are rendered. Default: <see cref="Undoc.RevisionHandling.AcceptAll"/>.</summary>
    public RevisionHandling RevisionHandling { get; set; } = RevisionHandling.AcceptAll;

    /// <summary>Drop bold or italic that covers a whole heading or header cell. Default: <see langword="true"/>.</summary>
    public bool StripRedundantEmphasisInHeadings { get; set; } = true;

    /// <summary>Write <c>---</c> for hard page breaks. Default: <see langword="false"/>.</summary>
    public bool EmitPageBreaks { get; set; } = false;

    /// <summary>Render DOCX section headers and footers. Default: <see langword="false"/>.</summary>
    public bool IncludeHeadersFooters { get; set; } = false;

    /// <summary>
    /// Write the comments people left on the document: on a Word document's text as footnotes, on
    /// a worksheet's cell after its text, on a slide after the slide. Default: <see langword="true"/>.
    /// </summary>
    public bool IncludeComments { get; set; } = true;

    /// <summary>
    /// Render hidden text, sheets and slides like the rest. Default: <see langword="false"/> —
    /// they are left out, and <see cref="UndocDocument.GetHiddenContent"/> says how much that was.
    /// </summary>
    public bool IncludeHidden { get; set; } = false;

    /// <summary>A 1×1 table of emphasized text as a blockquote. Default: <see langword="false"/>.</summary>
    public bool CalloutBlockquote { get; set; } = false;

    /// <summary>Markers at slide and sheet boundaries. Default: <see cref="SectionMarkerStyle.None"/>.</summary>
    public SectionMarkerStyle SectionMarkers { get; set; } = SectionMarkerStyle.None;

    /// <summary>
    /// The options as <c>undoc_to_markdown_with_options</c> reads them — every property.
    /// </summary>
    internal string ToJson() =>
        JsonSerializer.Serialize(
            new RenderOptionsJson(
                IncludeFrontmatter,
                EscapeSpecialChars,
                ParagraphSpacing,
                Refine,
                ImagePathPrefix,
                IncludeImages,
                TableFallback switch
                {
                    TableFallback.Markdown => "markdown",
                    TableFallback.Html => "html",
                    TableFallback.Repeat => "repeat",
                    _ => throw new ArgumentOutOfRangeException(nameof(TableFallback)),
                },
                MaxHeadingLevel,
                PreserveLineBreaks,
                IncludeEmptyParagraphs,
                ListMarker.ToString(),
                Cleanup switch
                {
                    null => "none",
                    CleanupPreset.Minimal => "minimal",
                    CleanupPreset.Standard => "standard",
                    CleanupPreset.Aggressive => "aggressive",
                    _ => throw new ArgumentOutOfRangeException(nameof(Cleanup)),
                },
                RevisionHandling switch
                {
                    RevisionHandling.AcceptAll => "accept_all",
                    RevisionHandling.RejectAll => "reject_all",
                    RevisionHandling.ShowMarkup => "show_markup",
                    _ => throw new ArgumentOutOfRangeException(nameof(RevisionHandling)),
                },
                StripRedundantEmphasisInHeadings,
                EmitPageBreaks,
                IncludeHeadersFooters,
                IncludeComments,
                IncludeHidden,
                CalloutBlockquote,
                SectionMarkers switch
                {
                    SectionMarkerStyle.None => "none",
                    SectionMarkerStyle.Comment => "comment",
                    _ => throw new ArgumentOutOfRangeException(nameof(SectionMarkers)),
                }),
            UndocJsonContext.Default.RenderOptionsJson);
}

/// <summary>
/// The JSON object <c>undoc_to_markdown_with_options</c> reads.
/// </summary>
internal sealed record RenderOptionsJson(
    [property: JsonPropertyName("include_frontmatter")] bool IncludeFrontmatter,
    [property: JsonPropertyName("escape_special_chars")] bool EscapeSpecialChars,
    [property: JsonPropertyName("paragraph_spacing")] bool ParagraphSpacing,
    [property: JsonPropertyName("refine")] bool Refine,
    [property: JsonPropertyName("image_path_prefix")] string ImagePathPrefix,
    [property: JsonPropertyName("include_images")] bool IncludeImages,
    [property: JsonPropertyName("table_fallback")] string TableFallback,
    [property: JsonPropertyName("max_heading_level")] int MaxHeadingLevel,
    [property: JsonPropertyName("preserve_line_breaks")] bool PreserveLineBreaks,
    [property: JsonPropertyName("include_empty_paragraphs")] bool IncludeEmptyParagraphs,
    [property: JsonPropertyName("list_marker")] string ListMarker,
    [property: JsonPropertyName("cleanup_preset")] string CleanupPreset,
    [property: JsonPropertyName("revision_handling")] string RevisionHandling,
    [property: JsonPropertyName("strip_redundant_emphasis_in_headings")] bool StripRedundantEmphasisInHeadings,
    [property: JsonPropertyName("emit_page_breaks")] bool EmitPageBreaks,
    [property: JsonPropertyName("include_headers_footers")] bool IncludeHeadersFooters,
    [property: JsonPropertyName("include_comments")] bool IncludeComments,
    [property: JsonPropertyName("include_hidden")] bool IncludeHidden,
    [property: JsonPropertyName("callout_blockquote")] bool CalloutBlockquote,
    [property: JsonPropertyName("section_markers")] string SectionMarkers);

/// <summary>
/// Represents a parsed Office document.
/// </summary>
/// <remarks>
/// This class provides methods to extract content from DOCX, XLSX, and PPTX
/// documents in various formats (Markdown, plain text, JSON).
/// </remarks>
public class UndocDocument : IDisposable
{
    private IntPtr _handle;
    private bool _disposed;

    private UndocDocument(IntPtr handle)
    {
        _handle = handle;
    }

    /// <summary>
    /// Get the undoc library version.
    /// </summary>
    public static string Version
    {
        get
        {
            var ptr = NativeMethods.undoc_version();
            return ptr == IntPtr.Zero ? "unknown" : PtrToStringUtf8(ptr);
        }
    }

    /// <summary>
    /// Parse a document from a file path.
    /// </summary>
    /// <param name="path">Path to the document file</param>
    /// <returns>Parsed document</returns>
    /// <exception cref="UndocException">If parsing fails</exception>
    /// <exception cref="FileNotFoundException">If file doesn't exist</exception>
    public static UndocDocument ParseFile(string path)
    {
        if (!System.IO.File.Exists(path))
            throw new System.IO.FileNotFoundException($"File not found: {path}", path);

        var handle = NativeMethods.undoc_parse_file(path);
        if (handle == IntPtr.Zero)
            throw NativeFailure($"Failed to parse {path}");

        return new UndocDocument(handle);
    }

    /// <summary>
    /// Parse a document from a byte array.
    /// </summary>
    /// <param name="data">Document content as bytes</param>
    /// <returns>Parsed document</returns>
    /// <exception cref="UndocException">If parsing fails</exception>
    public static UndocDocument ParseBytes(byte[] data)
    {
        var dataPtr = Marshal.AllocHGlobal(data.Length);
        try
        {
            Marshal.Copy(data, 0, dataPtr, data.Length);
            var handle = NativeMethods.undoc_parse_bytes(dataPtr, (UIntPtr)data.Length);
            if (handle == IntPtr.Zero)
                throw NativeFailure("Failed to parse bytes");

            return new UndocDocument(handle);
        }
        finally
        {
            Marshal.FreeHGlobal(dataPtr);
        }
    }

    /// <summary>
    /// Convert the document to Markdown.
    /// </summary>
    /// <param name="options">Optional rendering options</param>
    /// <returns>Markdown string</returns>
    public string ToMarkdown(MarkdownOptions? options = null)
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_to_markdown_with_options(
            _handle, (options ?? new MarkdownOptions()).ToJson());
        if (ptr == IntPtr.Zero)
            throw NativeFailure("Failed to convert to markdown");

        return CopyAndFreeNativeUtf8String(ptr, NativeMethods.undoc_free_string);
    }

    /// <summary>
    /// Convert the document to plain text.
    /// </summary>
    /// <returns>Plain text string</returns>
    public string ToText()
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_to_text(_handle);
        if (ptr == IntPtr.Zero)
            throw NativeFailure("Failed to convert to text");

        return CopyAndFreeNativeUtf8String(ptr, NativeMethods.undoc_free_string);
    }

    /// <summary>
    /// Convert the document to JSON.
    /// </summary>
    /// <param name="compact">Use compact JSON format</param>
    /// <returns>JSON string</returns>
    public string ToJson(bool compact = false)
    {
        ThrowIfDisposed();
        int format = compact ? NativeMethods.UNDOC_JSON_COMPACT : NativeMethods.UNDOC_JSON_PRETTY;
        var ptr = NativeMethods.undoc_to_json(_handle, format);
        if (ptr == IntPtr.Zero)
            throw NativeFailure("Failed to convert to JSON");

        return CopyAndFreeNativeUtf8String(ptr, NativeMethods.undoc_free_string);
    }

    /// <summary>
    /// Get plain text content (faster than ToText for simple extraction).
    /// </summary>
    /// <returns>Plain text string</returns>
    public string PlainText()
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_plain_text(_handle);
        return CopyAndFreeRequiredNativeUtf8String(
            ptr,
            "Failed to get plain text",
            NativeFailure,
            NativeMethods.undoc_free_string);
    }

    /// <summary>
    /// Get the number of sections in the document.
    /// </summary>
    public int SectionCount
    {
        get
        {
            ThrowIfDisposed();
            var count = NativeMethods.undoc_section_count(_handle);
            if (count < 0)
                throw NativeFailure("Failed to get section count");
            return count;
        }
    }

    /// <summary>
    /// Get the number of resources in the document.
    /// </summary>
    public int ResourceCount
    {
        get
        {
            ThrowIfDisposed();
            var count = NativeMethods.undoc_resource_count(_handle);
            if (count < 0)
                throw NativeFailure("Failed to get resource count");
            return count;
        }
    }

    /// <summary>
    /// Get the document title, if set.
    /// </summary>
    public string? Title
    {
        get
        {
            ThrowIfDisposed();
            var ptr = NativeMethods.undoc_get_title(_handle);
            if (ptr == IntPtr.Zero)
                return null;

            return CopyAndFreeNativeUtf8String(ptr, NativeMethods.undoc_free_string);
        }
    }

    /// <summary>
    /// Get the document author, if set.
    /// </summary>
    public string? Author
    {
        get
        {
            ThrowIfDisposed();
            var ptr = NativeMethods.undoc_get_author(_handle);
            if (ptr == IntPtr.Zero)
                return null;

            return CopyAndFreeNativeUtf8String(ptr, NativeMethods.undoc_free_string);
        }
    }

    /// <summary>
    /// Get every table of the document as delimited text, in reading order.
    /// </summary>
    /// <remarks>
    /// Each table is CSV (RFC 4180), or tab-separated when <paramref name="tsv"/> is true: a
    /// merged cell's text is in its top-left position and the positions it covers are empty,
    /// so every record has the same number of fields; records end with CRLF. A table nested
    /// in a cell is a table of its own, right after the one that holds it. Hidden sheets,
    /// slides and text are left out.
    /// </remarks>
    /// <param name="tsv">Tab-separated instead of comma-separated.</param>
    /// <returns>The tables with their section and place in it; empty when there are none.</returns>
    public IReadOnlyList<TableText> GetTables(bool tsv = false)
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_tables(_handle, tsv ? 1 : 0);
        var json = CopyAndFreeRequiredNativeUtf8String(
            ptr,
            "Failed to get tables",
            NativeFailure,
            NativeMethods.undoc_free_string);
        return JsonSerializer.Deserialize(json, UndocJsonContext.Default.TableTextArray)
            ?? throw new UndocException("Failed to deserialize tables");
    }

    /// <summary>
    /// How much of the document is hidden: what Markdown, text and tables leave out.
    /// </summary>
    /// <remarks>
    /// <see cref="MarkdownOptions.IncludeHidden"/> keeps it in Markdown, and
    /// <see cref="ToJson"/> always has it, marked.
    /// </remarks>
    public HiddenContent GetHiddenContent()
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_hidden_content(_handle);
        var json = CopyAndFreeRequiredNativeUtf8String(
            ptr,
            "Failed to get hidden content",
            NativeFailure,
            NativeMethods.undoc_free_string);
        return JsonSerializer.Deserialize(json, UndocJsonContext.Default.HiddenContent)
            ?? throw new UndocException("Failed to deserialize hidden content");
    }

    /// <summary>
    /// What the output leaves out: the hidden sheets, slides, text and pictures, and the charts and
    /// other objects that were not read.
    /// </summary>
    /// <returns>
    /// One entry to each reason and unit; none when nothing is known to be missing. The output is
    /// incomplete when an entry's <see cref="Omission.Lost"/> is set.
    /// </returns>
    public Omission[] GetOmissions()
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_omissions(_handle);
        var json = CopyAndFreeRequiredNativeUtf8String(
            ptr,
            "Failed to get omissions",
            NativeFailure,
            NativeMethods.undoc_free_string);
        return JsonSerializer.Deserialize(json, UndocJsonContext.Default.OmissionArray)
            ?? throw new UndocException("Failed to deserialize omissions");
    }

    /// <summary>
    /// Get list of resource IDs in the document.
    /// </summary>
    /// <returns>Array of resource ID strings</returns>
    public string[] GetResourceIds()
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_get_resource_ids(_handle);
        return ParseResourceIdsFromNativeJson(ptr, NativeFailure, NativeMethods.undoc_free_string);
    }

    /// <summary>
    /// Get metadata for a resource.
    /// </summary>
    /// <param name="resourceId">The resource ID</param>
    /// <returns>Resource metadata as JSON, or null if not found</returns>
    public JsonDocument? GetResourceInfo(string resourceId)
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_get_resource_info(_handle, resourceId);
        if (ptr == IntPtr.Zero)
            return null;

        var json = CopyAndFreeNativeUtf8String(ptr, NativeMethods.undoc_free_string);
        return JsonDocument.Parse(json);
    }

    /// <summary>
    /// Get binary data for a resource.
    /// </summary>
    /// <param name="resourceId">The resource ID</param>
    /// <returns>Resource data as bytes, or null if not found</returns>
    public byte[]? GetResourceData(string resourceId)
    {
        ThrowIfDisposed();
        var ptr = NativeMethods.undoc_get_resource_data(_handle, resourceId, out var length);
        if (ptr == IntPtr.Zero)
            return null;

        try
        {
            var data = new byte[(int)length];
            Marshal.Copy(ptr, data, 0, data.Length);
            return data;
        }
        finally
        {
            NativeMethods.undoc_free_bytes(ptr, length);
        }
    }

    /// <summary>
    /// Render a section to a PNG. A section of a presentation is a slide; it is painted from
    /// the package this document was parsed from, without reading the file again.
    /// </summary>
    /// <remarks>
    /// Anything the renderer cannot paint yet (charts, embedded objects and other graphic frames, custom
    /// geometry, pictures other than PNG and JPEG, text no face covers) is left out and
    /// counted in <see cref="RenderedSection.Gaps"/>; the rest of the slide is painted.
    /// </remarks>
    /// <param name="index">Section index (0-based), in presentation order.</param>
    /// <param name="options">Resolution and fonts; <c>null</c> for 150 dpi with the system's fonts.</param>
    /// <exception cref="UndocException">
    /// <see cref="UndocErrorKind.SectionOutOfRange"/> for a section the document does not have;
    /// <see cref="UndocErrorKind.UnsupportedFormat"/> for a document that is not a .pptx
    /// presentation; <see cref="UndocErrorKind.Render"/> for a resolution it cannot draw.
    /// </exception>
    public RenderedSection RenderSection(int index, RenderSectionOptions? options = null)
    {
        ThrowIfDisposed();
        options ??= new RenderSectionOptions();
        var json = JsonSerializer.Serialize(
            new RenderOptionsPayload
            {
                Dpi = options.Dpi,
                FontDirs = options.FontDirectories,
                SystemFonts = options.SystemFonts,
            },
            UndocJsonContext.Default.RenderOptionsPayload);
        var ptr = NativeMethods.undoc_render_section(_handle, index, json, out var length, out var info);
        if (ptr == IntPtr.Zero)
            throw NativeFailure($"Failed to render section {index}");

        try
        {
            var png = new byte[(int)length];
            Marshal.Copy(ptr, png, 0, png.Length);
            var report = info == IntPtr.Zero
                ? null
                : JsonSerializer.Deserialize(PtrToStringUtf8(info), UndocJsonContext.Default.RenderInfoPayload);
            if (report is null)
                throw new UndocException("Failed to read the render report");
            return new RenderedSection
            {
                Png = png,
                Width = report.Width,
                Height = report.Height,
                Gaps = report.Gaps,
                SubstitutedTextRuns = report.SubstitutedTextRuns,
            };
        }
        finally
        {
            NativeMethods.undoc_free_bytes(ptr, length);
            if (info != IntPtr.Zero)
                NativeMethods.undoc_free_string(info);
        }
    }

    private static string GetLastError()
    {
        var ptr = NativeMethods.undoc_last_error();
        if (ptr == IntPtr.Zero)
            return "Unknown error";
        return PtrToStringUtf8(ptr);
    }

    /// <summary>
    /// Read the native classification of the last failure.
    /// </summary>
    /// <remarks>
    /// An unrecognised number is passed through unchanged rather than folded into
    /// <see cref="UndocErrorKind.Other"/>, so a newer native library stays usable and
    /// the raw value survives in logs. Zero is the one value that cannot stand: we are
    /// building a failure, and zero means success.
    /// </remarks>
    private static UndocErrorKind GetLastErrorKind()
    {
        var kind = NativeMethods.undoc_last_error_kind();
        return kind == (int)UndocErrorKind.None ? UndocErrorKind.Other : (UndocErrorKind)kind;
    }

    /// <summary>
    /// Build the exception for a failed native call, carrying both its message and its
    /// classification.
    /// </summary>
    /// <remarks>
    /// Every native failure goes through here so that no throw site can quietly drop
    /// the classification and leave the caller with <see cref="UndocErrorKind.Other"/>.
    /// </remarks>
    internal static UndocException NativeFailure(string operation) =>
        new UndocException($"{operation}: {GetLastError()}", GetLastErrorKind());

    internal static string CopyAndFreeNativeUtf8String(IntPtr ptr, Action<IntPtr> free)
    {
        if (ptr == IntPtr.Zero)
            return string.Empty;

        try
        {
            return PtrToStringUtf8(ptr);
        }
        finally
        {
            free(ptr);
        }
    }

    /// <remarks>
    /// Takes a factory that builds the whole exception rather than just its message, so
    /// the failure classification travels with it — a message-only seam would silently
    /// downgrade every failure routed through here to
    /// <see cref="UndocErrorKind.Other"/>.
    /// </remarks>
    internal static string CopyAndFreeRequiredNativeUtf8String(
        IntPtr ptr,
        string operation,
        Func<string, UndocException> nativeFailure,
        Action<IntPtr> free)
    {
        if (ptr == IntPtr.Zero)
            throw nativeFailure(operation);

        return CopyAndFreeNativeUtf8String(ptr, free);
    }

    internal static string[] ParseResourceIdsFromNativeJson(
        IntPtr ptr,
        Func<string, UndocException> nativeFailure,
        Action<IntPtr> free)
    {
        var json = CopyAndFreeRequiredNativeUtf8String(
            ptr,
            "Failed to get resource IDs",
            nativeFailure,
            free);
        return JsonSerializer.Deserialize(json, UndocJsonContext.Default.StringArray) ?? Array.Empty<string>();
    }

    internal static string PtrToStringUtf8(IntPtr ptr)
    {
        if (ptr == IntPtr.Zero)
            return string.Empty;

        // Find null terminator
        int len = 0;
        while (Marshal.ReadByte(ptr, len) != 0)
            len++;

        if (len == 0)
            return string.Empty;

        byte[] buffer = new byte[len];
        Marshal.Copy(ptr, buffer, 0, len);
        return Encoding.UTF8.GetString(buffer);
    }

    private void ThrowIfDisposed()
    {
        if (_disposed)
            throw new ObjectDisposedException(nameof(UndocDocument));
    }

    /// <summary>
    /// Release the native document handle.
    /// </summary>
    public void Dispose()
    {
        Dispose(true);
        GC.SuppressFinalize(this);
    }

    /// <summary>
    /// Release managed and unmanaged resources associated with this document.
    /// </summary>
    /// <param name="disposing">
    /// True when called from <see cref="Dispose()"/>; false when called from the finalizer.
    /// </param>
    protected virtual void Dispose(bool disposing)
    {
        if (!_disposed)
        {
            if (_handle != IntPtr.Zero)
            {
                NativeMethods.undoc_free_document(_handle);
                _handle = IntPtr.Zero;
            }
            _disposed = true;
        }
    }

    /// <summary>
    /// Finalizer for releasing the native document handle if <see cref="Dispose()"/> was not called.
    /// </summary>
    ~UndocDocument()
    {
        Dispose(false);
    }
}
