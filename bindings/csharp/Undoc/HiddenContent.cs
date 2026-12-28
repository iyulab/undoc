using System.Text.Json.Serialization;

namespace Undoc;

/// <summary>
/// How much of a document is hidden — see <see cref="UndocDocument.GetHiddenContent"/>.
/// </summary>
public sealed class HiddenContent
{
    /// <summary>Hidden sheets or slides. What they hold is not counted again below.</summary>
    [JsonPropertyName("sections")]
    public int Sections { get; init; }

    /// <summary>Characters of hidden text in the sections that are shown.</summary>
    [JsonPropertyName("characters")]
    public long Characters { get; init; }

    /// <summary>Pictures standing in hidden text, in the sections that are shown.</summary>
    [JsonPropertyName("images")]
    public int Images { get; init; }

    /// <summary>
    /// Rows hidden or folded away in the sheets that are shown. They are written with the rest.
    /// </summary>
    [JsonPropertyName("rows")]
    public int Rows { get; init; }

    /// <summary>
    /// Rows a filter leaves out of view in the sheets that are shown. They are written with the rest.
    /// </summary>
    [JsonPropertyName("filtered_rows")]
    public int FilteredRows { get; init; }

    /// <summary>
    /// Hidden columns in the sheets that are shown. They are written with the rest.
    /// </summary>
    [JsonPropertyName("columns")]
    public int Columns { get; init; }

    /// <summary>Whether nothing is hidden.</summary>
    [JsonIgnore]
    public bool IsEmpty => Sections == 0 && Characters == 0 && Images == 0
        && Rows == 0 && FilteredRows == 0 && Columns == 0;
}
