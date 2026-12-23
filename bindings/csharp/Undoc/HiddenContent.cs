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

    /// <summary>Whether nothing is hidden.</summary>
    [JsonIgnore]
    public bool IsEmpty => Sections == 0 && Characters == 0 && Images == 0;
}
