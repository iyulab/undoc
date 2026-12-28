using System.Text.Json.Serialization;

namespace Undoc;

/// <summary>
/// Source-generated serialization metadata for every type the binding exchanges with the
/// native library as JSON. Using it instead of reflection keeps the binding working in
/// trimmed, Native AOT, and other apps that disable reflection-based serialization.
/// </summary>
[JsonSerializable(typeof(string[]))]
[JsonSerializable(typeof(Omission[]))]
[JsonSerializable(typeof(TableText[]))]
[JsonSerializable(typeof(HiddenContent))]
[JsonSerializable(typeof(RenderInfoPayload))]
[JsonSerializable(typeof(RenderOptionsPayload))]
[JsonSerializable(typeof(RenderOptionsJson))]
internal sealed partial class UndocJsonContext : JsonSerializerContext
{
}
