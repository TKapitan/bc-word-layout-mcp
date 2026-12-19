using System.Text.Json;
using System.Text.Json.Serialization;
using ModelContextProtocol;

namespace BcWordLayout.McpHost;

/// <summary>
/// The one set of serializer options for everything this server exchanges as JSON with an agent: the SDK binds
/// tool arguments and serializes every returned <see cref="ToolResponse"/> with it (passed to
/// <c>WithToolsFromAssembly</c> in <see cref="ToolCallBoundary.WithBcWordLayoutTools"/>), and the places that
/// build an envelope's text themselves (<see cref="ToolCallBoundary"/>'s binding-failure envelopes,
/// <c>render_preview_pages</c>) use it too, so all of them produce the same shape.
/// </summary>
/// <remarks>
/// It is <see cref="McpJsonUtilities.DefaultOptions"/> (camelCase names, the SDK's type resolvers) plus one
/// setting the envelope contract needs: members that would be <c>null</c> are omitted, never sent as
/// <c>null</c> (a success has no <c>error</c> key, a failure no <c>data</c> key, an absent optional field is
/// simply missing; documented in the skill's §3). <c>ModelContextProtocol</c> up to 2.4.0 omitted nulls in
/// its defaults; 2.4.1 writes them (csharp-sdk #2067), which would have added <c>"error":null</c> to every
/// success and <c>"data":null</c> to every failure. Setting it here keeps the shape independent of the
/// SDK's default.
/// </remarks>
internal static class ToolJson
{
    internal static readonly JsonSerializerOptions Options = Create();

    private static JsonSerializerOptions Create()
    {
        var options = new JsonSerializerOptions(McpJsonUtilities.DefaultOptions)
        {
            DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        };
        options.MakeReadOnly();
        return options;
    }
}
