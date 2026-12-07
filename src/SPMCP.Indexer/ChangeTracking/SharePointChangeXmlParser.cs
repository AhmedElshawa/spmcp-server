using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace SPMCP.Indexer.ChangeTracking;

/// <summary>
/// Parses the ADO-rowset XML returned by GetListItemChangesSinceToken. This is the only SharePoint
/// REST endpoint used by this codebase that returns raw XML instead of application/json;odata=verbose
/// JSON, so this parser is intentionally independent of SharePointClient/SharePointService's JSON
/// helpers.
///
/// Verified against the lab SharePoint Server environment for: a no-change response (unchanged
/// LastChangeToken, no rows, no deletion events), a single document addition (lookup-style
/// ows_FileLeafRef value "25;#Test Document for crawl.docx"), and a single document deletion
/// (a bare &lt;Id ChangeType="Delete" UniqueId="{...}"&gt;25&lt;/Id&gt; event with no corresponding row).
/// ows_FileRef is assumed (not independently live-confirmed) to use the identical "id;#value"
/// lookup-style serialization as ows_FileLeafRef, per documented SharePoint CAML rowset behavior,
/// and is stripped the same way; if a live response ever shows otherwise this must be revisited.
/// Modification, rename, move, and multi-page pagination response shapes were NOT independently
/// live-validated; this parser's handling of those cases is a best-effort implementation based on
/// documented SharePoint change-log semantics and must be confirmed against a live response before
/// being fully trusted (see docs/INCREMENTAL_CRAWL_DESIGN.md, "Known limitations").
/// </summary>
public static class SharePointChangeXmlParser
{
    public static ChangeQueryResult Parse(string xml)
    {
        if (string.IsNullOrWhiteSpace(xml))
            throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.MalformedResponse, "Empty GetListItemChangesSinceToken response body.");

        XElement root;
        try
        {
            // Defense-in-depth: this response originates from the configured SharePoint server, but
            // DTD/external-entity processing is disabled unconditionally so a compromised or
            // misconfigured endpoint can never be used for an XXE attack via this parser.
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true
            };
            using var stringReader = new StringReader(xml);
            using var xmlReader = XmlReader.Create(stringReader, settings);
            root = XElement.Load(xmlReader);
        }
        catch (XmlException ex)
        {
            throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.MalformedResponse, "GetListItemChangesSinceToken response was not well-formed XML.", ex);
        }

        var changesElement = root.DescendantsAndSelf().FirstOrDefault(e => e.Name.LocalName == "Changes");
        var listItemsElement = root.DescendantsAndSelf().FirstOrDefault(e => e.Name.LocalName == "listitems") ?? root;

        string? lastChangeToken = changesElement?.Attribute("LastChangeToken")?.Value;
        string? continuation = listItemsElement.Attribute("ListItemCollectionPositionNext")?.Value;

        var changeByItemId = new Dictionary<int, (SpChangeType ChangeType, string? UniqueId)>();
        bool tokenInvalid = false;

        if (changesElement != null)
        {
            foreach (var idEl in changesElement.Elements().Where(e => e.Name.LocalName == "Id"))
            {
                var changeType = MapChangeType(idEl.Attribute("ChangeType")?.Value ?? "");
                if (changeType == SpChangeType.InvalidToken)
                {
                    tokenInvalid = true;
                    continue;
                }

                var idText = idEl.Value?.Trim();
                if (!int.TryParse(idText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var itemId))
                    continue; // Can't classify without a numeric item ID; skip rather than guess.

                // Last entry wins if the same item appears more than once in one response
                // (duplicate change events for the same document, deduplicated here).
                changeByItemId[itemId] = (changeType, idEl.Attribute("UniqueId")?.Value);
            }
        }

        var rows = new List<SpChangeRow>();
        var rowItemIds = new HashSet<int>();

        foreach (var rowEl in root.Descendants().Where(e => e.Name.LocalName == "row"))
        {
            var idRaw = GetOwsAttribute(rowEl, "ID");
            if (!int.TryParse(idRaw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var itemId))
                continue;

            rowItemIds.Add(itemId);

            var isFolder = GetOwsAttribute(rowEl, "FSObjType") == "1";
            var fileLeafRef = StripLookupPrefix(GetOwsAttribute(rowEl, "FileLeafRef"));
            // ows_FileRef is serialized with the same "id;#value" lookup-style prefix as
            // ows_FileLeafRef (confirmed live for FileLeafRef; FileRef uses the identical CAML
            // rowset convention), so it must be stripped the same way or every document identity
            // derived from it would be corrupted with a leading "25;#".
            var fileRef = StripLookupPrefix(GetOwsAttribute(rowEl, "FileRef"));
            var rowUniqueId = GetOwsAttribute(rowEl, "UniqueId");

            SpChangeType changeType;
            string? uniqueId;
            if (changeByItemId.TryGetValue(itemId, out var known))
            {
                changeType = known.ChangeType;
                uniqueId = known.UniqueId ?? rowUniqueId;
            }
            else
            {
                // A row present with no matching Changes/Id entry happens on a bootstrap query
                // (ChangeToken = null returns every current item with no Changes block at all) --
                // treat as Add, matching "initial crawl" semantics.
                changeType = SpChangeType.Add;
                uniqueId = rowUniqueId;
            }

            rows.Add(new SpChangeRow(itemId, StripBraces(uniqueId), changeType, fileLeafRef, fileRef, isFolder, HasRowData: true));
        }

        // Changes/Id entries with no corresponding row are pure change events with no current item
        // state -- this is exactly how a deletion is reported (confirmed live: a Delete event has
        // no row in the rowset). Any other change type reported this way (e.g. a modification whose
        // row was for some reason omitted) is still surfaced so the caller can decide how to handle
        // a "changed but no row data" case rather than this parser silently dropping it.
        foreach (var (itemId, info) in changeByItemId)
        {
            if (rowItemIds.Contains(itemId)) continue;
            rows.Add(new SpChangeRow(itemId, StripBraces(info.UniqueId), info.ChangeType, null, null, IsFolder: false, HasRowData: false));
        }

        return new ChangeQueryResult(lastChangeToken, rows, tokenInvalid, continuation);
    }

    // SharePoint lookup-style fields are serialized as "{id};#{value}" (confirmed live:
    // "25;#Test Document for crawl.docx"). Strip the numeric-id/"#" prefix when present; leave any
    // value that doesn't match that exact shape untouched rather than guessing at malformed input.
    public static string? StripLookupPrefix(string? raw)
    {
        if (string.IsNullOrEmpty(raw)) return raw;
        var sep = raw.IndexOf(";#", StringComparison.Ordinal);
        if (sep < 0) return raw;
        if (!int.TryParse(raw.AsSpan(0, sep), NumberStyles.Integer, CultureInfo.InvariantCulture, out _)) return raw;
        return raw[(sep + 2)..];
    }

    private static string? StripBraces(string? uniqueId) =>
        string.IsNullOrEmpty(uniqueId) ? uniqueId : uniqueId.Trim('{', '}');

    private static string? GetOwsAttribute(XElement row, string name) =>
        row.Attribute("ows_" + name)?.Value;

    private static SpChangeType MapChangeType(string raw) => raw.Trim().ToLowerInvariant() switch
    {
        "add" => SpChangeType.Add,
        "update" => SpChangeType.Update,
        "delete" or "deleteobject" => SpChangeType.Delete,
        "rename" => SpChangeType.Rename,
        "move" or "movingrename" => SpChangeType.Move,
        "systemupdate" => SpChangeType.SystemUpdate,
        "invalidtoken" => SpChangeType.InvalidToken,
        _ => SpChangeType.Unknown
    };
}
