namespace Morph;

/// <summary>
/// The request the browser sends as the editor's page goes away (<see cref="IWopiConnection.LeaveAsync"/>): a
/// POST to <paramref name="Url"/>. It carries <see cref="Fields"/> as a form, or <see cref="Body"/> as it is
/// given, never both. With neither <see cref="Headers"/> nor a <see cref="Body"/> it is a beacon, which can
/// carry no headers. Otherwise it is a fetch kept alive past the page: for a host that takes a write only with a
/// header of its own, such as a request digest, or only in a body of its own, such as a SOAP request.
/// </summary>
/// <param name="Url">Where the request goes: the page's own origin, or one that allows it.</param>
/// <example>
/// A SOAP request, whose envelope and framing the host requires exactly:
/// <code>
/// new WopiLeave("https://host/_vti_bin/cellstorage.svc/CellStorageService")
/// {
///     Body = envelope,
///     Headers = new Dictionary&lt;string, string&gt;
///     {
///         ["Content-Type"] = "multipart/related; type=\"application/xop+xml\"; boundary=\"...\"",
///         ["SOAPAction"] = "\"http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest\""
///     }
/// }
/// </code>
/// </example>
public sealed record WopiLeave(string Url)
{
    /// <summary>
    /// The form the request posts; none when empty, for a fetch with headers or a body. Refused alongside a
    /// <see cref="Body"/>, which is the whole of the request.
    /// </summary>
    /// <exception cref="InvalidOperationException">Set to any field while the request has a body.</exception>
    public IReadOnlyDictionary<string, string> Fields
    {
        get;
        init
        {
            if (value.Count > 0 &&
                Body != null)
            {
                throw new InvalidOperationException(bothRefused);
            }

            field = value;
        }
    } = new Dictionary<string, string>();

    /// <summary>Headers the request carries; with any, it is sent as a fetch rather than a beacon.</summary>
    public IReadOnlyDictionary<string, string> Headers { get; init; } = new Dictionary<string, string>();

    /// <summary>
    /// The body the request posts, sent exactly as given (as UTF-8), for a host that takes the request only
    /// in a form of its own; null for none. A request with a body is a fetch kept alive past the page, and its
    /// <c>Content-Type</c> is the one in <see cref="Headers"/>: without one the browser sends
    /// <c>text/plain;charset=UTF-8</c>. A browser sends at most 64 KiB in the bodies of such requests at once.
    /// Refused alongside <see cref="Fields"/>, which would be a second body.
    /// </summary>
    /// <exception cref="InvalidOperationException">Set while the request has fields.</exception>
    public string? Body
    {
        get;
        init
        {
            if (value != null &&
                Fields.Count > 0)
            {
                throw new InvalidOperationException(bothRefused);
            }

            field = value;
        }
    }

    const string bothRefused = "A leave request posts a form (Fields) or a body (Body), not both.";
}
