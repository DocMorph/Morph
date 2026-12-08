// A leave request whose body is the whole of the request: an MS-FSSHTTP ExitCoauthoring request framed as
// MTOM, as SharePoint takes it, with the CRLF before the first boundary that no form would write. Its file
// name is not ASCII, so a body that arrives as it was given arrived as UTF-8.
static class SoapLeave
{
    const string boundary = "urn:uuid:5e6f2a1c-0b6d-4d7e-9a43-1f2e3d4c5b6a";

    public static string Body { get; } = string.Concat(
        "\r\n",
        $"--{boundary}\r\n",
        "Content-ID: <http://tempuri.org/xml/0>\r\n",
        "Content-Transfer-Encoding: 8bit\r\n",
        "Content-Type: application/xop+xml;charset=utf-8;type=\"text/xml; charset=utf-8\"\r\n",
        "\r\n",
        "<s:Envelope xmlns:s=\"http://schemas.xmlsoap.org/soap/envelope/\"><s:Body>",
        "<RequestVersion Version=\"2\" MinorVersion=\"2\" xmlns=\"http://schemas.microsoft.com/sharepoint/soap/\"/>",
        "<RequestCollection CorrelationId=\"{6E2B1F0C-6A0B-4C31-9B8E-3D2A1C0F9E8D}\" xmlns=\"http://schemas.microsoft.com/sharepoint/soap/\">",
        "<Request Url=\"https://host/briefs/Résumé.docx\" RequestToken=\"1\">",
        "<SubRequest Type=\"Coauth\" SubRequestToken=\"1\">",
        "<SubRequestData CoauthRequestType=\"ExitCoauthoring\" SchemaLockID=\"29358EC1-E813-4793-8E70-ED0344E7B73C\" ClientID=\"{0F1E2D3C-4B5A-6978-8796-A5B4C3D2E1F0}\"/>",
        "</SubRequest></Request></RequestCollection></s:Body></s:Envelope>\r\n",
        $"--{boundary}--\r\n");

    public static Dictionary<string, string> Headers => new()
    {
        ["Content-Type"] = $"multipart/related; type=\"application/xop+xml\"; boundary=\"{boundary}\"; start=\"<http://tempuri.org/xml/0>\"; start-info=\"text/xml; charset=utf-8\"",
        ["SOAPAction"] = "\"http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest\""
    };

    public static WopiLeave Request(string url) =>
        new(url)
        {
            Body = Body,
            Headers = Headers
        };
}
