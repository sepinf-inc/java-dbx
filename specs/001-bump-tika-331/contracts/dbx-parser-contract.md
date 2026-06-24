# Contract: Outlook DBX Tika Parser

## Provider

`dpf.sp.gpinf.indexer.parsers.OutlookDBXParserImpl`

## Public Integration Surface

The parser integrates with Apache Tika through the `org.apache.tika.parser.Parser` contract inherited from `AbstractParser`.

### Supported Types

```text
getSupportedTypes(ParseContext context) -> Set<MediaType>
```

Required behavior:

- Return a set containing `application/outlook-dbx`.
- Do not add or remove supported media types as part of the Tika bump.

### Parse Operation

```text
parse(InputStream input, ContentHandler handler, Metadata metadata, ParseContext context)
    throws IOException, SAXException, TikaException
```

Required behavior:

- Accept a DBX input stream supplied by Tika or a downstream caller.
- Emit a valid XHTML document lifecycle to the provided content handler.
- Use the resource name metadata when available for diagnostics.
- Traverse DBX folder/message structures with the existing OE reader classes.
- For each valid embedded email, create metadata with content type `message/rfc822`.
- Preserve subject metadata as the embedded document title, using the existing fallback for missing subjects.
- Preserve creation date metadata when available.
- Delegate embedded email parsing through the `EmbeddedDocumentExtractor` from the provided `ParseContext`.
- Respect thread interruption by converting parser interruption into a `TikaException`.
- Close temporary resources and the OE reader after parsing.

## Compatibility Requirements for Tika 3.3.1

- The parser must compile against Apache Tika 3.3.1 core APIs.
- Any source changes required by Tika 3.3.1 must preserve the public integration surface above.
- No dependency on Apache Tika 4.x preview APIs is allowed for this feature.

## Contract Validation

Minimum validation after implementation:

- `mvn -DskipTests compile`
- `mvn dependency:tree -Dincludes=org.apache.tika`
- A focused parser check that instantiates `OutlookDBXParserImpl` and verifies `getSupportedTypes(new ParseContext())` contains `MediaType.application("outlook-dbx")`.

Optional validation when DBX fixtures are available:

- Parse a known valid DBX fixture and assert that at least one embedded `message/rfc822` document is delegated to the embedded extractor.
