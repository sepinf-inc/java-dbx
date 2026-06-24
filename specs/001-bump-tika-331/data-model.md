# Data Model: Bump Apache Tika to 3.3.1

This feature does not add persisted business data. The relevant model is a small set of maintenance entities that describe what must be changed and validated.

## Entity: Dependency Baseline

**Purpose**: Records the dependency version requirement for the module.

**Fields**:

- `dependencyGroup`: `org.apache.tika`
- `dependencyArtifact`: `tika-core`
- `currentVersion`: `2.4.0`
- `targetVersion`: `3.3.1`
- `minimumRuntime`: Java 11+
- `scope`: compile dependency for the Maven JAR module

**Validation Rules**:

- `targetVersion` must be exactly `3.3.1`.
- No direct `org.apache.tika:tika-core:2.4.0` declaration may remain.
- Any Java baseline recorded in build metadata or documentation must be compatible with Java 11+.

## Entity: DBX Parser Contract

**Purpose**: Describes the externally visible parser behavior that must survive the bump.

**Fields**:

- `parserClass`: `dpf.sp.gpinf.indexer.parsers.OutlookDBXParserImpl`
- `supportedMediaType`: `application/outlook-dbx`
- `parseInput`: `InputStream`
- `parseOutput`: XHTML SAX events and embedded RFC822 documents
- `metadataInputs`: resource name and content metadata accepted by Tika
- `metadataOutputs`: message title and creation date when available

**Validation Rules**:

- `getSupportedTypes(ParseContext)` must continue to include `application/outlook-dbx`.
- `parse(...)` must compile against Apache Tika 3.3.1.
- Embedded RFC822 messages must continue to be delegated through Tika's embedded document extractor.

## Entity: Validation Evidence

**Purpose**: Captures commands and expected outcomes used to prove the bump is safe.

**Fields**:

- `javaVersionCommand`: `mvn -version`
- `dependencyCommand`: `mvn dependency:tree "-Dincludes=org.apache.tika"` on PowerShell
- `compileCommand`: `mvn -DskipTests compile`
- `testCommand`: `mvn test`
- `contractCheck`: `OutlookDBXParserImplTest` verifies `application/outlook-dbx` remains supported

**Validation Rules**:

- Java version output must show Java 11 or newer; implementation validation used BellSoft Liberica JDK 11.0.31.
- Dependency output must show Tika 3.3.1 and no direct Tika 2.4.0 dependency.
- Compile/test commands must finish successfully after implementation, including the focused parser contract test.
