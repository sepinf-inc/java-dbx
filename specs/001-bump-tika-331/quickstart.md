# Quickstart: Validate Apache Tika 3.3.1 Bump

## Prerequisites

- Java 11 or newer. The implementation was validated with BellSoft Liberica JDK 11.0.31 at `H:\java\LibericaJDK-11-Full`.
- Apache Maven. The local planning environment reports Maven 3.9.16.
- Network or local Maven cache access for resolving Apache Tika 3.3.1.

## Validation Steps

1. Confirm Java and Maven baseline:

   ```powershell
   $env:JAVA_HOME = 'H:\java\LibericaJDK-11-Full'
   $env:Path = "$env:JAVA_HOME\bin;$env:Path"
   mvn -version
   ```

   Expected: Maven starts successfully and reports Java 11.0.31 or another Java 11+ runtime.

2. After implementation, confirm the project resolves Apache Tika 3.3.1:

   ```powershell
   mvn dependency:tree "-Dincludes=org.apache.tika"
   ```

   Expected: `org.apache.tika:tika-core:jar:3.3.1` appears, and no direct `org.apache.tika:tika-core:jar:2.4.0` dependency remains.

3. Compile the module against the updated dependency:

   ```powershell
   mvn -DskipTests compile
   ```

   Expected: compilation succeeds with the Tika 3.3.1 dependency.

4. Run the Maven test lifecycle:

   ```powershell
   mvn test
   ```

   Expected: the lifecycle succeeds and `OutlookDBXParserImplTest` reports 1 passing test.

5. Validate the parser contract:

- Confirm `OutlookDBXParserImpl#getSupportedTypes(new ParseContext())` includes `application/outlook-dbx`; this is covered by `src/test/java/dpf/sp/gpinf/indexer/parsers/OutlookDBXParserImplTest.java`.
   - If a DBX fixture is available, parse it with a test `EmbeddedDocumentExtractor` and confirm embedded `message/rfc822` documents are delegated.

## Expected Review Evidence

- Diff shows `pom.xml` using Apache Tika 3.3.1.
- Dependency output shows no direct Tika 2.4.0 dependency.
- Compile/test output succeeds on Java 11+ using `JAVA_HOME=H:\java\LibericaJDK-11-Full` or another Java 11+ JDK.
- Any source compatibility changes in `OutlookDBXParserImpl.java` are limited to Tika 3.3.1 API requirements.
