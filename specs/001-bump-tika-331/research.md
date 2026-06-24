# Research: Bump Apache Tika to 3.3.1

## Decision: Target Apache Tika 3.3.1 stable

**Rationale**: The requested target is Apache Tika 3.3.1. Apache's download page lists 3.3.1 as the latest stable release, while 4.0.0-alpha-1 is marked as a preview release. The project homepage also notes that 3.3.1 was released on 2026-05-26 with dependency upgrades and bug fixes.

**Alternatives considered**:

- Stay on Tika 2.4.0: rejected because the request is explicitly to bump to 3.3.1 and the 2.x line is no longer the forward-compatible baseline.
- Move to Tika 4.0.0-alpha-1: rejected because Apache labels it as a preview release and not the requested target.

**Sources**:

- https://tika.apache.org/download.html
- https://tika.apache.org/

## Decision: Keep the dependency on `org.apache.tika:tika-core`

**Rationale**: This module implements a custom Tika parser and currently imports core Tika interfaces and support classes such as `AbstractParser`, `ParseContext`, `Metadata`, `TikaInputStream`, and `EmbeddedDocumentExtractor`. Apache's 3.3.1 getting-started documentation describes `tika-core` as the artifact containing Tika's core interfaces and classes. The broader parser package is intended for projects that need Tika's built-in parsers, which this module does not currently declare.

**Alternatives considered**:

- Add `tika-parsers-standard-package`: rejected for the plan because it would broaden transitive dependency scope without evidence that this module needs built-in parsers.
- Replace Tika APIs with local abstractions: rejected because the module's public integration point is already the Tika parser API.

**Sources**:

- https://tika.apache.org/3.3.1/gettingstarted.html

## Decision: Treat Java 11+ as the required runtime baseline

**Rationale**: Apache's Tika roadmap lists Tika 3.x with a minimum JRE of 11, and the Tika release news for 3.0.0 and 3.1.0 repeats that the 3.x branch requires Java 11. The local environment is Java 18.0.2, so it can validate the bump. The implementation should document or encode the Java baseline so downstream users understand the compatibility change from old Tika 2.x-era environments.

**Alternatives considered**:

- Preserve Java 8 compatibility: rejected because Tika 3.x does not support it.
- Target Java 17: rejected because Tika 3.x requires 11; Java 17 may be acceptable for downstream users but is stricter than needed for this bump.

**Sources**:

- https://cwiki.apache.org/confluence/display/TIKA/Tika%2BRoadmap%2B--%2B2.x%2C%2B3.x%2Band%2BBeyond
- https://tika.apache.org/

## Decision: Validate parser API compatibility by compile and contract checks

**Rationale**: Apache's 3.3.1 Parser API documentation still presents the same core `parse(InputStream, ContentHandler, Metadata, ParseContext)` shape used by this module. The implementation should still rely on compilation as the authoritative compatibility check because imports such as metadata constants or extractor classes may have changed across Tika lines.

**Alternatives considered**:

- Preemptive source refactor: rejected until compilation identifies a concrete incompatibility.
- Runtime-only validation: rejected because compile-time API breakage is the primary risk for this bump.

**Sources**:

- https://tika.apache.org/3.3.1/parser.html
- https://tika.apache.org/3.3.1/api/

## Decision: Use Maven dependency and compile validation as the review path

**Rationale**: The repository is a small Maven module with no existing `src/test` tree. The quickest reliable validation path is dependency inspection plus compilation. If sample DBX input is available later, a smoke or contract test should assert supported type and embedded extraction behavior.

**Alternatives considered**:

- Full parser regression suite in this planning phase: rejected because no fixtures are present and planning should not invent binary test data.
- Manual POM inspection only: rejected because it would miss transitive dependency and API conflicts.
