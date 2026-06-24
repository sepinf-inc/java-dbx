# Implementation Plan: Bump Apache Tika to 3.3.1

**Branch**: `001-bump-tika-331` | **Date**: 2026-06-24 | **Spec**: [spec.md](spec.md)

**Input**: Feature specification from `/specs/001-bump-tika-331/spec.md`

## Summary

Update this Maven JAR module from Apache Tika 2.4.0 to Apache Tika 3.3.1 while preserving the existing Outlook DBX parser contract. The technical approach is to keep the dependency scope limited to `tika-core`, validate the Java 11+ runtime baseline required by Tika 3.x, compile the current parser against the new APIs, and add focused validation for dependency resolution and parser contract behavior.

## Technical Context

**Language/Version**: Java Maven project. Local validation environment is Maven 3.9.16 on BellSoft Liberica JDK 11.0.31; target dependency line requires Java 11+.

**Primary Dependencies**: `org.apache.tika:tika-core` currently 2.4.0, target 3.3.1; `org.slf4j:slf4j-api` 1.7.12 remains unchanged unless dependency validation proves a conflict.

**Storage**: N/A. The module parses input streams and temporary files but does not persist application data.

**Testing**: Maven compilation, dependency inspection, and a focused JUnit 4 parser contract test.

**Target Platform**: JVM library packaged as a JAR and consumed by downstream Tika/IPED-style parsing pipelines.

**Project Type**: Single-module Java library/parser extension.

**Performance Goals**: No intentional parsing behavior regression; avoid adding broad parser package dependencies unless required by compilation or validation.

**Constraints**: Java 11+ runtime baseline for Tika 3.x; preserve `application/outlook-dbx` support and embedded RFC822 extraction; keep scope limited to the Tika bump and directly required compatibility changes.

**Scale/Scope**: One `pom.xml`, one Tika-facing parser class, and existing `net.sf.oereader` DBX reader classes.

## Constitution Check

*GATE: Must pass before Phase 0 research. Re-check after Phase 1 design.*

The constitution file still contains template placeholders and defines no enforceable project-specific gates. This feature passes the available Spec Kit gates because scope is bounded, validation is documented, and no additional architectural complexity is introduced.

**Pre-Design Gate**: PASS

## Project Structure

### Documentation (this feature)

```text
specs/001-bump-tika-331/
|-- plan.md
|-- research.md
|-- data-model.md
|-- quickstart.md
|-- contracts/
|   `-- dbx-parser-contract.md
|-- checklists/
|   `-- requirements.md
`-- spec.md
```

### Source Code (repository root)

```text
pom.xml
src/
`-- main/
    `-- java/
        |-- dpf/sp/gpinf/indexer/parsers/
        |   `-- OutlookDBXParserImpl.java
        `-- net/sf/oereader/
            |-- OEBase.java
            |-- OEData.java
            |-- OEDeletedMessage.java
            |-- OEFileHeader.java
            |-- OEFileInfo.java
            |-- OEIndexedInfo.java
            |-- OEMessage.java
            |-- OEMessageInfo.java
            |-- OEReader.java
            `-- OETree.java
src/
`-- test/
    `-- java/
        `-- dpf/sp/gpinf/indexer/parsers/
            `-- OutlookDBXParserImplTest.java
```

**Structure Decision**: Use the existing single-module Maven layout. The implementation updates `pom.xml`, adds a focused parser contract test, and only touches `OutlookDBXParserImpl.java` if Tika 3.3.1 API compatibility requires source changes. No new production modules are planned.

## Phase 0: Research

Research findings are captured in [research.md](research.md). All technical unknowns from the initial context were resolved:

- Target Tika release and stability: resolved to Apache Tika 3.3.1 stable, not 4.x preview.
- Dependency artifact strategy: resolved to keep `tika-core` unless compilation proves more is needed.
- Java baseline: resolved to Java 11+ for Tika 3.x.
- Parser API risk: resolved by validating against Tika 3.3.1 Parser API and compile checks.
- Validation strategy: resolved to Maven dependency tree, compile/test, and focused parser contract validation.

## Phase 1: Design & Contracts

Design artifacts:

- [data-model.md](data-model.md)
- [contracts/dbx-parser-contract.md](contracts/dbx-parser-contract.md)
- [quickstart.md](quickstart.md)

The feature does not introduce persisted data. The data model documents the dependency baseline, parser contract, and validation evidence tracked by the implementation.

## Post-Design Constitution Check

No new project-specific gates were introduced by Phase 1. The design keeps the change scoped to dependency and compatibility validation, with no extra architectural layers or broad parser dependencies.

**Post-Design Gate**: PASS

## Complexity Tracking

No constitution violations or additional complexity justifications are required.
