# Feature Specification: Bump Apache Tika to 3.3.1

**Feature Branch**: `001-bump-tika-331`

**Created**: 2026-06-24

**Status**: Draft

**Input**: User description: "Vamos fazer um bump do tika desse projeto para a versao 3.3.1"

## User Scenarios & Testing *(mandatory)*

### User Story 1 - Maintain supported Tika baseline (Priority: P1)

As a maintainer, I want this module to depend on Apache Tika 3.3.1 so the DBX parser is aligned with the current supported Tika 3.x line instead of the older 2.4.0 baseline.

**Why this priority**: The requested change is specifically a dependency baseline bump; completing it reduces exposure to outdated transitive dependencies and prepares the module for downstream projects that already expect Tika 3.x.

**Independent Test**: Inspect the resolved project dependency tree and confirm that the declared Tika dependency is version 3.3.1 with no remaining direct dependency on 2.4.0.

**Acceptance Scenarios**:

1. **Given** the current project build file, **When** the dependency baseline is reviewed, **Then** Apache Tika is declared at version 3.3.1.
2. **Given** the project dependency tree, **When** dependencies are resolved, **Then** no direct Apache Tika 2.4.0 dependency remains.

---

### User Story 2 - Preserve DBX parser compatibility (Priority: P2)

As a downstream application using this DBX parser, I want the parser to compile and keep exposing the same DBX parsing behavior after the Tika bump.

**Why this priority**: A dependency bump only has value if the parser remains usable by downstream consumers that rely on Tika parser interfaces.

**Independent Test**: Build the module and verify that the DBX parser class compiles against Tika 3.3.1 without public behavior changes for supported DBX media types and embedded email extraction.

**Acceptance Scenarios**:

1. **Given** the DBX parser source, **When** the module is built against Tika 3.3.1, **Then** all Tika API imports and parser method signatures compile.
2. **Given** a DBX parse flow that contains embedded RFC822 email content, **When** the parser processes the file, **Then** embedded email metadata and content are still handed to the configured embedded document extractor.

---

### User Story 3 - Document validation path (Priority: P3)

As a maintainer preparing the change for review, I want a clear validation checklist so reviewers can confirm the dependency bump and compatibility constraints without rediscovering the commands.

**Why this priority**: This project is small and dependency-focused; concise validation reduces review friction and catches runtime or dependency conflicts early.

**Independent Test**: Follow the quickstart validation guide and confirm all listed commands and expected outcomes can be checked by a reviewer.

**Acceptance Scenarios**:

1. **Given** the feature artifacts, **When** a reviewer opens the validation guide, **Then** it lists commands for dependency resolution, compilation, and optional parser smoke testing.

### Edge Cases

- The build environment runs on a Java runtime lower than the Tika 3.x minimum baseline and must fail with a clear compatibility signal.
- Tika 3.3.1 removes or relocates an API currently used by the DBX parser, requiring a source compatibility adjustment.
- A transitive dependency introduces a conflict with an existing project dependency, especially logging or XML/SAX-related libraries.
- The parser compiles but embedded message extraction changes behavior because of Tika metadata or extractor contract changes.

## Requirements *(mandatory)*

### Functional Requirements

- **FR-001**: The project MUST declare Apache Tika 3.3.1 as the Tika dependency used by this module.
- **FR-002**: The project MUST NOT retain a direct Apache Tika 2.4.0 dependency after the bump.
- **FR-003**: The Outlook DBX parser MUST compile against Apache Tika 3.3.1 without changing its supported DBX media type contract.
- **FR-004**: The parser MUST preserve embedded RFC822 email extraction behavior for valid DBX inputs.
- **FR-005**: The implementation MUST document the Java runtime baseline required by the new Tika line during validation.
- **FR-006**: The validation path MUST include dependency resolution and compilation checks that expose Tika API or transitive dependency conflicts.

### Key Entities

- **Dependency Baseline**: The approved Apache Tika version and any Java runtime baseline required to use it.
- **DBX Parser Contract**: The externally visible parser behavior, including supported media type and embedded message extraction.
- **Validation Evidence**: Build and dependency checks showing that the bump is applied and compatible.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: Dependency inspection shows Apache Tika version 3.3.1 and zero direct references to Apache Tika 2.4.0.
- **SC-002**: The module compiles successfully against the updated dependency baseline.
- **SC-003**: At least one validation path confirms the DBX parser still exposes the same supported media type after the bump.
- **SC-004**: Reviewers can complete the documented validation checklist in under 10 minutes on a prepared development environment.

## Assumptions

- The scope is limited to this `java-dbx` Maven module.
- The requested target is Apache Tika 3.3.1, not the preview Tika 4.x line.
- The module currently depends only on Tika core APIs, so the bump should not require adding parser package dependencies unless compilation or validation proves otherwise.
- Existing downstream packaging continues to supply any broader Tika parser runtime dependencies outside this module.
