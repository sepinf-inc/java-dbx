# Tasks: Bump Apache Tika to 3.3.1

**Input**: Design documents from `/specs/001-bump-tika-331/`
**Prerequisites**: plan.md, spec.md, research.md, data-model.md, contracts/, quickstart.md
**Tests**: Focused contract test included because the plan requests parser contract validation when feasible.

**Organization**: Tasks are grouped by user story to enable independent implementation and testing.

## Format: `[ID] [P?] [Story] Description`

- **[P]**: Can run in parallel (different files, no dependencies)
- **[Story]**: Which user story this task belongs to (US1, US2, US3)
- All task descriptions include exact file paths.

## Phase 1: Setup (Shared Infrastructure)

**Purpose**: Prepare the Maven module and repository hygiene for a Java 11 dependency baseline.

- [X] T001 Verify Java ignore patterns in .gitignore
- [X] T002 Configure Maven Java 11 compiler baseline in pom.xml

---

## Phase 2: Foundational (Blocking Prerequisites)

**Purpose**: Add the small test foundation required before parser contract validation.

**CRITICAL**: User story work depends on this phase.

- [X] T003 Add JUnit test dependency for parser contract checks in pom.xml

**Checkpoint**: Maven can compile production and test sources on Java 11.

---

## Phase 3: User Story 1 - Maintain supported Tika baseline (Priority: P1) MVP

**Goal**: The module declares Apache Tika 3.3.1 and no direct Tika 2.4.0 dependency remains.

**Independent Test**: Run `mvn dependency:tree -Dincludes=org.apache.tika` with Java 11 and verify `org.apache.tika:tika-core:jar:3.3.1`.

### Implementation for User Story 1

- [X] T004 [US1] Update Apache Tika core dependency from 2.4.0 to 3.3.1 in pom.xml
- [X] T005 [US1] Validate resolved Apache Tika dependency for pom.xml with `mvn dependency:tree -Dincludes=org.apache.tika`

**Checkpoint**: User Story 1 is complete when dependency resolution shows Tika 3.3.1 and no direct 2.4.0 dependency.

---

## Phase 4: User Story 2 - Preserve DBX parser compatibility (Priority: P2)

**Goal**: The DBX parser compiles against Tika 3.3.1 and preserves the supported media type contract.

**Independent Test**: Run `mvn test` with Java 11 and verify the parser contract test passes.

### Tests for User Story 2

- [X] T006 [US2] Add supported media type contract test in src/test/java/dpf/sp/gpinf/indexer/parsers/OutlookDBXParserImplTest.java

### Implementation for User Story 2

- [X] T007 [US2] Compile OutlookDBXParserImpl against Tika 3.3.1 and adjust src/main/java/dpf/sp/gpinf/indexer/parsers/OutlookDBXParserImpl.java only if required

**Checkpoint**: User Story 2 is complete when `mvn test` passes on Java 11.

---

## Phase 5: User Story 3 - Document validation path (Priority: P3)

**Goal**: Reviewers have an accurate Java 11 validation path for the Tika bump.

**Independent Test**: Follow quickstart validation steps and confirm the commands match the implemented project state.

### Implementation for User Story 3

- [X] T008 [US3] Update Java 11 validation instructions in specs/001-bump-tika-331/quickstart.md
- [X] T009 [US3] Update implementation context after Java 11 validation in specs/001-bump-tika-331/plan.md and specs/001-bump-tika-331/data-model.md

**Checkpoint**: User Story 3 is complete when the docs reference Java 11 validation and the implemented commands.

---

## Phase 6: Polish & Cross-Cutting Concerns

**Purpose**: Final validation and task bookkeeping.

- [X] T010 Run `mvn -DskipTests compile` with Java 11 for pom.xml and src/main/java/dpf/sp/gpinf/indexer/parsers/OutlookDBXParserImpl.java
- [X] T011 Run `mvn test` with Java 11 for src/test/java/dpf/sp/gpinf/indexer/parsers/OutlookDBXParserImplTest.java
- [X] T012 Review final diff for pom.xml, src/test/java/dpf/sp/gpinf/indexer/parsers/OutlookDBXParserImplTest.java, specs/001-bump-tika-331/tasks.md, specs/001-bump-tika-331/plan.md, specs/001-bump-tika-331/data-model.md, and specs/001-bump-tika-331/quickstart.md

---

## Dependencies & Execution Order

### Phase Dependencies

- **Setup (Phase 1)**: No dependencies.
- **Foundational (Phase 2)**: Depends on Setup completion.
- **User Story 1 (Phase 3)**: Depends on Foundational completion.
- **User Story 2 (Phase 4)**: Depends on User Story 1 because it compiles against the bumped dependency.
- **User Story 3 (Phase 5)**: Depends on completed validation results from User Stories 1 and 2.
- **Polish (Phase 6)**: Depends on all user stories.

### User Story Dependencies

- **US1**: MVP and first implementation slice.
- **US2**: Depends on US1 dependency update.
- **US3**: Depends on validation outcomes from US1 and US2.

### Parallel Opportunities

- No task is marked [P] because the implementation is intentionally small and most tasks touch `pom.xml` or depend on validation output.

---

## Implementation Strategy

### MVP First

1. Complete setup and JUnit foundation.
2. Complete US1 by bumping `tika-core` to 3.3.1 and validating dependency resolution.
3. Stop to verify that the dependency baseline is correct.

### Incremental Delivery

1. US1 delivers the requested dependency bump.
2. US2 proves parser compatibility.
3. US3 updates reviewer-facing validation documentation.
4. Polish reruns the Maven validation commands and reviews the final diff.
