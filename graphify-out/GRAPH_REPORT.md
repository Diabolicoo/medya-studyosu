# Graph Report - medya_studyosu  (2027-01-01)

## Corpus Check
- 35 files · ~64,169 words
- Verdict: corpus is large enough that graph structure adds value.
- Unclassified: 7 file(s) not represented in the graph (top: .ico 2, .traineddata 2, (none) 1)

## Summary
- 829 nodes · 2076 edges · 42 communities (30 shown, 12 thin omitted)
- Extraction: 87% EXTRACTED · 13% INFERRED · 0% AMBIGUOUS · INFERRED: 265 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `2ee702bd`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- office_engine.py
- Task
- MedyaStudyosu.Services
- app.js
- JobStartRequest
- ToolLocator
- ShellAppContext
- WatchFolderService
- TestMediaFixture
- MediaJob
- doc_engine.py
- UploadedFileInfo
- MediaJobService
- ProbeDetails
- action_doc_convert
- _pdf_to_text_formats
- MediaProbeInfo
- run_all_tests.ps1
- action_health
- _extract_pdf_structure
- MedyaStudyosu.Tests
- render_latex_to_bytes
- _tex_source_to_html
- _markdown_to_html_body
- MedyaStudyosu
- xunit.runner.json
- _read_doc_model
- convert_office
- TrayAppContext
- DocumentService
- _ensure_parent
- _exec_com_task
- TempCleanupService
- Medya Stüdyosu
- PdfSession
- DesktopShellHost
- _read_workbook
- JobStore
- DateTime

## God Nodes (most connected - your core abstractions)
1. `JobStartRequest` - 100 edges
2. `MediaJobService` - 75 edges
3. `MediaJob` - 52 edges
4. `TestWorkspace` - 45 edges
5. `ToolLocator` - 44 edges
6. `TestMediaFixture` - 43 edges
7. `UploadedFileInfo` - 30 edges
8. `action_doc_convert()` - 30 edges
9. `WatchFolderService` - 29 edges
10. `ShellAppContext` - 27 edges

## Surprising Connections (you probably didn't know these)
- `Mimari ve Son İyileştirmeler` --references--> `_run_com_subprocess()`  [INFERRED]
  README.md → engine/office_engine.py
- `Mimari ve Son İyileştirmeler` --references--> `_export_sheets()`  [INFERRED]
  README.md → engine/office_engine.py
- `Mimari ve Son İyileştirmeler` --references--> `_export_doc_model()`  [INFERRED]
  README.md → engine/office_engine.py
- `TestWorkspace` --references--> `DocumentService`  [EXTRACTED]
  MedyaStudyosu.Tests/Infrastructure/TestWorkspace.cs → Services/DocumentService.cs
- `TestWorkspace` --references--> `HardwareEncoderService`  [EXTRACTED]
  MedyaStudyosu.Tests/Infrastructure/TestWorkspace.cs → Services/HardwareEncoderService.cs

## Import Cycles
- None detected.

## Communities (42 total, 12 thin omitted)

### Community 1 - "Task"
Cohesion: 0.10
Nodes (18): MediaVerifier, VisualQualityMetrics, ProcessExecutionResult, TestWorkspace, DocService, HwService, JobService, Store (+10 more)

### Community 2 - "MedyaStudyosu.Services"
Cohesion: 0.05
Nodes (13): MedyaStudyosu.Tests.Tests, MedyaStudyosu.Services, MedyaStudyosu.Tests.Infrastructure, ProcessRunner, QualityThreshold, QualityThresholds, BibFile, LatexCompileRequest (+5 more)

### Community 3 - "app.js"
Cohesion: 0.11
Nodes (62): apiJson(), applyLatexModal(), applyPreset(), autoSelectDocTarget(), bindEvents(), buildJobPayload(), clearDraft(), cloneEditorSnapshot() (+54 more)

### Community 4 - "JobStartRequest"
Cohesion: 0.03
Nodes (60): JobStartRequest, AspectMode, AspectRatio, AudioBitrate, AudioChannels, Category, ClearMetadata, CompressMode (+52 more)

### Community 5 - "ToolLocator"
Cohesion: 0.10
Nodes (17): ToolLocator, DataDir, DocEngineAvailable, DocEngineScriptPath, FfmpegAvailable, FfmpegPath, FfprobeAvailable, FfprobePath (+9 more)

### Community 7 - "WatchFolderService"
Cohesion: 0.15
Nodes (5): WatchConfig, Enabled, Request, WatchFolderService, IsEnabled

### Community 8 - "TestMediaFixture"
Cohesion: 0.05
Nodes (34): FfmpegIntegrationCollection, TestMediaFixture, AvailableHwEncoders, CorruptedMp4, EmptyMp4, FfmpegPath, FfprobePath, HighBitrateAudioMp3 (+26 more)

### Community 9 - "MediaJob"
Cohesion: 0.10
Nodes (24): MediaJob, ActiveProcess, Category, CompletedAt, Completion, CreatedAt, Cts, EngineNote (+16 more)

### Community 10 - "doc_engine.py"
Cohesion: 0.13
Nodes (16): action_image_process(), action_latex_compile_doc(), _apply_resize_and_rotate(), _apply_watermark(), _encode_to_target_kb(), ensure_parent(), _find_aux_tool(), find_font_file() (+8 more)

### Community 11 - "UploadedFileInfo"
Cohesion: 0.20
Nodes (9): UploadedFileInfo, Category, CreatedAt, Extension, FileId, OriginalName, Probe, Size (+1 more)

### Community 12 - "MediaJobService"
Cohesion: 0.20
Nodes (4): MediaJobService, FfmpegTimeout, FfprobeTimeout, JobsVersion

### Community 13 - "ProbeDetails"
Cohesion: 0.12
Nodes (17): ProbeDetails, AudioCodec, Channels, DisplayHeight, DisplayWidth, DurationSec, FormatName, Fps (+9 more)

### Community 14 - "action_doc_convert"
Cohesion: 0.17
Nodes (9): action_doc_convert(), _html_to_text(), _parse_page_ranges(), can_handle(), DocAndOfficeEngineTests, _make_sample_docx(), _make_sample_pdf(), _make_sample_pptx() (+1 more)

### Community 16 - "_pdf_to_text_formats"
Cohesion: 0.50
Nodes (3): _escape_latex_text(), _pdf_to_text_formats(), _wrap_html_doc()

### Community 18 - "MediaProbeInfo"
Cohesion: 0.18
Nodes (10): MediaProbeInfo, AudioCodec, Bitrate, DurationSec, Fps, HasAudio, HasVideo, Height (+2 more)

### Community 20 - "action_health"
Cohesion: 0.40
Nodes (4): action_health(), _find_tessdata(), detect_office_apps(), get_office_libs_status()

### Community 21 - "_extract_pdf_structure"
Cohesion: 0.25
Nodes (7): action_pdf_inspect(), classify_font(), _extract_pdf_structure(), int_color_to_hex(), _pdf_to_docx(), _pdf_to_docx_fallback(), _sample_bg_hex()

### Community 22 - "MedyaStudyosu.Tests"
Cohesion: 0.22
Nodes (7): MedyaStudyosu.Tests, net10.0-windows, Microsoft.NET.Test.Sdk (17.12.0), xunit (2.9.3), xunit.runner.visualstudio (2.8.2), Xunit.SkippableFact (1.5.23), Microsoft.NET.Sdk

### Community 23 - "render_latex_to_bytes"
Cohesion: 0.24
Nodes (9): action_latex_preview(), action_pdf_apply_edits(), hex_to_rgb01(), _insert_unicode_text(), _normalize_latex_for_mathtext(), _parse_matrix_expr(), render_latex_to_bytes(), stash_math() (+1 more)

### Community 24 - "_tex_source_to_html"
Cohesion: 0.57
Nodes (6): _tex_inline_to_html(), _tex_source_to_html(), convert_list(), convert_tabular(), repl_sec(), stash_block()

### Community 25 - "_markdown_to_html_body"
Cohesion: 0.50
Nodes (4): _markdown_to_html_body(), flush_table(), _inline_md(), repl_math()

### Community 27 - "MedyaStudyosu"
Cohesion: 0.50
Nodes (4): net10.0-windows, MedyaStudyosu, Microsoft.Web.WebView2 (1.0.2903.40), Microsoft.NET.Sdk.Web

### Community 28 - "xunit.runner.json"
Cohesion: 0.50
Nodes (3): maxParallelThreads, parallelizeTestCollections, $schema

### Community 29 - "_read_doc_model"
Cohesion: 0.13
Nodes (16): _acquire_com_lock(), _extract_ole_strings(), _find_office_exe(), _model_to_deck(), _read_deck(), get_txt(), _read_doc_model(), elem_text() (+8 more)

### Community 30 - "convert_office"
Cohesion: 0.15
Nodes (18): convert_office(), convert_to_temp_pdf(), _deck_to_model(), _deck_to_pdf(), _expand_deck_slides(), _export_doc_model(), _find_font_file(), _model_to_html_body() (+10 more)

### Community 33 - "_ensure_parent"
Cohesion: 0.23
Nodes (12): _clean_bullet(), _coerce_cell(), _ensure_parent(), _export_sheets(), _safe_sheet_name(), _sheets_to_xml(), _write_docx_from_model(), _write_ods() (+4 more)

### Community 34 - "_exec_com_task"
Cohesion: 0.21
Nodes (8): _unique_ext_path(), _exec_com_task(), _list_exe_pids(), main(), _pid_from_hwnd(), _render_pdf_to_images(), _unique_path_with_ext(), _write_csv_or_tsv()

### Community 36 - "Medya Stüdyosu"
Cohesion: 0.15
Nodes (12): Derleme ve Çalıştırma, Gereksinimler, Güncel Doğrulanmış Sonuçlar, İkili Çözümleme Sırası, Kullanım, Medya Stüdyosu, Mimari ve Son İyileştirmeler, Otomatik Test Hattı (`run_all_tests.ps1`) (+4 more)

### Community 37 - "PdfSession"
Cohesion: 0.20
Nodes (8): PdfSession, CreatedAt, FileName, FileSize, SessionDir, SessionId, SourcePdfPath, PdfSessionStore

### Community 39 - "_read_workbook"
Cohesion: 0.22
Nodes (5): _dicts_to_rows(), _model_to_sheets(), _pdf_to_sheets(), _read_workbook(), _sheets_to_json()

## Knowledge Gaps
- **182 isolated node(s):** `FormatName`, `DurationSec`, `SizeBytes`, `HasVideo`, `HasAudio` (+177 more)
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 298 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **12 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `MediaJob` connect `MediaJob` to `Task`, `MedyaStudyosu.Services`, `UploadedFileInfo`, `MediaJobService`, `MediaJobService.ExecuteMultiFileJobAsync`, `List`, `DocumentService`, `DateTime`?**
  _High betweenness centrality (0.186) - this node is a cross-community bridge._
- **Are the 22 inferred relationships involving `JobStartRequest` (e.g. with `AudioIntegrationTests.AudioCompress_HighBitrateSources_AreStrictlySmaller()` and `AudioIntegrationTests.AudioConvert_WavToAllFormats_PassesIntegrityAndDuration()`) actually correct?**
  _`JobStartRequest` has 22 INFERRED edges - model-reasoned connections that need verification._
- **What connects `FormatName`, `DurationSec`, `SizeBytes` to the rest of the system?**
  _182 weakly-connected nodes found - possible documentation gaps or missing edges._
- **Should `office_engine.py` be split into smaller, more focused modules?**
  _Cohesion score 0.08620689655172414 - nodes in this community are weakly interconnected._
- **Why does `MediaJobService` connect `MediaJobService` to `Task`, `MedyaStudyosu.Services`, `ToolLocator`, `ShellAppContext`, `WatchFolderService`, `TestMediaFixture`, `MediaJob`, `UploadedFileInfo`, `MediaJobService.ExecuteMultiFileJobAsync`, `List`, `MediaProbeInfo`, `TrayAppContext`, `DocumentService`, `TempCleanupService`, `PdfSession`, `DesktopShellHost`, `JobStore`, `DateTime`?**
  _High betweenness centrality (0.173) - this node is a cross-community bridge._
- **Are the 2 inferred relationships involving `MediaJobService` (e.g. with `TestWorkspace.TestWorkspace()` and `LocaleAndCommandBuilderUnitTests.JobsVersion_IncrementsOnRealChange_AndStaysUnchangedOnNoOp()`) actually correct?**
  _`MediaJobService` has 2 INFERRED edges - model-reasoned connections that need verification._
- **Should `Task` be split into smaller, more focused modules?**
  _Cohesion score 0.09778481012658227 - nodes in this community are weakly interconnected._