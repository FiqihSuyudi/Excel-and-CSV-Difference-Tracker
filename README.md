# Excel-and-CSV-Difference-Tracker
Advanced Excel change tracking tool with smart key detection, data comparison, and QA insights to identify dataset differences and ensure data accuracy.

🚀 Features
🔍 Smart Key Detection
Automatically detects the best key column(s) for comparison
Supports single and multi-column keys
Uses intelligent scoring (ID-like patterns, uniqueness, null handling)
⚡ Fast & Efficient Processing
Optional fast mode using data sampling for large datasets
Thread-safe execution to prevent UI freezing
🔄 Comprehensive Data Comparison
Detects:
Added rows
Deleted rows
Modified values
Added/removed columns
Prevents false positives by comparing only shared columns
🧠 Advanced Change Detection
Highlights exact differences using old → new format
Tracks:
Changed columns
Changed rows
Number of changes per column
📊 Interactive GUI Interface
Built with Tkinter
Easy file selection (OLD vs NEW)
Key selection & auto-detection
Toggle comparison modes (full / added-only)
🎯 Compact & Detailed Views
Full dataset comparison (wide format)
Compact preview showing:
Column-level changes
Old vs new values
Row summaries
🎨 Excel Export with Visual Highlighting
Automatically generates Excel reports with:
Changed cells → yellow
New rows → green
Deleted rows → red
New columns → blue
📈 Built-in QA Insights (Fast Mode)
Analyzes only changed data for performance
Detects:
Invalid date formats
Numeric parsing issues
Data type shifts
Whitespace inconsistencies
Provides actionable warnings and insights
📜 History Tracking
Saves comparison results automatically as CSV
Enables tracking of changes over time
🔁 Flexible Comparison Modes
Full comparison (rows + columns + values)
Added-only mode (lightweight, faster)
🧩 Robust Data Handling
Handles:
Missing values
Mixed data types
Duplicate keys (with warnings)
Column mismatches
🖥️ Detailed Context Viewer
Double-click any row to view:
OLD vs NEW data side-by-side
Highlighted differences
Navigation between changed columns
