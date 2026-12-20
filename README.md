# Indicator sample test

This private repository checks sample script extraction on a GitHub-hosted Windows runner. It is an early smoke test, not a working remote TradingCharts updater.

Files: To_Succeed_Indicator_Generator_Copy.html is the copied generator with built-in sample data. auto_update_copy.py is a copy of the broader updater and contains other modes. .github/workflows/sample.yml is the manual sample workflow.

To run: Open Actions, select "Sample extraction only", choose "Run workflow", leave main selected, and choose "Run workflow" again. Open the new run and the sample job to read the logs.

The job installs Microsoft Playwright from PyPI on a temporary runner and extracts only built-in sample data. It uses GitHub Actions allowance. Generated files are not retained as artifacts.

## Result

On 20 December 2026, run #1 succeeded. The extract-only step reported three sample scripts: Test_MP_TP (289 lines), Test_Nifty_MP_TP (142 lines), and Test_Nifty_min_max (39 lines).

## Limits

This test does not verify TradingCharts login, saving or publishing, does not use current BhavCopy, and does not prove that a live indicator can be updated with the laptop off. It did not update any TradingCharts indicators.
