# Process Bottleneck Analysis: Recorded Business Tasks

**Type:** Portfolio project (business analysis / process improvement)
**Data:** Microsoft `50BusinessAssignmentsLog` (public, GitHub). Automated UI recordings of 50 business processes.
**Tools:** Python (pandas), Excel (openpyxl workbook with charts)
**Scope note:** This is a public practice dataset. It is not employer data, and it contains no revenue or customer figures.

## Question
Where does time go in routine business tasks, and what would make them faster?

## Approach
1. Cleaned the 5,718 recorded steps and sorted them by run and timestamp.
2. Calculated run duration, step count, application switches and typing steps per run (165 runs).
3. Compared switch-heavy and switch-light runs, and looked at which processes are slowest.
4. Normalised event labels (619 raw labels to 556 after normalising case and punctuation) to test whether stage-level analysis is reliable.

## Findings
- **Effort, not switching, drives duration.** Run time correlates with step count (r = 0.84) much more strongly than with app switches (r = 0.38).
- **Clicking dominates.** Clicks, presses and selections are 78% of steps; typing and keystrokes are 20%. The biggest efficiency gain is fewer repeated clicks, through templates, saved views or automation.
- **Switch-heavy runs were not slower.** The High-switch third ran in a median 2.97 minutes against 4.87 for the Low-switch third, because those runs had fewer steps (median 28 vs 40). Switching looks like a symptom of task size, not the cause of delay.
- **Process times vary widely.** Median run times by process range from 0.9 to 7.8 minutes. Slower processes have more steps (r = 0.88) and more app switches (r = 0.50), so at process level both matter.
- **Event labelling is inconsistent.** Near-duplicate labels (e.g. "Connect the database server with podcasting app" and the same text with a full stop) mean stage-level reporting needs a controlled list of event names before it can be trusted.

## Recommendations
1. Target the highest-step processes first, since they carry most of the time.
2. Replace repeated clicking with templates, saved views or scripted steps for the most common sequences.
3. Introduce a controlled event-name list so task stages can be reported consistently.
4. Measure again after changes, using median run time and steps per run as the success measures.

## Limitations
- Only 3 runs per process on average, so process-level medians are indicative, not conclusive.
- Recordings are of simulated or sample office tasks, so the times do not reflect any real organisation.
- Event-stage durations are approximate because labels are inconsistent.

## Files
- `build_portfolio.py`: reproduces every figure in this README and the workbook.
- `Process_Bottleneck_Analysis.xlsx`: Summary, Switch bands, Processes, Runs (with scatter chart), Data quality.
- `Recorded_Business_Tasks.csv`: source data, from the Microsoft repository.

## CV bullets (use only the ones you're comfortable defending in interview)
- Analysed 5,718 recorded steps across 165 task runs of 50 business processes; identified step count as the main driver of run time (r = 0.84) and clicks as 78% of effort.
- Built a reproducible Python and Excel analysis with a summary, process ranking and data-quality review; found 619 raw event labels that reduce to 556 after normalising, a reporting risk for stage-level analysis.
- Recommended templates and automation for repetitive clicking, and a controlled event-naming list, with median run time and steps per run as success measures.
