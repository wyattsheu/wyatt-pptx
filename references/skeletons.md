# How the deck argues

Pick one skeleton before writing a single slide. The skeleton fixes the order
of the argument; it says nothing about how the slides look.

## By purpose

| Skeleton | Use it when | Order |
|---|---|---|
| **Conclusion first** | You need a decision, approval or resources | the ask → the two or three reasons → evidence for each → cost and risk → the ask again |
| **Story** | You must make people care: a pitch, a case, a retrospective | where things stood → what went wrong or what is at stake → the turn → what it led to → what comes next |
| **Walkthrough** | You teach, or explain something you built | the goal → the whole in one picture → each part in the order it is used → it working → limits → how to use it |
| **Briefing** | A status update for people who know the context | what changed since last time → evidence → what it means → blockers and decisions needed → next steps |
| **Showcase** | A demo, a launch, a portfolio | the thing itself, large → three moments that show what it does → one number → where to get it |

Rules that hold for all of them:

- The first content slide answers "why should I listen". The last slide says
  what to do or remember; it is never "Thank you" or "Q&A".
- One claim per slide. A slide that needs "and" in its title is two slides.
- A 10-minute talk carries about 8 to 12 slides. Cut slides before shrinking type.
- If the deck will be read without you, each slide needs one more sentence
  than a presented slide would; put it in a `callout`, not in smaller text.

## Research talks, by kind of paper

Open with two answers in plain words: what question was open, and what the
field can now do or know. Then:

| Paper | Order |
|---|---|
| Method (model, algorithm) | bottleneck in prior work → the idea → architecture → the design choices that matter → evaluation setup → main results against baselines → ablations and failures → limits → what transfers to our work |
| System (robot, real-world pipeline) | task and constraints → system overview → sensing and hardware → each module's job → real-world results with trial counts → failure modes → the gap to our setup |
| Resource (dataset, benchmark, simulator) | what existing resources lack → what was built and how → scale and quality checks, with samples → what baselines score and what that reveals → how we could use it |
| Survey | scope → taxonomy on one slide → per branch: a representative work and its trade-off → comparison table → open problems → where our work sits |
| Analysis (an empirical finding) | the surprising claim → experimental design → evidence → alternative explanations ruled out → what it changes |

Use the paper's own figures (crop them with `scripts/figure.py`), keep their
legends and axes, and cite figure and table numbers. Separate what the authors
claim from what you conclude.

## Implementation report

You built or reproduced something; the room must come to trust it.

target and the test for "done" → architecture (`layers` or `steps`, mark what
is yours) → it running (screenshot, clip, log in `code`) → your numbers beside
the reference's in the same setting, gap stated → what broke and how it was
fixed → limits and how to run it → next step.

## Terminology ledger

While reading the sources, list each model, dataset, metric and abbreviation
once, with the spelling the deck will use and the variants it will not:

```python
deck.terms({"3DGS": ["3D-GS", "Gaussian splatting"], "PSNR": ["psnr"]})
```

`qa.py` warns for every slide, notes included, where a variant appears. Spell
out an abbreviation the first time it is used.
