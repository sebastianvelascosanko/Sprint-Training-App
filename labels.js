/* Day labels: plain keyword rules, no AI.
   The app reads the Program cell for each day and checks it against the rules below, top to bottom.
   Every rule whose keyword appears adds its label to the day tile. A rule with "stop: true"
   ends the check there, so "Vægt test" shows only "Weight test" and not "Weight" as well.
   If no rule matches, the tile shows a plain dot.
   To add a label: add a line here, and its name to "labels" in i18n.js (English and Danish). */
window.LABEL_RULES = [
  { label: "weightTest", match: /vægt\s*test|weight\s*test/i, stop: true },
  { label: "sprintTest", match: /sprint\s*test/i, stop: true },
  { label: "off",        match: /^\s*fri\s*$/i, stop: true },
  { label: "taper",      match: /taper/i, stop: true },
  { label: "sprint",     match: /warm\s*up|\d+\s*x\s*\d+/i },   // track sessions: "Warm up + …" or reps like "5x10m", "6x35sek"
  { label: "fartlek",    match: /fartle[gk]/i },
  { label: "mobility",   match: /mobility|mobilitet/i },
  { label: "plyo",       match: /plyo/i },
  { label: "weight",     match: /weight|vægt/i },
];
