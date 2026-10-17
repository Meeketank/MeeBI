// What a build without some part of Python (or R) says. Kept apart so the page
// can show them without loading the worker's code.

/** A Python visual, when the build has no matplotlib. */
export const NO_MATPLOTLIB = 'This build of MeeBI doesn\'t include matplotlib, so Python visuals can\'t draw. Rebuild it once with internet access so the Python packages (matplotlib and pandas) are bundled.';

/** R visuals need webR, which this build does not include. */
export const R_AVAILABLE = false;
export const R_UNAVAILABLE = 'R isn\'t available in this build of MeeBI. R would run through webR, which this build doesn\'t bundle. Use a Python visual instead: it draws with matplotlib from the same `dataset`.';
