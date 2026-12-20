// pdf.js 4.x ships only as an ES module; expose it as the global the app expects.
import * as pdfjsLib from './pdf.min.mjs';
window.pdfjsLib = pdfjsLib;
