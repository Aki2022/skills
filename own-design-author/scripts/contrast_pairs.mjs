// Contrast ratios for a batch of colour pairs, for the Python side (brand_core.py): reads
// [{"fg": "#rrggbb", "bg": "#rrggbb"}, ...] on stdin and prints the ratios as a JSON array.
// The ratio is computed by contrast_kit.mjs, the one place that spells the formula; this file only reads hex and calls it.
import { readFileSync } from 'node:fs';
import { contrastKit } from './contrast_kit.mjs';

const HEX = /^#[0-9a-fA-F]{6}$/;
const channels = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));

const pairs = JSON.parse(readFileSync(0, 'utf8'));
if (!Array.isArray(pairs)) throw new Error('a list of {fg, bg} pairs is required');
const ratios = pairs.map(({ fg, bg }) => {
  if (!HEX.test(fg) || !HEX.test(bg)) throw new Error(`six-digit hex colours are required: ${fg} ${bg}`);
  return contrastKit.ratio(channels(fg), channels(bg));
});
process.stdout.write(JSON.stringify(ratios));
