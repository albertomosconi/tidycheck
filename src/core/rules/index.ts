/**
 * Rule registry. To add a rule: create a module exporting a `Rule`, then add it to ALL_RULES
 * (the order here is the order shown in the side panel). See README.md › "Adding a rule".
 */
import { OptionValues, Rule } from "../types";
import { bodyAlignment } from "./bodyAlignment";
import { bodyDirectFormatting } from "./bodyDirectFormatting";
import { captionDirectFormatting } from "./captionDirectFormatting";
import { captionManualNumber } from "./captionManualNumber";
import { captionMissing } from "./captionMissing";
import { captionMixedLabels } from "./captionMixedLabels";
import { captionStyle } from "./captionStyle";
import { doubleSpaces } from "./doubleSpaces";
import { emptyParagraphs } from "./emptyParagraphs";
import { headingDirectFormatting } from "./headingDirectFormatting";
import { headingEmpty } from "./headingEmpty";
import { headingFake } from "./headingFake";
import { headingFirstLevel } from "./headingFirstLevel";
import { headingSkippedLevel } from "./headingSkippedLevel";
import { pageBreakBeforeHeading } from "./pageBreakBeforeHeading";
import { styleNotAllowed } from "./styleNotAllowed";

/** Widens a rule with specific option types to the generic Rule type used by the engine. */
const r = <O extends OptionValues>(rule: Rule<O>): Rule => rule as unknown as Rule;

export const ALL_RULES: Rule[] = [
  // Headings
  r(headingSkippedLevel),
  r(headingFirstLevel),
  r(headingEmpty),
  r(headingFake),
  r(headingDirectFormatting),
  // Figures, tables, captions
  r(captionMissing),
  r(captionStyle),
  r(captionDirectFormatting),
  r(captionManualNumber),
  r(captionMixedLabels),
  // Styles and formatting
  r(styleNotAllowed),
  r(bodyDirectFormatting),
  r(bodyAlignment),
  r(emptyParagraphs),
  r(doubleSpaces),
  r(pageBreakBeforeHeading),
];
