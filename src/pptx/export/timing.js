import { walk } from '../../xml/index.js';

/**
 * @typedef {import('../../xml/index.js').Xml} Xml
 * @typedef {import('../../xml/index.js').Element} Element
 */

/** @param {Xml} xml a slide can have its animation twice, for old and new programs */
const timingsIn = (xml) => [...walk(xml.root)].filter(({ local }) => local === 'timing');

/** @param {Xml} xml */
const inTimings = (xml) => timingsIn(xml).flatMap((timing) => [...walk(timing)]);

/**
 * What goes if something in an animation goes: the step of a sequence that it
 * lies in, an entry of the build list, or all of the animation.
 *
 * @param {Element} target
 */
function stepOf(target) {
  let step = target;
  while (step.parent && step.local !== 'timing') {
    if (step.parent.local === 'childTnLst' || step.parent.local === 'bldLst') return step;
    step = step.parent;
  }
  return step;
}

/** @param {Element} element */
const isEmptyList = ({ local, children }) =>
  (local === 'childTnLst' || local === 'bldLst') && children.length === 0;

/**
 * Takes steps out of an animation, and then what they leave empty.
 *
 * @param {Xml} xml
 * @param {(element: Element) => boolean} isGone
 * @returns {boolean} whether there was any
 */
function cutSteps(xml, isGone) {
  let found = false;
  for (;;) {
    const steps = new Set(
      inTimings(xml).flatMap((each) => {
        if (isEmptyList(each)) return each.local === 'bldLst' ? [each] : [stepOf(each)];
        return isGone(each) ? [stepOf(each)] : [];
      }),
    );
    if (steps.size === 0) return found;
    found = true;
    const isInside = (/** @type {Element} */ step) => {
      for (let each = step.parent; each; each = each.parent) if (steps.has(each)) return true;
      return false;
    };
    const outer = [...steps].filter((step) => !isInside(step));
    xml.splice(outer.map(({ start, end }) => ({ start, end, by: '' })));
  }
}

/**
 * The version of the slide that an element is for. A program plays only one.
 *
 * @param {Element} element
 */
function versionOf(element) {
  let each = element;
  while (each.local !== 'timing' && each.parent) each = each.parent;
  const { local = '', attributes = {} } = each.parent ?? {};
  return `${local} ${attributes.Requires ?? ''}`;
}

/** @param {Xml} xml */
const timersIn = (xml) =>
  new Set(
    inTimings(xml).flatMap((each) =>
      each.local === 'cTn' ? [`${versionOf(each)} ${each.attributes.id}`] : [],
    ),
  );

/**
 * Takes the animation of some shapes out of a slide, and the effects that wait
 * for it. The rest plays as before.
 *
 * @param {Xml} xml a slide
 * @param {(target: Element) => boolean} isGone asked for each target and each entry of the build list
 * @returns {{ stopped: boolean, waited: boolean }} `waited`: whether an effect of another shape went too
 */
export function stopAnimating(xml, isGone) {
  const timers = timersIn(xml);
  const stopped = cutSteps(xml, (each) => each.attributes.spid !== undefined && isGone(each));
  let waited = false;
  for (let left = timersIn(xml); ; left = timersIn(xml)) {
    const isWaiting = cutSteps(xml, (each) => {
      const timer = `${versionOf(each)} ${each.attributes.val}`;
      return each.local === 'tn' && timers.has(timer) && !left.has(timer);
    });
    if (!isWaiting) return { stopped, waited };
    waited = true;
  }
}
