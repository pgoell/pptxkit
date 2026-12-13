import { child, walk } from '../../xml/index.js';

/**
 * @typedef {import('../../xml/index.js').Xml} Xml
 * @typedef {import('../../xml/index.js').Element} Element
 */

/**
 * The largest piece of an animation that holds nothing but this target.
 *
 * @param {Element} target
 */
function effectOf(target) {
  let effect = target;
  while (effect.parent && effect.parent.local !== 'childTnLst') effect = effect.parent;
  while (effect.parent?.children.length === 1) {
    const node = effect.parent.parent?.parent;
    if (effect.parent.local !== 'childTnLst' || !node?.parent) break;
    effect = node;
  }
  return effect;
}

/**
 * Takes the animation of some shapes out of a slide. The rest plays as before.
 *
 * @param {Xml} xml a slide
 * @param {(target: Element) => boolean} isGone asked for each `spTgt` and each entry of the build list
 * @returns {boolean} whether there was any
 */
export function stopAnimating(xml, isGone) {
  let found = false;
  for (;;) {
    const timing = child(xml.root, 'timing');
    const target = [...walk(timing)].find(
      (each) => each.attributes.spid !== undefined && isGone(each),
    );
    if (!timing || !target) return found;
    found = true;
    const list = target.parent;
    if (list?.local === 'bldLst') {
      xml.replace(list.children.length === 1 ? list : target, '');
      continue;
    }
    const effect = effectOf(target);
    const isAll = !effect.parent || effect.parent.local === 'tnLst' || effect === timing;
    xml.replace(isAll ? timing : effect, '');
  }
}
