import Automizer from '../src/automizer';
import { expectXml } from './helpers/expect-xml';
import JSZip from 'jszip';
import fs from 'fs';

/**
 * Slides, notesSlides, masters, layouts and themes are numbered after a
 * counter, like charts and images (see part-names-of-existing-parts.test.ts).
 * The number of existing parts is not the highest number in use if the root
 * template has gaps in its numbering - which every output written with
 * `removeExistingSlides` or `removeMaster()` has. A part copied to a number
 * that is taken overwrites a part of the root template.
 */

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

const readOutput = (file: string): Buffer =>
  fs.readFileSync(`${outputDir}/${file}`);

/**
 * Contents of all parts lying directly in one of the given `ppt/` folders.
 */
const readParts = async (
  file: Buffer,
  folders: string[],
): Promise<Record<string, string>> => {
  const zip = await JSZip.loadAsync(file);
  const pattern = new RegExp(`^ppt/(${folders.join('|')})/[^/]+$`);
  const parts: Record<string, string> = {};
  for (const name of Object.keys(zip.files).filter((name) =>
    pattern.test(name),
  )) {
    parts[name] = await zip.file(name).async('base64');
  }
  return parts;
};

const changedParts = (
  before: Record<string, string>,
  after: Record<string, string>,
): string[] =>
  Object.keys(before).filter((name) => after[name] !== before[name]);

/**
 * Targets of the relationships of ppt/presentation.xml with the given type.
 */
const presentationTargets = async (
  file: string,
  type: string,
): Promise<string[]> =>
  (await expectXml(file, 'ppt/_rels/presentation.xml.rels'))
    .elements('Relationship')
    .filter((rel) => rel.getAttribute('Type').split('/').pop() === type)
    .map((rel) => rel.getAttribute('Target'));

/**
 * PartNames of the Override entries of [Content_Types].xml in a folder.
 */
const overrides = async (file: string, folder: string): Promise<string[]> =>
  (await expectXml(file, '[Content_Types].xml'))
    .elements('Override')
    .map((override) => override.getAttribute('PartName'))
    .filter((partName) => partName.startsWith(`/ppt/${folder}/`));

test('slides added to an output written with removeExistingSlides get unused numbers', async () => {
  // The slide of the root template is dropped from the slide list, the
  // added slides are slide2 and slide3: two slides, highest number 3.
  const first = `part-numbers-with-gaps-slides-1.test.pptx`;
  await new Automizer({ templateDir, outputDir, removeExistingSlides: true })
    .loadRoot(`RootTemplate.pptx`)
    .load(`SlideWithShapes.pptx`, 'shapes')
    .addSlide('shapes', 1)
    .addSlide('shapes', 2)
    .write(first);

  expect(await presentationTargets(first, 'slide')).toEqual([
    'slides/slide2.xml',
    'slides/slide3.xml',
  ]);

  const second = `part-numbers-with-gaps-slides-2.test.pptx`;
  const result = await new Automizer({ templateDir, outputDir })
    .loadRoot(readOutput(first))
    .load(`SlideWithShapes.pptx`, 'shapes')
    .addSlide('shapes', 3)
    .write(second);

  expect(result.slides).toBe(3);

  // slide3 of the root template is still the slide it was
  const before = await readParts(readOutput(first), ['slides']);
  const after = await readParts(readOutput(second), ['slides']);
  expect(changedParts(before, after)).toEqual([]);
  expect(Object.keys(after)).toContain('ppt/slides/slide4.xml');

  // each slide is listed and typed once
  expect(await presentationTargets(second, 'slide')).toEqual([
    'slides/slide2.xml',
    'slides/slide3.xml',
    'slides/slide4.xml',
  ]);
  (await expectXml(second, 'ppt/presentation.xml')).toContainElementTimes(
    'p:sldId',
    3,
  );
  const slideOverrides = await overrides(second, 'slides');
  expect(new Set(slideOverrides).size).toBe(slideOverrides.length);
  expect(slideOverrides).toContain('/ppt/slides/slide4.xml');
});

test('a notesSlide numbered above the slides of the root template is kept', async () => {
  // One slide, its notes are notesSlide2: a slide copied to slide2 would
  // bring its own notesSlide2 along.
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${templateDir}/SlideWithNotes.pptx`),
  );
  for (const part of [
    'ppt/notesSlides/notesSlide1.xml',
    'ppt/notesSlides/_rels/notesSlide1.xml.rels',
  ]) {
    zip.file(
      part.replace('notesSlide1', 'notesSlide2'),
      await zip.file(part).async('nodebuffer'),
    );
    zip.remove(part);
  }
  for (const part of [
    '[Content_Types].xml',
    'ppt/slides/_rels/slide1.xml.rels',
  ]) {
    const xml = await zip.file(part).async('string');
    zip.file(
      part,
      xml.replace('notesSlides/notesSlide1.xml', 'notesSlides/notesSlide2.xml'),
    );
  }
  const root = await zip.generateAsync({ type: 'nodebuffer' });

  const output = `part-numbers-with-gaps-notes.test.pptx`;
  await new Automizer({ templateDir, outputDir })
    .loadRoot(root)
    .load(`SlideWithNotes.pptx`, 'notes')
    .addSlide('notes', 1)
    .write(output);

  const before = await readParts(root, ['slides', 'notesSlides']);
  const after = await readParts(readOutput(output), ['slides', 'notesSlides']);
  expect(changedParts(before, after)).toEqual([]);

  // slide and notes of the root still belong together, so do the new ones
  (
    await expectXml(output, 'ppt/notesSlides/_rels/notesSlide2.xml.rels')
  ).toHaveAttribute('Relationship', 'Target', '../slides/slide1.xml');
  (
    await expectXml(output, 'ppt/notesSlides/_rels/notesSlide3.xml.rels')
  ).toHaveAttribute('Relationship', 'Target', '../slides/slide3.xml');
  expect(await presentationTargets(output, 'slide')).toEqual([
    'slides/slide1.xml',
    'slides/slide3.xml',
  ]);
});

test('a master added to an output written with removeMaster gets unused numbers', async () => {
  // Master 1 and its layouts 1-12 are removed: one master (slideMaster2),
  // eight layouts (slideLayout13-20).
  const first = `part-numbers-with-gaps-masters-1.test.pptx`;
  await new Automizer({ templateDir, outputDir, removeExistingSlides: true })
    .loadRoot(`SlidesWithAdditionalMaster.pptx`)
    .load(`SlideWithShapes.pptx`, 'shapes')
    .addSlide('shapes', 1, (slide) => {
      slide.useSlideLayout(13);
    })
    .removeMaster(1)
    .write(first);

  expect(await presentationTargets(first, 'slideMaster')).toEqual([
    'slideMasters/slideMaster2.xml',
  ]);

  const second = `part-numbers-with-gaps-masters-2.test.pptx`;
  const result = await new Automizer({ templateDir, outputDir })
    .loadRoot(readOutput(first))
    .load(`SlideMasters.pptx`, 'masters')
    .addMaster('masters', 1)
    .write(second);

  expect(result.masters).toBe(2);

  // master, layouts and themes of the root template are untouched
  const folders = ['slideMasters', 'slideLayouts', 'theme'];
  const before = await readParts(readOutput(first), folders);
  const after = await readParts(readOutput(second), folders);
  expect(changedParts(before, after)).toEqual([]);
  expect(Object.keys(after)).toContain('ppt/slideMasters/slideMaster3.xml');
  expect(Object.keys(after)).toContain('ppt/slideLayouts/slideLayout21.xml');

  expect(await presentationTargets(second, 'slideMaster')).toEqual([
    'slideMasters/slideMaster2.xml',
    'slideMasters/slideMaster3.xml',
  ]);
  const layoutOverrides = await overrides(second, 'slideLayouts');
  expect(new Set(layoutOverrides).size).toBe(layoutOverrides.length);

  // the new master refers to its own layouts, all above the root's
  const layoutsOfNewMaster = (
    await expectXml(second, 'ppt/slideMasters/_rels/slideMaster3.xml.rels')
  )
    .elements('Relationship')
    .filter((rel) => rel.getAttribute('Type').endsWith('/slideLayout'))
    .map((rel) => Number(rel.getAttribute('Target').match(/(\d+)\.xml$/)[1]));
  expect(layoutsOfNewMaster.length).toBeGreaterThan(0);
  expect(Math.min(...layoutsOfNewMaster)).toBeGreaterThan(20);
});
