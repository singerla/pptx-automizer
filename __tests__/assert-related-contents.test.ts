import Automizer, { ChartData, modify } from '../src/index';
import { ILogger } from '../src/helper/logger';
import { expectXml } from './helpers/expect-xml';
import { withoutPptxInvariants } from './helpers/setup-pptx-invariants';
import JSZip from 'jszip';
import fs from 'fs';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;
const mediaDir = `${__dirname}/media`;

const MODEL_REL =
  'http://schemas.microsoft.com/office/2017/06/relationships/model3d';
const INK_REL =
  'http://schemas.microsoft.com/office/2011/relationships/inkAction';
const CONTROL_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/control';

const MODEL_TYPE = 'model/gltf-binary';
const INK_TYPE = 'application/vnd.ms-office.inkAction+xml';

/**
 * A slide with related parts of kinds no shape class copies:
 * - a 3D model (a file with an extension of its own),
 * - an ink action part (an .xml part with a content type override),
 * - optionally an ActiveX control, which has a related part itself.
 */
const slideWithUnknownParts = async (withControl = false): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${templateDir}/threeSlidePres.pptx`),
  );
  const patch = async (file: string, replace: (xml: string) => string) =>
    zip.file(file, replace(await zip.file(file).async('string')));

  zip.file('ppt/media/model3d1.glb', 'model');
  zip.file('ppt/ink/inkAction1.xml', '<inkAction/>');
  if (withControl) {
    zip.file('ppt/activeX/activeX1.xml', '<ocx/>');
    zip.file(
      'ppt/activeX/_rels/activeX1.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary" Target="activeX1.bin"/></Relationships>',
    );
    zip.file('ppt/activeX/activeX1.bin', 'binary');
  }

  await patch('[Content_Types].xml', (xml) =>
    xml.replace(
      '<Override ',
      `<Default Extension="glb" ContentType="${MODEL_TYPE}"/>` +
        (withControl
          ? '<Default Extension="bin" ContentType="application/vnd.ms-office.activeX"/>' +
            '<Override PartName="/ppt/activeX/activeX1.xml" ContentType="application/vnd.ms-office.activeX+xml"/>'
          : '') +
        `<Override PartName="/ppt/ink/inkAction1.xml" ContentType="${INK_TYPE}"/><Override `,
    ),
  );
  await patch('ppt/slides/_rels/slide1.xml.rels', (xml) =>
    xml.replace(
      '</Relationships>',
      `<Relationship Id="rId90" Type="${MODEL_REL}" Target="../media/model3d1.glb"/>` +
        `<Relationship Id="rId91" Type="${INK_REL}" Target="../ink/inkAction1.xml"/>` +
        (withControl
          ? `<Relationship Id="rId92" Type="${CONTROL_REL}" Target="../activeX/activeX1.xml"/>`
          : '') +
        '</Relationships>',
    ),
  );
  // The parts are referred to from an extension list of the slide.
  await patch('ppt/slides/slide1.xml', (xml) =>
    xml.replace(
      '</p:cSld>',
      '<p:extLst><p:ext uri="{00000000-0000-0000-0000-000000000090}">' +
        '<x:parts xmlns:x="urn:pptx-automizer:test" r:model="rId90" r:ink="rId91"' +
        (withControl ? ' r:control="rId92"' : '') +
        '/></p:ext></p:extLst></p:cSld>',
    ),
  );

  return zip.generateAsync({ type: 'nodebuffer' });
};

const collectWarnings = () => {
  const warnings: string[] = [];
  const logger: ILogger = {
    error: () => undefined,
    warn: (message) => warnings.push(String(message)),
    info: () => undefined,
    debug: () => undefined,
  };
  return { warnings, logger };
};

const relationshipTargets = async (output: string) =>
  Object.fromEntries(
    (await expectXml(output, 'ppt/slides/_rels/slide2.xml.rels'))
      .elements('Relationship')
      .map((rel) => [rel.getAttribute('Id'), rel.getAttribute('Target')]),
  );

const partsOf = async (output: string) =>
  Object.keys(
    (await JSZip.loadAsync(fs.readFileSync(`${outputDir}/${output}`))).files,
  );

test.each([
  ['assertRelatedContents', { assertRelatedContents: true }, 0],
  // `showIntegrityInfo` alone has copied missing content since 0.3.2.
  ['showIntegrityInfo', { showIntegrityInfo: true }, 2],
])(
  '%s copies related parts no shape class knows',
  async (label, options, warned) => {
    const output = `assert-related-contents-${label}.test.pptx`;
    const { warnings, logger } = collectWarnings();

    await new Automizer({ templateDir, outputDir, logger, ...options })
      .loadRoot(`RootTemplate.pptx`)
      .load(await slideWithUnknownParts(), 'unknown')
      .addSlide('unknown', 1)
      .write(output);

    const targets = await relationshipTargets(output);
    expect(targets.rId90).toMatch(/^\.\.\/media\/model3d1-[0-9a-f]{10}\.glb$/);
    expect(targets.rId91).toMatch(/^\.\.\/ink\/inkAction1-[0-9a-f]{10}\.xml$/);

    const zip = await JSZip.loadAsync(
      fs.readFileSync(`${outputDir}/${output}`),
    );
    const model = targets.rId90.replace('../', 'ppt/');
    const ink = targets.rId91.replace('../', 'ppt/');
    expect(await zip.file(model).async('string')).toBe('model');
    expect(await zip.file(ink).async('string')).toBe('<inkAction/>');

    // The parts keep the content type they have in the source.
    const contentTypes = await expectXml(output, '[Content_Types].xml');
    expect(
      contentTypes
        .elements('Default')
        .find((element) => element.getAttribute('Extension') === 'glb')
        ?.getAttribute('ContentType'),
    ).toBe(MODEL_TYPE);
    expect(
      contentTypes
        .elements('Override')
        .find((element) => element.getAttribute('PartName') === `/${ink}`)
        ?.getAttribute('ContentType'),
    ).toBe(INK_TYPE);

    expect(
      warnings.filter((warning) =>
        warning.includes('was not copied from the source; copied as'),
      ),
    ).toHaveLength(warned);
  },
);

test('showIntegrityInfo reports and does not copy if assertRelatedContents is false', async () => {
  const output = `assert-related-contents-report.test.pptx`;
  const { warnings, logger } = collectWarnings();

  // The output keeps two relationships to parts it does not have.
  await withoutPptxInvariants(() =>
    new Automizer({
      templateDir,
      outputDir,
      logger,
      showIntegrityInfo: true,
      assertRelatedContents: false,
    })
      .loadRoot(`RootTemplate.pptx`)
      .load(slideWithUnknownPartsBuffer, 'unknown')
      .addSlide('unknown', 1)
      .write(output),
  );

  expect(await relationshipTargets(output)).toMatchObject({
    rId90: '../media/model3d1.glb',
    rId91: '../ink/inkAction1.xml',
  });
  expect(
    (await partsOf(output)).filter((part) => /model3d|inkAction/.test(part)),
  ).toEqual([]);

  expect(warnings).toEqual([
    'ppt/slides/slide2.xml: the target of rId90 (model3d), ppt/media/model3d1.glb, was not copied from the source; set assertRelatedContents: true to copy it.',
    'ppt/slides/slide2.xml: the target of rId91 (inkAction), ppt/ink/inkAction1.xml, was not copied from the source; set assertRelatedContents: true to copy it.',
  ]);
});

test('without the options nothing is reported or copied', async () => {
  const output = `assert-related-contents-off.test.pptx`;
  const { warnings, logger } = collectWarnings();

  await withoutPptxInvariants(() =>
    new Automizer({ templateDir, outputDir, logger })
      .loadRoot(`RootTemplate.pptx`)
      .load(slideWithUnknownPartsBuffer, 'unknown')
      .addSlide('unknown', 1)
      .write(output),
  );

  expect(
    (await partsOf(output)).filter((part) => /model3d|inkAction/.test(part)),
  ).toEqual([]);
  expect(warnings).toEqual([]);
});

test('a part with related parts of its own is reported, not copied', async () => {
  const output = `assert-related-contents-control.test.pptx`;
  const { warnings, logger } = collectWarnings();

  await withoutPptxInvariants(async () =>
    new Automizer({
      templateDir,
      outputDir,
      logger,
      assertRelatedContents: true,
    })
      .loadRoot(`RootTemplate.pptx`)
      .load(await slideWithUnknownParts(true), 'unknown')
      .addSlide('unknown', 1)
      .write(output),
  );

  expect((await relationshipTargets(output)).rId92).toBe(
    '../activeX/activeX1.xml',
  );
  expect(
    (await partsOf(output)).filter((part) => part.includes('activeX')),
  ).toEqual([]);
  expect(warnings).toEqual([
    'ppt/slides/slide2.xml: the target of rId92 (control), ppt/activeX/activeX1.xml, was not copied from the source; it has related parts of its own and cannot be copied by assertRelatedContents.',
  ]);
});

/*
 * Until 0.9.4, each of these threw `Could not find file ...` or wrote a
 * chart part without its relationships when missing content was copied:
 * the target of the relationship is written later in the run, or the
 * relationship is a leftover of a modified chart.
 */
describe('assertRelatedContents leaves alone what is not missing', () => {
  const options = {
    templateDir,
    outputDir,
    assertRelatedContents: true,
    showIntegrityInfo: true,
  };

  test('an internal link to a slide', async () => {
    const output = `assert-related-contents-link.test.pptx`;
    const { warnings, logger } = collectWarnings();

    await new Automizer({ ...options, logger })
      .loadRoot(`RootTemplate.pptx`)
      .load(`SlideWithLink.pptx`, 'link')
      .addSlide('link', 1)
      .write(output);

    expect(warnings).toEqual([]);
  });

  test('an image loaded by loadMediaBuffer()', async () => {
    const output = `assert-related-contents-media.test.pptx`;
    const { warnings, logger } = collectWarnings();

    await new Automizer({ ...options, logger })
      .loadRoot(`RootTemplate.pptx`)
      .loadMediaBuffer('custom.png', fs.readFileSync(`${mediaDir}/test.png`))
      .load(`SlideWithImages.pptx`, 'images')
      .addSlide('images', 1, (slide) => {
        slide.modifyElement('Grafik 5', [
          modify.setRelationTarget('custom.png'),
        ]);
      })
      .write(output);

    expect(await partsOf(output)).toContain('ppt/media/custom.png');
    expect(warnings).toEqual([]);
  });

  test('the leftover relationship of a modified chart', async () => {
    const output = `assert-related-contents-chart.test.pptx`;
    const { warnings, logger } = collectWarnings();
    const data = <ChartData>(<unknown>{
      series: [{ label: 'series s1' }],
      categories: [{ label: 'r1', values: [{ x: 10, y: 20 }] }],
    });

    await new Automizer({ ...options, logger })
      .loadRoot(`RootTemplate.pptx`)
      .load(`ChartScatter.pptx`, 'charts')
      .addSlide('charts', 4, (slide) => {
        slide.modifyElement('ScatterPointLabel', [
          modify.setChartScatter(data),
        ]);
      })
      .addSlide('charts', 1, (slide) => {
        slide.modifyElement('Scatter', [modify.setChartScatter(data)]);
      })
      .write(output);

    // The relationship of the source chart is still on the slide, and no
    // element refers to it.
    const leftover = (
      await expectXml(output, 'ppt/slides/_rels/slide2.xml.rels')
    )
      .elements('Relationship')
      .find((rel) => rel.getAttribute('Id') === 'rId2');
    expect(leftover.getAttribute('Target')).toBe('../charts/chart4.xml');
    expect(
      (await expectXml(output, 'ppt/slides/slide2.xml')).raw(),
    ).not.toContain('r:id="rId2"');

    expect(warnings).toEqual([]);
    // No second, incomplete copy of a chart part.
    expect(
      (await partsOf(output)).filter((part) =>
        /^ppt\/charts\/chart[^/]*-[0-9a-f]{10}\.xml$/.test(part),
      ),
    ).toEqual([]);
  });
});

let slideWithUnknownPartsBuffer: Buffer;
beforeAll(async () => {
  slideWithUnknownPartsBuffer = await slideWithUnknownParts();
});
