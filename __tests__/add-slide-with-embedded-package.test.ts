import Automizer from '../src/automizer';
import { XmlRelationshipHelper } from '../src/helper/xml-relationship-helper';
import { expectXml } from './helpers/expect-xml';
import JSZip from 'jszip';
import fs from 'fs';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

const PACKAGE_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';

/**
 * A slide with an embedded Excel workbook (Insert > Object), as PowerPoint
 * writes it: a p:oleObj related to the workbook by a `package`
 * relationship. The relationship is listed before the slide layout.
 */
const slideWithEmbeddedWorkbook = async (
  packageRelFirst = true,
): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${templateDir}/threeSlidePres.pptx`),
  );
  zip.file('ppt/embeddings/Microsoft_Excel_Worksheet.xlsx', 'workbook');

  const contentTypes = await zip.file('[Content_Types].xml').async('string');
  zip.file(
    '[Content_Types].xml',
    contentTypes.replace(
      '<Default ',
      '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Default ',
    ),
  );

  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  const packageRel = `<Relationship Id="rId90" Type="${PACKAGE_REL}" Target="../embeddings/Microsoft_Excel_Worksheet.xlsx"/>`;
  const relsXml = await zip.file(rels).async('string');
  zip.file(
    rels,
    packageRelFirst
      ? relsXml.replace('<Relationship ', `${packageRel}<Relationship `)
      : relsXml.replace('</Relationships>', `${packageRel}</Relationships>`),
  );

  const slide = 'ppt/slides/slide1.xml';
  zip.file(
    slide,
    (await zip.file(slide).async('string')).replace(
      '</p:spTree>',
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Workbook"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
        '<p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">' +
        '<p:oleObj progId="Excel.Sheet.12" r:id="rId90"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame></p:spTree>',
    ),
  );

  return zip.generateAsync({ type: 'nodebuffer' });
};

test('a package relationship only matches an embeddings prefix', () => {
  const embeddings = '../embeddings/Microsoft_Excel_Worksheet.xlsx';

  expect(
    XmlRelationshipHelper.targetMatchesRelationship(
      'package',
      '',
      embeddings,
      '../embeddings/',
    ),
  ).toBe(true);

  for (const prefix of [
    '../charts/chart',
    '../diagrams/data',
    '../slideLayouts/slideLayout',
  ]) {
    expect(
      XmlRelationshipHelper.targetMatchesRelationship(
        'package',
        prefix.split('/').pop(),
        embeddings,
        prefix,
      ),
    ).toBe(false);
  }
});

/**
 * What the output says about the workbook embedded on a slide: its
 * relationship, the part it points at and the content type of that part.
 */
const embeddedWorkbook = async (output: string, slideNumber: number) => {
  const rels = (
    await expectXml(output, `ppt/slides/_rels/slide${slideNumber}.xml.rels`)
  ).elements('Relationship');
  const packageRels = rels.filter(
    (rel) => rel.getAttribute('Type') === PACKAGE_REL,
  );
  const target = packageRels[0]?.getAttribute('Target');
  const partName = target?.replace('..', '/ppt');

  const zip = await JSZip.loadAsync(fs.readFileSync(`${outputDir}/${output}`));
  const part = partName && zip.file(partName.substring(1));

  return {
    packageRels: packageRels.length,
    layoutRels: rels.filter((rel) =>
      rel.getAttribute('Type').endsWith('/slideLayout'),
    ).length,
    rId: packageRels[0]?.getAttribute('Id'),
    target,
    content: part ? await part.async('string') : undefined,
    contentTypes: (await expectXml(output, '[Content_Types].xml'))
      .elements('Override')
      .filter((override) => override.getAttribute('PartName') === partName)
      .map((override) => override.getAttribute('ContentType')),
    embeddings: Object.keys(zip.files).filter((name) =>
      /^ppt\/embeddings\/[^/]+$/.test(name),
    ),
  };
};

const SHEET =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// Default options on purpose: `showIntegrityInfo` copies missing related
// content as a side effect, which would hide a workbook that is not copied.
test.each([
  ['package relationship listed first', true, {}],
  ['package relationship listed last', false, {}],
  ['cleanup', true, { cleanup: true, removeExistingSlides: true }],
])(
  'append a slide with an embedded Excel object (%s)',
  async (name, packageRelFirst, params) => {
    const output = `add-slide-with-embedded-package-${name.replace(/ /g, '-')}.test.pptx`;
    const automizer = new Automizer({ templateDir, outputDir, ...params });

    const result = await automizer
      .loadRoot(`RootTemplate.pptx`)
      .load(await slideWithEmbeddedWorkbook(packageRelFirst), 'workbook')
      .addSlide('workbook', 1)
      .write(output);

    expect(result.charts).toBe(0);

    // The workbook is copied along with the slide: one package relation
    // that points at an existing part of the right type - and one layout.
    const workbook = await embeddedWorkbook(output, 2);
    expect(workbook.packageRels).toBe(1);
    expect(workbook.layoutRels).toBe(1);
    expect(workbook.target).toBe('../embeddings/oleObject1.xlsx');
    expect(workbook.content).toBe('workbook');
    expect(workbook.contentTypes).toEqual([SHEET]);
    expect(workbook.embeddings).toEqual(['ppt/embeddings/oleObject1.xlsx']);

    // The frame on the slide refers to the relation of the copied workbook
    (await expectXml(output, 'ppt/slides/slide2.xml')).toHaveAttribute(
      'p:oleObj',
      'r:id',
      workbook.rId,
    );
  },
);

test('embedded Excel objects of two slides are copied as two parts', async () => {
  const output = `add-slide-with-embedded-package-twice.test.pptx`;
  const automizer = new Automizer({ templateDir, outputDir });

  await automizer
    .loadRoot(`RootTemplate.pptx`)
    .load(await slideWithEmbeddedWorkbook(), 'workbook')
    .addSlide('workbook', 1)
    .addSlide('workbook', 1)
    .write(output);

  expect((await embeddedWorkbook(output, 2)).target).toBe(
    '../embeddings/oleObject1.xlsx',
  );
  const second = await embeddedWorkbook(output, 3);
  expect(second.target).toBe('../embeddings/oleObject2.xlsx');
  expect(second.content).toBe('workbook');
  expect(second.contentTypes).toEqual([SHEET]);
});
