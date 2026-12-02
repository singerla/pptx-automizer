import Automizer from '../src/automizer';
import { expectXml } from './helpers/expect-xml';
import JSZip from 'jszip';
import fs from 'fs';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// A 1x1 png, used as bullet and as picture.
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64',
);

const BULLET = '<a:buBlip><a:blip r:embed="rId90"/></a:buBlip>';

const paragraph = (text: string, runProps = '<a:rPr lang="en-US"/>') =>
  `<a:p><a:pPr marL="342900" indent="-342900">${BULLET}</a:pPr><a:r>${runProps}<a:t>${text}</a:t></a:r></a:p>`;

const textBox = (id: number, name: string, body: string, fill = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="457200" y="${
    (id - 89) * 914400
  }"/><a:ext cx="3657600" cy="822960"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;

const LINK = '<a:rPr lang="en-US"><a:hlinkClick r:id="rId91"/></a:rPr>';

/**
 * threeSlidePres.pptx with a picture bullet (Bullets > Picture) - on three
 * text boxes and a linked picture of slide 1, on a text box of the layout of
 * slide 1, or in the body style of the slide master.
 */
const withPictureBullets = async (
  where: 'slide' | 'layout' | 'master',
): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${templateDir}/threeSlidePres.pptx`),
  );
  const patch = async (file: string, replace: (xml: string) => string) =>
    zip.file(file, replace(await zip.file(file).async('string')));
  const addRels = (file: string, more = '') =>
    patch(file, (xml) =>
      xml.replace(
        '</Relationships>',
        `<Relationship Id="rId90" Type="${REL}/image" Target="../media/bullet90.png"/>${more}</Relationships>`,
      ),
    );

  zip.file('ppt/media/bullet90.png', PNG);
  await patch('[Content_Types].xml', (xml) =>
    xml.replace(
      '<Override ',
      '<Default Extension="png" ContentType="image/png"/><Override ',
    ),
  );

  if (where === 'slide') {
    await addRels(
      'ppt/slides/_rels/slide1.xml.rels',
      `<Relationship Id="rId91" Type="${REL}/hyperlink" Target="https://example.org/" TargetMode="External"/>`,
    );
    await patch('ppt/slides/slide1.xml', (xml) =>
      xml.replace(
        '</p:spTree>',
        textBox(90, 'Bullets', paragraph('one') + paragraph('two')) +
          textBox(91, 'BulletsWithLink', paragraph('link', LINK)) +
          textBox(
            92,
            'FilledWithLink',
            `<a:p><a:r>${LINK}<a:t>link</a:t></a:r></a:p>`,
            '<a:blipFill><a:blip r:embed="rId90"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>',
          ) +
          '<p:pic><p:nvPicPr><p:cNvPr id="93" name="PictureWithLink"><a:hlinkClick r:id="rId91"/></p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
          '<p:blipFill><a:blip r:embed="rId90"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
          '<p:spPr><a:xfrm><a:off x="4572000" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' +
          '</p:spTree>',
      ),
    );
  }

  if (where === 'layout') {
    const slideRels = await zip
      .file('ppt/slides/_rels/slide1.xml.rels')
      .async('string');
    const layout = /slideLayouts\/(slideLayout\d+)\.xml/.exec(slideRels)[1];
    await addRels(`ppt/slideLayouts/_rels/${layout}.xml.rels`);
    await patch(`ppt/slideLayouts/${layout}.xml`, (xml) =>
      xml.replace(
        '</p:spTree>',
        textBox(90, 'Bullets', paragraph('layout')) + '</p:spTree>',
      ),
    );
  }

  if (where === 'master') {
    await addRels('ppt/slideMasters/_rels/slideMaster1.xml.rels');
    await patch('ppt/slideMasters/slideMaster1.xml', (xml) => {
      // In a:lvl1pPr of p:bodyStyle, a bullet goes before a:defRPr.
      const level1 = xml.indexOf('<a:lvl1pPr', xml.indexOf('<p:bodyStyle>'));
      const at = xml.indexOf('<a:defRPr', level1);
      return xml.slice(0, at) + BULLET + xml.slice(at);
    });
  }

  return zip.generateAsync({ type: 'nodebuffer' });
};

/**
 * The picture bullets of a part of an output file, each with the target of
 * the relationship its a:blip refers to and whether that file is the bullet
 * image.
 */
const pictureBullets = async (outputFile: string, part: string) => {
  const dir = part.slice(0, part.lastIndexOf('/'));
  const rels = await expectXml(
    outputFile,
    `${dir}/_rels/${part.slice(dir.length + 1)}.rels`,
  );
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${outputDir}/${outputFile}`),
  );
  const bullets = [];
  for (const buBlip of (await expectXml(outputFile, part)).elements(
    'a:buBlip',
  )) {
    const rId = buBlip
      .getElementsByTagName('a:blip')[0]
      .getAttribute('r:embed');
    const rel = rels
      .elements('Relationship')
      .find((rel) => rel.getAttribute('Id') === rId);
    const media = zip.file(rel?.getAttribute('Target').replace('../', 'ppt/'));
    bullets.push({
      type: rel?.getAttribute('Type'),
      isBulletImage: !!media && PNG.equals(await media.async('nodebuffer')),
    });
  }
  return bullets;
};

const BULLET_IMAGE = { type: `${REL}/image`, isBulletImage: true };

test.each([
  ['default options', false],
  ['cleanup', true],
])('a copied slide keeps its picture bullets (%s)', async (label, cleanup) => {
  const output = `picture-bullets-slide-${label.split(' ')[0]}.test.pptx`;
  const options = { cleanup, removeExistingSlides: cleanup };

  await new Automizer({ templateDir, outputDir, ...options })
    .loadRoot(`RootTemplate.pptx`)
    .load(await withPictureBullets('slide'), 'bullets')
    .addSlide('bullets', 1)
    .write(output);

  // The root has one slide, which stays slide1.xml until it is removed.
  expect(await pictureBullets(output, 'ppt/slides/slide2.xml')).toEqual([
    BULLET_IMAGE,
    BULLET_IMAGE,
    BULLET_IMAGE,
  ]);

  // The paragraph properties around the bullet are kept, too.
  const paragraphs = (
    await expectXml(output, 'ppt/slides/slide2.xml')
  ).elements('a:pPr');
  expect(
    paragraphs.filter((pPr) => pPr.getAttribute('marL') === '342900'),
  ).toHaveLength(3);
});

test.each([
  ['a text box', 'Bullets', 2],
  ['a text box with a hyperlink', 'BulletsWithLink', 1],
])(
  'an added element keeps its picture bullets (%s)',
  async (label, shape, count) => {
    const output = `picture-bullets-element-${shape}.test.pptx`;

    await new Automizer({ templateDir, outputDir })
      .loadRoot(`RootTemplate.pptx`)
      .load(await withPictureBullets('slide'), 'bullets')
      .load(`SlideWithImages.pptx`, 'images')
      .addSlide('images', 1, (slide) => {
        slide.addElement('bullets', 1, shape);
      })
      .write(output);

    expect(await pictureBullets(output, 'ppt/slides/slide2.xml')).toEqual(
      Array(count).fill(BULLET_IMAGE),
    );
  },
);

test.each(['FilledWithLink', 'PictureWithLink'])(
  'an added element with an image and a hyperlink gets both relationships (%s)',
  async (shape) => {
    const output = `picture-bullets-element-${shape}.test.pptx`;

    await new Automizer({ templateDir, outputDir })
      .loadRoot(`RootTemplate.pptx`)
      .load(await withPictureBullets('slide'), 'bullets')
      .load(`SlideWithImages.pptx`, 'images')
      .addSlide('images', 1, (slide) => {
        slide.addElement('bullets', 1, shape);
      })
      .write(output);

    const slide = await expectXml(output, 'ppt/slides/slide2.xml');
    const added = slide
      .elements(shape === 'PictureWithLink' ? 'p:pic' : 'p:sp')
      .find((element) =>
        Array.from(element.getElementsByTagName('p:cNvPr')).some(
          (cNvPr) => cNvPr.getAttribute('name') === shape,
        ),
      );
    const relationship = async (rId: string) =>
      (await expectXml(output, 'ppt/slides/_rels/slide2.xml.rels'))
        .elements('Relationship')
        .find((rel) => rel.getAttribute('Id') === rId);

    const image = await relationship(
      added.getElementsByTagName('a:blip')[0].getAttribute('r:embed'),
    );
    expect(image?.getAttribute('Type')).toBe(`${REL}/image`);

    const link = await relationship(
      added.getElementsByTagName('a:hlinkClick')[0].getAttribute('r:id'),
    );
    expect(link?.getAttribute('Type')).toBe(`${REL}/hyperlink`);
    expect(link?.getAttribute('Target')).toBe('https://example.org/');
  },
);

test.each([
  ['layout', 'slideLayouts', /^slideLayout\d+\.xml$/],
  ['master', 'slideMasters', /^slideMaster\d+\.xml$/],
] as const)(
  'an imported %s keeps its picture bullets',
  async (where, folder, partName) => {
    const output = `picture-bullets-${where}.test.pptx`;
    const partsOf = async (file: Buffer) =>
      Object.keys((await JSZip.loadAsync(file)).files).filter(
        (name) =>
          name.startsWith(`ppt/${folder}/`) &&
          partName.test(name.slice(`ppt/${folder}/`.length)),
      );
    const rootParts = await partsOf(
      fs.readFileSync(`${templateDir}/RootTemplate.pptx`),
    );

    await new Automizer({
      templateDir,
      outputDir,
      autoImportSlideMasters: true,
    })
      .loadRoot(`RootTemplate.pptx`)
      .load(await withPictureBullets(where), 'bullets')
      .addSlide('bullets', 1)
      .write(output);

    const imported = (
      await partsOf(fs.readFileSync(`${outputDir}/${output}`))
    ).filter((part) => !rootParts.includes(part));

    const bullets = [];
    for (const part of imported) {
      bullets.push(...(await pictureBullets(output, part)));
    }
    expect(bullets).toEqual([BULLET_IMAGE]);
  },
);

test('a deck that is root and source keeps the bullet image, with cleanup', async () => {
  const deck = `picture-bullets-in-place-0.test.pptx`;
  fs.mkdirSync(outputDir, { recursive: true });
  fs.writeFileSync(`${outputDir}/${deck}`, await withPictureBullets('slide'));

  // Written twice: the output of the first run is root and source of the
  // second.
  for (const run of [1, 2]) {
    await new Automizer({ templateDir: outputDir, outputDir, cleanup: true })
      .loadRoot(`picture-bullets-in-place-${run - 1}.test.pptx`)
      .load(`picture-bullets-in-place-${run - 1}.test.pptx`, 'self')
      .addSlide('self', 1)
      .write(`picture-bullets-in-place-${run}.test.pptx`);
  }

  for (const slide of [1, 4, 5]) {
    expect(
      await pictureBullets(
        `picture-bullets-in-place-2.test.pptx`,
        `ppt/slides/slide${slide}.xml`,
      ),
    ).toEqual([BULLET_IMAGE, BULLET_IMAGE, BULLET_IMAGE]);
  }
});
