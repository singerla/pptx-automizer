import slugify from 'slugify';
import { ShapeTargetType } from '../types/types';

/**
 * Any numbered part sharing the `ppt/<prefix>s/<prefix><n>.xml` convention.
 */
type NumberedPartPrefix = ShapeTargetType | 'notesSlide';

/**
 * Central builder for all part paths inside a .pptx archive.
 *
 * OOXML paths follow strict conventions (`ppt/slides/slide<n>.xml`,
 * `ppt/slides/_rels/slide<n>.xml.rels`, …). Build them here instead of
 * inlining template strings — one typo-prone convention, one place.
 *
 * Numbering is 1-based and file-name-driven throughout.
 */
export class PptPaths {
  static readonly presentation = 'ppt/presentation.xml';
  static readonly presentationRels = 'ppt/_rels/presentation.xml.rels';
  static readonly contentTypes = '[Content_Types].xml';
  static readonly mediaDir = 'ppt/media';
  static readonly drawingsDir = 'ppt/drawings';
  static readonly slidesDir = 'ppt/slides';
  static readonly notesSlidesDir = 'ppt/notesSlides';
  static readonly slideMastersDir = 'ppt/slideMasters';
  static readonly slideLayoutsDir = 'ppt/slideLayouts';
  static readonly themeDir = 'ppt/theme';
  static readonly chartsDir = 'ppt/charts';
  static readonly diagramsDir = 'ppt/diagrams';
  static readonly embeddingsDir = 'ppt/embeddings';

  /**
   * Generic numbered part: `ppt/<prefix>s/<prefix><n>.xml`.
   * Covers slide, slideMaster, slideLayout and notesSlide.
   */
  static part(prefix: NumberedPartPrefix, n: number): string {
    return `ppt/${prefix}s/${prefix}${n}.xml`;
  }

  /**
   * Relationships file of a numbered part:
   * `ppt/<prefix>s/_rels/<prefix><n>.xml.rels`.
   */
  static partRels(prefix: NumberedPartPrefix, n: number): string {
    return `ppt/${prefix}s/_rels/${prefix}${n}.xml.rels`;
  }

  static slide(n: number): string {
    return PptPaths.part('slide', n);
  }

  static slideRels(n: number): string {
    return PptPaths.partRels('slide', n);
  }

  static slideMaster(n: number): string {
    return PptPaths.part('slideMaster', n);
  }

  static slideMasterRels(n: number): string {
    return PptPaths.partRels('slideMaster', n);
  }

  static slideLayout(n: number): string {
    return PptPaths.part('slideLayout', n);
  }

  static slideLayoutRels(n: number): string {
    return PptPaths.partRels('slideLayout', n);
  }

  static notesSlide(n: number): string {
    return PptPaths.part('notesSlide', n);
  }

  static notesSlideRels(n: number): string {
    return PptPaths.partRels('notesSlide', n);
  }

  static theme(n: number | string): string {
    return `ppt/theme/theme${n}.xml`;
  }

  /**
   * Numbered part in `ppt/charts/`: pass 'chart', 'chartEx', 'style'
   * or 'colors' as name.
   */
  static chartPart(name: string, n: number): string {
    return `ppt/charts/${name}${n}.xml`;
  }

  static chartPartRels(name: string, n: number): string {
    return `ppt/charts/_rels/${name}${n}.xml.rels`;
  }

  static media(filename: string): string {
    return `ppt/media/${filename}`;
  }

  /**
   * The part a file loaded by `loadMedia()` / `loadMediaBuffer()` is written
   * to at the end of a run.
   */
  static loadedMedia(file: { file: string; prefix?: string }): string {
    return PptPaths.media(slugify((file.prefix || '') + file.file));
  }

  /**
   * Resolves the `Target` of a relationship of a part in `partDir`
   * (`ppt/slides/`) to a path in the archive: `../media/image1.png`,
   * `slide2.xml` and the absolute `/ppt/media/image1.png` are all valid.
   */
  static resolveTarget(partDir: string, target: string): string {
    if (target.startsWith('/')) {
      return target.slice(1);
    }
    const segments: string[] = [];
    for (const segment of (partDir + target).split('/')) {
      if (segment === '..') {
        segments.pop();
      } else if (segment !== '.' && segment !== '') {
        segments.push(segment);
      }
    }
    return segments.join('/');
  }

  /**
   * Chart user shapes drawing (`chartUserShapes` relationship of a chart).
   */
  static drawing(n: number | string): string {
    return `${PptPaths.drawingsDir}/drawing${n}.xml`;
  }

  static drawingRels(n: number | string): string {
    return `${PptPaths.drawingsDir}/_rels/drawing${n}.xml.rels`;
  }

  /**
   * Relationships file of any part: `<dir>/_rels/<file>.rels`.
   * For parts whose name is taken from a source archive rather than built
   * from a number (e.g. a chart's user shapes drawing).
   */
  static relsOf(partPath: string): string {
    const slash = partPath.lastIndexOf('/');
    const dir = partPath.substring(0, slash);
    const file = partPath.substring(slash + 1);
    return `${dir}/_rels/${file}.rels`;
  }

  static embedding(filename: string): string {
    return `ppt/embeddings/${filename}`;
  }

  /**
   * `[Content_Types].xml` PartName attributes require a leading slash.
   */
  static partName(path: string): string {
    return `/${path}`;
  }

  /**
   * Relative targets as used inside `_rels` files
   * (relative to the referencing part's directory).
   */
  static relative = {
    slide: (n: number): string => `../slides/slide${n}.xml`,
    notesSlide: (n: number): string => `../notesSlides/notesSlide${n}.xml`,
    slideLayout: (n: number): string => `../slideLayouts/slideLayout${n}.xml`,
    slideMaster: (n: number): string => `../slideMasters/slideMaster${n}.xml`,
    theme: (n: number | string): string => `../theme/theme${n}.xml`,
    drawing: (n: number | string): string => `../drawings/drawing${n}.xml`,
  };
}
