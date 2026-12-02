import { ElementSubtype, ElementType } from '../enums/element-type';
import {
  ElementInfo,
  RelationshipAttribute,
  SlideInfo,
  TemplateInfo,
  XmlDocument,
  XmlElement,
} from './xml-types';
import IArchive, { ArchiveMode } from '../interfaces/iarchive';
import { ContentTypeExtension } from '../enums/content-type-map';
import type PptxGenJS from 'pptxgenjs';
import { ILogger, Verbosity } from '../helper/logger';
import { IPptxGenJSSlide } from '../interfaces/ipptxgenjs-slide';
import { ShapeActionMode } from '../interfaces/ishape-action';
import HasShapes from '../classes/has-shapes';
import { ISlide } from '../interfaces/islide';
import { IMaster } from '../interfaces/imaster';

export type ShapeTargetType = 'slide' | 'slideMaster' | 'slideLayout';

/**
 * Selects a slide layout of the output presentation by name for
 * `slide.useSlideLayout()`: the layout name as shown in PowerPoint's layout
 * gallery, optionally narrowed down by the master's name and by the
 * template the layout came from (`'root'` for the root template's own
 * layouts, or the alias of a loaded template for layouts imported from it).
 * Names are compared exactly.
 */
export type SlideLayoutSelector = {
  layout: string;
  master?: string;
  template?: 'root' | string;
};
export type SourceIdentifier = number | string;
export type SlideModificationCallback = (document: XmlDocument, parent?: HasShapes | ISlide | IMaster) => Promise<void> | void;
export type SlidePlaceholder = {
  xml: XmlElement;
  type: string;
  /** Value of the ph 'id' attribute; has always been the raw attribute string. */
  id?: string;
};
export type ModificationCallback =
  | ChartModificationCallback
  | ShapeModificationCallback;
export type ShapeModificationCallback = (
  element: XmlElement,
  relation?: XmlElement,
  info?: ElementInfo
) => void | Promise<void>;
export type ChartModificationCallback = (
  element: XmlElement,
  chart?: XmlDocument,
  workbook?: Workbook,
) => void;
export type GetRelationshipsCallback = (
  element: XmlElement,
  rels: Target[],
) => void;

export type AutomizerFile = string | Buffer | Uint8Array;

export type AutomizerParams = {
  /**
   * Prefix for all template files. You can set a path here.
   */
  templateDir?: string;
  /**
   * Specify a fallback directory if template file was not found
   * in templateDir.
   */
  templateFallbackDir?: string;
  /**
   * Prefix for the output files for `Automizer` instance.
   * You can set a path here.
   */
  outputDir?: string;
  /**
   * Path to media directory, in case you need to import additional
   * files. You can set a path here. Load files with Automizer.loadMedia
   */
  mediaDir?: string;
  /**
   * Use 'fs' if you want to extract all archive contents to disc.
   * ArchiveParams.mode defaults to 'jszip'.
   */
  archiveType?: ArchiveParams;
  /**
   * Zip compression level 0-9
   */
  compression?: number;
  /**
   * Pass an AutomizerFile directly and skip loadRoot().
   */
  rootTemplate?: AutomizerFile;
  /**
   * If you require another version of pptxGenJs, you can e.g. use your
   * customized library.
   */
  pptxGenJs?: PptxGenJS;
  /**
   * Array of template files to be loaded on initialization.
   * If files are Buffer or Uint8Array, they will be named 0.pptx, 1.pptx, ...
   * according to their order in the array.
   */
  presTemplates?: AutomizerFile[];
  useCreationIds?: boolean;
  /**
   * Turn this to true if you always want to import all required slide masters.
   * You don't need to adjust with slide.useSlideLayout, but it will have a
   * negative impact on performance.
   * It is highly recommended to activate autoImportSlideMasters in case your
   * loaded templates have different sets of slideMasters & -layouts.
   */
  autoImportSlideMasters?: boolean;
  /**
   * In case PowerPoint offers to repair a created presentation, you can turn
   * this to true. It logs a warning for each related part of an added slide
   * or master that was left behind in the source template, with the part
   * that refers to it.
   *
   * For compatibility, this also copies those parts (see
   * "assertRelatedContents") unless `assertRelatedContents: false` is set.
   * Set `assertRelatedContents` explicitly; the implied copy will be removed
   * in a future minor version.
   */
  showIntegrityInfo?: boolean;
  /**
   * Copy related parts of an added slide or master that no shape class has
   * copied (a 3D model, an ink part, …), so that the output has no
   * relationship to a missing part. The part is copied under a new name with
   * the content type it has in the source template.
   *
   * This is a safety net for content pptx-automizer does not know: a part
   * with related parts of its own (e.g. an ActiveX control) cannot be copied
   * this way and is only reported.
   */
  assertRelatedContents?: boolean;
  /**
   * Delete all existing slides from rootTemplate
   * before automation starts.
   */
  removeExistingSlides?: boolean;
  /**
   * Eventually remove all unnecessary files from archive.
   */
  cleanup?: boolean;
  /**
   * Remove all unused shape placeholders from slide.
   * Set to false when you are using slide.mergeIntoSlideLayout.
   */
  cleanupPlaceholders?: boolean;
  /**
   * statusTracker will be triggered on each appended slide.
   * You can e.g. attach a custom callback to a progress bar.
   */
  statusTracker?: StatusTracker['next'];
  /**
   * Set logging verbosity of the default console logger.
   * 0: errors only
   * 1: errors and warnings (default)
   * 2: everything, including info (e.g. on import & append)
   */
  verbosity?: Verbosity;
  /**
   * Inject a custom logger to route library output into your own
   * logging stack. Defaults to a console logger filtered by `verbosity`.
   * Use `NullLogger` to keep the library completely silent.
   */
  logger?: ILogger;
  /**
   * By default, a throwing modification callback or an unresolvable
   * element selector fails the run loudly with a typed error.
   * Set to true to restore the lenient behavior: log a warning,
   * skip the failing modification and continue.
   */
  continueOnError?: boolean;
};
export type StatusTracker = {
  current: number;
  max: number;
  share: number;
  info: string | undefined;
  next: (tracker: StatusTracker) => void;
  increment: () => void;
};
export type AutomizerSummary = {
  status: string;
  duration: number;
  file: string;
  filename: string;
  templates: number;
  slides: number;
  charts: number;
  images: number;
  masters: number;
};
export type PresentationInfo = {
  templateByName: (tplName: string) => TemplateInfo;
  slidesByTemplate: (tplName: string) => SlideInfo[];
  slideByNumber: (tplName: string, slideNumber: number) => SlideInfo;
  elementByName: (
    tplName: string,
    slideNumber: number,
    elementName: string,
  ) => ElementInfo;
};
export type Target = {
  file: string;
  type: string;
  filename: string;
  number?: number;
  rId?: string;
  prefix?: string;
  element?: XmlElement;
  subtype?: ElementSubtype;
  filenameExt?: ContentTypeExtension;
  filenameBase?: string;
  isExternal?: boolean;
  getCreatedContent?: () => TrackedRelationInfo;
  getRelatedContent?: () => Promise<Target>;
  getTargetValue?: () => string;
  updateTargetValue?: (newTarget: string) => void;
  updateTargetIndex?: (newIndex: number) => void;
  updateId?: (newId: string) => void;
  relatedContent?: Target;
  copiedTarget?: string;
};
export type FileInfo = {
  base: string;
  extension: string;
  dir: string;
  isDir: boolean;
};
export type MediaFileFromPath = {
  source: 'path';
  file: string;
  directory: string;
  filepath: string;
  prefix?: string;
  extension: ContentTypeExtension;
};

export type MediaFileFromBuffer = {
  source: 'buffer';
  file: string;
  buffer: Buffer;
  prefix?: string;
  extension: ContentTypeExtension;
};

export type MediaFile = MediaFileFromPath | MediaFileFromBuffer;

/**
 * Gets the buffer data from a MediaFile, handling both path-based and buffer-based sources.
 * @param file - The media file to get buffer from
 * @param fsReadFileSync - The fs.readFileSync function (passed to avoid circular imports)
 * @returns Buffer containing the media data
 */
export function getMediaBuffer(
  file: MediaFile,
  fsReadFileSync: (path: string) => Buffer,
): Buffer {
  if (file.source === 'buffer') {
    return file.buffer;
  }
  return fsReadFileSync(file.filepath);
}
export type TrackedFiles = Record<string, string[]>;
export type TrackedRelationInfo = {
  base: string;
  attributes?: RelationshipAttribute;
};
export type TrackedRelations = Record<string, TrackedRelationInfo[]>;
export type TrackedRelation = {
  tag: string;
  type?: string;
  attribute?: string;
  role?:
    | 'image'
    | 'slideMaster'
    | 'slide'
    | 'chart'
    | 'externalData'
    | 'slideLayout'
    | 'hyperlink';
  targets?: Target[];
};
export type TrackedRelationTag = {
  source: string;
  relationsKey: string;
  isDir?: boolean;
  tags: TrackedRelation[];
  getTrackedRelations?: (role: string) => TrackedRelation[];
};
export type ArchiveParams = {
  mode: ArchiveMode;
  baseDir?: string;
  workDir?: string;
  cleanupWorkDir?: boolean;
  name?: string;
  // Set this to true to run TextDecoder.decode before parsing XML.
  // This will e.g. remove BOM and prevent errors.
  decodeText?: boolean;
};
export type ImportElement = {
  presName: string;
  slideNumber: number;
  selector: FindElementSelector;
  mode: ShapeActionMode;
  callback?: ShapeModificationCallback | ShapeModificationCallback[];
  info?: ImportedElement;
};
export type GenerateOnSlideCallback = (
  pptxGenJSSlide: IPptxGenJSSlide,
  pptxGenJS: PptxGenJS,
) => Promise<void> | void;
export type GenerateElements = {
  objectName?: string;
  tmpSlideNumber?: number;
  callback?: GenerateOnSlideCallback;
  addedObjects?: AddedObject[];
};
export type AddedObject = {
  objectName: string;
  callbacks: ModificationCallback[];
};
export type FindElementSelector =
  | string
  | FindElementMultiSelector

export type FindElementMultiSelector = {
  creationId?: string;
  name: string;
  // Specify the nth occurance in case you have more than one
  // shape with the same name on your template slide:
  nameIdx?: number;
};

export type FindElementStrategy = {
  mode: 'findByElementCreationId' | 'findByElementName';
  selector: string;
  nameIdx?: number;
};
export type ImportedElement = {
  mode: ShapeActionMode;
  name?: string;
  selector?: FindElementMultiSelector;
  hasCreationId?: boolean;
  sourceArchive: IArchive;
  sourceSlideNumber: number;
  callback?: ImportElement['callback'];
  target?: AnalyzedElementType['target'];
  type?: AnalyzedElementType['type'];
  sourceElement?: XmlElement;
  hash?: string;
  sourceRid?: string;
  sourceMode?:
    | 'image:svg'
    | 'image:media'
    | 'image:audioFile'
    | 'image:videoFile';
  continueOnError?: boolean;
};
export type AnalyzedElementType = {
  type: ElementType;
  target?: Target;
  element?: XmlElement;
};
export type ElementOnSlide = {
  sourceElement: XmlElement;
  selector: string;
  mode?: 'findByElementCreationId' | 'findByElementName';
};
export type TargetByRelIdMapParam = {
  relRootTag: string;
  relAttribute: string;
  prefix: string;
  expression?: RegExp;
  findAll?: boolean;
  relType?: string;
};
export type Workbook = {
  archive: IArchive;
  sheet: XmlDocument;
  sharedStrings: XmlDocument;
  table: XmlDocument;
};
