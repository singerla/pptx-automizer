import { FileHelper } from '../helper/file-helper';
import { HyperlinkProcessor } from '../helper/hyperlink-processor';
import { log } from '../helper/logger';
import { PptPaths } from '../helper/ppt-paths';
import { XmlHelper } from '../helper/xml-helper';
import { XmlRelationshipHelper } from '../helper/xml-relationship-helper';
import { Shape } from '../classes/shape';
import { RelationshipAttribute, XmlElement } from '../types/xml-types';
import {
  ImportedElement,
  ShapeModificationCallback,
  ShapeTargetType,
  Target,
} from '../types/types';
import { IImage } from '../interfaces/iimage';
import { IShapeAction } from '../interfaces/ishape-action';
import { RootPresTemplate } from '../interfaces/root-pres-template';
import { ElementType } from '../enums/element-type';
import IArchive from '../interfaces/iarchive';
import { ContentTypeExtension } from '../enums/content-type-map';
import { TargetByRelIdMap } from '../constants/constants';

export class Image extends Shape implements IImage, IShapeAction {
  extension: ContentTypeExtension;
  createdRelation: XmlElement;
  callbacks: ShapeModificationCallback[];

  constructor(shape: ImportedElement, targetType: ShapeTargetType) {
    super(shape, targetType);

    this.sourceFile = shape.target.file.replace('../media/', '');
    this.extension = FileHelper.getFileExtension(this.sourceFile);
    this.relAttribute = 'r:embed';
    this.relType =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

    // A shape retrieved by Image.getAllOnSlide() can also be (nested) SVG.
    if (!shape.sourceMode && this.extension === 'svg') {
      shape.sourceMode = 'image:svg';
    }

    switch (shape.sourceMode) {
      case 'image:svg':
        this.relRootTag = TargetByRelIdMap['image:svg'].relRootTag;
        this.relParent = (element: XmlElement) =>
          element.parentNode as XmlElement;
        break;
      case 'image:media':
      case 'image:audioFile':
      case 'image:videoFile':
        this.relRootTag = TargetByRelIdMap[shape.sourceMode].relRootTag;
        this.relAttribute = TargetByRelIdMap[shape.sourceMode].relAttribute;
        this.relType = TargetByRelIdMap[shape.sourceMode].relType;
        this.relParent = (element: XmlElement) =>
          element.parentNode as XmlElement;
        break;
      default:
        this.relRootTag = 'a:blip';
        this.relParent = (element: XmlElement) =>
          element.parentNode.parentNode as XmlElement;
        break;
    }
  }

  /*
   * The copied slide already carries the source image relation; point its
   * Target at the copied media file instead of appending a second relation.
   * Appending would leave the source-named relation orphaned in the rels
   * file, and PowerPoint asks to repair the file when such a Target does
   * not exist in the output archive.
   */
  async modifyOnAddedSlide(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Image> {
    await this.setTarget(targetTemplate, targetSlideNumber);
    await this.copyFiles();
    await this.appendTypes();
    await this.updateSlideRelTarget();

    return this;
  }

  private async updateSlideRelTarget(): Promise<void> {
    const relXml = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
      this.targetSlideRelFile,
    );
    const relations = relXml.getElementsByTagName('Relationship');
    for (let i = 0; i < relations.length; i++) {
      if (relations.item(i).getAttribute('Id') === this.sourceRid) {
        relations
          .item(i)
          .setAttribute('Target', XmlHelper.sanitizeAttr(`../media/${this.targetFile}`));
        break;
      }
    }
    await XmlHelper.writeXmlToArchive(
      this.targetArchive,
      this.targetSlideRelFile,
      relXml,
    );
  }

  async modify(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Image> {
    await this.prepare(targetTemplate, targetSlideNumber);

    await this.setTargetElement();
    await this.updateTargetElementRelId();
    await this.processImageRelations(targetTemplate, targetSlideNumber);

    await this.applyImageCallbacks();

    await this.replaceIntoSlideTree();

    return this;
  }

  async append(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Image> {
    await this.prepare(targetTemplate, targetSlideNumber);
    await this.setTargetElement();

    await this.updateTargetElementRelId();
    await this.processImageRelations(targetTemplate, targetSlideNumber);

    await this.applyImageCallbacks();

    await this.appendToSlideTree();

    // A picture can be a link (a:hlinkClick in p:cNvPr): its hyperlink
    // relation is not on the target slide yet.
    await HyperlinkProcessor.copyMultipleHyperlinks(
      this.targetElement,
      this.sourceArchive,
      this.sourceSlideNumber,
      this.targetArchive,
      this.targetSlideRelFile,
      this.sourceElement,
    );

    return this;
  }

  /**
   * For audio/video and svg, some more relations need to be handled.
   */
  async processImageRelations(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ) {
    /*
     * SVG images require a corresponding PNG image.
     */
    if (this.hasSvgBlipRelation()) {
      await this.processRelatedContent(
        targetTemplate,
        targetSlideNumber,
        'image:svg',
      );
    }

    /**
     * Media files are children of images with additional relations
     */
    if (this.hasAudioRelation()) {
      await this.processRelatedMediaContent(
        targetTemplate,
        targetSlideNumber,
        'image:audioFile',
      );
    }
    if (this.hasVideoRelation()) {
      await this.processRelatedMediaContent(
        targetTemplate,
        targetSlideNumber,
        'image:videoFile',
      );
    }
  }

  async processRelatedMediaContent(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
    sourceMode: ImportedElement['sourceMode'],
  ) {
    await this.processRelatedContent(
      targetTemplate,
      targetSlideNumber,
      'image:media',
    );
    await this.processRelatedContent(
      targetTemplate,
      targetSlideNumber,
      sourceMode,
    );
  }

  async processRelatedContent(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
    sourceMode: ImportedElement['sourceMode'],
  ) {
    const relsPath = PptPaths.slideRels(this.sourceSlideNumber);

    const target = await XmlRelationshipHelper.resolveElementTarget(
      this.sourceArchive,
      relsPath,
      this.targetElement,
      sourceMode,
    );
    await new Image(
      {
        mode: 'append',
        target,
        sourceArchive: this.sourceArchive,
        sourceSlideNumber: this.sourceSlideNumber,
        type: ElementType.Image,
        sourceMode,
      },
      this.targetType,
    ).modifyMediaRelation(
      targetTemplate,
      targetSlideNumber,
      this.targetElement,
    );
  }

  async modifyMediaRelation(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
    targetElement: XmlElement,
  ): Promise<Image> {
    await this.prepare(targetTemplate, targetSlideNumber);

    this.targetElement = targetElement;
    await this.updateTargetElementRelId();

    return this;
  }

  /*
   * Apply all ShapeModificationCallbacks to target element.
   * Third argument this.createdRelation is necessery to directly
   * manipulate relation Target and change the image.
   */
  async applyImageCallbacks(): Promise<void> {
    await this.applyCallbacks(
      this.callbacks,
      this.targetElement,
      this.createdRelation,
    );
  }

  async remove(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Image> {
    await this.prepare(targetTemplate, targetSlideNumber);
    await this.removeFromSlideTree();

    return this;
  }

  async prepare(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<void> {
    await this.setTarget(targetTemplate, targetSlideNumber);

    await this.copyFiles();
    await this.appendTypes();
    await this.appendToSlideRels();
  }

  /**
   * Add the source media file to the output archive - unless an identical
   * file is already there. Re-using it keeps the output small; the relation
   * created by appendToSlideRels() is specific to this shape either way.
   */
  async copyFiles(): Promise<void> {
    const sourcePath = PptPaths.media(this.sourceFile);
    const content = (await this.sourceArchive.read(
      sourcePath,
      'nodebuffer',
    )) as Buffer;

    const existingFile = await this.targetTemplate.mediaDeduplicator.find(
      content,
    );

    if (existingFile) {
      this.targetFile = existingFile;
      return;
    }

    this.targetNumber = this.targetTemplate.incrementCounter('images');
    this.targetFile = this.getTargetFileName();

    await FileHelper.zipCopy(
      this.sourceArchive,
      sourcePath,
      this.targetArchive,
      PptPaths.media(this.targetFile),
    );

    this.targetTemplate.mediaDeduplicator.add(content, this.targetFile);
  }

  getTargetFileName(): string {
    const targetFileType = this.target.file.includes('media')
      ? 'media'
      : 'image';
    return targetFileType + this.targetNumber + '.' + this.extension;
  }

  async appendTypes(): Promise<void> {
    await this.appendImageExtensionToContentType(this.extension);
  }

  /**
   * ToDo: This will always append a new relation, and never replace an
   * existing relation. At the end of creation process, unused relations will
   * remain existing in the .xml.rels file. PowerPoint will not complain, but
   * integrity checks will not be valid by this.
   */
  async appendToSlideRels(): Promise<void> {
    const targetRelFile = `ppt/${this.targetType}s/_rels/${this.targetType}${this.targetSlideNumber}.xml.rels`;
    this.createdRid = await XmlRelationshipHelper.getNextRelId(
      this.targetArchive,
      targetRelFile,
    );

    const attributes = {
      Id: this.createdRid,
      Type: this.relType,
      Target: `../media/${this.targetFile}`,
    } as RelationshipAttribute;

    this.createdRelation = await XmlHelper.append(
      XmlRelationshipHelper.createRelationshipChild(
        this.targetArchive,
        targetRelFile,
        attributes,
      ),
    );
  }

  hasSvgBlipRelation(): boolean {
    return this.targetElement.getElementsByTagName('asvg:svgBlip').length > 0;
  }

  hasAudioRelation(): boolean {
    return this.targetElement.getElementsByTagName('a:audioFile').length > 0;
  }

  hasVideoRelation(): boolean {
    return this.targetElement.getElementsByTagName('a:videoFile').length > 0;
  }

  /**
   * All images of a slide that are part of the presentation. A linked
   * picture (TargetMode="External") has no media file to copy; its
   * relationship is copied with the slide as it is.
   */
  /**
   * Copies the images a shape of another class refers to: media files,
   * content types and relations on the target slide, and points the shape's
   * `r:embed` attributes at the new relations.
   *
   * A shape can be filled with an image (`a:blipFill` inside `p:spPr`), use
   * one as a bullet (`a:buBlip`), and a group shape can contain any number of
   * pictures. None of these are `p:pic` elements, so the element is imported
   * by another shape class and its images would be missing on the target
   * slide.
   */
  static async copyRelationshipsOf(
    shape: Shape,
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<void> {
    if (!shape.targetElement) return;

    const blips = [
      ...Array.from(shape.targetElement.getElementsByTagName('a:blip')),
      // An svg blip is nested inside the a:blip holding its png fallback and
      // requires a relation of its own.
      ...Array.from(shape.targetElement.getElementsByTagName('asvg:svgBlip')),
    ].filter((blip) => blip.getAttribute('r:embed'));

    if (!blips.length) return;

    const sourceImages = await Image.getAllOnSlide(
      shape.sourceArchive,
      PptPaths.slideRels(shape.sourceSlideNumber),
    );

    for (const blip of blips) {
      const sourceRid = blip.getAttribute('r:embed');
      const target = sourceImages.find((image) => image.rId === sourceRid);

      if (!target) {
        log.warn(
          `Can't find image relation ${sourceRid} of ${shape.name} on slide ${shape.sourceSlideNumber}`,
        );
        continue;
      }

      const image = new Image(
        {
          mode: 'append',
          target,
          sourceArchive: shape.sourceArchive,
          sourceSlideNumber: shape.sourceSlideNumber,
          type: ElementType.Image,
        },
        shape.targetType,
      );

      // Copies the media file, registers its content type and appends a
      // relation to the target slide rels.
      await image.prepare(targetTemplate, targetSlideNumber);

      blip.setAttribute('r:embed', image.createdRid);
    }
  }

  static async getAllOnSlide(
    archive: IArchive,
    relsPath: string,
  ): Promise<Target[]> {
    const images = await XmlRelationshipHelper.getTargetsByRelationshipType(
      archive,
      relsPath,
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
    );
    return images.filter(
      (image) => image.element.getAttribute('TargetMode') !== 'External',
    );
  }
}
