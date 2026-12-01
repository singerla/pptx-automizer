import { log } from '../helper/logger';
import { AutomizerError } from '../errors';
import { FileHelper } from '../helper/file-helper';
import { PptPaths } from '../helper/ppt-paths';
import { XmlHelper } from '../helper/xml-helper';
import { XmlRelationshipHelper } from '../helper/xml-relationship-helper';
import { Shape } from '../classes/shape';
import { ImportedElement, ShapeTargetType, Target } from '../types/types';
import { XmlElement } from '../types/xml-types';
import IArchive from '../interfaces/iarchive';
import { IShapeAction } from '../interfaces/ishape-action';
import { RootPresTemplate } from '../interfaces/root-pres-template';
import path from 'path';

const REL_TYPE_OLE_OBJECT =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject';
/**
 * An Office document embedded on a slide (Insert > Object: Excel sheet,
 * Word document, …) is related as a `package`, not as an `oleObject`.
 */
const REL_TYPE_PACKAGE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';

export class OLEObject extends Shape implements IShapeAction {
  private readonly oleObjectPath: string;
  /**
   * Type of the source relationship (`oleObject` or `package`); a
   * relationship created for the copied object keeps it.
   */
  private sourceRelType: string = REL_TYPE_OLE_OBJECT;

  constructor(
    shape: ImportedElement,
    targetType: ShapeTargetType,
    sourceArchive: IArchive,
  ) {
    super(shape, targetType);
    this.sourceArchive = sourceArchive;
    this.oleObjectPath = PptPaths.embedding(
      `${this.sourceRid}${this.getFileExtension(shape.target?.file)}`,
    );
    this.relRootTag = 'p:oleObj';
    this.relAttribute = 'r:id';
  }

  private getFileExtension(file?: string): string {
    if (!file) return '.bin';
    const ext = path.extname(file).toLowerCase();
    return Object.keys(OLEObject.contentTypes).includes(ext) ? ext : '.bin';
  }

  /**
   * Appending OLE objects is not supported; only remove() is implemented.
   */
  async append(): Promise<OLEObject> {
    throw new AutomizerError(
      'OLE objects cannot be appended to a slide; only remove() is supported.',
    );
  }

  /**
   * Modifying OLE objects is not supported; only remove() is implemented.
   */
  async modify(): Promise<OLEObject> {
    throw new AutomizerError(
      'OLE objects cannot be modified; only remove() is supported.',
    );
  }

  // TODO: remove is not currently properly implemented,
  //  suggest we delete the file from the archive as well as removing the relationship.
  async remove(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<OLEObject> {
    await this.prepare(targetTemplate, targetSlideNumber);
    await this.removeFromSlideTree();
    await this.removeOleObjectFile();
    await this.removeFromContentTypes();
    await this.removeFromSlideRels();

    return this;
  }

  async prepare(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
    oleObjects?: Target[],
  ): Promise<void> {
    await this.setTarget(targetTemplate, targetSlideNumber);

    const allOleObjects =
      oleObjects ||
      (await OLEObject.getAllOnSlide(
        this.sourceArchive,
        this.targetSlideRelFile,
      ));

    const oleObject = allOleObjects.find((obj) => obj.rId === this.sourceRid);
    if (!oleObject) {
      throw new Error(`OLE object with rId ${this.sourceRid} not found.`);
    }

    const sourceFilePath = PptPaths.embedding(oleObject.file.split('/').pop());
    this.sourceRelType = oleObject.type || REL_TYPE_OLE_OBJECT;

    this.createdRid = await XmlRelationshipHelper.getNextRelId(
      this.targetArchive,
      this.targetSlideRelFile,
    );
    // The embedding needs a name that is unique in the presentation; the
    // created rel id is only unique on its slide.
    this.targetNumber = this.targetTemplate.incrementCounter('oleObjects');

    await this.copyOleObjectFile(sourceFilePath);
    await this.appendToContentTypes();
    await this.updateSlideRels();
    await this.updateSlideXml();
  }

  private async copyOleObjectFile(sourceFilePath: string): Promise<void> {
    const fileExtension = this.getFileExtension(sourceFilePath);
    const targetFileName = PptPaths.embedding(`oleObject${this.targetNumber}${fileExtension}`);

    try {
      await FileHelper.zipCopy(
        this.sourceArchive,
        sourceFilePath,
        this.targetArchive,
        targetFileName,
      );
    } catch (error) {
      log.error('Error copying OLE object file:', error);
      throw error;
    }
  }

  private async appendToContentTypes(): Promise<void> {
    const contentTypesPath = '[Content_Types].xml';
    const contentTypesXml = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
      contentTypesPath,
    );

    const types = contentTypesXml.getElementsByTagName('Types')[0];
    const fileExtension = this.getFileExtension(this.oleObjectPath);
    const partName = PptPaths.partName(
      PptPaths.embedding(`oleObject${this.targetNumber}${fileExtension}`),
    );
    const existingOverride = Array.from(
      types.getElementsByTagName('Override'),
    ).find((override) => override.getAttribute('PartName') === partName);

    if (!existingOverride) {
      const newOverride = contentTypesXml.createElement('Override');
      newOverride.setAttribute('PartName', partName);
      newOverride.setAttribute(
        'ContentType',
        this.getContentType(fileExtension),
      );
      types.appendChild(newOverride);

      await XmlHelper.writeXmlToArchive(
        this.targetArchive,
        contentTypesPath,
        contentTypesXml,
      );
    }
  }

  private async updateSlideRels(): Promise<void> {
    const targetRelFile = `ppt/${this.targetType}s/_rels/${this.targetType}${this.targetSlideNumber}.xml.rels`;
    const relXml = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
      targetRelFile,
    );
    const relationships = relXml.getElementsByTagName('Relationship');

    const fileExtension = this.getFileExtension(this.oleObjectPath);
    const newTarget = `../embeddings/oleObject${this.targetNumber}${fileExtension}`;

    // Update or create the relationship
    let relationshipUpdated = false;
    for (let i = 0; i < relationships.length; i++) {
      if (relationships[i].getAttribute('Id') === this.sourceRid) {
        relationships[i].setAttribute('Id', this.createdRid);
        relationships[i].setAttribute('Target', XmlHelper.sanitizeAttr(newTarget));
        relationshipUpdated = true;
        break;
      }
    }

    if (!relationshipUpdated) {
      const newRel = relXml.createElement('Relationship');
      newRel.setAttribute('Id', this.createdRid);
      newRel.setAttribute('Type', this.sourceRelType);
      newRel.setAttribute('Target', XmlHelper.sanitizeAttr(newTarget));
      relXml.documentElement.appendChild(newRel);
    }

    await XmlHelper.writeXmlToArchive(
      this.targetArchive,
      targetRelFile,
      relXml,
    );
  }

  private async updateSlideXml(): Promise<void> {
    // targetSlideFile respects targetType — an OLE object can sit on a
    // slideLayout or slideMaster (e.g. think-cell data objects), where a
    // hardcoded slide path would hit ppt/slides/slide<layoutNumber>.xml.
    const slideXmlPath = this.targetSlideFile;
    const slideXml = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
      slideXmlPath,
    );

    const oleObjs = Array.from(slideXml.getElementsByTagName('p:oleObj'));
    oleObjs.forEach((oleObj) => {
      if (oleObj.getAttribute('r:id') === this.sourceRid) {
        oleObj.setAttribute('r:id', this.createdRid);
        const oleObjPr = oleObj.getElementsByTagName('p:oleObjPr')[0];
        if (oleObjPr) {
          const links = Array.from(oleObjPr.getElementsByTagName('a:link'));
          links.forEach((link) => {
            link.setAttribute('r:id', this.createdRid);
          });
        }
      }
    });

    await XmlHelper.writeXmlToArchive(
      this.targetArchive,
      slideXmlPath,
      slideXml,
    );
  }

  /**
   * Content types of the embeddings that keep their file extension; any
   * other embedding is copied as `.bin`.
   */
  private static readonly contentTypes: { [key: string]: string } = {
    '.bin': 'application/vnd.openxmlformats-officedocument.oleObject',
    '.xls': 'application/vnd.ms-excel',
    '.xlsx':
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.12',
    '.xlsb': 'application/vnd.ms-excel.sheet.binary.macroEnabled.12',
    '.doc': 'application/msword',
    '.docx':
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    '.docm': 'application/vnd.ms-word.document.macroEnabled.12',
    '.ppt': 'application/vnd.ms-powerpoint',
    '.pptx':
      'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    '.pptm': 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
  };

  private getContentType(fileExtension: string): string {
    return (
      OLEObject.contentTypes[fileExtension.toLowerCase()] ||
      OLEObject.contentTypes['.bin']
    );
  }

  private async removeOleObjectFile(): Promise<void> {
    const fileExtension = this.getFileExtension(this.oleObjectPath);
    const fileName = PptPaths.embedding(`oleObject${this.targetNumber}${fileExtension}`);
    await this.targetArchive.remove(fileName);
  }

  private async removeFromContentTypes(): Promise<void> {
    const contentTypesPath = '[Content_Types].xml';
    const contentTypesXml = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
      contentTypesPath,
    );

    const types = contentTypesXml.getElementsByTagName('Types')[0];
    const fileExtension = this.getFileExtension(this.oleObjectPath);
    const partName = PptPaths.partName(
      PptPaths.embedding(`oleObject${this.targetNumber}${fileExtension}`),
    );
    const overrideToRemove = Array.from(
      types.getElementsByTagName('Override'),
    ).find((override) => override.getAttribute('PartName') === partName);

    if (overrideToRemove) {
      types.removeChild(overrideToRemove);
      await XmlHelper.writeXmlToArchive(
        this.targetArchive,
        contentTypesPath,
        contentTypesXml,
      );
    }
  }

  private async removeFromSlideRels(): Promise<void> {
    const targetRelFile = `ppt/${this.targetType}s/_rels/${this.targetType}${this.targetSlideNumber}.xml.rels`;
    const relXml = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
      targetRelFile,
    );
    const relationships = relXml.getElementsByTagName('Relationship');

    for (let i = 0; i < relationships.length; i++) {
      if (relationships[i].getAttribute('Id') === this.createdRid) {
        relationships[i].parentNode.removeChild(relationships[i]);
        break;
      }
    }

    await XmlHelper.writeXmlToArchive(
      this.targetArchive,
      targetRelFile,
      relXml,
    );
  }

  /**
   * All objects embedded on a slide: OLE objects and embedded Office
   * documents (`package` relationships). Without the latter, a copied slide
   * would keep a relationship to a workbook nobody copied.
   */
  static async getAllOnSlide(
    archive: IArchive,
    relsPath: string,
  ): Promise<Target[]> {
    return XmlRelationshipHelper.getRelationshipItems(
      archive,
      relsPath,
      (element: XmlElement, rels: Target[]) => {
        const type = element.getAttribute('Type');

        // A linked object (TargetMode="External") has no embedded file
        // to copy; its relationship is copied with the slide as it is.
        if (
          (type === REL_TYPE_OLE_OBJECT || type === REL_TYPE_PACKAGE) &&
          element.getAttribute('TargetMode') !== 'External'
        ) {
          rels.push({
            rId: element.getAttribute('Id'),
            type: element.getAttribute('Type'),
            file: element.getAttribute('Target'),
            element: element,
          } as Target);
        }
      },
    );
  }

  async modifyOnAddedSlide(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
    oleObjects: Target[],
  ): Promise<void> {
    await this.prepare(targetTemplate, targetSlideNumber, oleObjects);
  }
}
