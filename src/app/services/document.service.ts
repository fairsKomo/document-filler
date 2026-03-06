import { Injectable } from '@angular/core';
import PizZip from 'pizzip';
import { saveAs } from 'file-saver';

@Injectable({
  providedIn: 'root'
})
export class DocumentService {

  /**
   * Reads a File object and returns its contents as an ArrayBuffer.
   * We need ArrayBuffer (raw binary data) because PizZip works with binary.
   */
  // file.arrayBuffer() is the modern Blob API — returns a Promise directly,
  // avoiding the event-based FileReader which can fail with zone.js in Angular.
  readFile(file: File): Promise<ArrayBuffer> {
    return file.arrayBuffer();
  }

  /**
   * Takes the raw .docx binary and form data, modifies the Word XML,
   * and triggers a download of the filled document.
   *
   * @param fileBuffer - ArrayBuffer of the original .docx file
   * @param formData   - Object where keys are Word tag names, values are form inputs
   */
  async generateDocument(
    fileBuffer: ArrayBuffer,
    formData: Record<string, string>
  ): Promise<void> {

    // --- Step 1: Unzip the .docx ---
    const zip = new PizZip(fileBuffer);

    // --- Step 2: Read the main XML document ---
    const xmlContent = zip.file('word/document.xml')?.asText();
    if (!xmlContent) {
      throw new Error('word/document.xml not found in the .docx file');
    }

    // --- Step 3: Parse the XML string into a DOM tree ---
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlContent, 'application/xml');

    // Check for XML parse errors
    const parseError = xmlDoc.querySelector('parsererror');
    if (parseError) {
      throw new Error('Failed to parse word/document.xml: ' + parseError.textContent);
    }

    // --- Step 4: Find all Content Controls (<w:sdt> elements) ---
    const wordNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const sdtElements = xmlDoc.getElementsByTagNameNS(wordNS, 'sdt');
    console.log('[DocService] SDT elements found:', sdtElements.length);

    // --- Step 5: Process each Content Control ---
    for (let i = 0; i < sdtElements.length; i++) {
      const sdt = sdtElements[i];

      const tagElement = sdt.getElementsByTagNameNS(wordNS, 'tag')[0];
      if (!tagElement) {
        const sdtPrDebug = sdt.getElementsByTagNameNS(wordNS, 'sdtPr')[0];
        if (sdtPrDebug) {
          const childNames = Array.from(sdtPrDebug.children).map(c => c.nodeName).join(', ');
          console.log(`[DocService] SDT ${i}: no <w:tag>. sdtPr children: [${childNames}]`);
        } else {
          console.log(`[DocService] SDT ${i}: no <w:tag> and no <w:sdtPr>`);
        }
        continue;
      }

      // Try namespace-aware first, then fall back to plain attribute name
      const tagName = tagElement.getAttributeNS(wordNS, 'val')
                   || tagElement.getAttribute('w:val')
                   || tagElement.getAttribute('val');
      console.log(`[DocService] SDT ${i}: tag = "${tagName}"`);
      if (!tagName) continue;

      if (!(tagName in formData)) {
        console.log(`[DocService] SDT ${i}: tag "${tagName}" not in formData — skipping`);
        continue;
      }

      const newValue = formData[tagName];
      console.log(`[DocService] SDT ${i}: replacing "${tagName}" → "${newValue}"`);

      // Remove <w:showingPlcHdr/> if present — this flag tells Word to keep
      // showing placeholder text even after we've set a value.
      const sdtPr = sdt.getElementsByTagNameNS(wordNS, 'sdtPr')[0];
      if (sdtPr) {
        const plcHdr = sdtPr.getElementsByTagNameNS(wordNS, 'showingPlcHdr')[0];
        if (plcHdr) sdtPr.removeChild(plcHdr);
      }

      const sdtContent = sdt.getElementsByTagNameNS(wordNS, 'sdtContent')[0];
      if (!sdtContent) continue;

      const textElements = sdtContent.getElementsByTagNameNS(wordNS, 't');
      console.log(`[DocService] SDT ${i}: <w:t> elements inside sdtContent:`, textElements.length);
      if (textElements.length === 0) continue;

      textElements[0].textContent = newValue;

      for (let j = 1; j < textElements.length; j++) {
        textElements[j].textContent = '';
      }
    }

    // --- Step 6: Serialize the modified DOM back to an XML string ---
    const serializer = new XMLSerializer();
    const modifiedXml = serializer.serializeToString(xmlDoc);

    // --- Step 7: Write the modified XML back into the ZIP ---
    zip.file('word/document.xml', modifiedXml);

    // --- Step 8: Generate the new .docx as a Blob ---
    // PizZip doesn't support mimeType in generate(). Generate as uint8array,
    // then wrap in a Blob with the correct Office MIME type.
    const arrayBuffer = zip.generate({ type: 'arraybuffer' });
    const output = new Blob([arrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });

    // --- Step 9: Trigger the browser download ---
    saveAs(output, 'filled-document.docx');
  }
}
