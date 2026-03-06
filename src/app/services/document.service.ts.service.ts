import { Injectable } from '@angular/core';
import PizZip from 'pizzip';
import { saveAs } from 'file-saver';

@Injectable({
  providedIn: 'root'
})
export class DocumentServiceTsService {
  constructor() { }

  /**
   * Reads a File object and returns its contents as an ArrayBuffer.
   * We need ArrayBuffer (raw binary data) because PizZip works with binary.
   */
  readFile(file: File): Promise<ArrayBuffer> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();

      // Called when reading completes successfully
      reader.onload = (event) => {
        resolve(event.target!.result as ArrayBuffer);
      };

      // Called if reading fails
      reader.onerror = () => {
        reject(new Error('Failed to read file'));
      };

      // Start reading the file as a binary ArrayBuffer
      reader.readAsArrayBuffer(file);
    })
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
    // A .docx file is just a ZIP archive. PizZip unpacks it so we can
    // access its internal files, including word/document.xml
    const zip = new PizZip(fileBuffer);


     // --- Step 2: Read the main XML document ---
    const xmlContent = zip.file('word/document.xml')?.asText();
    if (!xmlContent) {
      throw new Error('word/document.xml not found in the .docx file');
    }

    // --- Step 3: Parse the XML string into a DOM tree ---
    // DOMParser is a built-in browser API — no library needed.
    // 'application/xml' tells it to parse as XML (not HTML).
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlContent, 'application/xml');

    // Check for XML parse errors (DOMParser doesn't throw — it embeds errors in the doc)
    const parseError = xmlDoc.querySelector('parsererror');
    if (parseError) {
      throw new Error('Failed to parse word/document.xml: ' + parseError.textContent);
    }

    // --- Step 4: Find all Content Controls (<w:sdt> elements) ---
    // Word Content Controls are represented as <w:sdt> in the XML.
    // We need to use getElementsByTagNameNS because the XML uses namespaces.
    const wordNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const sdtElements = xmlDoc.getElementsByTagNameNS(wordNS, 'sdt');

    // --- Step 5: Process each Content Control ---
    for (let i = 0; i < sdtElements.length; i++) {
      const sdt = sdtElements[i];

      // 5a. Get the <w:tag> element inside <w:sdtPr> (the properties section)
      // Structure: <w:sdt> → <w:sdtPr> → <w:tag w:val="tag_name"/>
      const tagElement = sdt.getElementsByTagNameNS(wordNS, 'tag')[0];
      if (!tagElement) continue; // Skip if no tag is defined

      // 5b. Read the tag name from the w:val attribute
      const tagName = tagElement.getAttributeNS(wordNS, 'val');
      if (!tagName) continue; // Skip if tag has no value

      // 5c. Check if this tag matches any of our form data keys
      if (!(tagName in formData)) continue; // Skip unknown tags

      const newValue = formData[tagName];

      // 5d. Find the content area: <w:sdtContent> → first <w:r> → <w:t>
      // Structure: <w:sdt> → <w:sdtContent> → <w:p> → <w:r> → <w:t>
      const sdtContent = sdt.getElementsByTagNameNS(wordNS, 'sdtContent')[0];
      if (!sdtContent) continue;

      // Get ALL <w:t> text nodes within this content control
      const textElements = sdtContent.getElementsByTagNameNS(wordNS, 't');
      if (textElements.length === 0) continue;

      // Replace the text in the FIRST <w:t> element with our form value
      textElements[0].textContent = newValue;

      // Clear all other <w:t> elements (in case the original text spanned multiple runs)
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
    // 'blob' type tells PizZip to output a Blob (browser binary data object)
    // mime type must be the Office Open XML format
    const output = zip.generate({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });

    // --- Step 9: Trigger the browser download ---
    // FileSaver's saveAs() creates a download prompt with the given filename
    saveAs(output, 'filled-document.docx');
  }
}
