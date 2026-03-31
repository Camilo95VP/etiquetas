import { Injectable } from '@angular/core';
import * as JSZip from 'jszip';

export interface PcsProcessResult {
  /** Archivo .docx modificado como Blob */
  blob: Blob;
  /** Total de etiquetas PCS encontradas */
  totalFound: number;
}

@Injectable({
  providedIn: 'root'
})
export class DocxService {

  /** Patrón para detectar el campo PCS con formato "X de Y" o "X of Y" */
  private readonly PCS_PATTERN = /(\d+)\s+(de|of)\s+(\d+)/g;

  /**
   * Lee un archivo .docx (que es un ZIP), localiza todas las ocurrencias
   * del patrón "X de Y" dentro del XML principal (word/document.xml)
   * y las reemplaza con numeración continua global.
   *
   * @param file Archivo .docx subido por el usuario
   * @param totalOverride Total manual de etiquetas (opcional)
   */
  async processDocx(file: File, totalOverride?: number): Promise<PcsProcessResult> {
    const arrayBuffer = await file.arrayBuffer();
    const zip = await JSZip.loadAsync(arrayBuffer);

    // Buscar y procesar todos los archivos XML relevantes del documento
    const xmlFiles = ['word/document.xml', 'word/header1.xml', 'word/header2.xml',
      'word/header3.xml', 'word/footer1.xml', 'word/footer2.xml', 'word/footer3.xml'];

    let totalFound = 0;

    // Primero, contar el total de ocurrencias en document.xml
    const docXmlFile = zip.file('word/document.xml');
    if (!docXmlFile) {
      throw new Error('El archivo no contiene word/document.xml. ¿Es un .docx válido?');
    }

    let docXml = await docXmlFile.async('string');

    // Contar las ocurrencias totales del patrón PCS
    // Necesitamos manejar el caso donde Word fragmenta el texto en múltiples <w:t> runs
    const totalOccurrences = this.countPcsOccurrences(docXml);

    if (totalOccurrences === 0) {
      throw new Error('No se encontraron campos PCS con el patrón "X de/of Y" en el documento.');
    }

    const total = totalOverride || totalOccurrences;

    // Reemplazar las ocurrencias con numeración continua
    docXml = this.replacePcsValues(docXml, total);
    totalFound = totalOccurrences;

    // Actualizar el archivo XML en el ZIP
    zip.file('word/document.xml', docXml);

    // Generar el nuevo .docx
    const blob = await zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });

    return { blob, totalFound };
  }

  /**
   * Cuenta el total de ocurrencias del patrón PCS en el XML.
   * Maneja tanto texto directo como texto fragmentado por Word en múltiples runs.
   */
  private countPcsOccurrences(xml: string): number {
    // Contar ocurrencias directas (texto no fragmentado)
    const directMatches = xml.match(this.PCS_PATTERN);
    const directCount = directMatches ? directMatches.length : 0;

    // Contar ocurrencias fragmentadas entre múltiples <w:t> tags
    const fragmentedCount = this.countFragmentedPcs(xml);

    return directCount + fragmentedCount;
  }

  /**
   * Busca patrones PCS fragmentados entre múltiples elementos <w:t>.
   * Word a veces divide "1 de 138" en runs separados como:
   * <w:t>1</w:t>...</w:t> de </w:t>...<w:t>138</w:t>
   */
  private countFragmentedPcs(xml: string): number {
    // Buscar dentro de cada <w:p> (párrafo)
    const paragraphPattern = /<w:p[\s>][\s\S]*?<\/w:p>/g;
    let count = 0;

    let pMatch;
    while ((pMatch = paragraphPattern.exec(xml)) !== null) {
      const paragraph = pMatch[0];
      // Extraer todo el texto plano del párrafo
      const textContent = this.extractTextFromParagraph(paragraph);

      // Verificar si hay patrones PCS que no están en un solo <w:t>
      const pcsInText = textContent.match(this.PCS_PATTERN);
      if (pcsInText) {
        // Verificar si estos ya fueron contados como directos
        const directInParagraph = paragraph.match(this.PCS_PATTERN);
        const directCount = directInParagraph ? directInParagraph.length : 0;
        const fragmentedInParagraph = pcsInText.length - directCount;
        if (fragmentedInParagraph > 0) {
          count += fragmentedInParagraph;
        }
      }
    }

    return count;
  }

  /**
   * Extrae el texto plano de un párrafo XML de Word.
   */
  private extractTextFromParagraph(paragraphXml: string): string {
    const textPattern = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
    let text = '';
    let tMatch;
    while ((tMatch = textPattern.exec(paragraphXml)) !== null) {
      text += tMatch[1];
    }
    return text;
  }

  /**
   * Reemplaza TODAS las ocurrencias del patrón PCS en el XML
   * con numeración continua global (1 de Total, 2 de Total, ..., N de Total).
   */
  private replacePcsValues(xml: string, total: number): string {
    let counter = 0;

    // Primero intentar reemplazar ocurrencias directas dentro de <w:t> tags
    // Usamos un enfoque que recorre los <w:t> y reemplaza el patrón dentro de cada uno
    xml = xml.replace(
      /(<w:t(?:\s[^>]*)?>)([\s\S]*?)(<\/w:t>)/g,
      (_match: string, openTag: string, content: string, closeTag: string) => {
        const newContent = content.replace(this.PCS_PATTERN, (_m: string, _x: string, connector: string) => {
          counter++;
          return `${counter} ${connector} ${total}`;
        });
        return openTag + newContent + closeTag;
      }
    );

    // Si hay ocurrencias fragmentadas, necesitamos un enfoque diferente
    // Reconstruir párrafos donde el texto está fragmentado
    if (counter < total) {
      xml = this.replaceFragmentedPcs(xml, total, counter);
    }

    return xml;
  }

  /**
   * Maneja el caso donde Word divide el patrón PCS entre múltiples <w:r>/<w:t> elements.
   * Reconstruye el texto fragmentado y reemplaza manteniendo la estructura XML.
   */
  private replaceFragmentedPcs(xml: string, total: number, startCounter: number): string {
    let counter = startCounter;
    const paragraphPattern = /<w:p[\s>][\s\S]*?<\/w:p>/g;

    xml = xml.replace(paragraphPattern, (paragraph: string) => {
      const textContent = this.extractTextFromParagraph(paragraph);
      const pcsMatches = textContent.match(this.PCS_PATTERN);

      if (!pcsMatches) return paragraph;

      // Verificar si ya tienen numeración correcta (fueron procesados en el paso anterior)
      const directMatches = paragraph.match(
        /<w:t(?:\s[^>]*)?>[\s\S]*?\d+\s+(?:de|of)\s+\d+[\s\S]*?<\/w:t>/g
      );

      if (directMatches && directMatches.length === pcsMatches.length) {
        return paragraph; // Ya procesado
      }

      // Recombinar runs fragmentados que forman un patrón PCS
      return this.mergeAndReplaceFragmentedRuns(paragraph, total, counter, (newCount) => {
        counter = newCount;
      });
    });

    return xml;
  }

  /**
   * Fusiona runs fragmentados que forman un patrón PCS y reemplaza el valor.
   */
  private mergeAndReplaceFragmentedRuns(
    paragraph: string,
    total: number,
    counter: number,
    updateCounter: (n: number) => void
  ): string {
    // Extraer las posiciones de todos los <w:t> en el párrafo
    const tPattern = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
    const tElements: { fullMatch: string; text: string; index: number }[] = [];

    let tMatch;
    while ((tMatch = tPattern.exec(paragraph)) !== null) {
      tElements.push({
        fullMatch: tMatch[0],
        text: tMatch[1],
        index: tMatch.index
      });
    }

    if (tElements.length < 2) return paragraph;

    // Concatenar textos adyacentes y buscar el patrón
    const concatenated = tElements.map(t => t.text).join('');
    const pcsPattern = /(\d+)\s+(de|of)\s+(\d+)/g;
    let pcsMatch;

    while ((pcsMatch = pcsPattern.exec(concatenated)) !== null) {
      counter++;
      const connector = pcsMatch[2];
      const replacement = `${counter} ${connector} ${total}`;
      const matchStart = pcsMatch.index;
      const matchEnd = matchStart + pcsMatch[0].length;

      // Encontrar qué <w:t> elements cubren este rango
      let charPos = 0;
      let firstTIndex = -1;
      let lastTIndex = -1;

      for (let i = 0; i < tElements.length; i++) {
        const tStart = charPos;
        const tEnd = charPos + tElements[i].text.length;

        if (tStart <= matchStart && matchStart < tEnd && firstTIndex === -1) {
          firstTIndex = i;
        }
        if (tStart < matchEnd && matchEnd <= tEnd) {
          lastTIndex = i;
        }

        charPos += tElements[i].text.length;
      }

      if (firstTIndex >= 0 && lastTIndex >= 0) {
        // Poner todo el texto de reemplazo en el primer <w:t> y vaciar los intermedios
        const firstT = tElements[firstTIndex];
        const beforeMatch = firstT.text.substring(0, matchStart - this.getCharOffset(tElements, firstTIndex));
        const lastT = tElements[lastTIndex];
        const afterMatchInLast = lastT.text.substring(
          matchEnd - this.getCharOffset(tElements, lastTIndex)
        );

        // Actualizar el primer elemento
        const newFirstText = beforeMatch + replacement + (firstTIndex === lastTIndex ? afterMatchInLast : '');
        paragraph = paragraph.replace(
          firstT.fullMatch,
          firstT.fullMatch.replace(firstT.text, newFirstText)
        );

        // Vaciar elementos intermedios y el último
        if (firstTIndex !== lastTIndex) {
          for (let i = firstTIndex + 1; i < lastTIndex; i++) {
            paragraph = paragraph.replace(tElements[i].fullMatch, tElements[i].fullMatch.replace(tElements[i].text, ''));
          }
          paragraph = paragraph.replace(
            lastT.fullMatch,
            lastT.fullMatch.replace(lastT.text, afterMatchInLast)
          );
        }
      }
    }

    updateCounter(counter);
    return paragraph;
  }

  /**
   * Calcula el offset de caracteres acumulado hasta un índice dado.
   */
  private getCharOffset(elements: { text: string }[], index: number): number {
    let offset = 0;
    for (let i = 0; i < index; i++) {
      offset += elements[i].text.length;
    }
    return offset;
  }
}
