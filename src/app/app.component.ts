import { Component } from '@angular/core';
import { DocxService, PcsProcessResult } from './services/docx.service';
import { saveAs } from 'file-saver';

@Component({
  selector: 'app-root',
  templateUrl: './app.component.html',
  styleUrls: ['./app.component.css']
})
export class AppComponent {
  selectedFile: File | null = null;
  totalOverride: number | null = null;
  processedBlob: Blob | null = null;
  processing = false;
  message = '';
  messageType: 'success' | 'error' | '' = '';
  totalFound = 0;
  fileName = '';

  constructor(private docxService: DocxService) {}

  onFileSelected(event: Event): void {
    const input = event.target as HTMLInputElement;
    if (input.files && input.files.length > 0) {
      const file = input.files[0];
      if (!file.name.toLowerCase().endsWith('.docx')) {
        this.showMessage('Por favor selecciona un archivo .docx válido.', 'error');
        this.selectedFile = null;
        return;
      }
      this.selectedFile = file;
      this.fileName = file.name;
      this.processedBlob = null;
      this.message = '';
    }
  }

  async processFile(): Promise<void> {
    if (!this.selectedFile) {
      this.showMessage('Selecciona un archivo .docx primero.', 'error');
      return;
    }

    this.processing = true;
    this.message = '';
    this.processedBlob = null;

    try {
      const result: PcsProcessResult = await this.docxService.processDocx(
        this.selectedFile,
        this.totalOverride ?? undefined
      );

      this.processedBlob = result.blob;
      this.totalFound = result.totalFound;

      const totalUsed = this.totalOverride || result.totalFound;
      this.showMessage(
        `Procesado correctamente. Se encontraron ${result.totalFound} etiquetas PCS. ` +
        `Numeración aplicada: 1 de ${totalUsed} → ${totalUsed} de ${totalUsed}.`,
        'success'
      );
    } catch (err: any) {
      this.showMessage(err.message || 'Error al procesar el archivo.', 'error');
    } finally {
      this.processing = false;
    }
  }

  downloadDocx(): void {
    if (!this.processedBlob) return;
    const name = this.fileName.replace('.docx', '_corregido.docx');
    saveAs(this.processedBlob, name);
  }

  private showMessage(text: string, type: 'success' | 'error'): void {
    this.message = text;
    this.messageType = type;
  }
}
