import { Component, ChangeDetectionStrategy, signal, computed, inject } from '@angular/core';
import { FormBuilder, Validators, ReactiveFormsModule } from '@angular/forms';
import { CommonModule } from '@angular/common';

// To satisfy TypeScript compiler for CDN-loaded libraries
declare var jspdf: any;
declare var html2canvas: any;
declare var docx: any;

interface FilePreview {
  passport: string | null;
  personal: string | null;
  tazkera: string | null;
}

interface FileStore {
    passport: File | null;
    personal: File | null;
    tazkera: File | null;
}


@Component({
  selector: 'app-root',
  templateUrl: './app.component.html',
  changeDetection: ChangeDetectionStrategy.OnPush,
  standalone: true,
  imports: [ReactiveFormsModule, CommonModule]
})
export class AppComponent {
  private fb = inject(FormBuilder);

  step = signal<'form' | 'preview'>('form');
  isLoading = signal<boolean>(false);
  
  filePreviews = signal<FilePreview>({ passport: null, personal: null, tazkera: null });
  private files = signal<FileStore>({ passport: null, personal: null, tazkera: null });

  consulates = [
    'سفارت کبرای جمهوری اسلامی افغانستان در تهران',
    'کنسولگری جمهوری اسلامی افغانستان در مشهد',
    'کنسولگری جمهوری اسلامی افغانستان در زاهدان'
  ];

  registrationForm = this.fb.group({
    passportNumber: ['', [Validators.required, Validators.pattern(/^[A-Z0-9]{7,9}$/)]],
    nameFarsi: ['', Validators.required],
    nameEnglish: ['', [Validators.required, Validators.pattern(/^[a-zA-Z\s]+$/)]],
    fatherName: ['', Validators.required],
    grandfatherName: ['', Validators.required],
    motherName: ['', Validators.required],
    addressAfghanistan: ['', Validators.required],
    phoneAfghanistan: ['', [Validators.required, Validators.pattern(/^\+93[0-9]{9}$/)]],
    occupation: ['', Validators.required],
    addressIran: ['', Validators.required],
    consulate: ['', Validators.required],
    passportPhoto: [null, Validators.required],
    personalPhoto: [null, Validators.required],
    tazkeraPhoto: [null, Validators.required],
  });

  get formControls() {
    return this.registrationForm.controls;
  }

  handleFileInput(event: Event, field: keyof FilePreview): void {
    const input = event.target as HTMLInputElement;
    if (input.files && input.files[0]) {
      const file = input.files[0];
      const reader = new FileReader();
      reader.onload = (e: any) => {
        this.filePreviews.update(previews => ({ ...previews, [field]: e.target.result }));
        this.files.update(files => ({ ...files, [field]: file }));
      };
      reader.readAsDataURL(file);
      this.registrationForm.get(`${field}Photo`)?.setValue(file);
    }
  }

  submitForm(): void {
    this.registrationForm.markAllAsTouched();
    if (this.registrationForm.valid) {
      this.step.set('preview');
      window.scrollTo(0, 0);
    }
  }

  editForm(): void {
    this.step.set('form');
  }

  async generatePdf(): Promise<void> {
    this.isLoading.set(true);
    try {
      const { jsPDF } = jspdf;
      const content = document.getElementById('pdf-content');
      if (!content) return;
      
      const canvas = await html2canvas(content, { scale: 2, useCORS: true });
      const imgData = canvas.toDataURL('image/png');
      
      const pdf = new jsPDF('p', 'mm', 'a4');
      const pdfWidth = pdf.internal.pageSize.getWidth();
      const pdfHeight = (canvas.height * pdfWidth) / canvas.width;
      
      pdf.addImage(imgData, 'PNG', 0, 0, pdfWidth, pdfHeight);
      pdf.save(`registration_${this.registrationForm.value.passportNumber}.pdf`);

    } catch(e) {
      console.error("Error generating PDF", e);
      alert("خطا در ایجاد فایل PDF. لطفا دوباره تلاش کنید.");
    } finally {
      this.isLoading.set(false);
    }
  }

  private async getFileAsBase64(file: File): Promise<string> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.readAsDataURL(file);
      reader.onload = () => {
          // result includes 'data:image/jpeg;base64,' prefix, remove it for docx
          if (typeof reader.result === 'string') {
              resolve(reader.result.split(',')[1]);
          } else {
              reject(new Error("Failed to read file as base64"));
          }
      };
      reader.onerror = error => reject(error);
    });
  }

  async generateWord(): Promise<void> {
      this.isLoading.set(true);
      try {
          const { Document, Packer, Paragraph, TextRun, HeadingLevel, ImageRun } = docx;

          const formValue = this.registrationForm.value;
          const filesValue = this.files();

          const doc = new Document({
              creator: "Registration System",
              title: "Registration Form",
              description: "User Registration Details",
              sections: [{
                  properties: {
                      page: {
                          margin: { top: 1000, right: 1200, bottom: 1000, left: 1200 }
                      }
                  },
                  children: [
                      new Paragraph({ heading: HeadingLevel.TITLE, text: "فرم ثبت نام خدمات کنسولی", alignment: 'center' }),
                      ...this.createWordContent(formValue),
                  ]
              }]
          });
          
          if(filesValue.personal) {
              const personalImageB64 = await this.getFileAsBase64(filesValue.personal);
              doc.sections[0].addParagraph(new Paragraph({
                  children: [new TextRun("عکس پرسنلی:")],
                  heading: HeadingLevel.HEADING_2
              }));
              doc.sections[0].addParagraph(new Paragraph({
                  children: [new ImageRun({ data: personalImageB64, transformation: { width: 150, height: 150 } })]
              }));
          }

          if(filesValue.passport) {
              const passportImageB64 = await this.getFileAsBase64(filesValue.passport);
              doc.sections[0].addParagraph(new Paragraph({
                  children: [new TextRun("عکس پاسپورت:")],
                  heading: HeadingLevel.HEADING_2
              }));
              doc.sections[0].addParagraph(new Paragraph({
                  children: [new ImageRun({ data: passportImageB64, transformation: { width: 400, height: 250 } })]
              }));
          }

           if(filesValue.tazkera) {
              const tazkeraImageB64 = await this.getFileAsBase64(filesValue.tazkera);
              doc.sections[0].addParagraph(new Paragraph({
                  children: [new TextRun("عکس تذکره:")],
                  heading: HeadingLevel.HEADING_2
              }));
              doc.sections[0].addParagraph(new Paragraph({
                  children: [new ImageRun({ data: tazkeraImageB64, transformation: { width: 400, height: 250 } })]
              }));
          }

          Packer.toBlob(doc).then(blob => {
              const url = window.URL.createObjectURL(blob);
              const a = document.createElement("a");
              a.href = url;
              a.download = `registration_${formValue.passportNumber}.docx`;
              document.body.appendChild(a);
              a.click();
              window.URL.revokeObjectURL(url);
              document.body.removeChild(a);
          });
      } catch (e) {
          console.error("Error generating Word doc", e);
          alert("خطا در ایجاد فایل Word. لطفا دوباره تلاش کنید.");
      } finally {
          this.isLoading.set(false);
      }
  }

  // FIX: Cannot find namespace 'docx'. Changed return type to any[] as docx is a global variable of type any.
  private createWordContent(data: any): any[] {
      const { Paragraph, TextRun, HeadingLevel } = docx;
      const textRunOptions = { run: { rtl: true } };

      const createField = (label: string, value: string) => new Paragraph({
          children: [
              new TextRun({ text: `${label}: `, bold: true, ...textRunOptions }),
              new TextRun({ text: value || '', ...textRunOptions })
          ],
          bidirectional: true
      });
      
      return [
          new Paragraph({ heading: HeadingLevel.HEADING_1, text: "اطلاعات هویتی", bidirectional: true }),
          createField("شماره پاسپورت", data.passportNumber),
          createField("نام و تخلص (فارسی)", data.nameFarsi),
          createField("نام و تخلص (انگلیسی)", data.nameEnglish),
          createField("نام پدر", data.fatherName),
          createField("نام پدرکلان", data.grandfatherName),
          createField("نام مادر", data.motherName),
          new Paragraph(" "),
          new Paragraph({ heading: HeadingLevel.HEADING_1, text: "اطلاعات تماس و سکونت", bidirectional: true }),
          createField("آدرس دقیق در افغانستان", data.addressAfghanistan),
          createField("شماره تماس افغانستان", data.phoneAfghanistan),
          createField("شغل فعلی", data.occupation),
          createField("آدرس محل سکونت در ایران", data.addressIran),
          createField("سفارت/کنسولگری", data.consulate),
          new Paragraph(" "),
      ];
  }
}