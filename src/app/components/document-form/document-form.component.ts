import { Component, OnInit } from '@angular/core';
import { FormBuilder, FormGroup, Validators } from '@angular/forms';
import { DocumentService } from '../../services/document.service';

@Component({
  selector: 'app-document-form',
  standalone: false,
  templateUrl: './document-form.component.html',
  styleUrl: './document-form.component.css'
})
export class DocumentFormComponent implements OnInit{

  // Reactive form group
  documentForm!: FormGroup;

  // The file selected by the user
  selectedFile: File | null = null;

  // Loading state
  isGenerating = false;

  // Error Message
  errorMessage = '';

  constructor(
    private fb: FormBuilder,
    private documentService: DocumentService
  ) {}

  ngOnInit(): void {
    // Building the form
    this.documentForm = this.fb.group({
      employeeName: ['', Validators.required],
      department: ['', Validators.required],
      position: ['', Validators.required],
      startDate: ['', Validators.required],
      managerName: ['', Validators.required],
      email: ['', [Validators.required, Validators.email]],
    });
  }

  // On file selection
  onFileSelected(event: Event): void {
    const input = event.target as HTMLInputElement;
    if(input.files && input.files.length > 0){
      this.selectedFile = input.files[0];
    }
  }

  // Generate Button handling
  async generate(): Promise<void> {
    if(this.documentForm.invalid || !this.selectedFile){
      return;
    }

    this.isGenerating = true;
    this.errorMessage = '';

    try{
      // Read file into buffer
      const buffer = await this.documentService.readFile(this.selectedFile);

      // Map form control names to Word content control tag names
      const formData: Record<string, string> = {
        employee_name: this.documentForm.value.employeeName,
        department:    this.documentForm.value.department,
        position:      this.documentForm.value.position,
        start_date:    this.documentForm.value.startDate,
        manager_name:  this.documentForm.value.managerName,
        email:         this.documentForm.value.email
      };

      await this.documentService.generateDocument(buffer, formData);
    } catch (err: any) {
      if (err?.name === 'NotReadableError') {
        this.errorMessage = 'Cannot read the file — it may be open in Word. Close it in Word and try again.';
      } else {
        this.errorMessage = 'Failed to generate document: ' + (err?.message ?? 'Unknown error');
      }
      console.error(err);
    } finally {
      this.isGenerating = false;
    }
  }

  // Helper getters for cleaner template access to validation state
  get employeeName() { return this.documentForm.get('employeeName'); }
  get department()   { return this.documentForm.get('department'); }
  get position()     { return this.documentForm.get('position'); }
  get startDate()    { return this.documentForm.get('startDate'); }
  get managerName()  { return this.documentForm.get('managerName'); }
  get email()        { return this.documentForm.get('email'); }
}
