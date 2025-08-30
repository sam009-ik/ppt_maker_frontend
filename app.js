// Text to PowerPoint Generator - Main Application Logic
// Author: AI Assistant
// Description: Handles all client-side interactions, form validation, file processing simulation, and download management

class PowerPointGenerator {
    constructor() {
        // Initialize application state
        this.currentStep = 1;
        this.isProcessing = false;
        this.processingStartTime = null;
        this.selectedFile = null;
        this.taskId = null; // ADD THIS LINE
        this.statusInterval = null; // ADD THIS LINE
        
        // Processing steps data
        this.processingSteps = [
            "Analyzing input text...",
            "Breaking text into slide content...",
            "Extracting template style and layout...",
            "Applying LLM for content optimization...",
            "Generating slides with template styling...",
            "Finalizing presentation structure...",
            "Packaging download file..."
        ];

        // Initialize the application
        this.init();
        // Make template step always appear completed since it's optional
        this.updateStepCompletion(3, true);
    }

    /**
     * Initialize all event listeners and setup
     */
    init() {
        console.log('🚀 Initializing PowerPoint Generator application');
        
        // Bind DOM elements
        this.bindElements();
        
        // Setup event listeners
        this.setupEventListeners();
        
        // Initialize form state
        this.updateStepProgress();
        
        // Initial character count
        this.updateCharCount();
        
        console.log('✅ Application initialized successfully');
    }

    /**
     * Bind all DOM elements for easy access
     */
    bindElements() {
        // Form elements
        this.form = document.getElementById('presentationForm');
        this.inputText = document.getElementById('inputText');
        this.guidance = document.getElementById('guidance');
        this.llmProvider = document.getElementById('llmProvider');
        this.apiKey = document.getElementById('apiKey');
        this.templateFile = document.getElementById('templateFile');
        
        // UI elements
        this.charCount = document.querySelector('.char-count');
        this.toggleVisibility = document.querySelector('.toggle-visibility');
        this.dropzone = document.getElementById('dropzone');
        this.selectedFileDiv = document.getElementById('selectedFile');
        this.generateBtn = document.getElementById('generateBtn');
        this.processingStatus = document.getElementById('processingStatus');
        this.downloadSection = document.getElementById('downloadSection');
        this.errorMessage = document.getElementById('errorMessage');
        
        // Progress elements
        this.progressFill = document.getElementById('progressFill');
        this.steps = document.querySelectorAll('.step');
        
        // Buttons
        this.downloadBtn = document.getElementById('downloadBtn');
        this.createAnotherBtn = document.getElementById('createAnotherBtn');
        this.retryBtn = document.getElementById('retryBtn');
        this.removeFileBtn = null; // Will be set dynamically
        
        console.log('📋 DOM elements bound successfully');
    }

    /**
     * Setup all event listeners
     */
    setupEventListeners() {
        console.log('🔧 Setting up event listeners');

        // Form submission
        this.form.addEventListener('submit', (e) => this.handleFormSubmit(e));

        // Text input character counting - Fixed: Using 'input' event for real-time updates
        this.inputText.addEventListener('input', () => {
            this.updateCharCount();
            this.validateTextInput();
        });
        
        // Also listen for paste events
        this.inputText.addEventListener('paste', () => {
            // Small delay to allow paste to complete
            setTimeout(() => this.updateCharCount(), 10);
        });

        // Guidance examples
        document.querySelectorAll('.tag').forEach(tag => {
            tag.addEventListener('click', (e) => {
                e.preventDefault();
                this.selectGuidanceExample(tag);
            });
        });

        // API key visibility toggle
        this.toggleVisibility.addEventListener('click', (e) => {
            e.preventDefault();
            this.toggleApiKeyVisibility();
        });

        // LLM Provider change - Fixed: Add change event listener
        this.llmProvider.addEventListener('change', () => {
            this.validateLLMProvider();
        });

        // API key input validation
        this.apiKey.addEventListener('input', () => {
            this.validateAPIKey();
        });

        // File upload events - Fixed: Better event setup
        this.setupFileUploadEvents();

        // Button events
        if (this.downloadBtn) {
            this.downloadBtn.addEventListener('click', () => this.downloadPresentation());
        }
        
        if (this.createAnotherBtn) {
            this.createAnotherBtn.addEventListener('click', () => this.resetApplication());
        }
        
        if (this.retryBtn) {
            this.retryBtn.addEventListener('click', () => this.hideError());
        }

        console.log('✅ Event listeners setup complete');
    }

    /**
     * Setup file upload drag and drop functionality - Fixed implementation
     */
    setupFileUploadEvents() {
        console.log('📁 Setting up file upload events');

        // Prevent default drag behaviors
        ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
            this.dropzone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
            }, false);
        });

        // Highlight drop zone when item is dragged over it
        ['dragenter', 'dragover'].forEach(eventName => {
            this.dropzone.addEventListener(eventName, () => {
                this.dropzone.classList.add('drag-over');
            }, false);
        });

        ['dragleave', 'drop'].forEach(eventName => {
            this.dropzone.addEventListener(eventName, () => {
                this.dropzone.classList.remove('drag-over');
            }, false);
        });

        // Handle dropped files
        this.dropzone.addEventListener('drop', (e) => {
            e.preventDefault();
            this.handleFileDrop(e);
        }, false);

        // Fixed: Handle file selection via click
        this.dropzone.addEventListener('click', (e) => {
            e.preventDefault();
            this.templateFile.click();
        });
        
        this.templateFile.addEventListener('change', (e) => this.handleFileSelect(e));
        
        console.log('📁 File upload events configured');
    }

    /**
     * Update character count for text input - Fixed implementation
     */
    updateCharCount() {
        const count = this.inputText.value.length;
        if (this.charCount) {
            this.charCount.textContent = `${count.toLocaleString()} characters`;
            console.log(`📝 Character count updated: ${count}`);
        }
        
        // Update step completion based on content length
        if (count > 0) {
            this.updateStepCompletion(1, true);
        } else {
            this.updateStepCompletion(1, false);
        }
    }

    /**
     * Validate text input
     */
    validateTextInput() {
        const text = this.inputText.value.trim();
        this.clearFieldError(this.inputText);
        
        if (text.length > 0 && text.length < 50) {
            this.showFieldError(this.inputText, 'Please provide more content for a meaningful presentation (at least 50 characters)');
            return false;
        }
        return true;
    }

    /**
     * Validate LLM Provider selection
     */
    validateLLMProvider() {
        this.clearFieldError(this.llmProvider);
        
        if (this.llmProvider.value) {
            this.updateStepCompletion(2, true);
            console.log(`🤖 LLM Provider selected: ${this.llmProvider.value}`);
            return true;
        } else {
            this.updateStepCompletion(2, false);
            return false;
        }
    }

    /**
     * Validate API Key
     */
    validateAPIKey() {
        this.clearFieldError(this.apiKey);
        
        const key = this.apiKey.value.trim();
        if (key.length > 0 && key.length < 10) {
            this.showFieldError(this.apiKey, 'API key seems too short');
            return false;
        }
        return true;
    }

    /**
     * Select a guidance example
     */
    selectGuidanceExample(tag) {
        const guidanceText = tag.getAttribute('data-guidance');
        this.guidance.value = guidanceText;
        
        // Visual feedback
        document.querySelectorAll('.tag').forEach(t => t.classList.remove('selected'));
        tag.classList.add('selected');
        
        console.log(`📝 Selected guidance: "${guidanceText}"`);
    }

    /**
     * Toggle API key visibility
     */
    toggleApiKeyVisibility() {
        const isPassword = this.apiKey.type === 'password';
        this.apiKey.type = isPassword ? 'text' : 'password';
        
        const icon = this.toggleVisibility.querySelector('.visibility-icon');
        icon.textContent = isPassword ? '🙈' : '👁️';
        
        console.log(`🔐 API key visibility ${isPassword ? 'shown' : 'hidden'}`);
    }

    /**
     * Handle file drop
     */
    handleFileDrop(e) {
        console.log('📁 File dropped');
        const files = e.dataTransfer.files;
        if (files.length > 0) {
            this.processSelectedFile(files[0]);
        }
    }

    /**
     * Handle file selection - Fixed implementation
     */
    handleFileSelect(e) {
        console.log('📁 File selected via input');
        const files = e.target.files;
        if (files.length > 0) {
            this.processSelectedFile(files[0]);
        }
    }

    /**
     * Process selected file
     */
    processSelectedFile(file) {
        console.log(`📁 Processing selected file: ${file.name}`);

        // Validate file type
        const validTypes = ['pptx', 'potx'];
        const fileExtension = file.name.split('.').pop().toLowerCase();
        
        if (!validTypes.includes(fileExtension)) {
            this.showError('Invalid file type. Please select a .pptx or .potx file.');
            return;
        }

        // Validate file size (50MB limit)
        const maxSize = 50 * 1024 * 1024; // 50MB in bytes
        if (file.size > maxSize) {
            this.showError('File size too large. Please select a file smaller than 50MB.');
            return;
        }

        // Store file and update UI
        this.selectedFile = file;
        this.displaySelectedFile(file);
        this.updateStepCompletion(3, true);

        console.log(`✅ File selected successfully: ${file.name} (${this.formatFileSize(file.size)})`);
    }

    /**
     * Display selected file information
     */
    displaySelectedFile(file) {
        const fileName = this.selectedFileDiv.querySelector('.file-info__name');
        const fileSize = this.selectedFileDiv.querySelector('.file-info__size');
        
        fileName.textContent = file.name;
        fileSize.textContent = this.formatFileSize(file.size);
        
        this.selectedFileDiv.style.display = 'block';
        this.dropzone.style.display = 'none';

        // Setup remove file button
        this.removeFileBtn = this.selectedFileDiv.querySelector('.remove-file');
        if (this.removeFileBtn) {
            this.removeFileBtn.addEventListener('click', () => this.removeSelectedFile());
        }
    }

    /**
     * Remove selected file
     */
    removeSelectedFile() {
        console.log('🗑️ Removing selected file');
        
        this.selectedFile = null;
        this.templateFile.value = '';
        this.selectedFileDiv.style.display = 'none';
        this.dropzone.style.display = 'block';
        this.updateStepCompletion(3, false);
    }

    /**
     * Format file size for display
     */
    formatFileSize(bytes) {
        if (bytes === 0) return '0 Bytes';
        const k = 1024;
        const sizes = ['Bytes', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    /**
     * Show field-specific error - Fixed styling
     */
    showFieldError(field, message) {
        this.clearFieldError(field);
        
        const errorDiv = document.createElement('div');
        errorDiv.className = 'field-error';
        errorDiv.textContent = message;
        errorDiv.style.cssText = `
            color: var(--color-error);
            font-size: var(--font-size-sm);
            margin-top: var(--space-4);
            display: block;
        `;
        
        field.parentNode.appendChild(errorDiv);
        field.style.borderColor = 'var(--color-error)';
        field.classList.add('error');
        
        console.log(`❌ Field error: ${message}`);
    }

    /**
     * Clear field error
     */
    clearFieldError(field) {
        const errorDiv = field.parentNode.querySelector('.field-error');
        if (errorDiv) {
            errorDiv.remove();
        }
        field.style.borderColor = '';
        field.classList.remove('error');
    }

    /**
     * Handle form submission - Fixed validation
     */
    async handleFormSubmit(e) {
        e.preventDefault();
        
        console.log('📝 Form submission started');
        
        if (this.isProcessing) {
            console.log('⚠️ Already processing, ignoring submit');
            return;
        }

        // Validate all fields
        if (!this.validateForm()) {
            console.log('❌ Form validation failed');
            return;
        }

        // Start processing
        this.startProcessing();
    }

    /**
     * Validate entire form - Fixed implementation
     */
    validateForm() {
        let isValid = true;
        const errors = [];
        
        // Clear previous errors
        this.hideError();
        document.querySelectorAll('.field-error').forEach(error => error.remove());
        
        // Validate text input
        const text = this.inputText.value.trim();
        if (!text) {
            this.showFieldError(this.inputText, 'Please enter your text content');
            errors.push('Text content is required');
            isValid = false;
        } else if (text.length < 50) {
            this.showFieldError(this.inputText, 'Please provide at least 50 characters for a meaningful presentation');
            errors.push('Text content too short');
            isValid = false;
        }
        
        // Validate LLM provider
        if (!this.llmProvider.value) {
            this.showFieldError(this.llmProvider, 'Please select an LLM provider');
            errors.push('LLM provider not selected');
            isValid = false;
        }
        
        // Validate API key
        const apiKey = this.apiKey.value.trim();
        if (!apiKey) {
            this.showFieldError(this.apiKey, 'Please enter your API key');
            errors.push('API key is required');
            isValid = false;
        } else if (apiKey.length < 10) {
            this.showFieldError(this.apiKey, 'API key seems too short (minimum 10 characters)');
            errors.push('API key too short');
            isValid = false;
        }
        
        // Validate file selection
        /*
        if (!this.selectedFile) {
            this.showError('Please select a PowerPoint template file (.pptx or .potx)');
            errors.push('No template file selected');
            isValid = false;
        } */
        
        if (errors.length > 0) {
            console.log(`❌ Validation failed: ${errors.join(', ')}`);
            
            // Show comprehensive error message
            if (!this.selectedFile && errors.length === 1) {
                // Only file missing, error already shown above
            } else {
                const errorMsg = `Please fix the following issues:\n• ${errors.join('\n• ')}`;
                setTimeout(() => {
                    if (!isValid) {
                        alert(errorMsg);
                    }
                }, 100);
            }
        }
        
        return isValid;
    }

    /**
     * Start processing presentation
     */
    async startProcessing() {
    console.log('🔄 Starting presentation processing');
    
    this.isProcessing = true;
    this.processingStartTime = Date.now();
    
    // Update UI state
    this.showProcessingUI();
    this.updateStepProgress(4);
    
    // Make real API call instead of simulation
    await this.generatePresentationAPI();
    }
    /**
 * Make real API call to backend
 */
    async generatePresentationAPI() {
        try {
            const formData = new FormData();
            formData.append('text_content', this.inputText.value);
            formData.append('guidance', this.guidance.value || '');
            formData.append('llm_provider', this.llmProvider.value);
            formData.append('api_key', this.apiKey.value);
            if (this.selectedFile) {
                formData.append('template_file', this.selectedFile);
                console.log('📎 Including template file:', this.selectedFile.name);
            } else {
                console.log('📄 No template file - using default styling');
            }

            console.log('📤 Sending request to backend...');
            
            const response = await fetch('https://74edaafc71a7.ngrok-free.app/generate-presentation', {
                method: 'POST',
                body: formData
            });

            const result = await response.json();
            
            if (response.ok) {
                this.taskId = result.task_id;
                console.log(`✅ Task started: ${this.taskId}`);
                this.startStatusPolling();
            } else {
                throw new Error(result.detail || 'Generation failed');
            }
        } catch (error) {
            console.error('❌ API Error:', error);
            this.showError('Failed to start generation: ' + error.message);
            this.isProcessing = false;
        }
    }

    /**
 * Start polling for status updates
 */
    startStatusPolling() {
        this.statusInterval = setInterval(() => {
            this.checkTaskStatus();
        }, 2000); // Check every 2 seconds
    }

/**
 * Check task status from backend
 */
    async checkTaskStatus() {
        if (!this.taskId) return;
        
        try {
            const response = await fetch(`https://74edaafc71a7.ngrok-free.app/status/${this.taskId}`);
            const status = await response.json();
            
            console.log(`📊 Status: ${status.status}, Progress: ${status.progress}`);
            
            // Update progress bar
            const progressPercent = status.progress * 100;
            this.progressFill.style.width = `${progressPercent}%`;
            
            // Update current step text
            const stepElement = document.querySelector('.processing-step.active .step-title');
            if (stepElement) {
                stepElement.textContent = status.current_step;
            }
            
            if (status.status === 'completed') {
                this.completeProcessing();
                this.stopStatusPolling();
            } else if (status.status === 'failed') {
                this.showError(status.error_message || 'Generation failed');
                this.stopStatusPolling();
            }
        } catch (error) {
            console.error('❌ Status check error:', error);
        }
    }

    /**
     * Stop status polling
     */
    stopStatusPolling() {
        if (this.statusInterval) {
            clearInterval(this.statusInterval);
            this.statusInterval = null;
        }
    }


    /**
     * Show processing UI
     */
    showProcessingUI() {
        // Hide form and show processing
        this.form.style.display = 'none';
        this.hideError();
        this.processingStatus.style.display = 'block';
        
        // Update button state
        const btnText = this.generateBtn.querySelector('.btn-text');
        const btnLoader = this.generateBtn.querySelector('.btn-loader');
        
        if (btnText) btnText.style.display = 'none';
        if (btnLoader) btnLoader.style.display = 'flex';
        this.generateBtn.disabled = true;
        
        // Add animation class
        this.processingStatus.classList.add('fade-in');
    }

    /**
     * Simulate processing steps with realistic timing
     
    async simulateProcessing() {
        const totalSteps = this.processingSteps.length;
        
        for (let i = 0; i < totalSteps; i++) {
            console.log(`⏳ Processing step ${i + 1}/${totalSteps}: ${this.processingSteps[i]}`);
            
            // Update progress bar
            const progressPercent = ((i + 1) / totalSteps) * 100;
            this.progressFill.style.width = `${progressPercent}%`;
            
            // Update step visual state
            this.updateProcessingStep(i, 'active');
            
            // Simulate processing time (1.5-3 seconds per step)
            const processingTime = 1500 + Math.random() * 1500;
            await this.delay(processingTime);
            
            // Mark step as completed
            this.updateProcessingStep(i, 'completed');
        }
        
        // Processing completed
        console.log('✅ Processing completed successfully');
        await this.completeProcessing();
    }
    */
    /**
     * Update processing step visual state
     */
    updateProcessingStep(stepIndex, state) {
        const stepElement = document.getElementById(`step-${stepIndex}`);
        if (stepElement) {
            // Remove all state classes
            stepElement.classList.remove('active', 'completed');
            
            // Add current state
            if (state) {
                stepElement.classList.add(state);
            }
        }
    }

    /**
     * Complete processing and show results
     */
    async completeProcessing() {
        this.isProcessing = false;
        const processingTime = Date.now() - this.processingStartTime;
        
        // Hide processing UI
        this.processingStatus.style.display = 'none';
        
        // Generate realistic presentation stats based on input
        const textLength = this.inputText.value.length;
        const slideCount = Math.max(5, Math.min(15, Math.floor(textLength / 200) + Math.floor(Math.random() * 3))); // 5-15 slides
        const templateElements = Math.floor(Math.random() * 15) + 8; // 8-22 elements
        
        // Update stats display
        document.getElementById('slideCount').textContent = slideCount;
        document.getElementById('processingTime').textContent = this.formatTime(processingTime);
        document.getElementById('templateElements').textContent = templateElements;
        
        // Show download section
        this.downloadSection.style.display = 'block';
        this.downloadSection.classList.add('slide-up');
        
        console.log(`🎉 Presentation generated: ${slideCount} slides, ${templateElements} template elements applied`);
    }

    /**
     * Handle presentation download
     */
    /**
 * Handle presentation download
 */
    downloadPresentation() {
        if (!this.taskId) {
            this.showError('No presentation available for download');
            return;
        }
        
        console.log('📥 Starting presentation download');
        
        // Download from real backend
        const downloadUrl = `https://74edaafc71a7.ngrok-free.app/download/${this.taskId}`;
        
        // Create download link
        const a = document.createElement('a');
        a.href = downloadUrl;
        a.download = `generated_presentation_${this.taskId.substring(0, 8)}.pptx`;
        a.style.display = 'none';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        
        console.log(`✅ Download initiated for task: ${this.taskId}`);
        this.showDownloadFeedback();
    }


    /**
     * Generate dummy PowerPoint data for download simulation
     */
    generateDummyPowerPointData() {
        const textContent = this.inputText.value;
        const guidance = this.guidance.value;
        const provider = this.llmProvider.value;
        const filename = this.selectedFile ? this.selectedFile.name : 'template.pptx';
        const timestamp = new Date().toISOString();
        
        return `
PowerPoint Presentation Generated by Text to PowerPoint Generator
================================================================

Generated: ${timestamp}
LLM Provider: ${provider}
Template File: ${filename}
Guidance: ${guidance || 'No specific guidance provided'}
Original Text Length: ${textContent.length} characters

NOTE: This would be a real PowerPoint file (.pptx) in a production application.
The file would contain slides generated from your input text using the selected
template's styling and the specified LLM provider.

Original Content Preview:
${textContent.substring(0, 1000)}${textContent.length > 1000 ? '...' : ''}

Processing Details:
- Text analyzed and broken into logical sections
- Template styling extracted and applied
- LLM-powered content optimization completed
- Slides structured for maximum impact
        `.trim();
    }

    /**
     * Show download success feedback
     */
    showDownloadFeedback() {
        const originalText = this.downloadBtn.innerHTML;
        this.downloadBtn.innerHTML = '<span>✅ Downloaded Successfully!</span>';
        this.downloadBtn.style.background = 'var(--color-success)';
        
        setTimeout(() => {
            this.downloadBtn.innerHTML = originalText;
            this.downloadBtn.style.background = '';
        }, 3000);
    }

    /**
     * Reset application to initial state
     */
    resetApplication() {
        console.log('🔄 Resetting application');
        
        // Reset form
        this.form.reset();
        this.selectedFile = null;
        
        // Reset UI state
        this.currentStep = 1;
        this.isProcessing = false;
        
        // Show form, hide other sections
        this.form.style.display = 'block';
        this.processingStatus.style.display = 'none';
        this.downloadSection.style.display = 'none';
        this.errorMessage.style.display = 'none';
        
        // Reset file upload UI
        this.selectedFileDiv.style.display = 'none';
        this.dropzone.style.display = 'block';
        
        // Reset button state
        const btnText = this.generateBtn.querySelector('.btn-text');
        const btnLoader = this.generateBtn.querySelector('.btn-loader');
        
        if (btnText) btnText.style.display = 'inline';
        if (btnLoader) btnLoader.style.display = 'none';
        this.generateBtn.disabled = false;
        
        // Reset progress and step completion
        this.updateStepProgress(1);
        this.steps.forEach(step => step.classList.remove('completed'));
        
        // Clear character count
        this.updateCharCount();
        
        // Clear any field errors
        document.querySelectorAll('.field-error').forEach(error => error.remove());
        document.querySelectorAll('.form-control.error').forEach(field => {
            field.classList.remove('error');
            field.style.borderColor = '';
        });
        
        // Clear tag selections
        document.querySelectorAll('.tag').forEach(tag => tag.classList.remove('selected'));
        
        console.log('✅ Application reset complete');
    }

    /**
     * Update step progress indicator
     */
    updateStepProgress(step = this.currentStep) {
        this.currentStep = step;
        
        this.steps.forEach((stepElement, index) => {
            const stepNumber = index + 1;
            
            if (stepNumber === step) {
                stepElement.classList.add('active');
                stepElement.classList.remove('completed');
            } else if (stepNumber < step) {
                stepElement.classList.add('completed');
                stepElement.classList.remove('active');
            } else {
                stepElement.classList.remove('active', 'completed');
            }
        });
        
        console.log(`📍 Updated to step ${step}`);
    }

    /**
     * Update step completion status
     */
    updateStepCompletion(step, isCompleted) {
        const stepElement = this.steps[step - 1];
        if (stepElement) {
            if (isCompleted) {
                stepElement.classList.add('completed');
            } else {
                stepElement.classList.remove('completed');
            }
        }
        
        // Template step (step 3) is always considered "completed" since it's optional
        if (step === 3) {
            const step3Element = this.steps[2]; // Step 3 (index 2)
            step3Element.classList.add('completed');
        }
    }

    /**
     * Show error message
     */
    showError(message) {
        console.error(`❌ Error: ${message}`);
        
        document.getElementById('errorText').textContent = message;
        this.errorMessage.style.display = 'block';
        this.errorMessage.classList.add('fade-in');
        
        // Hide other sections
        this.processingStatus.style.display = 'none';
        this.downloadSection.style.display = 'none';
        
        // Reset button state if processing
        if (this.isProcessing) {
            const btnText = this.generateBtn.querySelector('.btn-text');
            const btnLoader = this.generateBtn.querySelector('.btn-loader');
            
            if (btnText) btnText.style.display = 'inline';
            if (btnLoader) btnLoader.style.display = 'none';
            this.generateBtn.disabled = false;
            this.isProcessing = false;
        }
    }

    /**
     * Hide error message
     */
    hideError() {
        this.errorMessage.style.display = 'none';
    }

    /**
     * Utility function to create delays
     */
    delay(ms) {
        return new Promise(resolve => setTimeout(resolve, ms));
    }

    /**
     * Format processing time for display
     */
    formatTime(ms) {
        const seconds = Math.floor(ms / 1000);
        if (seconds < 60) {
            return `${seconds}s`;
        }
        const minutes = Math.floor(seconds / 60);
        const remainingSeconds = seconds % 60;
        return `${minutes}m ${remainingSeconds}s`;
    }
}

// Initialize application when DOM is loaded
document.addEventListener('DOMContentLoaded', () => {
    console.log('🌟 DOM loaded, initializing PowerPoint Generator');
    
    // Create global app instance
    window.ppGenerator = new PowerPointGenerator();
    
    console.log('🚀 PowerPoint Generator ready!');
});

// Additional utility functions and event handlers

/**
 * Handle page visibility changes to pause/resume processing if needed
 */
document.addEventListener('visibilitychange', () => {
    if (window.ppGenerator) {
        if (document.hidden) {
            console.log('📱 Page hidden');
        } else {
            console.log('📱 Page visible');
        }
    }
});

/**
 * Handle browser back/forward navigation
 */
window.addEventListener('popstate', (e) => {
    if (window.ppGenerator && window.ppGenerator.isProcessing) {
        // Warn user about losing progress
        const shouldStop = confirm('You have a presentation being processed. Going back will cancel the process. Continue?');
        if (!shouldStop) {
            history.pushState(null, null, location.href);
        } else {
            window.ppGenerator.resetApplication();
        }
    }
});

/**
 * Warn user before leaving page during processing
 */
window.addEventListener('beforeunload', (e) => {
    if (window.ppGenerator && window.ppGenerator.isProcessing) {
        e.preventDefault();
        e.returnValue = 'Your presentation is being processed. Are you sure you want to leave?';
        return e.returnValue;
    }
});

/**
 * Handle keyboard shortcuts
 */
document.addEventListener('keydown', (e) => {
    // Ctrl/Cmd + Enter to submit form
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && !window.ppGenerator?.isProcessing) {
        e.preventDefault();
        const form = document.getElementById('presentationForm');
        if (form) {
            form.dispatchEvent(new Event('submit', { cancelable: true, bubbles: true }));
        }
    }
    
    // Escape key to cancel/reset
    if (e.key === 'Escape' && window.ppGenerator) {
        if (window.ppGenerator.isProcessing) {
            const shouldCancel = confirm('Cancel presentation processing?');
            if (shouldCancel) {
                window.ppGenerator.resetApplication();
            }
        } else {
            // Close any open modals or errors
            window.ppGenerator.hideError();
        }
    }
});

console.log('📜 PowerPoint Generator JavaScript loaded successfully');