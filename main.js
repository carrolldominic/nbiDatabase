const fs = require('fs');
const https = require('https');
const XLSX = require('xlsx');
require('dotenv').config();

// Configuration
const GROQ_API_KEY = process.env.GROQ_API_KEY;
const GROQ_API_URL = 'https://api.groq.com/openai/v1/chat/completions';
const INPUT_FILE = 'NBI.xlsx';
const OUTPUT_FILE = 'NBI_Refined.xlsx';

if (!GROQ_API_KEY) {
    console.error('Error: GROQ_API_KEY environment variable is required');
    process.exit(1);
}

class BiotechDataProcessor {
    constructor() {
        this.processedData = [];
        this.currentRow = 0;
    }

    // Read Excel file and return company data
    readExcelFile(filename) {
        try {
            console.log(`Reading Excel file: ${filename}`);
            const workbook = XLSX.readFile(filename);
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            
            // Convert to JSON with header row
            const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
            
            if (data.length < 2) {
                throw new Error('Excel file must contain at least header row and one data row');
            }

            const headers = data[0];
            const rows = data.slice(1);
            
            console.log(`Found ${rows.length} companies to process`);
            console.log('Headers:', headers);
            
            return { headers, rows };
        } catch (error) {
            console.error('Error reading Excel file:', error.message);
            throw error;
        }
    }

    // Make API call to Groq with retry logic
    async callGroqAPI(companyName, retryCount = 0, maxRetries = 3) {
        const prompt = `You are a biotech industry expert. For the biotech company "${companyName}", provide the following information in a structured JSON format.

CRITICAL FORMATTING REQUIREMENTS:
- Respond with ONLY a valid JSON object, no markdown code blocks or additional text
- Use exactly these field names (case-sensitive): leadAsset, phase, indication, therapeuticArea, modality, target, rationale, confidence
- Keep all values as strings except confidence (number 0-100)
- Use standardized phase formats: "Preclinical", "Phase I", "Phase II", "Phase III", "Approved", "Discontinued"
- Use consistent therapeutic area terms: "Oncology", "Neurology", "Immunology", "Cardiology", "Rare Disease", etc.
- Use consistent modality terms: "Small molecule", "Monoclonal antibody", "Gene therapy", "Cell therapy", "mRNA", "Protein", etc.
- If unknown/not found, use "Unknown" for strings and 0 for confidence

Required JSON structure:
{
  "leadAsset": "Name of the primary drug/asset in development",
  "phase": "Clinical development phase using standard format above",
  "indication": "Primary disease/condition being treated",
  "therapeuticArea": "Medical area using standard terms above",
  "modality": "Type of therapy using standard terms above",
  "target": "Biological target or mechanism of action",
  "rationale": "Brief explanation of why this is the lead asset with source information if available",
  "confidence": 85
}

Confidence scoring guidelines:
- 90-100: Well-known public company with verified pipeline data
- 70-89: Established company with publicly available information
- 50-69: Some public information available but limited details
- 20-49: Limited or outdated information found
- 1-19: Minimal information, mostly speculation
- 0: Company not found or not a biotech company

Research "${companyName}" and provide accurate, current information. Focus on their most advanced or promising asset.`;

        const requestData = JSON.stringify({
            model: "compound-beta",
            messages: [
                {
                    role: "user",
                    content: prompt
                }
            ],
            temperature: 0.1,
            max_tokens: 1000
        });

        return new Promise((resolve, reject) => {
            const options = {
                hostname: 'api.groq.com',
                port: 443,
                path: '/openai/v1/chat/completions',
                method: 'POST',
                timeout: 30000, // 30 second timeout
                headers: {
                    'Authorization': `Bearer ${GROQ_API_KEY}`,
                    'Content-Type': 'application/json',
                    'Content-Length': Buffer.byteLength(requestData)
                }
            };

            const req = https.request(options, (res) => {
                let data = '';

                res.on('data', (chunk) => {
                    data += chunk;
                });

                res.on('end', () => {
                    try {
                        const response = JSON.parse(data);
                        
                        if (response.error) {
                            reject(new Error(`Groq API error: ${response.error.message}`));
                            return;
                        }

                        let content = response.choices[0].message.content;
                        
                        // Clean up the response - remove markdown code blocks if present
                        content = content.trim();
                        if (content.startsWith('```json')) {
                            content = content.replace(/^```json\s*/, '').replace(/\s*```$/, '');
                        } else if (content.startsWith('```')) {
                            content = content.replace(/^```\s*/, '').replace(/\s*```$/, '');
                        }
                        
                        // Remove any leading/trailing whitespace
                        content = content.trim();
                        
                        const biotechData = JSON.parse(content);
                        resolve(biotechData);
                    } catch (error) {
                        reject(new Error(`Failed to parse Groq API response: ${error.message}. Raw content: ${data.substring(0, 200)}...`));
                    }
                });
            });

            req.on('error', (error) => {
                if (retryCount < maxRetries) {
                    console.log(`Network error for ${companyName}, retrying in ${(retryCount + 1) * 5} seconds... (attempt ${retryCount + 1}/${maxRetries})`);
                    console.log(`Error details: ${error.message}`);
                    
                    // Wait before retry with exponential backoff
                    setTimeout(async () => {
                        try {
                            const result = await this.callGroqAPI(companyName, retryCount + 1, maxRetries);
                            resolve(result);
                        } catch (retryError) {
                            reject(retryError);
                        }
                    }, (retryCount + 1) * 5000);
                } else {
                    reject(new Error(`Network request failed after ${maxRetries} retries: ${error.message}`));
                }
            });

            req.on('timeout', () => {
                req.destroy();
                reject(new Error('Request timeout - API took too long to respond'));
            });

            req.write(requestData);
            req.end();
        });
    }

    // Process a single company
    async processCompany(companyName, rowIndex) {
        try {
            console.log(`Processing ${rowIndex + 1}: ${companyName}`);
            
            if (!companyName || companyName.trim() === '') {
                console.log(`Skipping empty company name at row ${rowIndex + 1}`);
                return {
                    leadAsset: 'N/A',
                    phase: 'N/A',
                    indication: 'N/A',
                    therapeuticArea: 'N/A',
                    modality: 'N/A',
                    target: 'N/A',
                    rationale: 'Empty company name',
                    confidence: 0
                };
            }

            const biotechData = await this.callGroqAPI(companyName);
            
            // Log the results
            console.log(`Results for ${companyName}:`);
            console.log(`  Lead Asset: ${biotechData.leadAsset}`);
            console.log(`  Phase: ${biotechData.phase}`);
            console.log(`  Indication: ${biotechData.indication}`);
            console.log(`  Therapeutic Area: ${biotechData.therapeuticArea}`);
            console.log(`  Modality: ${biotechData.modality}`);
            console.log(`  Target: ${biotechData.target}`);
            console.log(`  Confidence: ${biotechData.confidence}%`);
            console.log(`  Rationale: ${biotechData.rationale}`);
            console.log('---');
            
            // Add longer delay to respect rate limits (3 seconds)
            console.log('Waiting 3 seconds before next request...');
            await new Promise(resolve => setTimeout(resolve, 3000));
            
            return biotechData;
        } catch (error) {
            console.error(`Error processing ${companyName}:`, error.message);
            return {
                leadAsset: 'Error',
                phase: 'Error',
                indication: 'Error',
                therapeuticArea: 'Error',
                modality: 'Error',
                target: 'Error',
                rationale: `Error: ${error.message}`,
                confidence: 0
            };
        }
    }

    // Check if a row needs processing (has empty critical fields)
    needsProcessing(row) {
        if (!row || row.length < 7) return true;
        
        // Check if key fields are empty, "Error", "Unknown", or missing
        const leadAsset = row[1] || '';
        const phase = row[2] || '';
        const indication = row[3] || '';
        const therapeuticArea = row[4] || '';
        const modality = row[5] || '';
        const target = row[6] || '';
        const confidence = row[8] || 0;
        
        const isEmpty = (field) => {
            return !field || 
                   field.toString().trim() === '' || 
                   field.toString().trim().toLowerCase() === 'unknown' ||
                   field.toString().trim().toLowerCase() === 'error' ||
                   field.toString().trim().toLowerCase() === 'n/a';
        };
        
        // If confidence is 0 or any critical field is empty/error, needs processing
        return confidence == 0 || 
               isEmpty(leadAsset) || 
               isEmpty(phase) || 
               isEmpty(indication) || 
               isEmpty(therapeuticArea) || 
               isEmpty(modality) || 
               isEmpty(target);
    }

    // Check if output file exists and get already processed companies
    getProcessedCompanies() {
        try {
            if (fs.existsSync(OUTPUT_FILE)) {
                console.log(`Found existing output file: ${OUTPUT_FILE}`);
                const workbook = XLSX.readFile(OUTPUT_FILE);
                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];
                const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                
                if (data.length > 1) {
                    console.log(`Found ${data.length - 1} entries in existing file`);
                    
                    // Check which entries need processing
                    const incompleteEntries = [];
                    for (let i = 1; i < data.length; i++) {
                        if (this.needsProcessing(data[i])) {
                            incompleteEntries.push(i - 1); // Convert to 0-based index for original data
                        }
                    }
                    
                    if (incompleteEntries.length > 0) {
                        console.log(`Found ${incompleteEntries.length} incomplete entries that need reprocessing`);
                    }
                    
                    return { headers: data[0], processedData: data, incompleteEntries };
                }
            }
            return null;
        } catch (error) {
            console.warn('Could not read existing output file:', error.message);
            return null;
        }
    }

    // Process all companies
    async processAllCompanies(data) {
        const { headers, rows } = data;
        
        // Check for existing progress
        const existingProgress = this.getProcessedCompanies();
        let results = [];
        let processQueue = [];

        if (existingProgress) {
            results = existingProgress.processedData;
            
            // Build queue of companies that need processing
            if (existingProgress.incompleteEntries.length > 0) {
                // Reprocess incomplete entries
                processQueue = existingProgress.incompleteEntries.map(index => ({
                    index,
                    isReprocess: true,
                    company: rows[index][0]
                }));
                console.log(`Reprocessing ${processQueue.length} incomplete entries`);
            }
            
            // Add any new companies not yet in the file
            const existingCount = results.length - 1; // Subtract header
            if (rows.length > existingCount) {
                for (let i = existingCount; i < rows.length; i++) {
                    processQueue.push({
                        index: i,
                        isReprocess: false,
                        company: rows[i][0]
                    });
                }
                console.log(`Found ${rows.length - existingCount} new companies to process`);
            }
            
            if (processQueue.length === 0) {
                console.log('All entries are complete! No processing needed.');
                return results;
            }
        } else {
            // No existing file, process all companies
            const newHeaders = [...headers, 'Rationale/Source', 'Confidence'];
            results.push(newHeaders);
            
            processQueue = rows.map((row, index) => ({
                index,
                isReprocess: false,
                company: row[0]
            }));
        }

        console.log(`Processing queue: ${processQueue.length} companies`);

        for (let queueIndex = 0; queueIndex < processQueue.length; queueIndex++) {
            const { index, isReprocess, company } = processQueue[queueIndex];
            const row = rows[index];
            const companyName = row[0];

            console.log(`\n${isReprocess ? 'Reprocessing' : 'Processing'} ${queueIndex + 1}/${processQueue.length}: ${companyName}`);

            // Process the company
            const biotechData = await this.processCompany(companyName, index);

            // Create new row with original company name + filled data
            const newRow = [
                companyName,
                biotechData.leadAsset || row[1] || '',
                biotechData.phase || row[2] || '',
                biotechData.indication || row[3] || '',
                biotechData.therapeuticArea || row[4] || '',
                biotechData.modality || row[5] || '',
                biotechData.target || row[6] || '',
                biotechData.rationale || '',
                biotechData.confidence || 0
            ];

            if (isReprocess) {
                // Update existing row
                results[index + 1] = newRow; // +1 because of header row
            } else {
                // Add new row
                results.push(newRow);
            }
            
            // Save progress after each company
            try {
                this.exportToExcel(results, OUTPUT_FILE);
                console.log(`✓ Progress saved: ${queueIndex + 1}/${processQueue.length} companies completed`);
            } catch (saveError) {
                console.warn(`Warning: Could not save progress after ${companyName}:`, saveError.message);
            }
        }

        return results;
    }

    // Export to Excel
    exportToExcel(data, filename) {
        try {
            console.log(`Exporting to ${filename}`);
            
            const worksheet = XLSX.utils.aoa_to_sheet(data);
            const workbook = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(workbook, worksheet, 'Biotech Companies');

            // Add some basic styling to the worksheet
            const range = XLSX.utils.decode_range(worksheet['!ref']);
            
            // Set column widths
            worksheet['!cols'] = [
                { width: 25 }, // Company
                { width: 30 }, // Lead Asset
                { width: 15 }, // Phase
                { width: 25 }, // Indication
                { width: 20 }, // Therapeutic Area
                { width: 20 }, // Modality
                { width: 25 }, // Target
                { width: 50 }, // Rationale/Source
                { width: 12 }  // Confidence
            ];

            XLSX.writeFile(workbook, filename);
            console.log(`Successfully exported to ${filename}`);
        } catch (error) {
            console.error('Error exporting to Excel:', error.message);
            throw error;
        }
    }

    // Main processing function
    async run() {
        try {
            console.log('Starting biotech data processing...');
            
            // Read input file
            const inputData = this.readExcelFile(INPUT_FILE);
            
            // Process all companies
            const processedData = await this.processAllCompanies(inputData);
            
            // Export results
            this.exportToExcel(processedData, OUTPUT_FILE);
            
            console.log('\n=== Processing Complete ===');
            console.log(`Input file: ${INPUT_FILE}`);
            console.log(`Output file: ${OUTPUT_FILE}`);
            console.log(`Total companies processed: ${processedData.length - 1}`);
            
        } catch (error) {
            console.error('Processing failed:', error.message);
            process.exit(1);
        }
    }
}

// Run the processor
if (require.main === module) {
    const processor = new BiotechDataProcessor();
    processor.run().catch(console.error);
}

module.exports = BiotechDataProcessor;