import express from 'express';
import multer from 'multer';
import cors from 'cors';
import mammoth from 'mammoth';
import { Document, Packer, Paragraph } from 'docx';
import { faker } from '@faker-js/faker';
import { pipeline } from '@xenova/transformers';

const app = express();
app.use(cors());

// Configure Multer to hold uploaded files in memory
const upload = multer({ storage: multer.memoryStorage() });

// Global variables for our Model and Dictionary
let nerPipeline = null;
const piiDictionary = new Map();

// 1. Pre-load the BERT model when the server starts
async function loadModel() {
    console.log("Downloading/Loading BERT model...");
    nerPipeline = await pipeline('token-classification', 'Xenova/bert-base-NER', {
        aggregation_strategy: 'simple'
    });
    console.log("BERT model loaded and ready to accept requests!");
}
loadModel();

// 2. Helper Functions
function getReplacement(originalValue, type) {
    if (piiDictionary.has(originalValue)) return piiDictionary.get(originalValue);
    
    let fakeValue = '';
    switch(type) {
        case 'EMAIL': fakeValue = faker.internet.email(); break;
        case 'PHONE': fakeValue = faker.string.numeric(10); break;
        case 'SSN': fakeValue = '***-**-****'; break;
        case 'CREDIT_CARD': fakeValue = faker.finance.creditCardNumber(); break;
        case 'IP_ADDRESS': fakeValue = faker.internet.ipv4(); break;
        case 'DOB': fakeValue = faker.date.birthdate().toISOString().split('T')[0]; break;
        case 'PER': fakeValue = faker.person.fullName(); break;
        case 'ORG': fakeValue = faker.company.name(); break;
        case 'LOC': fakeValue = faker.location.streetAddress(); break;
        default: fakeValue = '[REDACTED]';
    }
    
    piiDictionary.set(originalValue, fakeValue);
    return fakeValue;
}

function redactRegexPatterns(text) {
    let sanitizedText = text;
    const regexRules = [
        { type: 'EMAIL', pattern: /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/g },
        { type: 'PHONE', pattern: /\b(?:\+\d{1,3}[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}\b/g },
        { type: 'SSN', pattern: /\b(?!000|666|9\d{2})\d{3}[-.\s]?(?!00)\d{2}[-.\s]?(?!0000)\d{4}\b/g },
        { type: 'CREDIT_CARD', pattern: /\b(?:\d{4}[-\s]?\d{4}[-\s]?\d{4}[-\s]?\d{4}|\d{4}[-\s]?\d{6}[-\s]?\d{5})\b/g },
        { type: 'IP_ADDRESS', pattern: /\b(?:(?:25[0-5]|2[0-4]\d|[01]?\d\d?)\.){3}(?:25[0-5]|2[0-4]\d|[01]?\d\d?)\b/g },
        { type: 'DOB', pattern: /\b(?:\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|\d{4}[-/]\d{1,2}[-/]\d{1,2})\b/g } 
    ];

    regexRules.forEach(({ type, pattern }) => {
        sanitizedText = sanitizedText.replace(pattern, (match) => getReplacement(match, type));
    });
    return sanitizedText;
}

function escapeRegExp(string) {
    return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// 3. The API Endpoint
app.post('/api/redact', upload.single('document'), async (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ error: "No document uploaded. Please send a .docx file." });
        }
        if (!nerPipeline) {
            return res.status(503).json({ error: "Machine Learning model is still initializing. Try again in a few seconds." });
        }

        console.log("Processing incoming document...");

        // Extract text using the file buffer in memory
        const result = await mammoth.extractRawText({ buffer: req.file.buffer });
        let text = result.value;

        if (!text) return res.status(400).json({ error: "No text found in the document." });

        // Regex Layer
        text = redactRegexPatterns(text);

        // NLP Layer
        const nlpResults = await nerPipeline(text);
        const entitiesToRedact = nlpResults
            .map(entity => ({ word: entity.word.trim(), type: entity.entity_group }))
            .filter(entity => entity.word.length > 2) 
            .sort((a, b) => b.word.length - a.word.length);

        const processedWords = new Set();
        entitiesToRedact.forEach(({ word, type }) => {
            if (!processedWords.has(word)) {
                processedWords.add(word);
                const fakeVal = getReplacement(word, type);
                const regex = new RegExp('\\b' + escapeRegExp(word) + '\\b', 'g');
                text = text.replace(regex, fakeVal);
            }
        });

        // Rebuild Document
        const paragraphs = text.split('\n').map(line => new Paragraph({ text: line }));
        const doc = new Document({ sections: [{ properties: {}, children: paragraphs }] });
        const buffer = await Packer.toBuffer(doc);

        console.log("Document successfully redacted and sent back to client.");

        // Set headers so the client's browser downloads it as a .docx file
        res.setHeader('Content-Disposition', 'attachment; filename=Redacted_Output.docx');
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
        res.send(buffer);

    } catch (error) {
        console.error("Error during processing:", error);
        res.status(500).json({ error: "An internal server error occurred." });
    }
});

// A simple GET route for the home page
app.get('/', (req, res) => {
    res.send("Welcome to the PII Redaction API! Send a POST request with a .docx file to /api/redact to use the engine.");
});
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
    console.log(`Server is running on http://localhost:${PORT}`);
});