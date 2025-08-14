import { generatePPTX } from './htmlToPPTX.js';
import html from './slidegen.js';

// DOM Elements
const contentDescription = document.getElementById('contentDescription');
const generateFromDescriptionBtn = document.getElementById('generateFromDescriptionBtn');
const jsonInput = document.getElementById('jsonInput');
const generateBtn = document.getElementById('generateBtn');
const loadSampleBtn = document.getElementById('loadSampleBtn');
const downloadBtn = document.getElementById('downloadBtn');
const slidePreview = document.getElementById('slidePreview');
const errorContainer = document.getElementById('errorContainer');

// Global variables
let token = "";

// Initialize token
async function init() {
    try {
        // Load authentication token
        const tokenResponse = await fetch("https://llmfoundry.straive.com/token", { credentials: "include" });
        const tokenData = await tokenResponse.json();
        token = tokenData.token;
    } catch (error) {
        console.error('Error during initialization:', error);
    }
}

// Call initialization function
init();

// Basic template for slide deck
const defaultDeckTemplate = {
    "version": "1.0.0",
    "id": "deck-id",
    "name": "Example Deck",
    "slide_size": { "w": 1280, "h": 720, "unit": "px" },
    "colors": {
        "accent1": "#2563eb", 
        "accent2": "#16a34a",
        "text": "#0f172a", 
        "muted": "#475569",
        "bg": "#ffffff", 
        "surface": "#f8fafc"
    },
    "fonts": { "heading": "Inter", "body": "Inter" },
    "layouts": {
        "lyt-title": {
            "name": "Title Only",
            "bg": { "fill": "#ffffff" },
            "shapes": {
                "title": {
                    "id": "title",
                    "type": "text",
                    "role": "title",
                    "x": 8, "y": 28, "w": 84, "h": 20, "unit": "%",
                    "z": 10,
                    "text": "Slide Title",
                    "font_family": "Inter", "font_size": 48, "font_weight": 700,
                    "line_height": 1.1, "color": "#0f172a",
                    "text_align": "left"
                }
            }
        }
    },
    "slides": []
};

// Event Listeners
loadSampleBtn.addEventListener('click', () => {
    const sampleData = {
        ...defaultDeckTemplate,
        "slides": [
            {
                "id": "s1",
                "layout": "lyt-title",
                "shapes": {
                    "title": { "text": "LLM Strategy 2025" }
                },
                "notes": "Open with impact metrics.",
                "meta": { "org_name": "Straive", "date": "2025-08-12", "status": "draft" }
            }
        ]
    };
    jsonInput.value = JSON.stringify(sampleData, null, 2);
});

generateFromDescriptionBtn.addEventListener('click', async () => {
    const description = contentDescription.value.trim();
    if (!description) {
        showError('Please enter a content description');
        return;
    }

    try {
        // Show loading state
        generateFromDescriptionBtn.disabled = true;
        generateFromDescriptionBtn.innerHTML = '<span class="spinner-border spinner-border-sm" role="status" aria-hidden="true"></span> Generating...';
        errorContainer.style.display = 'none';
        slidePreview.innerHTML = '<div class="alert alert-info">Generating slides from your description...</div>';

        // Pass masters to LLM and get slides in return
        console.log('Calling LLM with description:', description);
        const slides = await callLLM(description);
        console.log('LLM returned slides:', slides);

        // Create a complete deck with the generated slides
        const generatedDeck = createDeckWithSlides(slides);
        console.log('Created deck with slides:', generatedDeck);

        // Display the generated JSON
        jsonInput.value = JSON.stringify(generatedDeck, null, 2);

        // Generate preview
        // Generate HTML using the html function from slidegen.js
        const slideHtml = html(generatedDeck);
        slidePreview.innerHTML = slideHtml;
        downloadBtn.disabled = false;

        // Reset button state
        generateFromDescriptionBtn.disabled = false;
        generateFromDescriptionBtn.textContent = 'Generate Slides from Description';
    } catch (error) {
        console.error('Error in slide generation:', error);
        showError('Error generating slides: ' + error.message);
        slidePreview.innerHTML = '<div class="alert alert-danger">Failed to generate slides. Please try again or check the console for details.</div>';
        generateFromDescriptionBtn.disabled = false;
        generateFromDescriptionBtn.textContent = 'Generate Slides from Description';
    }
});

generateBtn.addEventListener('click', () => {
    try {
        const jsonData = JSON.parse(jsonInput.value);
        // Generate HTML using the html function from slidegen.js
        const slideHtml = html(jsonData);
        slidePreview.innerHTML = slideHtml;
        downloadBtn.disabled = false;
        errorContainer.style.display = 'none';
    } catch (error) {
        showError('Invalid JSON: ' + error.message);
        downloadBtn.disabled = true;
    }
});

downloadBtn.addEventListener('click', () => {
    try {
        const jsonData = JSON.parse(jsonInput.value);
        generatePPTX(jsonData);
    } catch (error) {
        showError('Error generating PPTX: ' + error.message);
    }
});

// Function to show error messages
function showError(message) {
    errorContainer.textContent = message;
    errorContainer.style.display = 'block';
}

// Function to call LLM with description to generate slides
async function callLLM(description) {
    
    const systemPrompt = `You are a PowerPoint slide generator. Generate a complete slide deck based on the given description. Return ONLY valid JSON for the entire deck structure without any explanation or markdown formatting. The deck should include slide_size, colors, fonts, layouts, and slides arrays.`

    const userMessage = `Description: ${description}.
        
        Generate a complete slide deck in the following format (return ONLY valid JSON):

        {
          "version": "1.0.0",
          "id": "deck-id",
          "name": "Example Deck",
          "slide_size": { "w": 1280, "h": 720, "unit": "px" },
          "colors": {
            "accent1": "#2563eb",
            "accent2": "#16a34a",
            "text": "#0f172a",
            "muted": "#475569",
            "bg": "#ffffff",
            "surface": "#f8fafc"
          },
          "fonts": { "heading": "Inter", "body": "Inter" },
          "layouts": {
            "lyt-title": {
              "name": "Title Only",
              "bg": { "fill": "#ffffff" },
              "shapes": {
                "title": {
                  "id": "title",
                  "type": "text",
                  "role": "title",
                  "x": 8,
                  "y": 28,
                  "w": 84,
                  "h": 20,
                  "unit": "%",
                  "z": 10,
                  "text": "Slide Title",
                  "font_family": "Inter",
                  "font_size": 48,
                  "font_weight": 700,
                  "line_height": 1.1,
                  "color": "#0f172a",
                  "text_align": "left"
                }
              }
            }
          },
          "slides": [
            {
              "id": "s1",
              "layout": "lyt-title",
              "shapes": {
                "title": { "text": "LLM Strategy 2025" }
              },
              "notes": "Open with impact metrics.",
              "meta": { "org_name": "Straive", "date": "2025-08-12", "status": "draft" }
            }
          ]
        }
        `;

    try {

        const response = await fetch("https://llmfoundry.straive.com/openai/v1/chat/completions", {
            method: "POST",
            headers: {
                Authorization: `Bearer ${token}:slidegen`,
                "Content-Type": "application/json",
            },
            body: JSON.stringify({
                model: "gpt-5-mini",
                messages: [
                    { role: "system", content: systemPrompt },
                    { role: "user", content: userMessage },
                ],
            }),
        });

        const data = await response.json();
        if (data.error) {
            throw new Error(data.error.message || "API error occurred");
        }

        // Get the raw response content
        const rawContent = data.choices?.[0]?.message?.content;
        if (!rawContent) {
            throw new Error("No response content received from API");
        }

        // Extract JSON from the response - handle potential markdown code blocks
        let jsonContent = rawContent;
        if (rawContent.includes('```json')) {
            jsonContent = rawContent.split('```json')[1].split('```')[0].trim();
        } else if (rawContent.includes('```')) {
            jsonContent = rawContent.split('```')[1].split('```')[0].trim();
        }

        // Parse the JSON content
        try {
            const slides = JSON.parse(jsonContent);
            return slides;
        } catch (parseError) {
            console.error("Failed to parse JSON from LLM response:", jsonContent);
            throw new Error(`Failed to parse slides JSON: ${parseError.message}`);
        }

    } catch (error) {
        console.error("LLM API error:", error);
        throw new Error(`API call failed: ${error.message}`);
    }
}

// Function to create a complete deck with the generated slides
function createDeckWithSlides(llmResponse) {
    // Check if the LLM response is already a complete deck structure
    if (llmResponse && typeof llmResponse === 'object' && llmResponse.slides) {
        // It's already a complete deck structure
        const deck = llmResponse;
        
        // Add timestamp to ID to ensure uniqueness
        deck.id = deck.id || "generated-" + Date.now();
        deck.name = deck.name || "Generated Presentation";
        
        // Ensure slide_size is properly set
        deck.slide_size = deck.slide_size || { w: 1280, h: 720, unit: "px" };
        
        // Ensure slides array exists
        if (!Array.isArray(deck.slides)) {
            deck.slides = [];
            console.warn('Deck has no slides array, creating empty one');
        }
        
        return deck;
    } else {
        // Fall back to the old behavior if we just got slides
        const deck = JSON.parse(JSON.stringify(defaultDeckTemplate));
        deck.name = "Generated Presentation";
        deck.id = "generated-" + Date.now();

        // Ensure slides is an array
        let slides = llmResponse;
        if (!Array.isArray(slides)) {
            console.warn('Slides is not an array, attempting to extract slides array');
            // Try to extract slides if it's wrapped in an object with a slides property
            if (slides && slides.slides && Array.isArray(slides.slides)) {
                slides = slides.slides;
            } else {
                console.error('Invalid slides format:', slides);
                throw new Error('Invalid slides format received from LLM');
            }
        }

        // Validate each slide has required properties
        // Find available layouts in the deck
        const availableLayouts = Object.keys(deck.layouts || {});
        const titleLayout = availableLayouts.find(l => l.includes('title')) || availableLayouts[0];
        
        slides.forEach((slide, index) => {
            // Ensure each slide has required properties with sensible defaults
            if (!slide.id) slide.id = `s${index + 1}`;
            if (!slide.layout || !availableLayouts.includes(slide.layout)) {
                // Use title layout for first slide
                slide.layout = titleLayout;
            }
            if (!slide.meta) {
                slide.meta = {
                    "date": new Date().toISOString().split('T')[0]
                };
            }
        });

        deck.slides = slides;
        return deck;
    }
}
