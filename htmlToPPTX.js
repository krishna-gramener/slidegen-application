export function generatePPTX(data) {
    console.log('Generating PPTX with data:', data);
    const pptx = new PptxGenJS();
    
    // Set slide size
    if (data.slide_size) {
        // Convert pixels to inches (assuming 96 dpi)
        const width = data.slide_size.w / 96;
        const height = data.slide_size.h / 96;
        pptx.defineLayout({ name: 'CUSTOM', width, height });
        pptx.layout = 'CUSTOM';
    } else {
        // Default to 16:9 widescreen format (10 x 5.625 inches)
        pptx.defineLayout({ name: 'WIDESCREEN', width: 10, height: 5.625 });
        pptx.layout = 'WIDESCREEN';
    }
    
    // Set theme colors if available
    if (data.colors) {
        pptx.theme = {
            headFontFace: data.fonts?.heading || 'Arial',
            bodyFontFace: data.fonts?.body || 'Arial',
            colors: {
                accent1: data.colors.accent1?.replace('#', '') || '4472C4',
                accent2: data.colors.accent2?.replace('#', '') || 'ED7D31',
                text: data.colors.text?.replace('#', '') || '000000',
                background: data.colors.bg?.replace('#', '') || 'FFFFFF'
            }
        };
    }
    
    // Process each slide
    data.slides.forEach((slideData, index) => {
        const slide = pptx.addSlide();
        
        // Get layout for this slide
        const layoutId = slideData.layout;
        const layout = data.layouts?.[layoutId];
        
        if (!layout) {
            console.error(`Layout not found for slide ${index}: ${layoutId}`);
            return;
        }
        
        // Set background if specified in layout
        if (layout.bg?.fill) {
            slide.background = { color: layout.bg.fill };
        }
        if (layout.bg?.image) {
            slide.background = { path: layout.bg.image };
        }
        
        // Add layout shapes
        if (layout.shapes) {
            Object.entries(layout.shapes).forEach(([shapeId, baseShape]) => {
                // Check if the slide has an override for this shape
                const slideShape = slideData.shapes?.[shapeId];
                const finalShape = slideShape ? { ...baseShape, ...slideShape } : baseShape;
                
                // Add the shape to the slide
                addShapeToPPTX(slide, finalShape, slideData.meta);
            });
        }
        
        // Add any additional shapes defined directly in the slide
        if (slideData.shapes) {
            Object.entries(slideData.shapes).forEach(([shapeId, shape]) => {
                // Only add shapes that aren't overrides of layout shapes
                if (!layout.shapes?.[shapeId]) {
                    addShapeToPPTX(slide, shape, slideData.meta);
                }
            });
        }
        
        // Add notes if present
        if (slideData.notes) {
            slide.addNotes(slideData.notes);
        }
    });
    
    // Generate and download the file
    pptx.writeFile({ fileName: `${data.name || 'Presentation'}.pptx` });
}

export function addShapeToPPTX(slide, shape, meta = {}) {
    // Skip shapes without necessary properties
    if (!shape || !shape.type) {
        console.log('Skipping invalid shape:', shape);
        return;
    }
    
    // Skip image shapes as requested
    if (shape.type === 'image') {
        console.log('Skipping image shape:', shape.id);
        return;
    }

    // Get position and size based on unit
    const unit = shape.unit || '%';
    let x, y, w, h;

    if (unit === '%') {
        // Convert percentage to inches based on slide dimensions
        // PowerPoint slide default size is 10 x 5.625 inches (16:9)
        x = (shape.x / 100) * 10; // Convert percentage to inches (width)
        y = (shape.y / 100) * 5.625; // Convert percentage to inches (height)
        w = (shape.w / 100) * 10; // Convert percentage to inches (width)
        h = (shape.h / 100) * 5.625; // Convert percentage to inches (height)
    } else if (unit === 'in') {
        // Already in inches, use directly
        x = shape.x;
        y = shape.y;
        w = shape.w;
        h = shape.h;
    } else {
        // Convert pixels to inches (assuming 96 dpi)
        x = shape.x / 96;
        y = shape.y / 96;
        w = shape.w / 96;
        h = shape.h / 96;
    }

    // Process text with metadata replacements
    let text = shape.text || '';
    if (meta) {
        Object.keys(meta).forEach(key => {
            text = text.replace(new RegExp(`\{${key}\}`, 'g'), meta[key]);
        });
    }

    console.log(`Adding shape: ${shape.type} at (${x},${y}) with size (${w},${h})`);
    
    switch (shape.type) {
        case 'text':
            slide.addText(text, {
                x: x,
                y: y,
                w: w,
                h: h,
                fontFace: shape.font_family || 'Arial',
                fontSize: shape.font_size || 16,
                bold: shape.font_weight === 'bold' || shape.font_weight >= 700,
                color: shape.color?.replace('#', '') || '000000',
                align: shape.text_align || 'left',
                valign: shape.valign || 'top',
                margin: 5,  // Add margin for better text positioning
                fit: 'shrink', // Ensure text fits within the shape
                wrap: true,   // Enable text wrapping
                lineSpacing: shape.line_height ? parseFloat(shape.line_height) * 100 : 100 // Convert line height to percentage
            });
            break;

        case 'list':
            if (shape.items && Array.isArray(shape.items)) {
                // Create proper PowerPoint bullet list
                // PptxGenJS expects a string with line breaks for bullet lists
                const listText = shape.items.join('\n');
                slide.addText(listText, {
                    x: x,
                    y: y,
                    w: w,
                    h: h,
                    fontFace: shape.font_family || 'Arial',
                    fontSize: shape.font_size || 16,
                    color: shape.color?.replace('#', '') || '000000',
                    bullet: { 
                        type: shape.bullet === '1.' ? 'number' : 'bullet',
                        style: shape.bullet === '•' ? 'disc' : undefined
                    },
                    align: shape.text_align || 'left',
                    valign: shape.valign || 'top',
                    margin: 5,  // Add margin for better text positioning
                    fit: 'shrink', // Ensure text fits within the shape
                    wrap: true,   // Enable text wrapping
                    lineSpacing: shape.line_height ? parseFloat(shape.line_height) * 100 : 120 // Convert line height to percentage
                });
            }
            break;
            
        case 'rect':
            slide.addShape(pptx.ShapeType.rect, {
                x: x,
                y: y,
                w: w,
                h: h,
                fill: { color: shape.fill?.replace('#', '') || 'FFFFFF' },
                line: shape.stroke ? { color: shape.stroke.replace('#', ''), width: shape.stroke_width || 1 } : undefined
            });
            break;
            
        default:
            console.log(`Shape type not supported: ${shape.type}`);
    }
}
