/*
 * Commands for PowerPoint Chart Resizer Add-in
 * Handles ribbon button clicks for direct chart resizing
 */

Office.onReady(() => {
    // Add-in is ready
});

/**
 * Resize charts to Style 1 (5" × 3.5")
 */
function resizeChartsStyle1(event) {
    resizeChartsFunction(1, event);
}

/**
 * Resize charts to Style 2 (6.5" × 4")  
 */
function resizeChartsStyle2(event) {
    resizeChartsFunction(2, event);
}

/**
 * Main function to resize charts on selected slides
 */
async function resizeChartsFunction(styleNumber, event) {
    try {
        await PowerPoint.run(async (context) => {
            // Get selected slides
            const selectedSlides = context.presentation.getSelectedSlides();
            selectedSlides.load("items");
            
            await context.sync();
            
            if (selectedSlides.items.length === 0) {
                // Show notification if no slides selected
                Office.ribbon.requestUpdate({
                    tabs: [{
                        id: "TabHome",
                        groups: [{
                            id: "ChartResizerGroup",
                            controls: [{
                                id: styleNumber === 1 ? "Style1Button" : "Style2Button",
                                enabled: true
                            }]
                        }]
                    }]
                });
                
                showNotification('Please select one or more slides first', 'Error');
                event.completed();
                return;
            }
            
            let totalChartsProcessed = 0;
            const styles = getChartStyles();
            const currentStyle = styles[styleNumber];
            
            // Process each selected slide
            for (const slide of selectedSlides.items) {
                const shapes = slide.shapes;
                shapes.load("items,type");
                
                await context.sync();
                
                // Find and resize charts
                for (const shape of shapes.items) {
                    if (shape.type === "Chart") {
                        applyChartStyleToShape(shape, currentStyle);
                        totalChartsProcessed++;
                    }
                }
            }
            
            await context.sync();
            
            // Show success message
            const message = totalChartsProcessed === 0 
                ? 'No charts found on selected slides'
                : `Resized ${totalChartsProcessed} chart(s) to ${currentStyle.name} style`;
                
            showNotification(message, totalChartsProcessed > 0 ? 'Success' : 'Info');
        });
        
    } catch (error) {
        console.error('Error resizing charts:', error);
        showNotification(`Error: ${error.message}`, 'Error');
    }
    
    event.completed();
}

/**
 * Get chart style definitions
 */
function getChartStyles() {
    return {
        1: {
            width: 360,   // 5 inches (72 points per inch)
            height: 252,  // 3.5 inches
            name: 'Standard'
        },
        2: {
            width: 468,   // 6.5 inches  
            height: 288,  // 4 inches
            name: 'Wide'
        }
    };
}

/**
 * Apply style to a chart shape
 */
function applyChartStyleToShape(shape, style) {
    // Set dimensions
    shape.width = style.width;
    shape.height = style.height;
    
    // Center the chart on slide
    // Standard PowerPoint slide: 10" × 7.5" = 720 × 540 points
    const slideWidth = 720;
    const slideHeight = 540;
    
    shape.left = (slideWidth - style.width) / 2;
    shape.top = (slideHeight - style.height) / 2;
}

/**
 * Show notification to user
 */
function showNotification(message, type) {
    const iconType = type === 'Error' ? Office.NotificationMessageType.ErrorMessage 
                   : type === 'Success' ? Office.NotificationMessageType.InformationalMessage
                   : Office.NotificationMessageType.InformationalMessage;
    
    Office.ribbon.requestUpdate({
        tabs: [{
            id: "TabHome", 
            groups: [{
                id: "ChartResizerGroup",
                notification: {
                    id: "ChartResizerNotification",
                    type: iconType,
                    message: message,
                    actions: [{
                        id: "dismiss",
                        actionType: "dismiss",
                        title: "OK"
                    }]
                }
            }]
        }]
    });
}

// Register functions with Office
Office.actions.associate("resizeChartsStyle1", resizeChartsStyle1);
Office.actions.associate("resizeChartsStyle2", resizeChartsStyle2);