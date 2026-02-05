// PDF Designer - Visual layout editor using Fabric.js
(function () {
    'use strict';

    // Page dimensions in pixels (Letter size at 72 DPI)
    const PAGE_WIDTH = 612;
    const PAGE_HEIGHT = 792;
    const MARGIN = 36; // 0.5 inch

    let canvas = null;
    let dotNetHelper = null;
    let selectedObject = null;

    // Initialize the canvas
    window.PdfDesigner = {
        init: function (canvasId, dotNetRef) {
            dotNetHelper = dotNetRef;

            canvas = new fabric.Canvas(canvasId, {
                width: PAGE_WIDTH,
                height: PAGE_HEIGHT,
                backgroundColor: '#ffffff',
                selection: true,
                preserveObjectStacking: true
            });

            // Draw page margins as guides
            drawMarginGuides();

            // Set up event handlers
            canvas.on('selection:created', onSelectionChanged);
            canvas.on('selection:updated', onSelectionChanged);
            canvas.on('selection:cleared', onSelectionCleared);
            canvas.on('object:modified', onObjectModified);
            canvas.on('object:moving', onObjectMoving);
            canvas.on('text:changed', onTextChanged);

            return true;
        },

        // Load layout from JSON
        loadLayout: function (layoutJson) {
            if (!canvas) return false;

            canvas.clear();
            drawMarginGuides();

            if (!layoutJson) return true;

            try {
                const layout = JSON.parse(layoutJson);
                if (layout.elements) {
                    layout.elements.forEach(el => addElementFromData(el));
                }
                canvas.renderAll();
                return true;
            } catch (e) {
                console.error('Error loading layout:', e);
                return false;
            }
        },

        // Get layout as JSON
        getLayout: function () {
            if (!canvas) return null;

            const elements = [];
            canvas.getObjects().forEach(obj => {
                if (obj.elementType) { // Skip non-element objects like guides
                    elements.push(serializeElement(obj));
                }
            });

            return JSON.stringify({ elements: elements });
        },

        // Add a text element
        addText: function (text, options) {
            if (!canvas) return null;

            const textObj = new fabric.IText(text || 'New Text', {
                left: options?.left || MARGIN,
                top: options?.top || MARGIN,
                fontSize: options?.fontSize || 12,
                fontFamily: options?.fontFamily || 'Arial',
                fill: options?.fill || '#000000',
                fontWeight: options?.fontWeight || 'normal',
                fontStyle: options?.fontStyle || 'normal',
                textAlign: options?.textAlign || 'left',
                elementType: 'text',
                elementId: generateId()
            });

            canvas.add(textObj);
            canvas.setActiveObject(textObj);
            canvas.renderAll();

            return textObj.elementId;
        },

        // Add an image
        addImage: function (url, options) {
            if (!canvas) return null;

            const id = generateId();
            fabric.Image.fromURL(url, function (img) {
                img.set({
                    left: options?.left || MARGIN,
                    top: options?.top || MARGIN,
                    scaleX: options?.scaleX || 0.5,
                    scaleY: options?.scaleY || 0.5,
                    elementType: 'image',
                    elementId: id
                });
                canvas.add(img);
                canvas.setActiveObject(img);
                canvas.renderAll();
            });

            return id;
        },

        // Add a horizontal line
        addLine: function (options) {
            if (!canvas) return null;

            const line = new fabric.Line([
                options?.x1 || MARGIN,
                options?.y1 || 100,
                options?.x2 || (PAGE_WIDTH - MARGIN),
                options?.y2 || 100
            ], {
                stroke: options?.stroke || '#000000',
                strokeWidth: options?.strokeWidth || 2,
                elementType: 'line',
                elementId: generateId()
            });

            canvas.add(line);
            canvas.setActiveObject(line);
            canvas.renderAll();

            return line.elementId;
        },

        // Add a rectangle (for borders, boxes)
        addRectangle: function (options) {
            if (!canvas) return null;

            const rect = new fabric.Rect({
                left: options?.left || MARGIN,
                top: options?.top || 100,
                width: options?.width || 200,
                height: options?.height || 100,
                fill: options?.fill || 'transparent',
                stroke: options?.stroke || '#000000',
                strokeWidth: options?.strokeWidth || 1,
                elementType: 'rectangle',
                elementId: generateId()
            });

            canvas.add(rect);
            canvas.setActiveObject(rect);
            canvas.renderAll();

            return rect.elementId;
        },

        // Delete selected element
        deleteSelected: function () {
            if (!canvas) return false;

            const activeObj = canvas.getActiveObject();
            if (activeObj && activeObj.elementType) {
                canvas.remove(activeObj);
                canvas.renderAll();
                return true;
            }
            return false;
        },

        // Update selected element properties
        updateSelected: function (properties) {
            if (!canvas) return false;

            const activeObj = canvas.getActiveObject();
            if (!activeObj) return false;

            activeObj.set(properties);
            canvas.renderAll();
            notifyLayoutChanged();
            return true;
        },

        // Get selected element properties
        getSelectedProperties: function () {
            if (!canvas) return null;

            const activeObj = canvas.getActiveObject();
            if (!activeObj) return null;

            return JSON.stringify(serializeElement(activeObj));
        },

        // Bring selected to front
        bringToFront: function () {
            if (!canvas) return;
            const activeObj = canvas.getActiveObject();
            if (activeObj) {
                canvas.bringToFront(activeObj);
                canvas.renderAll();
            }
        },

        // Send selected to back
        sendToBack: function () {
            if (!canvas) return;
            const activeObj = canvas.getActiveObject();
            if (activeObj) {
                canvas.sendToBack(activeObj);
                // Keep margin guides at bottom
                drawMarginGuides();
                canvas.renderAll();
            }
        },

        // Export canvas as image for preview
        toDataURL: function () {
            if (!canvas) return null;
            return canvas.toDataURL({ format: 'png', quality: 1 });
        },

        // Dispose
        dispose: function () {
            if (canvas) {
                canvas.dispose();
                canvas = null;
            }
        }
    };

    // Helper functions
    function generateId() {
        return 'el_' + Date.now() + '_' + Math.random().toString(36).substr(2, 9);
    }

    function drawMarginGuides() {
        // Remove existing guides
        canvas.getObjects().forEach(obj => {
            if (obj.isGuide) canvas.remove(obj);
        });

        // Draw margin rectangle as a guide
        const marginRect = new fabric.Rect({
            left: MARGIN,
            top: MARGIN,
            width: PAGE_WIDTH - (MARGIN * 2),
            height: PAGE_HEIGHT - (MARGIN * 2),
            fill: 'transparent',
            stroke: '#e0e0e0',
            strokeWidth: 1,
            strokeDashArray: [5, 5],
            selectable: false,
            evented: false,
            isGuide: true
        });

        canvas.add(marginRect);
        canvas.sendToBack(marginRect);
    }

    function serializeElement(obj) {
        const base = {
            id: obj.elementId,
            type: obj.elementType,
            left: Math.round(obj.left),
            top: Math.round(obj.top),
            angle: obj.angle || 0
        };

        switch (obj.elementType) {
            case 'text':
                return {
                    ...base,
                    text: obj.text,
                    fontSize: obj.fontSize,
                    fontFamily: obj.fontFamily,
                    fill: obj.fill,
                    fontWeight: obj.fontWeight,
                    fontStyle: obj.fontStyle,
                    textAlign: obj.textAlign,
                    width: obj.width,
                    scaleX: obj.scaleX,
                    scaleY: obj.scaleY
                };
            case 'image':
                return {
                    ...base,
                    src: obj.getSrc ? obj.getSrc() : obj._element?.src,
                    scaleX: obj.scaleX,
                    scaleY: obj.scaleY,
                    width: obj.width,
                    height: obj.height
                };
            case 'line':
                return {
                    ...base,
                    x1: obj.x1,
                    y1: obj.y1,
                    x2: obj.x2,
                    y2: obj.y2,
                    stroke: obj.stroke,
                    strokeWidth: obj.strokeWidth
                };
            case 'rectangle':
                return {
                    ...base,
                    width: obj.width * (obj.scaleX || 1),
                    height: obj.height * (obj.scaleY || 1),
                    fill: obj.fill,
                    stroke: obj.stroke,
                    strokeWidth: obj.strokeWidth
                };
            default:
                return base;
        }
    }

    function addElementFromData(data) {
        switch (data.type) {
            case 'text':
                const textObj = new fabric.IText(data.text || '', {
                    left: data.left,
                    top: data.top,
                    fontSize: data.fontSize || 12,
                    fontFamily: data.fontFamily || 'Arial',
                    fill: data.fill || '#000000',
                    fontWeight: data.fontWeight || 'normal',
                    fontStyle: data.fontStyle || 'normal',
                    textAlign: data.textAlign || 'left',
                    angle: data.angle || 0,
                    scaleX: data.scaleX || 1,
                    scaleY: data.scaleY || 1,
                    elementType: 'text',
                    elementId: data.id || generateId()
                });
                canvas.add(textObj);
                break;

            case 'image':
                if (data.src) {
                    fabric.Image.fromURL(data.src, function (img) {
                        img.set({
                            left: data.left,
                            top: data.top,
                            scaleX: data.scaleX || 1,
                            scaleY: data.scaleY || 1,
                            angle: data.angle || 0,
                            elementType: 'image',
                            elementId: data.id || generateId()
                        });
                        canvas.add(img);
                        canvas.renderAll();
                    });
                }
                break;

            case 'line':
                const line = new fabric.Line([
                    data.x1 || data.left,
                    data.y1 || data.top,
                    data.x2 || (data.left + 100),
                    data.y2 || data.top
                ], {
                    stroke: data.stroke || '#000000',
                    strokeWidth: data.strokeWidth || 2,
                    angle: data.angle || 0,
                    elementType: 'line',
                    elementId: data.id || generateId()
                });
                canvas.add(line);
                break;

            case 'rectangle':
                const rect = new fabric.Rect({
                    left: data.left,
                    top: data.top,
                    width: data.width || 100,
                    height: data.height || 50,
                    fill: data.fill || 'transparent',
                    stroke: data.stroke || '#000000',
                    strokeWidth: data.strokeWidth || 1,
                    angle: data.angle || 0,
                    elementType: 'rectangle',
                    elementId: data.id || generateId()
                });
                canvas.add(rect);
                break;
        }
    }

    function onSelectionChanged(e) {
        selectedObject = e.selected ? e.selected[0] : null;
        if (dotNetHelper && selectedObject && selectedObject.elementType) {
            try {
                dotNetHelper.invokeMethodAsync('OnElementSelected', JSON.stringify(serializeElement(selectedObject)));
            } catch (err) {
                console.error('Error invoking OnElementSelected:', err);
            }
        }
    }

    function onSelectionCleared() {
        selectedObject = null;
        if (dotNetHelper) {
            try {
                dotNetHelper.invokeMethodAsync('OnElementDeselected');
            } catch (err) {
                console.error('Error invoking OnElementDeselected:', err);
            }
        }
    }

    function onObjectModified(e) {
        notifyLayoutChanged();
        if (dotNetHelper && e.target && e.target.elementType) {
            try {
                dotNetHelper.invokeMethodAsync('OnElementSelected', JSON.stringify(serializeElement(e.target)));
            } catch (err) {
                console.error('Error invoking OnElementSelected:', err);
            }
        }
    }

    function onObjectMoving(e) {
        // Optional: snap to grid or guides
    }

    function onTextChanged(e) {
        notifyLayoutChanged();
    }

    function notifyLayoutChanged() {
        if (dotNetHelper) {
            try {
                dotNetHelper.invokeMethodAsync('OnLayoutChanged');
            } catch (err) {
                console.error('Error invoking OnLayoutChanged:', err);
            }
        }
    }
})();
