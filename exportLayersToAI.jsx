/*
  exportLayersToAI.jsx
  Saves every top-level layer as a separate .ai file
  Illustrator 2025-compatible (ExtendScript)

  Default behavior:
  - Skips hidden and empty layers
  - Temporarily unlocks locked layers to copy their contents
  - New docs keep the active artboard size and original color space
  - Files named: <DocName>_<Index>_<LayerName>.ai (sanitized)
*/

#target illustrator
#targetengine "session"

(function () {
    if (!app.documents.length) {
        alert("Open a document before running this script.");
        return;
    }

    var CONFIG = {
        includeHiddenLayers: false,  // export hidden layers too
        includeLockedLayers: true,   // temporarily unlock locked layers to export
        skipEmptyLayers: true,       // ignore layers with no artwork
        prefixWithDocName: true,     // prefix file names with the document name
        prefixWithIndex: true,       // prefix with zero-padded index
        pdfCompatible: true,         // Illustrator Save Options
        embedICCProfile: true,
        compressed: true
    };

    var doc = app.activeDocument;

    // Choose destination folder
    var dest = Folder.selectDialog("Choose a folder to save each layer as a separate .ai file");
    if (!dest) return;

    // Basic document info
    var colorSpace = doc.documentColorSpace;
    var abIndex = doc.artboards.getActiveArtboardIndex();
    var ab = doc.artboards[abIndex];
    var abRect = ab.artboardRect; // [left, top, right, bottom]
    var abWidth = abRect[2] - abRect[0];
    var abHeight = abRect[1] - abRect[3];

    var docBaseName = stripExt(doc.name);
    var totalLayers = doc.layers.length;
    var indexDigits = String(totalLayers).length;

    var exportedCount = 0;
    var skipped = [];

    app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

    for (var i = 0; i < doc.layers.length; i++) {
        var lyr = doc.layers[i];

        // Skip template layers
        if (lyr.isTemplate) {
            skipped.push(reason("Template layer", lyr.name));
            continue;
        }

        // Visibility
        if (!CONFIG.includeHiddenLayers && !isVisible(lyr)) {
            skipped.push(reason("Hidden", lyr.name));
            continue;
        }

        // Emptiness
        if (CONFIG.skipEmptyLayers && !hasArtwork(lyr)) {
            skipped.push(reason("Empty", lyr.name));
            continue;
        }

        // Temporarily unlock if needed
        var prevLocked = lyr.locked;
        if (lyr.locked && CONFIG.includeLockedLayers) {
            try { lyr.locked = false; } catch (e) {}
        }
        if (lyr.locked) {
            skipped.push(reason("Locked", lyr.name));
            continue;
        }

        // Create a new doc (match active artboard size and color space)
        var newDoc = app.documents.add(colorSpace, abWidth, abHeight);
        var destLayer = newDoc.layers[0];
        destLayer.name = lyr.name;

        // Duplicate contents (recursively) into the new document's layer
        duplicateContents(lyr, destLayer);

        // If somehow nothing was copied, skip saving
        if (!hasArtwork(destLayer)) {
            newDoc.close(SaveOptions.DONOTSAVECHANGES);
            if (CONFIG.includeLockedLayers) try { lyr.locked = prevLocked; } catch (e) {}
            skipped.push(reason("Empty after copy", lyr.name));
            continue;
        }

        // Build file name
        var nameParts = [];
        if (CONFIG.prefixWithDocName) nameParts.push(sanitize(docBaseName));
        if (CONFIG.prefixWithIndex) nameParts.push(pad(i + 1, indexDigits));
        nameParts.push(sanitize(lyr.name));

        var outName = nameParts.join("_") + ".ai";
        var outFile = uniqueFile(File(dest.fsName + "/" + outName));

        // Save options
        var aiOpts = new IllustratorSaveOptions();
        try { aiOpts.pdfCompatible = CONFIG.pdfCompatible; } catch (e) {}
        try { aiOpts.embedICCProfile = CONFIG.embedICCProfile; } catch (e) {}
        try { aiOpts.compressed = CONFIG.compressed; } catch (e) {}

        try {
            newDoc.saveAs(outFile, aiOpts);
            exportedCount++;
        } catch (saveErr) {
            // If save fails, close without saving and record skip
            skipped.push(reason("Save failed", lyr.name, saveErr.message));
        } finally {
            newDoc.close(SaveOptions.DONOTSAVECHANGES);
        }

        // Restore lock state
        if (CONFIG.includeLockedLayers) {
            try { lyr.locked = prevLocked; } catch (e) {}
        }
    }

    app.userInteractionLevel = UserInteractionLevel.DISPLAYALERTS;

    // Summary
    alert("Export complete.\n\nExported: " + exportedCount + "\nSkipped: " + skipped.length + (skipped.length ? "\n\n" + skipped.join("\n") : ""));

    // ------------- helpers -------------

    function hasArtwork(layer) {
        // Checks recursively for any pageItems
        if (layer.pageItems && layer.pageItems.length > 0) return true;
        if (layer.layers && layer.layers.length > 0) {
            for (var s = 0; s < layer.layers.length; s++) {
                if (hasArtwork(layer.layers[s])) return true;
            }
        }
        return false;
    }

    function isVisible(layer) {
        // Only top-level visibility considered (parents don't exist here for top-level)
        return layer.visible;
    }

    function duplicateContents(srcLayer, dstLayer) {
        // Duplicate direct pageItems
        try {
            for (var p = srcLayer.pageItems.length - 1; p >= 0; p--) {
                srcLayer.pageItems[p].duplicate(dstLayer, ElementPlacement.PLACEATBEGINNING);
            }
        } catch (e) {}

        // Recursively duplicate sublayers' contents (flatten into the destination layer)
        if (srcLayer.layers && srcLayer.layers.length > 0) {
            for (var s = 0; s < srcLayer.layers.length; s++) {
                duplicateContents(srcLayer.layers[s], dstLayer);
            }
        }
    }

    function sanitize(name) {
        var s = String(name || "").replace(/[\/\\\:\*\?\"\<\>\|\x00-\x1F]/g, "_");
        s = s.replace(/\s+/g, " ").replace(/^\s+|\s+$/g, "");
        if (!s) s = "Layer";
        return s;
    }

    function stripExt(filename) {
        return filename.replace(/\.[^\.]+$/, "");
    }

    function pad(n, width) {
        var s = String(n);
        while (s.length < width) s = "0" + s;
        return s;
        }

    function uniqueFile(f) {
        var base = f.fsName.replace(/\.ai$/i, "");
        var ext = ".ai";
        var idx = 1;
        var candidate = File(base + ext);
        while (candidate.exists) {
            candidate = File(base + "_" + idx + ext);
            idx++;
        }
        return candidate;
    }

    function reason(why, layerName, extra) {
        var msg = "- " + why + ": " + layerName;
        if (extra) msg += " (" + extra + ")";
        return msg;
    }
})();