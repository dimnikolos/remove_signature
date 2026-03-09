console.log("SHDE Signature Remover Extension Loaded");

// Helper function to extract and rebuild the docx
async function processDocx(file) {
    console.log("Processing file:", file.name);

    const zip = new JSZip();
    try {
        // Read the zipped docx file
        const loadedZip = await zip.loadAsync(file);

        // Target the main document.xml file
        const docXmlPath = "word/document.xml";
        if (!loadedZip.file(docXmlPath)) {
            console.warn("document.xml not found. This might not be a valid docx.");
            return file; // Return original if not valid
        }

        // Get the XML content as text
        let xmlContent = await loadedZip.file(docXmlPath).async("string");

        // Parse the XML string into a DOM element
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(xmlContent, "application/xml");

        // Namespace for WordprocessingML
        const wns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        // Find all w:sdt elements
        const sdts = xmlDoc.getElementsByTagNameNS(wns, "sdt");
        let removedCount = 0;

        // Traverse backwards as we are modifying the DOM we're iterating over
        for (let i = sdts.length - 1; i >= 0; i--) {
            const sdt = sdts[i];

            // Check for w:sdtPr
            const sdtPrs = sdt.getElementsByTagNameNS(wns, "sdtPr");
            if (sdtPrs.length > 0) {
                // Check for w:alias
                const aliases = sdtPrs[0].getElementsByTagNameNS(wns, "alias");
                if (aliases.length > 0) {
                    // Check its val attribute
                    const val = aliases[0].getAttributeNS(wns, "val");
                    if (val && val.toLowerCase() === "signatures") {
                        // Remove the sdt element
                        sdt.parentNode.removeChild(sdt);
                        removedCount++;
                    }
                }
            }
        }

        if (removedCount > 0) {
            console.log(`Removed ${removedCount} signature block(s).`);

            // Serialize back to string
            const serializer = new XMLSerializer();
            xmlContent = serializer.serializeToString(xmlDoc);

            // Update the zip with the modified XML
            loadedZip.file(docXmlPath, xmlContent);

            // Generate the new docx file
            const newDocxBlob = await loadedZip.generateAsync({ type: "blob" });

            // Create a new File object with the same name
            const newFile = new File([newDocxBlob], file.name, {
                type: file.type || "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                lastModified: new Date().getTime()
            });

            return newFile;
        } else {
            console.log("No signature blocks found with alias 'signatures'.");
            return file; // Return original if nothing was changed
        }

    } catch (error) {
        console.error("Error processing docx:", error);
        return file; // Return original if error occurs to avoid breaking upload entirely
    }
}

// Function to intercept AJAX/XHR requests
function interceptNetworkRequests() {
    console.log("Setting up network interception for file uploads...");

    // 1. Intercept XMLHttpRequest (XHR)
    const originalXHRSend = XMLHttpRequest.prototype.send;
    XMLHttpRequest.prototype.send = function (body) {
        if (body instanceof FormData) {
            console.log("Intercepted XHR FormData upload");

            // We need to check if this FormData contains our file
            // Unfortunately, we can't pause XHR.send easily if processDocx is async
            // So we might need to do something tricky, OR assume the site uses fetch.
            // Let's implement a wrapper for FormData itself!
        }
        return originalXHRSend.apply(this, arguments);
    };

    // 2. The most robust way: Intercept FormData.append
    const originalAppend = FormData.prototype.append;
    FormData.prototype.append = function (name, value, filename) {
        if (value instanceof File && value.name.toLowerCase().endsWith('.docx')) {
            console.log(`Intercepted FormData append for file: ${value.name}`);

            // Because FormData.append is synchronous and processDocx is asynchronous,
            // we can't easily wait for it here out-of-the-box without blocking the main thread 
            // or breaking the site's expected execution flow.

            // *Alternative Strategy for SPAs (like Vue/React/Angular/jQuery)*:
            // Intercept the file selection, PREVENT the default framework behavior,
            // process the file, and then trigger the framework's behavior with the new file.
        }
        return originalAppend.apply(this, arguments);
    };
}

// ==========================================
// Strategy 3: The "Clone and Replace" Input Method
// Many frameworks (like React/Angular) keep internal state. 
// If we just change fileInput.files, the framework doesn't know.
// ==========================================

function attachListener() {
    const fileInput = document.querySelector('input[type="file"]');

    if (fileInput && !fileInput.dataset.intercepted) {
        console.log("Found file input, attaching advanced listener.");
        fileInput.dataset.intercepted = "true"; // Prevent multiple attachments

        // We capture the event in the CAPTURE phase (very early)
        fileInput.addEventListener('change', async function (event) {

            // If we generated this event synthetically, let it pass to the site's framework
            if (event.detail && event.detail.synthetic) {
                console.log("Letting synthetic event pass to SHDE framework.");
                return;
            }

            const fileList = event.target.files;
            if (!fileList || fileList.length === 0) return;

            const originalFile = fileList[0];

            if (originalFile.name.toLowerCase().endsWith('.docx')) {
                // STOP the site from seeing this immediate change event!
                event.preventDefault();
                event.stopPropagation();
                event.stopImmediatePropagation();

                console.log("Intercepted user file selection. Processing...");
                showFeedback(fileInput, 'processing');

                try {
                    const cleanFile = await processDocx(originalFile);

                    if (cleanFile !== originalFile) {
                        // 1. Swap the file in the DOM
                        const dataTransfer = new DataTransfer();
                        dataTransfer.items.add(cleanFile);
                        fileInput.files = dataTransfer.files;
                        console.log("Successfully replaced file in DOM input.");

                        showFeedback(fileInput, 'success');

                        // 2. Dispatch a NEW synthetic event that the site's framework WILL see,
                        // but tag it so we don't process it twice.
                        const newEvent = new Event('change', { bubbles: true });
                        newEvent.detail = { synthetic: true };
                        fileInput.dispatchEvent(newEvent);
                    } else {
                        // Nothing changed, just let the framework know
                        //showFeedback(fileInput, 'clean');

                        const newEvent = new Event('change', { bubbles: true });
                        newEvent.detail = { synthetic: true };
                        fileInput.dispatchEvent(newEvent);
                    }
                } catch (err) {
                    console.error("Failed to swap file", err);
                    showFeedback(fileInput, 'error');

                    // On error, let the original file proceed
                    const newEvent = new Event('change', { bubbles: true });
                    newEvent.detail = { synthetic: true };
                    fileInput.dispatchEvent(newEvent);
                }
            }
        }, true); // TRUE = Capture phase! We get it before the site does!
    } else if (!fileInput) {
        // console.log("File input not found yet. Will retry in 1s.");
        setTimeout(attachListener, 1000);
    }
}

// Start looking for the input
attachListener();

// --- UI Helper ---
function showFeedback(inputElement, type) {
    // Look for existing feedback message
    let msgContainer = inputElement.parentElement.querySelector('.shde-helper-msg');

    // If not found, create one
    if (!msgContainer) {
        msgContainer = document.createElement('span');
        msgContainer.className = 'shde-helper-msg';
        msgContainer.style.marginLeft = '10px';
        msgContainer.style.fontSize = '12px';
        msgContainer.style.fontWeight = 'bold';
        msgContainer.style.display = 'inline-block';
        msgContainer.style.padding = '3px 8px';
        msgContainer.style.borderRadius = '4px';
        // Insert right after the input
        inputElement.parentNode.insertBefore(msgContainer, inputElement.nextSibling);
    }

    if (type === 'success') {
        msgContainer.style.backgroundColor = '#d4edda';
        msgContainer.style.color = '#155724';
        msgContainer.style.border = '1px solid #c3e6cb';
        msgContainer.textContent = '✅ Ο πίνακας υπογραφών αφαιρέθηκε αυτόματα!';
    } else if (type === 'clean') {
        msgContainer.style.backgroundColor = '#e2e3e5';
        msgContainer.style.color = '#383d41';
        msgContainer.style.border = '1px solid #d6d8db';
        msgContainer.textContent = 'ℹ️ Το έγγραφο δεν είχε πίνακα υπογραφών.';
    } else if (type === 'processing') {
        msgContainer.style.backgroundColor = '#cce5ff';
        msgContainer.style.color = '#004085';
        msgContainer.style.border = '1px solid #b8daff';
        msgContainer.textContent = '⏳ Επεξεργασία...';
    } else if (type === 'error') {
        msgContainer.style.backgroundColor = '#f8d7da';
        msgContainer.style.color = '#721c24';
        msgContainer.style.border = '1px solid #f5c6cb';
        msgContainer.textContent = '❌ Σφάλμα κατά τον έλεγχο.';
    }
}
