Warning: truncated output (original token count: 370055)
... 431641 bytes omitted ...

// ======================================
require("./orama-runtime");
const CitationWorkflow = require("./citation-workflow");

// Word AI Assistant
// Main Application Controller
// PART 1
// التخزين + المستندات + بنية المستند
// ======================================

// ======================================
// Application State
// يجب أن يكون خارج Office.onReady
// ======================================

const AppState = {

    wordConnected: false,

    currentDocument: null,

    currentChat: null,

    currentProject: null,

    aiSettings: {

        provider: "openrouter",

        key: "",

        model: ""

    },

    currentCitationSources: [],

    searchState: {

        query: "",

        results: [],

        isSearching: false

    },

    streaming: {

        active: false,

        provider: "",

        text: ""

    }

};


let currentProject = null;
let currentDocument = null;
let currentChat = null;
let referencesSourceDocument = null;

let currentCitationSources = [];

let researchScope = null;
// =====================================================
// Chats IndexedDB Storage
// التخزين الموسع للمحادثات
// =====================================================

const CHATS_DB_NAME =
    "ResearchToolsDB";

const CHATS_DB_VERSION =
    1;

const CHATS_STORE_NAME =
    "appData";

const CHATS_STORAGE_KEY =
    "WORD_AI_CHATS";


function openChatsDB() {

    return new Promise(
        function (
            resolve,
            reject
        ) {

            const request =
                indexedDB.open(
                    CHATS_DB_NAME,
                    CHATS_DB_VERSION
                );


            request.onupgradeneeded =
                function () {

                    const db =
                        request.result;


                    if (
                        !db.objectStoreNames.contains(
                            CHATS_STORE_NAME
                        )
                    ) {

                        db.createObjectStore(
                            CHATS_STORE_NAME,
                            {
                                keyPath:
                                    "key"
                            }
                        );

                    }

                };


            request.onsuccess =
                function () {

                    resolve(
                        request.result
                    );

                };


            request.onerror =
                function () {

                    reject(
                        request.error
                    );

                };

        }
    );

}


async function loadChatsFromIndexedDB() {

    const db =
        await openChatsDB();


    return new Promise(
        function (
            resolve,
            reject
        ) {

            const transaction =
                db.transaction(
                    CHATS_STORE_NAME,
                    "readonly"
                );


            const store =
                transaction.objectStore(
                    CHATS_STORE_NAME
                );


            const request =
                store.get(
                    CHATS_STORAGE_KEY
                );


            request.onsuccess =
                function () {

                    const record =
                        request.result;


                    resolve(
                        record &&
                        Array.isArray(
                            record.value
                        )
                            ? record.value
                            : null
                    );

                };


            request.onerror =
                function () {

                    reject(
                        request.error
                    );

                };


            transaction.oncomplete =
                function () {

                    db.close();

                };

        }
    );

}


async function saveChatsToIndexedDB(
    chatsData
) {

    const db =
        await openChatsDB();


    return new Promise(
        function (
            resolve,
            reject
        ) {

            const transaction =
                db.transaction(
                    CHATS_STORE_NAME,
                    "readwrite"
                );


            const store =
                transaction.objectStore(
                    CHATS_STORE_NAME
                );


            store.put({

                key:
                    CHATS_STORAGE_KEY,

                value:
                    Array.isArray(
                        chatsData
                    )
                        ? chatsData
                        : []

            });


            transaction.oncomplete =
                function () {

                    db.close();

                    resolve();

                };


            transaction.onerror =
                function () {

                    db.close();

                    reject(
                        transaction.error
                    );

                };

        }
    );

}


async function migrateChatsToIndexedDB() {

    const existingChats =
        await loadChatsFromIndexedDB();


    // ==========================================
    // إذا كانت IndexedDB تحتوي على المحادثات
    // فلا نعيد الترحيل من localStorage.
    // ==========================================

    if (
        Array.isArray(
            existingChats
        )
    ) {

        return existingChats;

    }


    let oldChats =
        [];


    try {

        const raw =
            localStorage.getItem(
                CHATS_STORAGE_KEY
            );


        if (raw) {

            const parsed =
                JSON.parse(
                    raw
                );


            if (
                Array.isArray(
                    parsed
                )
            ) {

                oldChats =
                    parsed;

            }

        }

    }
    catch (error) {

        console.warn(
            "تعذر قراءة المحادثات القديمة:",
            error
        );

    }


    // ==========================================
    // حفظ النسخة القديمة في IndexedDB
    // ==========================================

    await saveChatsToIndexedDB(
        oldChats
    );


    console.log(
        "تم ترحيل المحادثات إلى IndexedDB:",
        oldChats.length
    );


    return oldChats;

}

// ======================================
// Office Initialization
// ======================================

Office.onReady(async function () {


// ======================================
// Elements
// ======================================

const projectsBtn =
    document.getElementById("projects-btn");

const projectsPopup =
    document.getElementById("projects-popup");

const projectsList =
    document.getElementById("projects-list");

const referencesBtn =
    document.getElementById("references-btn");

const referencesWorkspace =
    document.getElementById("references-workspace");

const closeReferences =
    document.getElementById("close-references");

const backReferencesSource =
    document.getElementById("back-references-source");

const referencesHeaderTitle =
    document.getElementById("references-header-title");

const referencesHeaderSubtitle =
    document.getElementById("references-header-subtitle");

const referencesContent =
    document.getElementById("references-content");

const referencesSourcePanel =
    referencesContent
        ? referencesContent.querySelector(".references-source-panel")
        : null;

const referencesSourceWorkspace =
    document.getElementById(
        "references-source-workspace"
    );

function setReferencesHeader(title, subtitle) {
    if (referencesHeaderTitle) {
        referencesHeaderTitle.textContent = title;
    }

    if (referencesHeaderSubtitle) {
        referencesHeaderSubtitle.textContent = subtitle;
    }
}

function showReferenceSourceChooser() {
    if (referencesSourcePanel) {
        referencesSourcePanel.classList.remove("is-hidden");
    }

    if (referencesSourceWorkspace) {
        referencesSourceWorkspace.innerHTML = "";
        referencesSourceWorkspace.classList.remove("project-reference-workspace");
    }

    if (backReferencesSource) {
        backReferencesSource.hidden = true;
    }

    setReferencesHeader("المراجع", "معالجة مراجع المستندات والمشاريع");
}

function showReferenceSourceWorkspace(source) {
    if (referencesSourcePanel) {
        referencesSourcePanel.classList.add("is-hidden");
    }

    if (backReferencesSource) {
        backReferencesSource.hidden = false;
    }

    if (source === "project-documents") {
        const projectName =
            currentProject && currentProject.name
                ? " — " + currentProject.name
                : "";

        setReferencesHeader(
            "مستندات المشروع",
            "حدد المستندات المراد معالجة مراجعها" + projectName
        );
        return;
    }

    setReferencesHeader(
        "المستند المفتوح حاليًا في Word",
        "اختر المعالجة التي تريد تنفيذها"
    );
}

if (backReferencesSource) {
    backReferencesSource.onclick = function (event) {
        event.preventDefault();
        event.stopPropagation();
        showReferenceSourceChooser();
    };
}


const wordDocumentPicker =
    document.getElementById(
        "word-document-picker"
    );

const newProjectBtn =
    document.getElementById("new-project-btn");

const chatBtn =
    document.getElementById("chat-btn");

const newChatBtn =
    document.getElementById("new-chat-btn");




// =====================================================
// تثبيت موضع زر الشريط الجانبي الأصلي
// =====================================================


const input =
    document.getElementById("user-input");

const inputArea =
    document.querySelector(".input-area");

const sendBtn =
    document.getElementById("send-btn");

const chatArea =
    document.getElementById("chat-area");

const documentTitle =
    document.getElementById("document-title");


// ======================================
// AI Settings Elements
// ======================================
const DUCKAI_LOCAL_API_BASE =
    "http://127.0.0.1:18080/v1";
const DUCKAI_MODELS_URL = DUCKAI_LOCAL_API_BASE + "/models";
const DUCKAI_CHAT_COMPLETIONS_URL = DUCKAI_LOCAL_API_BASE + "/chat/completions";

const settingsBtn =
    document.getElementById("settings-btn");

const settingsWindow =
    document.getElementById("settings-window");

const closeSettings =
    document.getElementById("close-settings");

const showKey =
    document.getElementById("show-key");

const apiKey =
    document.getElementById("api-key");

const provider =
    document.getElementById("provider-select");

const modelSelect =
    document.getElementById("model-select");

const refreshModels =
    document.getElementById("refresh-models");

const saveSettings =
    document.getElementById("save-settings");

const testConnection =
    document.getElementById("test-connection");

const settingsStatus =
    document.getElementById("settings-status");

const providerInfo =
    document.getElementById("provider-info");


// ======================================
// Chat popup
// ======================================

const chatPopup =
    document.getElementById("chat-popup");

const recentChatList =
    document.getElementById("recent-chat-list");


// ======================================
// Search
// ======================================

const searchPopup =
    document.getElementById("search-popup");

const searchInput =
    document.getElementById("search-input");

const searchResults =
    document.getElementById("search-results");

const searchBtn =
    document.getElementById("search-btn");


// ======================================
// Projects System
// ======================================

let projects = [];

try {

    projects =
        JSON.parse(
            localStorage.getItem(
                "WORD_AI_PROJECTS"
            )
        ) || [];

}
catch (e) {

    projects = [];

}


projects =
    projects
        .filter(function (project) {

            return (
                project &&
                typeof project === "object"
            );

        })
        .map(function (project) {

            const now =
                new Date().toISOString();

            return {

                id:
                    project.id ||
                    Date.now(),

                name:
                    project.name ||
                    "مشروع جديد",

                createdAt:
                    project.createdAt ||
                    now,

                updatedAt:
                    project.updatedAt ||
                    now,

                documents:
                    Array.isArray(
                        project.documents
                    )
                        ? project.documents
                        : [],

                references:
                    Array.isArray(
                        project.references
                    )
                        ? project.references
                        : [],

                chatIds:
                    Array.isArray(
                        project.chatIds
                    )
                        ? project.chatIds
                        : [],

                settings:
                    project.settings &&
                    typeof project.settings === "object"
                        ? project.settings
                        : {
                            citationStyle: "",
                            notes: ""
                        }

            };

        });





// ======================================
// Orama Retrieval Cache
// ذاكرة محرك البحث الجديد
// ======================================

let oramaRetrievalDb =
    null;

let oramaRetrievalCacheKey =
    "";


// ======================================
// Orama Document Cache
// فهرس Orama للمستند الحالي
// ======================================

let oramaDocumentDb =
    null;

let oramaDocumentId =
    null;


// ======================================
// Documents System
// ======================================

let documents = [];

try {

    documents =
        JSON.parse(
            localStorage.getItem(
                "WORD_AI_DOCUMENTS"
            )
        ) || [];


    documents =
        documents
            .filter(function (documentItem) {

                return (
                    documentItem &&
                    typeof documentItem === "object"
                );

            })
            .map(function (documentItem) {

                if (
                    typeof documentItem.indexTokenCount !==
                    "number"
                ) {

                    documentItem.indexTokenCount =
                        0;

                }

                if (
                    typeof documentItem.indexUniqueTerms !==
                    "number"
                ) {

                    documentItem.indexUniqueTerms =
                        0;

                }

                if (
                    typeof documentItem.indexUniqueFamilies !==
                    "number"
                ) {

                    documentItem.indexUniqueFamilies =
                        0;

                }

                return documentItem;

            });

}
catch (e) {

    documents = [];

}


// ======================================
// Save Documents
// ======================================

function saveDocuments() {

    localStorage.setItem(
        "WORD_AI_DOCUMENTS",
        JSON.stringify(
            documents
        )
    );

}


// ======================================
// Working Documents Storage
// ======================================

const DOCUMENT_DB_NAME =
    "WORD_AI_DOCUMENT_STORAGE";

const DOCUMENT_DB_VERSION =
    4;

const DOCUMENT_STORE_NAME =
    "files";

const DOCUMENT_TEXT_STORE_NAME =
    "texts";

const DOCUMENT_INDEX_STORE_NAME =
    "indexes";

const DOCUMENT_STRUCTURE_STORE_NAME =
    "structures";


// ======================================
// Orama Schema Version
// مهم: تغييره يجبر Orama على
// إعادة بناء الفهرس عند الحاجة
// ======================================

const ORAMA_SCHEMA_VERSION =
    1;


// ======================================
// Open Documents Database
// ======================================

function openDocumentDatabase() {

    return new Promise(
        function (
            resolve,
            reject
        ) {

            const request =
                indexedDB.open(
                    DOCUMENT_DB_NAME,
                    DOCUMENT_DB_VERSION
                );


            request.onupgradeneeded =
                function () {

                    const db =
                        request.result;


                    if (
                        !db.objectStoreNames.contains(
                            DOCUMENT_STORE_NAME
                        )
                    ) {

                        db.createObjectStore(
                            DOCUMENT_STORE_NAME
                        );

                    }


                    if (
                        !db.objectStoreNames.contains(
                            DOCUMENT_INDEX_STORE_NAME
                        )
                    ) {

                        db.createObjectStore(
                            DOCUMENT_INDEX_STORE_NAME
                        );

                    }


                    if (
                        !db.objectStoreNames.contains(
                            DOCUMENT_TEXT_STORE_NAME
                        )
                    ) {

                        db.createObjectStore(
                            DOCUMENT_TEXT_STORE_NAME
                        );

                    }


                    if (
                        !db.objectStoreNames.contains(
                            DOCUMENT_STRUCTURE_STORE_NAME
                        )
                    ) {

                        db.createObjectStore(
                            DOCUMENT_STRUCTURE_STORE_NAME
                        );

                    }

                };


            request.onsuccess =
                function () {

                    resolve(
                        request.result
                    );

                };


            request.onerror =
                function () {

                    reject(
                        request.error
                    );

                };

        }
    );

}



// ======================================
// Save Working Word File
// ======================================

async function saveWorkingWordFile(
    fileId,
    file
) {

    const db =
        await openDocumentDatabase();


    return new Promise(
        function (
            resolve,
            reject
        ) {

            const transaction =
                db.transaction(
                    DOCUMENT_STORE_NAME,
                    "readwrite"
                );

            const store =
                transaction.objectStore(
                    DOCUMENT_STORE_NAME
                );

            const request =
                store.put(
                    file,
                    fileId
                );


            request.onsuccess =
                function () {

                    resolve(
                        fileId
                    );

                };


            request.onerror =
                function () {

                    reject(
                        request.error
                    );

                };


            transaction.oncomplete =
                function () {

                    db.close();

                };

        }
    );

}

const referenceStyle = {

    order: "appearance",
    // Bibliography ordering.

    format: "author-title",
    // Bibliography output format retained for compatibility.

    addMissingAuthors: false
    // Bibliography-only author discovery.
};

const citationStyle = {
    format: "author-title",
    addMissingAuthors: false
};

function saveBibliographySettings() {
    const addMissingAuthors = referenceStyle.addMissingAuthors === true;
    citationStyle.addMissingAuthors = addMissingAuthors;

    localStorage.setItem("BIBLIOGRAPHY_SETTINGS", JSON.stringify({
        order: referenceStyle.order,
        format: referenceStyle.format,
        addMissingAuthors: addMissingAuthors
    }));

    localStorage.setItem("REFERENCE_SHARED_SETTINGS", JSON.stringify({
        format: referenceStyle.format,
        addMissingAuthors: addMissingAuthors
    }));

    saveCitationSettings();
}

function saveCitationSettings() {
    const addMissingAuthors = referenceStyle.addMissingAuthors === true;
    citationStyle.addMissingAuthors = addMissingAuthors;

    localStorage.setItem("CITATION_SETTINGS", JSON.stringify({
        format: citationStyle.format,
        addMissingAuthors: addMissingAuthors
    }));

    localStorage.setItem("REFERENCE_SHARED_SETTINGS", JSON.stringify({
        format: referenceStyle.format,
        addMissingAuthors: addMissingAuthors
    }));
}

function formatReferenceForOutput(
    reference,
    includeAuthor = true
) {

    const author =
        String(
            reference?.author ||
            ""
        ).trim();

    const title =
        String(
            reference?.title ||
            ""
        ).trim();

    switch (referenceStyle.format) {

        case "reference-only":

            return title;

        case "title-author":

            return [
                title,
                author
            ]
                .filter(Boolean)
                .join("، ");

        case "title-author-first":

            return [
                title,
                includeAuthor
                    ? author
                    : ""
            ]
                .filter(Boolean)
                .join("، ");

        case "author-title":

        default:

            return [
                author,
                title
            ]
                .filter(Boolean)
                .join("، ");
    }
}

function sortReferencesForOutput(references) {

    const list =
        Array.isArray(references)
            ? [...references]
            : [];

    if (
        referenceStyle.order === "author"
    ) {

        return list.sort(
            function (a, b) {

                return String(
                    a?.author || ""
                ).localeCompare(
                    String(
                        b?.author || ""
                    ),
                    "ar"
                );

            }
        );

    }

    if (
        referenceStyle.order === "title"
    ) {

        return list.sort(
            function (a, b) {

                return String(
                    a?.title || ""
                ).localeCompare(
                    String(
                        b?.title || ""
                    ),
                    "ar"
                );

            }
        );

    }

    return list;
}
// ======================================
// Get Working Word File
// ======================================

async function getWorkingWordFile(
    fileId
) {

    const db =
        await openDocumentDatabase();


    return new Promise(
        function (
            resolve,
            reject
        ) {

            const transaction =
                db.transaction(
                    DOCUMENT_STORE_NAME,
                    "readonly"
                );

            const store =
                transaction.objectStore(
                    DOCUMENT_STORE_NAME
                );

            const request =
                store.get(
                    fileId
                );


            request.onsuccess =
                function () {

                    resolve(
                        request.result ||
                        null
                    );

                };


            request.onerror =
                function () {

                    reject(
                        request.error
                    );

                };


            transaction.oncomplete =
                function () {

                    db.close();

                };

        }
    );

}
const PROJECT_REFERENCE_BATCH_SIZE = 200;
// =====================================================
// استخراج النص من مستند Word محفوظ في مستندات المشروع
// =====================================================

// =====================================================
// قراءة مصادر المراجع من ملف Word محفوظ في المشروع
// المتن + الحواشي السفلية + الحواشي الختامية
// =====================================================

async function extractReferenceSourcesFromProjectDocument(
    file
) {

    if (
        !file
    ) {

        throw new Error(
            "لم يتم العثور على ملف المستند."
        );

    }


    const zip =
        await JSZip.loadAsync(
            file
        );


    // =====================================================
    // استخراج النص من XML
    // =====================================================

    function extractXmlText(
        xml
    ) {

        const parser =
            new DOMParser();


        const xmlDocument =
            parser.parseFromString(
                xml,
                "application/xml"
            );


        const parserError =
            xmlDocument.querySelector(
                "parsererror"
            );


        if (
            parserError
        ) {

            throw new Error(
                "تعذر قراءة بنية مستند Word."
            );

        }


        const textNodes =
            Array.from(
                xmlDocument.getElementsByTagName(
                    "w:t"
                )
            );


        return textNodes
            .map(
                function (
                    node
                ) {

                    return String(
                        node.textContent ||
                        ""
                    );

                }
            )
            .join(" ")
            .replace(
                /\s+/g,
                " "
            )
            .trim();

    }


    // =====================================================
    // المتن
    // =====================================================

    const documentEntry =
        zip.file(
            "word/document.xml"
        );


    if (
        !documentEntry
    ) {

        throw new Error(
            "تعذر العثور على متن مستند Word."
        );

    }


    const documentXml =
        await documentEntry.async(
            "string"
        );


    const mainText =
        extractXmlText(
            documentXml
        );


    // =====================================================
    // الحواشي السفلية
    // =====================================================

    async function extractNotes(
        fileName,
        noteType
    ) {

        const entry =
            zip.file(
                fileName
            );


        if (
            !entry
        ) {

            return [];

        }


        const xml =
            await entry.async(
                "string"
            );


        const parser =
            new DOMParser();


        const xmlDocument =
            parser.parseFromString(
                xml,
                "application/xml"
            );


        const parserError =
            xmlDocument.querySelector(
                "parsererror"
            );


        if (
            parserError
        ) {

            throw new Error(
                "تعذر قراءة " +
                (
                    noteType ===
                    "footnote"
                        ? "الحواشي السفلية."
                        : "الحواشي الختامية."
                )
            );

        }


        const noteTag =
            noteType ===
            "footnote"
                ? "w:footnote"
                : "w:endnote";


        const noteElements =
            Array.from(
                xmlDocument.getElementsByTagName(
                    noteTag
                )
            );


        const notes = [];


        noteElements.forEach(
            function (
                noteElement
            ) {

                const rawId =
                    noteElement.getAttribute(
                        "w:id"
                    );


                const id =
                    Number(
                        rawId
                    );


                // =============================================
                // تجاهل عناصر الفواصل الخاصة بـ Word
                // مثل separator و continuationSeparator
                // =============================================

                if (
                    id < 0
                ) {

                    return;

                }


                const textNodes =
                    Array.from(
                        noteElement.getElementsByTagName(
                            "w:t"
                        )
                    );


                const text =
                    textNodes
                        .map(
                            function (
                                node
                            ) {

                                return String(
                                    node.textContent ||
                                    ""
                                );

                            }
                        )
                        .join(" ")
                        .replace(
                            /\s+/g,
                            " "
                        )
                        .trim();


                if (
                    !text
                ) {

                    return;

                }


                notes.push({

                    id:
                        noteType +
                        "-" +
                        (
                            Number.isFinite(id)
                                ? id
                                : notes.length + 1
                        ),

                    number:
                        Number.isFinite(id)
                            ? id
                            : notes.length + 1,

                    reference:
                        String(
                            Number.isFinite(id)
                                ? id
                                : notes.length + 1
                        ),

                    text:
                        text,

                    rawText:
                        text

                });

            }
        );


        // =====================================================
        // ترتيب الحواشي حسب رقمها
        // =====================================================

        notes.sort(
            function (
                a,
                b
            ) {

                return (
                    Number(
                        a.number || 0
                    ) -
                    Number(
                        b.number || 0
                    )
                );

            }
        );


        return notes;

    }


    const footnotes =
        await extractNotes(
            "word/footnotes.xml",
            "footnote"
        );


    const endnotes =
        await extractNotes(
            "word/endnotes.xml",
            "endnote"
        );


    return {

        mainText:
            mainText,

        footnotes:
            footnotes,

        endnotes:
            endnotes

    };

}
function splitReferenceMaterialsIntoBatches(
    materials,
    maxBatchSize,
    maxBatchChars = 14000
) {

    if (
        !Array.isArray(materials) ||
        materials.length === 0
    ) {
        return [];
    }

    const countLimit =
        Number.isFinite(Number(maxBatchSize)) && Number(maxBatchSize) > 0
            ? Number(maxBatchSize)
            : 200;

    const charLimit =
        Number.isFinite(Number(maxBatchChars)) && Number(maxBatchChars) > 0
            ? Number(maxBatchChars)
            : 14000;

    const batches = [];
    let currentBatch = [];
    let currentChars = 0;

    for (const material of materials) {
        if (!material) continue;

        // تقدير حجم JSON الفعلي للمواد، لا عددها وحده.
        const materialChars = JSON.stringify(material).length;

        if (materialChars > charLimit) {
            if (currentBatch.length) {
                batches.push(currentBatch);
                currentBatch = [];
                currentChars = 0;
            }

            // لا نجزّئ المادة الواحدة كيلا نفصل إحالة عن هويتها.
            // تُرسل منفردة، ويُمنع اعتماد أي رد مبتور.
            batches.push([material]);
            continue;
        }

        if (
            currentBatch.length > 0 &&
            (
                currentBatch.length >= countLimit ||
                currentChars + materialChars > charLimit
            )
        ) {
            batches.push(currentBatch);
            currentBatch = [];
            currentChars = 0;
        }

        currentBatch.push(material);
        currentChars += materialChars;
    }

    if (currentBatch.length) batches.push(currentBatch);

    return batches;
}

function renderProjectReferenceDocuments() {

    if (
        !referencesSourceWorkspace
    ) {
        

        return;

    }


    referencesSourceWorkspace.innerHTML =
        "";

    referencesSourceWorkspace.classList.add("project-reference-workspace");

    if (
        !currentProject ||
        !currentProject.id
    ) {

        referencesSourceWorkspace.innerHTML =
            `
            <div class="references-analysis-result">

                <div class="references-analysis-status error">
                    ⚠ يجب اختيار مشروع أولًا
                </div>

            </div>
            `;

        return;

    }


    const projectDocuments =
        getProjectDocuments(
            currentProject.id
        );


    if (
        !Array.isArray(
            projectDocuments
        ) ||
        projectDocuments.length === 0
    ) {

        referencesSourceWorkspace.innerHTML =
            `
            <div class="references-analysis-result">

                <div class="references-analysis-status">
                    لا توجد مستندات في هذا المشروع
                </div>

            </div>
            `;

        return;

    }


    referencesSourceWorkspace.innerHTML =
        `
        <div class="project-reference-documents-box">

            <div class="project-reference-documents-actions">

                <button
                    type="button"
                    id="select-all-project-reference-documents">
                    تحديد الكل
                </button>

                <button
                    type="button"
                    id="clear-all-project-reference-documents">
                    إلغاء التحديد
                </button>

            </div>

            <div
                id="project-reference-documents-list"
                class="project-reference-documents-list">

                ${
                    projectDocuments
                        .map(
                            function (
                                documentItem
                            ) {

                                return `
                                    <label class="project-reference-document-item">

                                        <input
                                            type="checkbox"
                                            class="project-reference-document-checkbox"
                                            value="${escapeReferenceHTML(
                                                documentItem.id
                                            )}">

                                        <span class="project-reference-document-name">
                                            ${escapeReferenceHTML(
                                                documentItem.name ||
                                                documentItem.fileName ||
                                                "مستند بلا اسم"
                                            )}
                                        </span>

                                    </label>
                                `;

                            }
                        )
                        .join("")
                }

            </div>

        </div>

        <div class="reference-style-options">

            <div class="reference-style-title">
                نمط قائمة المراجع
            </div>

            <div class="reference-style-row">

                <label>
                    الترتيب
                </label>

                <select id="project-reference-order-select">

                    <option value="appearance">
                        حسب ترتيب الظهور
                    </option>

                    <option value="author">
                        حسب المؤلف
                    </option>

                    <option value="title">
                        حسب عنوان الكتاب
                    </option>

                </select>

            </div>

            <div class="reference-style-row">
                <label>صيغة إدراج المؤلف والكتاب</label>
                <select id="project-reference-format-select">
                    <option value="author-title">المؤلف، الكتاب</option>
                    <option value="title-author">الكتاب، المؤلف</option>
                    <option value="reference-only">عنوان الكتاب فقط</option>
                </select>
            </div>

            <div class="reference-style-row">

                <label>
                    المؤلفون
                </label>

                <label
                    class="reference-author-toggle"
                    for="project-reference-add-missing-authors">

                    <input
                        type="checkbox"
                        id="project-reference-add-missing-authors">

                    <span class="reference-author-toggle-text">
                        تقصّي أسماء المؤلفين
                    </span>

                </label>

            </div>

        </div>

        <button
            type="button"
            id="analyze-project-references-btn"
            class="analyze-references-btn">

            استخراج المراجع

        </button>

        <div
            id="project-references-analysis-container"
            class="reference-result-container">
        </div>
        `;


    const orderSelect =
        document.getElementById(
            "project-reference-order-select"
        );


    if (
        orderSelect
    ) {

        orderSelect.value =
            referenceStyle.order;

        orderSelect.onchange =
            function () {

                referenceStyle.order =
                    this.value;

                saveBibliographySettings();

            };

    }


    const bibliographyFormatSelect =
        document.getElementById(
            "project-reference-format-select"
        );

    if (bibliographyFormatSelect) {
        bibliographyFormatSelect.value =
            referenceStyle.format === "reference-only" || referenceStyle.format === "title-author"
                ? referenceStyle.format
                : "author-title";

        bibliographyFormatSelect.onchange = function () {
            referenceStyle.format = this.value;
            saveBibliographySettings();
        };
    }

    const addAuthors =
        document.getElementById(
            "project-reference-add-missing-authors"
        );


    if (
        addAuthors
    ) {

        addAuthors.checked =
            referenceStyle.addMissingAuthors === true;

        addAuthors.onchange =
            function () {

                referenceStyle.addMissingAuthors =
                    this.checked;

                saveBibliographySettings();

            };

    }


    const checkboxes =
        referencesSourceWorkspace
            .querySelectorAll(
                ".project-reference-document-checkbox"
            );


    const selectAllButton =
        document.getElementById(
            "select-all-project-reference-documents"
        );


    const clearAllButton =
        document.getElementById(
            "clear-all-project-reference-documents"
        );


    if (
        selectAllButton
    ) {

        selectAllButton.onclick =
            function () {

                checkboxes.forEach(
                    function (
                        checkbox
                    ) {

                        checkbox.checked =
                            true;

                    }
                );

            };

    }


    if (
        clearAllButton
    ) {

        clearAllButton.onclick =
            function () {

                checkboxes.forEach(
                    function (
                        checkbox
                    ) {

                        checkbox.checked =
                            false;

                    }
                );

            };

    }


    const analyzeProjectReferencesBtn =
        document.getElementById(
            "analyze-project-references-btn"
        );


    if (
        !analyzeProjectReferencesBtn
    ) {

        return;

    }


    analyzeProjectReferencesBtn.onclick =
        async function () {

            const selectedIds =
                Array.from(
                    referencesSourceWorkspace
                        .querySelectorAll(
                            ".project-reference-document-checkbox:checked"
                        )
                )
                .map(
                    function (
                        checkbox
                    ) {

                        return checkbox.value;

                    }
                );


            if (
                selectedIds.length === 0
            ) {

                return;

            }


            analyzeProjectReferencesBtn.disabled =
                true;

            analyzeProjectReferencesBtn.textContent =
                "جارٍ قراءة المستندات...";

            const projectAnalysisContainer = document.getElementById(
                "project-references-analysis-container"
            );
            let projectProgressPercent = 2;
            const updateProjectReferenceProgress = function (details) {
                const progressDetails = Object.assign({}, details || {});
                if (progressDetails.percent === undefined) {
                    progressDetails.percent = projectProgressPercent;
                }
                projectProgressPercent = Math.max(
                    0,
                    Math.min(100, Math.round(Number(progressDetails.percent) || 0))
                );
                return renderReferenceAnalysisProgress(
                    projectAnalysisContainer,
                    progressDetails
                );
            };
            updateProjectReferenceProgress({
                title: "قراءة مستندات المشروع",
                detail: "يجري تجهيز المستندات المحددة وقراءة مواد المراجع.",
                percent: projectProgressPercent
            });

            try {
                await new Promise(function (resolve) {
                    setTimeout(resolve, 0);
                });

                // =====================================================
                // 1. تجهيز المستندات
                // =====================================================

                const projectInputs =
                    await readSelectedProjectReferenceDocuments(
                        selectedIds
                    );


                if (
                    !Array.isArray(
                        projectInputs
                    ) ||
                    projectInputs.length === 0
                ) {

                    throw new Error(
                        "لم يتم العثور على مواد قابلة للتحليل."
                    );

                }


                const projectTotalMaterials = projectInputs.reduce(
                    function (total, projectInput) {
                        const materials = Array.isArray(projectInput.processedReferences)
                            ? projectInput.processedReferences
                            : [];
                        return total + materials.length;
                    },
                    0
                );
                updateProjectReferenceProgress({
                    title: "اكتملت قراءة مستندات المشروع",
                    detail: "تم تجهيز " + projectInputs.length + " مستندات، ويجري إعداد مواد الإحالة للتحليل.",
                    percent: 10,
                    totalDocuments: projectInputs.length,
                    completedDocuments: 0,
                    totalMaterials: projectTotalMaterials,
                    completedMaterials: 0
                });

                // =====================================================
                // 2. المتغيرات العامة للنتيجة
                // =====================================================

                const allReferences = [];
                const failedProjectBatches = [];

                let totalMaterials = 0;

                let referenceCount = 0;

                let multipleReferenceCount = 0;

                let ibidCount = 0;

                let internalReferenceCount = 0;

                let hadithCount = 0;

                let explanatoryCount = 0;

                let mixedCount = 0;

                let reviewCount = 0;


                // =====================================================
                // 3. عدد مواد السياق المحيطة بكل دفعة
                //
                // هذه المواد تساعد الذكاء الاصطناعي على فهم
                // الاستمرارية بين الدفعات، لكنها لا تدخل في
                // التحليل الفعلي ولا تُنشأ منها occurrences.
                // =====================================================

                const projectProvider = String(getSavedSettings()?.provider || "openrouter").trim().toLowerCase();
                const projectBatchSize = projectProvider === "groq"
                    ? Math.min(PROJECT_REFERENCE_BATCH_SIZE, 8)
                    : PROJECT_REFERENCE_BATCH_SIZE;
                const projectBatchChars = projectProvider === "groq"
                    ? 4500
                    : projectProvider === "duckai"
                        ? 7000
                        : 9000;
                const PROJECT_REFERENCE_CONTEXT_SIZE = projectProvider === "groq" ? 2 : 4;
                const totalProjectBatches = projectInputs.reduce(
                    function (total, projectInput) {
                        const materials = Array.isArray(projectInput.processedReferences)
                            ? projectInput.processedReferences
                            : [];
                        return total + splitReferenceMaterialsIntoBatches(
                            materials,
                            projectBatchSize,
                            projectBatchChars
                        ).length;
                    },
                    0
                );
                let completedProjectBatches = 0;
                let completedProjectDocuments = 0;

                updateProjectReferenceProgress({
                    title: "تقسيم مواد المراجع إلى دفعات",
                    detail: "تم تقسيم " + projectTotalMaterials + " مادة إلى " + totalProjectBatches + " دفعة.",
                    percent: 14,
                    totalBatches: totalProjectBatches,
                    completedBatches: 0,
                    totalDocuments: projectInputs.length,
                    completedDocuments: 0,
                    totalMaterials: projectTotalMaterials,
                    completedMaterials: 0
                });


                // =====================================================
                // 4. تحليل كل مستند
                //    مع تقسيمه إلى دفعات عند تجاوز الحد
                // =====================================================

                for (
                    let documentIndex = 0;

                    documentIndex <
                        projectInputs.length;

                    documentIndex++
                ) {

                    const projectInput =
                        projectInputs[
                            documentIndex
                        ];


                    const processedReferences =
                        Array.isArray(
                            projectInput.processedReferences
                        )
                            ? projectInput.processedReferences
                            : [];


                    if (
                        processedReferences.length === 0
                    ) {
                        completedProjectDocuments += 1;
                        updateProjectReferenceProgress({
                            title: "تجاوز مستندًا بلا مواد قابلة للتحليل",
                            detail: "لا توجد مواد إحالة في " + (projectInput.documentName || "المستند المحدد") + "؛ يستمر التحليل في بقية المستندات.",
                            percent: totalProjectBatches > 0
                                ? 14 + Math.round((completedProjectBatches / totalProjectBatches) * 65)
                                : 79,
                            totalBatches: totalProjectBatches,
                            completedBatches: completedProjectBatches,
                            totalDocuments: projectInputs.length,
                            completedDocuments: completedProjectDocuments,
                            totalMaterials: projectTotalMaterials,
                            completedMaterials: totalMaterials
                        });
                        continue;
                    }


                    // -------------------------------------------------
                    // تقسيم المستند إلى دفعات
                    // -------------------------------------------------

                    const batches =
                        splitReferenceMaterialsIntoBatches(
                            processedReferences,
                            projectBatchSize,
                            projectBatchChars
                        );


                    // -------------------------------------------------
                    // تحليل الدفعات
                    // -------------------------------------------------

                    for (
                        let batchIndex = 0;

                        batchIndex <
                            batches.length;

                        batchIndex++
                    ) {

                        const batch =
                            batches[
                                batchIndex
                            ];


                        if (
                            !Array.isArray(
                                batch
                            ) ||
                            batch.length === 0
                        ) {

                            continue;

                        }


                        // =================================================
                        // تحديد موضع الدفعة داخل المستند الأصلي
                        // =================================================

                        const batchStartIndex =
                            processedReferences.indexOf(
                                batch[0]
                            );


                        const batchEndIndex =
                            batchStartIndex >= 0
                                ? (
                                    batchStartIndex +
                                    batch.length
                                )
                                : processedReferences.length;


                        // =================================================
                        // مواد السياق السابقة
                        // =================================================

                        const contextBefore =
                            batchStartIndex > 0
                                ? processedReferences.slice(
                                    Math.max(
                                        0,
                                        batchStartIndex -
                                            PROJECT_REFERENCE_CONTEXT_SIZE
                                    ),
                                    batchStartIndex
                                )
                                : [];


                        // =================================================
                        // مواد السياق اللاحقة
                        // =================================================

                        const contextAfter =
                            batchEndIndex <
                            processedReferences.length
                                ? processedReferences.slice(
                                    batchEndIndex,
                                    Math.min(
                                        processedReferences.length,
                                        batchEndIndex +
                                            PROJECT_REFERENCE_CONTEXT_SIZE
                                    )
                                )
                                : [];


                        const contextMaterials =
                            [
                                ...contextBefore,
                                ...contextAfter
                            ];


                        analyzeProjectReferencesBtn.textContent =
                            `جارٍ تحليل ${projectInput.documentName} — الدفعة ${batchIndex + 1} من ${batches.length}...`;

                        updateProjectReferenceProgress({
                            title: "تحليل مستند " + (documentIndex + 1) + " من " + projectInputs.length,
                            detail: "يجري تحليل " + (projectInput.documentName || "المستند المحدد") +
                                " — الدفعة " + (batchIndex + 1) + " من " + batches.length +
                                ". أُرسلت المواد إلى نموذج الذكاء الاصطناعي، ويجري انتظار نتيجة الدفعة.",
                            percent: totalProjectBatches > 0
                                ? 14 + Math.round((completedProjectBatches / totalProjectBatches) * 65)
                                : 79,
                            totalBatches: totalProjectBatches,
                            completedBatches: completedProjectBatches,
                            totalDocuments: projectInputs.length,
                            completedDocuments: completedProjectDocuments,
                            totalMaterials: projectTotalMaterials,
                            completedMaterials: totalMaterials
                        });
                        await new Promise(function (resolve) {
                            setTimeout(resolve, 0);
                        });

                        const addMissingAuthors =
                            addAuthors
                                ? addAuthors.checked
                                : false;


                        console.log(
                            "تحليل دفعة من مستند المشروع:",
                            {
                                documentName:
                                    projectInput.documentName,

                                documentId:
                                    projectInput.documentId,

                                batch:
                                    batchIndex + 1,

                                totalBatches:
                                    batches.length,

                                materials:
                                    batch.length,

                                contextBefore:
                                    contextBefore.length,

                                contextAfter:
                                    contextAfter.length,

                                contextTotal:
                                    contextMaterials.length
                            }
                        );


                        // =================================================
                        // تحليل الدفعة مع السياق
                        // =================================================

                        const recovery = await analyzeReferenceBatchWithRecovery(
                            batch,
                            contextMaterials,
                            "project-" + (documentIndex + 1) + "-" + (batchIndex + 1),
                            addMissingAuthors
                        );
                        recovery.failed.forEach(function (failure) {
                            failedProjectBatches.push({
                                ...failure,
                                documentName: projectInput.documentName || "مستند المشروع"
                            });
                        });

                        const aiAnalysisResult = recovery.result;
                        if (
                            !aiAnalysisResult ||
                            typeof aiAnalysisResult !== "object" ||
                            !Array.isArray(aiAnalysisResult.references)
                        ) {
                            completedProjectBatches += 1;
                            totalMaterials += batch.length;
                            updateProjectReferenceProgress({
                                title: "تعذر إكمال دفعة من مستند المشروع",
                                detail: "تعذر تحليل هذه المجموعة بعد محاولات الاستعادة؛ حُفظت هويّات المواد المتعثرة وانتقل العمل إلى بقية الدفعات.",
                                percent: totalProjectBatches > 0
                                    ? 14 + Math.round((completedProjectBatches / totalProjectBatches) * 65)
                                    : 79,
                                totalBatches: totalProjectBatches,
                                completedBatches: completedProjectBatches,
                                totalDocuments: projectInputs.length,
                                completedDocuments: completedProjectDocuments,
                                totalMaterials: projectTotalMaterials,
                                completedMaterials: totalMaterials,
                                failedBatches: failedProjectBatches.length
                            });
                            continue;
                        }


                        completedProjectBatches += 1;
                        updateProjectReferenceProgress({
                            title: "اكتملت الدفعة " + completedProjectBatches + " من " + totalProjectBatches,
                            detail: "اكتمل تحليل " + (projectInput.documentName || "المستند المحدد") +
                                "؛ جرى استخراج " + (Array.isArray(aiAnalysisResult.references) ? aiAnalysisResult.references.length : 0) +
                                " مرجعًا من هذه الدفعة.",
                            percent: totalProjectBatches > 0
                                ? 14 + Math.round((completedProjectBatches / totalProjectBatches) * 65)
                                : 79,
                            totalBatches: totalProjectBatches,
                            completedBatches: completedProjectBatches,
                            totalDocuments: projectInputs.length,
                            completedDocuments: completedProjectDocuments,
                            totalMaterials: projectTotalMaterials,
                            completedMaterials: totalMaterials + batch.length
                        });

                        console.log(
                            "نتيجة تحليل دفعة مستند المشروع:",
                            {
                                documentName:
                                    projectInput.documentName,

                                documentId:
                                    projectInput.documentId,

                                batch:
                                    batchIndex + 1,

                                totalBatches:
                                    batches.length,

                                result:
                                    aiAnalysisResult
                            }
                        );


                        // =================================================
                        // إحصاءات الدفعة
                        // =================================================

                        const batchStats =
                            aiAnalysisResult.stats &&
                            typeof aiAnalysisResult.stats ===
                                "object"
                                ? aiAnalysisResult.stats
                                : {};


                        totalMaterials +=
                            batch.length;


                        referenceCount +=
                            Number(
                                batchStats.referenceCount ||
                                0
                            );


                        multipleReferenceCount +=
                            Number(
                                batchStats.multipleReferenceCount ||
                                0
                            );


                        ibidCount +=
                            Number(
                                batchStats.ibidCount ||
                                0
                            );


                        internalReferenceCount +=
                            Number(
                                batchStats.internalReferenceCount ||
                                0
                            );


                        hadithCount +=
                            Number(
                                batchStats.hadithCount ||
                                0
                            );


                        explanatoryCount +=
                            Number(
                                batchStats.explanatoryCount ||
                                0
                            );


                        mixedCount +=
                            Number(
                                batchStats.mixedCount ||
                                0
                            );


                        reviewCount +=
                            Number(
                                batchStats.reviewCount ||
                                0
                            );


                        // =================================================
                        // جمع مراجع الدفعة
                        // =================================================

                        if (
                            Array.isArray(
                                aiAnalysisResult.references
                            )
                        ) {

                            aiAnalysisResult.references.forEach(
                                function (
                                    reference
                                ) {

                                    if (
                                        !reference ||
                                        typeof reference !==
                                            "object"
                                    ) {

                                        return;

                                    }


                                    allReferences.push(
                                        reference
                                    );

                                }
                            );

                        }

                    }

                    completedProjectDocuments += 1;
                    updateProjectReferenceProgress({
                        title: "اكتمل تحليل مستند " + completedProjectDocuments + " من " + projectInputs.length,
                        detail: "اكتملت دفعات هذا المستند؛ يجري الانتقال إلى تجميع المراجع الموحدة.",
                        percent: totalProjectBatches > 0
                            ? 14 + Math.round((completedProjectBatches / totalProjectBatches) * 65)
                            : 79,
                        totalBatches: totalProjectBatches,
                        completedBatches: completedProjectBatches,
                        totalDocuments: projectInputs.length,
                        completedDocuments: completedProjectDocuments,
                        totalMaterials: projectTotalMaterials,
                        completedMaterials: totalMaterials
                    });
                }


                updateProjectReferenceProgress({
                    title: "تجميع نتائج التحليل",
                    detail: failedProjectBatches.length
                        ? "اكتمل التحليل الجزئي؛ يجري دمج النتائج التي أمكن استعادتها، مع تسجيل " + failedProjectBatches.length + " دفعة متعثرة."
                        : "اكتمل تحليل الدفعات؛ يجري الآن دمج المراجع المتشابهة وإزالة التكرار.",
                    percent: 82,
                    failedBatches: failedProjectBatches.length,
                    totalBatches: totalProjectBatches,
                    completedBatches: completedProjectBatches,
                    totalDocuments: projectInputs.length,
                    completedDocuments: completedProjectDocuments,
                    totalMaterials: projectTotalMaterials,
                    completedMaterials: totalMaterials
                });

                // =====================================================
                // 5. التحقق من النتائج
                // =====================================================

                if (
                    allReferences.length === 0
                ) {

                    throw new Error(
                        "لم ينتج التحليل أي مراجع."
                    );

                }


                // =====================================================
                // 6. التوحيد النهائي بين جميع الدفعات والمستندات
                // =====================================================

                let finalReferenceResults =
                    mergeEquivalentReferences(
                        allReferences
                    );


                // =====================================================
                // 7. الترتيب
                // =====================================================

                finalReferenceResults =
                    sortUnifiedReferences(
                        finalReferenceResults,
                        referenceStyle.order
                    );

                updateProjectReferenceProgress({
                    title: "ترتيب قائمة المراجع الموحدة",
                    detail: "اكتمل دمج المراجع وترتيبها وفق إعدادات القائمة.",
                    percent: 91,
                    totalBatches: totalProjectBatches,
                    completedBatches: completedProjectBatches,
                    totalDocuments: projectInputs.length,
                    completedDocuments: completedProjectDocuments,
                    totalMaterials: projectTotalMaterials,
                    completedMaterials: totalMaterials
                });


                latestUnifiedReferences =
                    finalReferenceResults;

                // حفظ المراجع النهائية تلقائيًا في المشروع المرتبط بالمستند الحالي
                const referenceProjectId = currentDocument?.projectId ?? currentProject?.id ?? null;
                const referenceTargetProject = projects.find(function (project) {
                    return project && String(project.id) === String(referenceProjectId);
                });

                if (referenceTargetProject) {
                    referenceTargetProject.references = JSON.parse(JSON.stringify(finalReferenceResults));

                    referenceTargetProject.referenceAnalysis = {
                        analyzedDocumentIds: currentDocument?.id !== undefined && currentDocument?.id !== null
                            ? [String(currentDocument.id)]
                            : [],
                        stats: {
                            referenceCount: referenceCount,
                            multipleReferenceCount: multipleReferenceCount,
                            ibidCount: ibidCount,
                            internalReferenceCount: internalReferenceCount,
                            hadithCount: hadithCount,
                            explanatoryCount: explanatoryCount,
                            mixedCount: mixedCount,
                            reviewCount: reviewCount,
                            unifiedReferenceCount: finalReferenceResults.length,
                            totalOccurrences: totalOccurrences
                        },
                        updatedAt: new Date().toISOString()
                    };

                    referenceTargetProject.updatedAt = new Date().toISOString();
                    currentProject = referenceTargetProject;
                    saveProjects();
                    renderProjects();
                }


                // =====================================================
                // إجمالي مرات الاستشهاد
                // يجب حسابه قبل استخدامه في حفظ المشروع
                // =====================================================

                const totalOccurrences =
                    finalReferenceResults.reduce(
                        function (
                            total,
                            reference
                        ) {

                            const occurrences =
                                Array.isArray(
                                    reference?.occurrences
                                )
                                    ? reference.occurrences.length
                                    : 0;


                            return (
                                total +
                                occurrences
                            );

                        },
                        0
                    );


                // =====================================================
                //  7. حفظ المراجع الموحدة داخل المشروع
                // =====================================================

                const targetProject =
                    projects.find(
                        function (
                            project
                        ) {

                            return (
                                project &&
                                String(
                                    project.id
                                ) ===
                                String(
                                    currentProject?.id
                                )
                            );

                        }
                    );


                if (
                    targetProject
                ) {

                    targetProject.references =
                        JSON.parse(
                            JSON.stringify(
                                finalReferenceResults
                            )
                        );


                    targetProject.referenceAnalysis =
                        {
                            analyzedDocumentIds:
                                selectedIds.map(
                                    function (
                                        id
                                    ) {

                                        return String(
                                            id
                                        );

                                    }
                                ),

                            stats:
                                {
                                    totalMaterials:
                                        totalMaterials,

                                    referenceCount:
                                        referenceCount,

                                    multipleReferenceCount:
                                        multipleReferenceCount,

                                    ibidCount:
                                        ibidCount,

                                    internalReferenceCount:
                                        internalReferenceCount,

                                    hadithCount:
                                        hadithCount,

                                    explanatoryCount:
                                        explanatoryCount,

                                    mixedCount:
                                        mixedCount,

                                    reviewCount:
                                        reviewCount,

                                    unifiedReferenceCount:
                                        finalReferenceResults.length,

                                    totalOccurrences:
                                        totalOccurrences
                                },

                            updatedAt:
                                new Date()
                                    .toISOString()
                        };


                    targetProject.updatedAt =
                        new Date()
                            .toISOString();


                    currentProject =
                        targetProject;


                    saveProjects();

                }


                // =====================================================
                // 9. بناء HTML للمراجع
                // =====================================================

                updateProjectReferenceProgress({
                    title: "إعداد قائمة المراجع",
                    detail: "يجري تجهيز عرض المراجع الموحدة وبيانات الاستشهاد المرتبطة بها.",
                    percent: 96,
                    totalBatches: totalProjectBatches,
                    completedBatches: completedProjectBatches,
                    totalDocuments: projectInputs.length,
                    completedDocuments: completedProjectDocuments,
                    totalMaterials: projectTotalMaterials,
                    completedMaterials: totalMaterials
                });

                const finalReferenceHTML =
                    finalReferenceResults
                        .map(
                            function (
                                reference,
                                index
                            ) {

                                const type =
                                    String(
                                        reference?.type ||
                                        "book"
                                    )
                                        .trim()
                                        .toLowerCase();


                                const typeLabel =
                                    type === "hadith"
                                        ? "تخريج حديث"
                                        : type === "journal"
                                            ? "مجلة"
                                            : type === "article"
                                                ? "بحث / مقال"
                                                : type === "thesis"
                                                    ? "رسالة علمية"
                                                    : type === "website"
                                                        ? "موقع إلكتروني"
                                                        : "كتاب";


                                const author =
                                    escapeReferenceHTML(
                                        reference?.author ||
                                        "مؤلف غير محدد"
                                    );


                                const title =
                                    escapeReferenceHTML(
                                        reference?.title ||
                                        "عنوان غير محدد"
                                    );


                                const locations =
                                    Array.isArray(
                                        reference?.locations
                                    )
                                        ? reference.locations
                                        : [];


                                const variants =
                                    Array.isArray(
                                        reference?.variants
                                    )
                                        ? reference.variants
                                      …222152 tokens truncated…            ) ||
                        e.target.closest(
                            ".project-resource-content"
                        )
                    ) {

                        return;

                    }


                    e.stopPropagation();


                    currentProject =
                        project;


                    if (
                        projectsPopup
                    ) {

                        projectsPopup.classList.remove(
                            "open"
                        );

                    }

                };


            // =================================================
            // قائمة خيارات المشروع
            // =================================================

            const menu =
                item.querySelector(
                    ".project-menu"
                );


            const options =
                item.querySelector(
                    ".project-options-menu"
                );


            if (
                menu &&
                options
            ) {

                menu.onclick =
                    function (
                        e
                    ) {

                        e.preventDefault();

                        e.stopPropagation();


                        document
                            .querySelectorAll(
                                ".project-options-menu.open"
                            )
                            .forEach(
                                function (
                                    openMenu
                                ) {

                                    if (
                                        openMenu !==
                                        options
                                    ) {

                                        openMenu.classList.remove(
                                            "open"
                                        );

                                    }

                                }
                            );


                        options.classList.add(
                            "open"
                        );


                        const rect =
                            menu.getBoundingClientRect();


                        const menuWidth =
                            140;


                        const menuHeight =
                            options.offsetHeight ||
                            80;


                        const margin =
                            8;


                        let left =
                            rect.left -
                            menuWidth -
                            margin;


                        let top =
                            rect.bottom +
                            margin;


                        if (
                            left <
                            margin
                        ) {

                            left =
                                rect.right +
                                margin;

                        }


                        if (
                            left +
                                menuWidth >
                            window.innerWidth -
                                margin
                        ) {

                            left =
                                window.innerWidth -
                                menuWidth -
                                margin;

                        }


                        if (
                            top +
                                menuHeight >
                            window.innerHeight -
                                margin
                        ) {

                            top =
                                rect.top -
                                menuHeight -
                                margin;

                        }


                        if (
                            top <
                            margin
                        ) {

                            top =
                                margin;

                        }


                        options.style.position =
                            "fixed";


                        options.style.left =
                            left +
                            "px";


                        options.style.top =
                            top +
                            "px";


                        options.style.right =
                            "auto";


                        options.style.bottom =
                            "auto";


                        options.style.zIndex =
                            "999999";

                    };

            }


            // =================================================
            // إعادة التسمية
            // =================================================

            const renameProject =
                options
                    ? options.querySelector(
                        ".rename-project"
                    )
                    : null;


            if (
                renameProject
            ) {

                renameProject.onclick =
                    function (
                        e
                    ) {

                        e.preventDefault();

                        e.stopPropagation();


                        options.classList.remove(
                            "open"
                        );


                        const title =
                            item.querySelector(
                                ".project-title"
                            );


                        if (
                            !title
                        ) {

                            return;

                        }


                        const oldName =
                            project.name;


                        title.innerHTML =
                            `
                            <input
                                class="edit-project-title"
                                value="${oldName}">
                            `;


                        const edit =
                            title.querySelector(
                                ".edit-project-title"
                            );


                        if (
                            !edit
                        ) {

                            return;

                        }


                        edit.focus();


                        edit.setSelectionRange(
                            edit.value.length,
                            edit.value.length
                        );


                        edit.onkeydown =
                            function (
                                event
                            ) {

                                if (
                                    event.key ===
                                    "Enter"
                                ) {

                                    event.preventDefault();


                                    project.name =
                                        edit.value.trim() ||
                                        oldName;


                                    project.updatedAt =
                                        new Date()
                                            .toISOString();


                                    saveProjects();


                                    renderProjects();


                                }
                                else if (
                                    event.key ===
                                    "Escape"
                                ) {

                                    event.preventDefault();


                                    renderProjects();

                                }

                            };

                    };

            }


            // =================================================
            // حذف المشروع
            // =================================================

            const deleteProject =
                options
                    ? options.querySelector(
                        ".delete-project"
                    )
                    : null;


            if (
                deleteProject
            ) {

                deleteProject.onclick =
                    function (
                        e
                    ) {

                        e.preventDefault();

                        e.stopPropagation();


                        options.classList.remove(
                            "open"
                        );


                        const confirmBox =
                            document.createElement(
                                "div"
                            );


                        confirmBox.className =
                            "project-delete-confirm";


                        confirmBox.innerHTML =
                            `
                            <div class="confirm-dialog">

                                <p>
                                    هل تريد حذف المشروع:
                                    <br>

                                    <strong>
                                        ${project.name}
                                    </strong>

                                    ؟
                                </p>

                                <button
                                    class="confirm-project-delete"
                                    type="button">
                                    حذف
                                </button>

                                <button
                                    class="cancel-project-delete"
                                    type="button">
                                    إلغاء
                                </button>

                            </div>
                            `;


                        document.body.appendChild(
                            confirmBox
                        );


                        const confirmDelete =
                            confirmBox.querySelector(
                                ".confirm-project-delete"
                            );


                        if (
                            confirmDelete
                        ) {

                            confirmDelete.onclick =
                                async function () {

                                    const projectDocumentIds =
                                        Array.isArray(
                                            project.documents
                                        )
                                            ? project.documents
                                            : [];


                                    // =====================================
                                    // حذف ملفات المستندات
                                    // =====================================

                                    for (
                                        let i =
                                            0;

                                        i <
                                            projectDocumentIds.length;

                                        i++
                                    ) {

                                        const doc =
                                            documents.find(
                                                function (
                                                    d
                                                ) {

                                                    return (
                                                        d &&
                                                        String(
                                                            d.id
                                                        ) ===
                                                        String(
                                                            projectDocumentIds[
                                                                i
                                                            ]
                                                        )
                                                    );

                                                }
                                            );


                                        if (
                                            doc
                                        ) {

                                            try {

                                                await deleteWorkingWordFile(
                                                    doc.storageId
                                                );

                                            }
                                            catch (
                                                error
                                            ) {

                                                console.warn(
                                                    "تعذر حذف نسخة العمل:",
                                                    error
                                                );

                                            }

                                        }

                                    }


                                    // =====================================
                                    // حذف مستندات المشروع
                                    // =====================================

                                    documents =
                                        documents.filter(
                                            function (
                                                doc
                                            ) {

                                                return !projectDocumentIds.some(
                                                    function (
                                                        id
                                                    ) {

                                                        return (
                                                            String(
                                                                id
                                                            ) ===
                                                            String(
                                                                doc.id
                                                            )
                                                        );

                                                    }
                                                );

                                            }
                                        );


                                    // =====================================
                                    // حذف محادثات المشروع
                                    // =====================================

                                    chats =
                                        chats.filter(
                                            function (
                                                chat
                                            ) {

                                                return !(
                                                    chat &&
                                                    String(
                                                        chat.projectId
                                                    ) ===
                                                    String(
                                                        project.id
                                                    )
                                                );

                                            }
                                        );


                                    // =====================================
                                    // حذف المشروع
                                    // =====================================

                                    projects =
                                        projects.filter(
                                            function (
                                                p
                                            ) {

                                                return (
                                                    String(
                                                        p.id
                                                    ) !==
                                                    String(
                                                        project.id
                                                    )
                                                );

                                            }
                                        );


                                    // =====================================
                                    // تصفير الحالة الحالية
                                    // =====================================

                                    if (
                                        currentProject &&
                                        String(
                                            currentProject.id
                                        ) ===
                                        String(
                                            project.id
                                        )
                                    ) {

                                        currentProject =
                                            null;


                                        currentDocument =
                                            null;


                                        currentChat =
                                            null;


                                        currentCitationSources =
                                            [];


                                        if (
                                            documentTitle
                                        ) {

                                            documentTitle.textContent =
                                                "لا يوجد مستند مفتوح";

                                        }

                                    }


                                    // =====================================
                                    // إعادة ضبط Orama
                                    // =====================================

                                    oramaRetrievalDb =
                                        null;


                                    oramaRetrievalCacheKey =
                                        "";


                                    oramaRetrievalDocumentId =
                                        null;


                                    // =====================================
                                    // حفظ
                                    // =====================================

                                    saveDocuments();

                                    saveChats();

                                    saveProjects();


                                    // =====================================
                                    // إعادة الرسم
                                    // =====================================

                                    renderProjects();

                                    

                                    

                                    renderSidebarChats();

                                    renderRecentChats();


                                    confirmBox.remove();

                                };

                        }


                        const cancelDelete =
                            confirmBox.querySelector(
                                ".cancel-project-delete"
                            );


                        if (
                            cancelDelete
                        ) {

                            cancelDelete.onclick =
                                function () {

                                    confirmBox.remove();

                                };

                        }

                    };

            }


            projectsList.appendChild(
                item
            );

        }
    );

}

// =====================================================
// Projects Button
// =====================================================

if (projectsBtn) {

    projectsBtn.onclick =
        function (e) {

            e.stopPropagation();


            if (!projectsPopup)
                return;


            if (chatPopup) {

                chatPopup.classList.remove(
                    "open"
                );

            }


            if (searchPopup) {

                searchPopup.classList.remove(
                    "open"
                );

            }


            if (settingsWindow) {

                settingsWindow.classList.remove(
                    "open"
                );

            }


            projectsPopup.classList.toggle(
                "open"
            );


            renderProjects();

        };

}


// =====================================================
// New Project Button
// =====================================================

if (newProjectBtn) {

    newProjectBtn.onclick =
        function (e) {

            e.stopPropagation();


            if (!projectsPopup)
                return;


            const oldBox =
                document.querySelector(
                    ".project-create-box"
                );


            if (oldBox) {

                oldBox.remove();

            }


            const box =
                document.createElement(
                    "div"
                );


            box.className =
                "project-create-box";


            box.innerHTML = `

                <div class="rename-dialog">

                    <input
                        class="new-project-name"
                        placeholder="اسم المشروع">

                    <button
                        class="save-project"
                        type="button">
                        حفظ
                    </button>

                    <button
                        class="cancel-project"
                        type="button">
                        إلغاء
                    </button>

                </div>

            `;


            document.body.appendChild(
                box
            );


            const buttonRect =
                newProjectBtn.getBoundingClientRect();


            const boxHeight =
                120;


            const screenMargin =
                12;


            let left =
                buttonRect.left;


            let top =
                buttonRect.bottom +
                8;


            const actualBoxWidth =
                box.offsetWidth ||
                240;


            if (
                left +
                    actualBoxWidth >
                window.innerWidth -
                    screenMargin
            ) {

                left =
                    window.innerWidth -
                    actualBoxWidth -
                    screenMargin;

            }


            if (
                left <
                screenMargin
            ) {

                left =
                    screenMargin;

            }


            if (
                top +
                    boxHeight >
                window.innerHeight -
                    screenMargin
            ) {

                top =
                    buttonRect.top -
                    boxHeight -
                    8;

            }


            box.style.position =
                "fixed";


            box.style.left =
                left +
                "px";


            box.style.top =
                top +
                "px";


            box.style.zIndex =
                "999999";


            const inputProject =
                box.querySelector(
                    ".new-project-name"
                );


            if (inputProject) {

                inputProject.focus();

            }


            const saveProject =
                box.querySelector(
                    ".save-project"
                );


            if (saveProject) {

                saveProject.onclick =
                    function () {

                        const name =
                            inputProject
                                ? inputProject.value.trim()
                                : "";


                        if (
                            name !==
                            ""
                        ) {

                            createProject(
                                name
                            );

                        }


                        box.remove();

                    };

            }


            const cancelProject =
                box.querySelector(
                    ".cancel-project"
                );


            if (cancelProject) {

                cancelProject.onclick =
                    function () {

                        box.remove();

                    };

            }


            box.onclick =
                function (event) {

                    event.stopPropagation();

                };

        };

}





// =====================================================
// Render Sidebar Chats
// =====================================================

function renderSidebarChats() {

    const list =
        document.getElementById(
            "new-chat-list"
        );


    if (!list)
        return;


    list.innerHTML =
        "";


    if (
        chats.length ===
        0
    ) {

        list.innerHTML = `
            <div class="empty-chat">
                لا توجد محادثات
            </div>
        `;

        return;

    }


    chats
        .slice(
            0,
            8
        )
        .forEach(
            function (
                chat
            ) {

                const item =
                    document.createElement(
                        "div"
                    );


                item.className =
                    "recent-chat-item";


                item.innerHTML = `
                    <span class="chat-title">
                        ${chatIcon}
                        ${chat.title}
                    </span>
                `;


                item.onclick =
                    function (e) {

                        e.stopPropagation();


                        currentChat =
                            chat;


                        // ==================================
                        // المحادثة العامة لا تحمل سياق مستند
                        // ==================================

                        if (
                            !chat.projectId
                        ) {

                            setCurrentDocument(
                                null
                            );

                            researchScope =
                                null;

                        }


                        currentCitationSources =
                            [];


                        renderChat();


                        if (projectsPopup) {

                            projectsPopup.classList.remove(
                                "open"
                            );

                        }

                    };


                list.appendChild(
                    item
                );

            }
        );

}




// =====================================================
// Recent Chats Popup
// =====================================================

function renderRecentChats() {

    if (
        !recentChatList
    ) {

        return;

    }


    // =====================================================
    // تنظيف القائمة
    // =====================================================

    recentChatList.innerHTML = "";


    // =====================================================
    // إعداد التمرير
    // =====================================================

    recentChatList.style.maxHeight =
        "420px";

    recentChatList.style.overflowY =
        "auto";

    recentChatList.style.overflowX =
        "hidden";


    // =====================================================
    // التحقق من وجود محادثات
    // =====================================================

    if (
        !Array.isArray(chats) ||
        chats.length === 0
    ) {

        recentChatList.innerHTML =
            "<div class='empty-chat'>لا توجد محادثات</div>";

        return;

    }


    // =====================================================
    // التأكد من وجود معرف لكل محادثة
    // =====================================================

    chats.forEach(
        function (
            chat,
            index
        ) {

            if (
                chat &&
                !chat.id
            ) {

                chat.id =
                    "chat_" +
                    Date.now() +
                    "_" +
                    index +
                    "_" +
                    Math.random()
                        .toString(36)
                        .substring(2, 9);

            }

        }
    );


    // =====================================================
    // حفظ المحادثات
    // =====================================================

    function persistChats() {

        try {

            if (
                typeof saveChats ===
                "function"
            ) {

                saveChats();

            }

        }
        catch (
            error
        ) {

            console.warn(
                "تعذر حفظ المحادثات بواسطة saveChats:",
                error
            );

        }

    }


    // =====================================================
    // إنشاء نافذة حوار عامة
    // =====================================================

    function createChatDialog(
        type,
        chat,
        onDone
    ) {

        // -------------------------------------------------
        // إزالة أي نافذة قديمة
        // -------------------------------------------------

        const oldDialog =
            document.getElementById(
                "chat-management-dialog"
            );

        if (
            oldDialog
        ) {

            oldDialog.remove();

        }


        // -------------------------------------------------
        // الخلفية
        // -------------------------------------------------

        const overlay =
            document.createElement(
                "div"
            );


        overlay.id =
            "chat-management-dialog";


        overlay.style.position =
            "fixed";

        overlay.style.inset =
            "0";

        overlay.style.background =
            "rgba(0,0,0,0.28)";

        overlay.style.display =
            "flex";

        overlay.style.alignItems =
            "center";

        overlay.style.justifyContent =
            "center";

        overlay.style.zIndex =
            "99999999";

        overlay.style.direction =
            "rtl";


        // -------------------------------------------------
        // صندوق الحوار
        // -------------------------------------------------

        const dialog =
            document.createElement(
                "div"
            );


        dialog.style.width =
            "300px";

        dialog.style.maxWidth =
            "calc(100vw - 30px)";

        dialog.style.background =
            "#ffffff";

        dialog.style.border =
            "1px solid #dddddd";

        dialog.style.borderRadius =
            "12px";

        dialog.style.padding =
            "18px";

        dialog.style.boxSizing =
            "border-box";

        dialog.style.boxShadow =
            "0 10px 35px rgba(0,0,0,0.20)";

        dialog.style.textAlign =
            "right";


        // -------------------------------------------------
        // العنوان
        // -------------------------------------------------

        const title =
            document.createElement(
                "div"
            );


        title.style.fontSize =
            "14px";

        title.style.fontWeight =
            "600";

        title.style.color =
            "#222";

        title.style.marginBottom =
            "12px";


        title.textContent =
            type === "rename"
                ? "إعادة تسمية المحادثة"
                : type === "delete"
                    ? "حذف المحادثة"
                    : "حذف جميع المحادثات";


        dialog.appendChild(
            title
        );


        // =================================================
        // إعادة التسمية
        // =================================================

        if (
            type ===
            "rename"
        ) {

            const input =
                document.createElement(
                    "input"
                );


            input.type =
                "text";


            input.value =
                String(
                    chat?.title ||
                    "محادثة جديدة"
                );


            input.style.width =
                "100%";

            input.style.height =
                "38px";

            input.style.padding =
                "7px 9px";

            input.style.boxSizing =
                "border-box";

            input.style.border =
                "1px solid #d5d5d5";

            input.style.borderRadius =
                "7px";

            input.style.outline =
                "none";

            input.style.fontSize =
                "13px";

            input.style.direction =
                "rtl";

            input.style.textAlign =
                "right";


            input.addEventListener(
                "focus",
                function () {

                    input.style.borderColor =
                        "#999";

                }
            );


            const buttons =
                document.createElement(
                    "div"
                );


            buttons.style.display =
                "flex";

            buttons.style.gap =
                "8px";

            buttons.style.marginTop =
                "14px";


            const saveButton =
                document.createElement(
                    "button"
                );


            saveButton.type =
                "button";

            saveButton.textContent =
                "حفظ";


            saveButton.style.flex =
                "1";

            saveButton.style.height =
                "36px";

            saveButton.style.border =
                "none";

            saveButton.style.borderRadius =
                "7px";

            saveButton.style.background =
                "#222";

            saveButton.style.color =
                "#fff";

            saveButton.style.cursor =
                "pointer";

            saveButton.style.fontSize =
                "12px";


            const cancelButton =
                document.createElement(
                    "button"
                );


            cancelButton.type =
                "button";

            cancelButton.textContent =
                "إلغاء";


            cancelButton.style.flex =
                "1";

            cancelButton.style.height =
                "36px";

            cancelButton.style.border =
                "none";

            cancelButton.style.borderRadius =
                "7px";

            cancelButton.style.background =
                "#eeeeee";

            cancelButton.style.color =
                "#333";

            cancelButton.style.cursor =
                "pointer";

            cancelButton.style.fontSize =
                "12px";


            function closeDialog() {

                overlay.remove();

            }


            cancelButton.addEventListener(
                "click",
                function () {

                    closeDialog();

                }
            );


            saveButton.addEventListener(
                "click",
                function () {

                    const newTitle =
                        String(
                            input.value ||
                            ""
                        ).trim();


                    if (
                        !newTitle
                    ) {

                        input.focus();

                        return;

                    }


                    chat.title =
                        newTitle;


                    if (
                        currentChat &&
                        String(
                            currentChat.id
                        ) ===
                        String(
                            chat.id
                        )
                    ) {

                        currentChat.title =
                            newTitle;

                    }


                    persistChats();


                    closeDialog();


                    renderRecentChats();


                    if (
                        typeof onDone ===
                        "function"
                    ) {

                        onDone();

                    }

                }
            );


            buttons.appendChild(
                saveButton
            );

            buttons.appendChild(
                cancelButton
            );


            dialog.appendChild(
                input
            );

            dialog.appendChild(
                buttons
            );


            overlay.appendChild(
                dialog
            );


            document.body.appendChild(
                overlay
            );


            input.focus();

            input.select();


            input.addEventListener(
                "keydown",
                function (
                    event
                ) {

                    if (
                        event.key ===
                        "Enter"
                    ) {

                        event.preventDefault();

                        saveButton.click();

                    }


                    if (
                        event.key ===
                        "Escape"
                    ) {

                        event.preventDefault();

                        cancelButton.click();

                    }

                }
            );


            return;

        }


        // =================================================
        // رسالة التأكيد
        // =================================================

        const message =
            document.createElement(
                "div"
            );


        message.style.fontSize =
            "13px";

        message.style.lineHeight =
            "1.7";

        message.style.color =
            "#555";

        message.style.marginBottom =
            "16px";


        if (
            type ===
            "delete"
        ) {

            message.textContent =
                `هل تريد حذف المحادثة «${
                    String(
                        chat?.title ||
                        "محادثة جديدة"
                    )
                }»؟`;

        }
        else {

            message.textContent =
                `هل تريد حذف جميع المحادثات (${chats.length})؟ لا يمكن التراجع عن هذا الإجراء.`;

        }


        dialog.appendChild(
            message
        );


        const buttons =
            document.createElement(
                "div"
            );


        buttons.style.display =
            "flex";

        buttons.style.gap =
            "8px";


        const confirmButton =
            document.createElement(
                "button"
            );


        confirmButton.type =
            "button";

        confirmButton.textContent =
            type === "delete"
                ? "حذف"
                : "حذف الكل";


        confirmButton.style.flex =
            "1";

        confirmButton.style.height =
            "36px";

        confirmButton.style.border =
            "none";

        confirmButton.style.borderRadius =
            "7px";

        confirmButton.style.background =
            "#d93025";

        confirmButton.style.color =
            "#fff";

        confirmButton.style.cursor =
            "pointer";

        confirmButton.style.fontSize =
            "12px";


        const cancelButton =
            document.createElement(
                "button"
            );


        cancelButton.type =
            "button";

        cancelButton.textContent =
            "إلغاء";


        cancelButton.style.flex =
            "1";

        cancelButton.style.height =
            "36px";

        cancelButton.style.border =
            "none";

        cancelButton.style.borderRadius =
            "7px";

        cancelButton.style.background =
            "#eeeeee";

        cancelButton.style.color =
            "#333";

        cancelButton.style.cursor =
            "pointer";

        cancelButton.style.fontSize =
            "12px";


        function closeDialog() {

            overlay.remove();

        }


        cancelButton.addEventListener(
            "click",
            function () {

                closeDialog();

            }
        );


        confirmButton.addEventListener(
            "click",
            function () {

                if (
                    type ===
                    "delete"
                ) {

                    const chatId =
                        String(
                            chat.id
                        );


                    chats =
                        chats.filter(
                            function (
                                item
                            ) {

                                if (
                                    !item
                                ) {

                                    return false;

                                }


                                return String(
                                    item.id
                                ) !==
                                chatId;

                            }
                        );


                    if (
                        currentChat &&
                        String(
                            currentChat.id
                        ) ===
                        chatId
                    ) {

                        currentChat =
                            null;


                        renderChat();

                    }

                }
                else {

                    chats =
                        [];


                    currentChat =
                        null;


                    renderChat();

                }


                persistChats();


                closeDialog();


                renderRecentChats();


                if (
                    typeof onDone ===
                    "function"
                ) {

                    onDone();

                }

            }
        );


        buttons.appendChild(
            confirmButton
        );

        buttons.appendChild(
            cancelButton
        );


        dialog.appendChild(
            buttons
        );


        overlay.appendChild(
            dialog
        );


        document.body.appendChild(
            overlay
        );

    }


    // =====================================================
    // شريط أدوات القائمة
    // =====================================================

    const toolbar =
        document.createElement(
            "div"
        );


    toolbar.className =
        "recent-chat-toolbar";


    const toolbarTitle =
        document.createElement(
            "span"
        );


    toolbarTitle.textContent =
        `المحادثات (${chats.length})`;


    const deleteAllButton =
        document.createElement(
            "button"
        );


    deleteAllButton.type =
        "button";


    deleteAllButton.className =
        "recent-chat-delete-selected";


    deleteAllButton.textContent =
        "حذف الكل";


    deleteAllButton.addEventListener(
        "click",
        function (
            event
        ) {

            event.preventDefault();

            event.stopPropagation();


            if (
                !Array.isArray(chats) ||
                chats.length === 0
            ) {

                return;

            }


            createChatDialog(
                "deleteAll",
                null
            );

        }
    );


    toolbar.appendChild(
        toolbarTitle
    );


    toolbar.appendChild(
        deleteAllButton
    );


    recentChatList.appendChild(
        toolbar
    );


    // =====================================================
    // حاوية المحادثات
    // =====================================================

    const chatsContainer =
        document.createElement(
            "div"
        );


    chatsContainer.className =
        "recent-chats-container";


    recentChatList.appendChild(
        chatsContainer
    );


    // =====================================================
    // عرض جميع المحادثات
    // =====================================================

    chats.forEach(
        function (
            chat
        ) {

            if (
                !chat
            ) {

                return;

            }


            const item =
                document.createElement(
                    "div"
                );


            item.className =
                "recent-chat-item";


            item.dataset.chatId =
                String(
                    chat.id
                );


            // =================================================
            // زر اسم المحادثة
            // =================================================

            const titleButton =
                document.createElement(
                    "button"
                );


            titleButton.type =
                "button";


            titleButton.className =
                "recent-chat-title-btn";


            const icon =
                document.createElement(
                    "span"
                );


            icon.innerHTML =
                chatIcon;


            const titleText =
                document.createElement(
                    "span"
                );


            titleText.className =
                "recent-chat-title-text";


            titleText.textContent =
                String(
                    chat.title ||
                    "محادثة جديدة"
                );


            titleButton.appendChild(
                icon
            );


            titleButton.appendChild(
                titleText
            );


            // =================================================
            // فتح المحادثة
            // =================================================

            titleButton.addEventListener(
                "click",
                function (
                    event
                ) {

                    event.preventDefault();

                    event.stopPropagation();


                    currentChat =
                        chat;


                    renderChat();


                    if (
                        chatPopup
                    ) {

                        chatPopup.classList.remove(
                            "open"
                        );

                    }

                }
            );


            // =================================================
            // زر الثلاث نقاط
            // =================================================

            const menuButton =
                document.createElement(
                    "button"
                );


            menuButton.type =
                "button";


            menuButton.className =
                "recent-chat-menu-btn";


            menuButton.textContent =
                "⋮";


            menuButton.title =
                "خيارات المحادثة";


            // =================================================
            // قائمة الخيارات
            // =================================================

            const menu =
                document.createElement(
                    "div"
                );


            menu.className =
                "recent-chat-menu";


            // -----------------------------------------------
            // إعادة التسمية
            // -----------------------------------------------

            const renameOption =
                document.createElement(
                    "button"
                );


            renameOption.type =
                "button";


            renameOption.textContent =
                "إعادة التسمية";


            renameOption.addEventListener(
                "click",
                function (
                    event
                ) {

                    event.preventDefault();

                    event.stopPropagation();


                    menu.classList.remove(
                        "open"
                    );


                    createChatDialog(
                        "rename",
                        chat
                    );

                }
            );


            // -----------------------------------------------
            // حذف
            // -----------------------------------------------

            const deleteOption =
                document.createElement(
                    "button"
                );


            deleteOption.type =
                "button";


            deleteOption.textContent =
                "حذف";


            deleteOption.className =
                "recent-chat-delete-option";


            deleteOption.addEventListener(
                "click",
                function (
                    event
                ) {

                    event.preventDefault();

                    event.stopPropagation();


                    menu.classList.remove(
                        "open"
                    );


                    createChatDialog(
                        "delete",
                        chat
                    );

                }
            );


            menu.appendChild(
                renameOption
            );


            menu.appendChild(
                deleteOption
            );


            // =================================================
            // فتح قائمة الخيارات مع اختيار الاتجاه تلقائيًا
            // =================================================

            menuButton.addEventListener(
                "click",
                function (
                    event
                ) {

                    event.preventDefault();
                    event.stopPropagation();


                    // ---------------------------------------------
                    // إغلاق القوائم الأخرى
                    // ---------------------------------------------

                    document
                        .querySelectorAll(
                            ".recent-chat-menu.open"
                        )
                        .forEach(
                            function (
                                openMenu
                            ) {

                                openMenu.classList.remove(
                                    "open"
                                );

                                openMenu.classList.remove(
                                    "open-up"
                                );

                            }
                        );


                    // ---------------------------------------------
                    // إذا كانت مفتوحة: أغلقها
                    // ---------------------------------------------

                    if (
                        menu.classList.contains(
                            "open"
                        )
                    ) {

                        menu.classList.remove(
                            "open"
                        );

                        menu.classList.remove(
                            "open-up"
                        );

                        return;

                    }


                    // ---------------------------------------------
                    // نفتحها مؤقتًا لقياس حجمها
                    // ---------------------------------------------

                    menu.style.visibility =
                        "hidden";

                    menu.style.display =
                        "block";

                    menu.classList.add(
                        "open"
                    );


                    const itemRect =
                        item.getBoundingClientRect();


                    const menuRect =
                        menu.getBoundingClientRect();


                    const listRect =
                        recentChatList.getBoundingClientRect();


                    // المساحة أسفل العنصر
                    const spaceBelow =
                        listRect.bottom -
                        itemRect.bottom;


                    // المساحة أعلى العنصر
                    const spaceAbove =
                        itemRect.top -
                        listRect.top;


                    // ---------------------------------------------
                    // تحديد الاتجاه
                    // ---------------------------------------------

                    if (
                        spaceBelow <
                        menuRect.height + 8 &&
                        spaceAbove >
                        menuRect.height + 8
                    ) {

                        menu.classList.add(
                            "open-up"
                        );

                    }
                    else {

                        menu.classList.remove(
                            "open-up"
                        );

                    }


                    // ---------------------------------------------
                    // إعادة الوضع الطبيعي
                    // ---------------------------------------------

                    menu.style.display =
                        "";

                    menu.style.visibility =
                        "";

                }
            );


            // =================================================
            // بناء العنصر
            // =================================================

            item.appendChild(
                titleButton
            );


            item.appendChild(
                menuButton
            );


            item.appendChild(
                menu
            );


            chatsContainer.appendChild(
                item
            );

        }
    );


    // =====================================================
    // إغلاق قوائم الثلاث نقاط عند الضغط خارجها
    // =====================================================

    if (
        !renderRecentChats._outsideHandlerInstalled
    ) {

        document.addEventListener(
            "click",
            function () {

                document
                    .querySelectorAll(
                        ".recent-chat-menu.open"
                    )
                    .forEach(
                        function (
                            menu
                        ) {

                            menu.classList.remove(
                                "open"
                            );

                        }
                    );

            }
        );


        renderRecentChats._outsideHandlerInstalled =
            true;

    }

}


// =====================================================
// Chat Button
// =====================================================

if (chatBtn) {

    chatBtn.onclick =
        function (e) {

            e.stopPropagation();


            if (!chatPopup)
                return;


            if (projectsPopup) {

                projectsPopup.classList.remove(
                    "open"
                );

            }


            if (searchPopup) {

                searchPopup.classList.remove(
                    "open"
                );

            }


            if (settingsWindow) {

                settingsWindow.classList.remove(
                    "open"
                );

            }


            if (
                chatPopup.classList.contains(
                    "open"
                )
            ) {

                chatPopup.classList.remove(
                    "open"
                );


                return;

            }


            


            chatPopup.classList.add(
                "open"
            );

        };

}


// =====================================================
// New Chat Button
// =====================================================

if (newChatBtn) {

    newChatBtn.onclick =
        function (e) {

            e.stopPropagation();


            if (projectsPopup) {

                projectsPopup.classList.remove(
                    "open"
                );

            }


            if (chatPopup) {

                chatPopup.classList.remove(
                    "open"
                );

            }


            if (searchPopup) {

                searchPopup.classList.remove(
                    "open"
                );

            }


            if (settingsWindow) {

                settingsWindow.classList.remove(
                    "open"
                );

            }


            createNewChat();

        };

}


// =====================================================
// Search Button
// البحث الحالي في أسماء المحادثات
// =====================================================

if (searchBtn) {

    searchBtn.onclick =
        function (e) {

            e.stopPropagation();


            if (!searchPopup)
                return;


            if (projectsPopup) {

                projectsPopup.classList.remove(
                    "open"
                );

            }


            if (chatPopup) {

                chatPopup.classList.remove(
                    "open"
                );

            }


            if (settingsWindow) {

                settingsWindow.classList.remove(
                    "open"
                );

            }


            searchPopup.classList.toggle(
                "open"
            );


            if (
                searchPopup.classList.contains(
                    "open"
                ) &&
                searchInput
            ) {

                searchInput.focus();

            }

        };

}


// =====================================================
// Search Input
// البحث في عناوين المحادثات
// =====================================================

if (searchInput) {

    searchInput.oninput =
        function () {

            const keyword =
                searchInput.value
                    .trim()
                    .toLowerCase();


            if (!searchResults)
                return;


            searchResults.innerHTML =
                "";


            if (
                keyword ===
                ""
            ) {

                return;

            }


            chats.forEach(
                function (
                    chat
                ) {

                    const title =
                        String(
                            chat.title ||
                            ""
                        );


                    if (
                        title
                            .toLowerCase()
                            .includes(
                                keyword
                            )
                    ) {

                        const item =
                            document.createElement(
                                "div"
                            );


                        item.className =
                            "search-result-item";


                        item.innerHTML = `
                            <span class="chat-title">
                                ${chatIcon}
                                ${title}
                            </span>
                        `;


                        item.onclick =
                            function () {

                                currentChat =
                                    chat;


                                renderChat();


                                if (
                                    searchPopup
                                ) {

                                    searchPopup.classList.remove(
                                        "open"
                                    );

                                }


                                searchInput.value =
                                    "";


                                searchResults.innerHTML =
                                    "";

                            };


                        searchResults.appendChild(
                            item
                        );

                    }

                }
            );

        };

}
// ======================================
// Word AI Assistant
// PART 10 / 10
// Initialization + Diagnostics + Sidebar Pin
// ======================================


// =====================================================
// Test Current Document Index
// اختبار جاهزية مستند Orama الحالي
// =====================================================

window.testCurrentDocumentIndex =
    async function () {

    if (!currentDocument) {

        console.warn(
            "لا يوجد مستند نشط."
        );

        return null;

    }


    try {

        const structureData =
            await ensureDocumentStructure(
                currentDocument
            );


        if (!structureData) {

            console.warn(
                "لا توجد بنية محفوظة للمستند."
            );

            return null;

        }


        const db =
            await ensureOramaDocumentReady(
                currentDocument
            );


        if (!db) {

            console.warn(
                "تعذر تجهيز فهرس Orama."
            );

            return null;

        }


        const result =
            await searchIndexedDocument(
                currentDocument.id,
                "استصلاح",
                {
                    maxResults:
                        10
                }
            );


        console.log(
            "======================================"
        );

        console.log(
            "اختبار Orama للمستند الحالي"
        );

        console.log(
            "المستند:",
            currentDocument.name
        );

        console.log(
            "عدد الفقرات:",
            structureData.paragraphs
                ? structureData.paragraphs.length
                : 0
        );

        console.log(
            "عدد العناوين:",
            structureData.headings
                ? structureData.headings.length
                : 0
        );

        console.log(
            "عدد نتائج استصلاح:",
            result.count
        );

        console.log(
            "العائلات المطابقة:",
            result.matchedFamilies
        );

        console.log(
            "الكلمات المطابقة:",
            result.matchedTerms
        );

        console.log(
            "أول النتائج:",
            (
                result.results ||
                []
            ).slice(
                0,
                10
            )
        );

        console.log(
            "======================================"
        );


        return result;

    }
    catch (error) {

        console.error(
            "فشل اختبار المستند:",
            error
        );


        return null;

    }

}


// =====================================================
// Full Orama Diagnostic
// اختبار البحث في صيغ عائلة استصلاح
// =====================================================

window.testIstislahIndex =
    async function () {

        if (!currentDocument) {

            console.warn(
                "لا يوجد مستند نشط."
            );

            return null;

        }


        const testQueries = [

            "استصلاح",

            "الاستصلاح",

            "بالاستصلاح",

            "استصلاحيا"

        ];


        const results =
            [];


        console.log(
            "======================================"
        );

        console.log(
            "اختبار عائلة استصلاح مع Orama"
        );

        console.log(
            "المستند:",
            currentDocument.name
        );

        console.log(
            "======================================"
        );


        for (
            let i = 0;
            i < testQueries.length;
            i++
        ) {

            const query =
                testQueries[i];


            try {

                const result =
                    await searchIndexedDocument(
                        currentDocument.id,
                        query,
                        {
                            maxResults:
                                10
                        }
                    );


                const item = {

                    query:
                        query,

                    count:
                        result.count,

                    matchedTerms:
                        result.matchedTerms,

                    matchedFamilies:
                        result.matchedFamilies,

                    results:
                        (
                            result.results ||
                            []
                        ).slice(
                            0,
                            3
                        )

                };


                results.push(
                    item
                );


                console.log(
                    "الاستعلام:",
                    query
                );

                console.log(
                    "عدد النتائج:",
                    result.count
                );

                console.log(
                    "العائلات:",
                    result.matchedFamilies
                );

                console.log(
                    "أول النتائج:",
                    result.results.slice(
                        0,
                        3
                    )
                );

                console.log(
                    "--------------------------------------"
                );

            }
            catch (error) {

                console.error(
                    "فشل الاستعلام:",
                    query,
                    error
                );

            }

        }


        return results;

    };


// =====================================================
// Initialization
// التهيئة النهائية للتطبيق
// =====================================================


renderProjects();

renderSidebarChats();

renderRecentChats();

renderChat();

loadSettings();


// =====================================================
// Initial State
// =====================================================

if (currentProject) {

    renderProjects();

}


if (currentChat) {

    renderChat();

}


// =====================================================
// Unified MCP Chat Bridge
// يربط بحث المصادر بسجل المحادثة العادية نفسه.
// =====================================================

function findMcpChat(chatId) {
    const wantedId = String(chatId || "");
    if (!wantedId) return null;

    if (currentChat && String(currentChat.id) === wantedId) {
        return currentChat;
    }

    return chats.find(function (chat) {
        return chat && String(chat.id) === wantedId;
    }) || null;
}

function appendMcpUserMessage(text) {
    const prompt = String(text || "").trim();
    if (!prompt) return "";

    if (!currentChat) {
        createNewChat();
    }

    if (!currentChat) return "";

    if (currentChat.isTemporary) {
        finalizeCurrentChat(prompt);
    }

    addUserMessage(currentChat, prompt);
    renderChat();
    renderSidebarChats();
    renderRecentChats();

    return String(currentChat.id);
}

function getMcpChatMessages(chatId) {
    const chat = findMcpChat(chatId);
    if (!chat || !Array.isArray(chat.messages)) return [];

    return chat.messages
        .filter(function (message) {
            return message && typeof message.text === "string";
        })
        .map(function (message) {
            return {
                role: message.role === "ai" ? "assistant" : "user",
                text: String(message.text || "")
            };
        });
}

function appendMcpAssistantMessage(chatId, text, metadata) {
    const chat = findMcpChat(chatId);
    if (!chat || !Array.isArray(chats) ||
        !chats.some(function (item) {
            return item && String(item.id) === String(chat.id);
        })) {
        return false;
    }

    const details = metadata && typeof metadata === "object" ? metadata : {};
    const sources = Array.isArray(details.sources)
        ? details.sources.filter(function (source) {
            return source && typeof source === "object";
        }).map(function (source) {
            return {
                server: String(source.server || ""),
                label: String(source.label || ""),
                tool: String(source.tool || "")
            };
        })
        : [];

    chat.messages.push({
        role: "ai",
        text: String(text || ""),
        citationSources: [],
        mcpSources: sources,
        mcpProvider: String(details.provider || ""),
        mcpModel: String(details.model || ""),
        mcpError: details.isError === true,
        documentRevision: details.documentRevision && typeof details.documentRevision === "object"
            ? { ...details.documentRevision }
            : null,
        createdAt: new Date().toISOString()
    });

    chat.updatedAt = new Date().toISOString();
    saveChat(chat);

    if (currentChat && String(currentChat.id) === String(chat.id)) {
        renderChat();
    }

    renderSidebarChats();
    renderRecentChats();
    return true;
}

function addMcpPendingMessage(chatId, text) {
    if (!currentChat || String(currentChat.id) !== String(chatId) || !chatArea) {
        return null;
    }

    const pending = document.createElement("div");
    pending.className = "message ai-message mcp-research-pending";
    pending.textContent = String(text || "جارٍ البحث في المصادر…");
    pending.style.whiteSpace = "pre-wrap";
    chatArea.appendChild(pending);
    chatArea.scrollTop = chatArea.scrollHeight;
    return pending;
}

function updateMcpPendingMessage(pending, text) {
    if (!pending || !pending.parentNode) return false;
    pending.textContent = String(text || "جارٍ البحث في المصادر…");
    pending.style.whiteSpace = "pre-wrap";
    if (chatArea) chatArea.scrollTop = chatArea.scrollHeight;
    return true;
}

function removeMcpPendingMessage(pending) {
    if (pending && pending.parentNode) {
        pending.parentNode.removeChild(pending);
    }
}

async function importLegacyMcpThread(record) {
    const legacyKey = "AR_MCP_RESEARCH_THREAD";
    const migrationKey = "AR_MCP_RESEARCH_THREAD_MIGRATED";

    try {
        if (localStorage.getItem(migrationKey) === "true") {
            localStorage.removeItem(legacyKey);
            return true;
        }

        const messages = record && Array.isArray(record.messages)
            ? record.messages.filter(function (message) {
                return message &&
                    (message.role === "user" || message.role === "assistant") &&
                    typeof message.text === "string";
            }).slice(-60)
            : [];

        if (!messages.length) {
            localStorage.setItem(migrationKey, "true");
            localStorage.removeItem(legacyKey);
            return true;
        }

        const firstUserMessage = messages.find(function (message) {
            return message.role === "user";
        });
        const now = new Date().toISOString();
        const legacyChat = {
            id: "mcp-legacy-source-thread",
            title: String(firstUserMessage && firstUserMessage.text || "بحث سابق في المصادر").trim().slice(0, 30),
            messages: messages.map(function (message) {
                const sources = Array.isArray(message.sources)
                    ? message.sources.filter(function (source) {
                        return source && typeof source === "object";
                    }).map(function (source) {
                        return {
                            server: String(source.server || ""),
                            label: String(source.label || ""),
                            tool: String(source.tool || "")
                        };
                    })
                    : [];

                return {
                    role: message.role === "assistant" ? "ai" : "user",
                    text: String(message.text || ""),
                    citationSources: [],
                    mcpSources: sources,
                    mcpProvider: String(message.provider || ""),
                    mcpModel: String(message.model || ""),
                    createdAt: (function () {
                        const timestamp = Number(message.createdAt) || Date.parse(message.createdAt);
                        return Number.isFinite(timestamp) && timestamp > 0
                            ? new Date(timestamp).toISOString()
                            : now;
                    })()
                };
            }),
            isTemporary: false,
            projectId: null,
            createdAt: now,
            updatedAt: now
        };

        const existingIndex = chats.findIndex(function (chat) {
            return chat && String(chat.id) === legacyChat.id;
        });

        if (existingIndex >= 0) {
            chats[existingIndex] = legacyChat;
        } else {
            chats.unshift(legacyChat);
        }

        await saveChatsToIndexedDB(chats);
        localStorage.setItem(migrationKey, "true");
        localStorage.removeItem(legacyKey);
        renderSidebarChats();
        renderRecentChats();
        return true;
    } catch (error) {
        console.warn("تعذر ترحيل محادثة المصادر القديمة إلى سجل المحادثات:", error);
        return false;
    }
}

window.WordAIChatBridge = Object.freeze({
    ready: true,
    getCurrentChatId: function () {
        return currentChat ? String(currentChat.id || "") : "";
    },
    appendUserMessage: appendMcpUserMessage,
    getMessages: getMcpChatMessages,
    appendAssistantMessage: appendMcpAssistantMessage,
    addPendingMessage: addMcpPendingMessage,
    updatePendingMessage: updateMcpPendingMessage,
    removePendingMessage: removeMcpPendingMessage,
    importLegacyThread: importLegacyMcpThread
});

window.dispatchEvent(new Event("word-ai-chat-ready"));


// =====================================================
// End Office.onReady
// الإغلاق الصحيح هنا
// =====================================================

});


// =====================================================
// Sidebar Pin
// خارج Office.onReady
// =====================================================

const sidebar =
    document.querySelector(
        ".sidebar"
    );


const pinSidebar =
    document.getElementById(
        "pin-sidebar"
    );


if (
    pinSidebar &&
    sidebar
) {

    let sidebarPinned =
        localStorage.getItem(
            "sidebarPinned"
        ) ===
        "true";


    // ==================================
    // استعادة حالة التثبيت
    // ==================================

    if (sidebarPinned) {

        sidebar.classList.add(
            "pinned"
        );


        pinSidebar.classList.add(
            "pinned"
        );


        document.body.classList.add(
            "sidebar-is-pinned"
        );

    }


    // ==================================
    // زر التثبيت
    // ==================================

    pinSidebar.addEventListener(
        "click",
        function (e) {

            e.preventDefault();
            e.stopPropagation();


            sidebarPinned =
                !sidebarPinned;


            sidebar.classList.toggle(
                "pinned",
                sidebarPinned
            );


            pinSidebar.classList.toggle(
                "pinned",
                sidebarPinned
            );


            document.body.classList.toggle(
                "sidebar-is-pinned",
                sidebarPinned
            );


            localStorage.setItem(
                "sidebarPinned",
                sidebarPinned
                    ? "true"
                    : "false"
            );

        }
    );

}


// =====================================================
// Global Error Diagnostics
// تشخيص الأخطاء غير المعالجة
// =====================================================

window.addEventListener(
    "unhandledrejection",
    function (
        event
    ) {

        console.error(
            "Unhandled Promise Rejection:",
            event.reason
        );

    }
);


window.addEventListener(
    "error",
    function (
        event
    ) {

        console.error(
            "Global JavaScript Error:",
            event.error ||
            event.message
        );

    }
);


// =====================================================
// Final App Marker
// =====================================================

console.log(
    "✓ تم تحميل taskpane.js بالكامل."
);
