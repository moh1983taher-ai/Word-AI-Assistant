// ======================================
require("./orama-runtime");
const CitationWorkflow = require("./citation-workflow");

// Word AI Assistant
// Main Application Controller
// PART 1
// Ø§Ù„ØªØ®Ø²ÙŠÙ† + Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª + Ø¨Ù†ÙŠØ© Ø§Ù„Ù…Ø³ØªÙ†Ø¯
// ======================================

// ======================================
// Application State
// ÙŠØ¬Ø¨ Ø£Ù† ÙŠÙƒÙˆÙ† Ø®Ø§Ø±Ø¬ Office.onReady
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
// Ø§Ù„ØªØ®Ø²ÙŠÙ† Ø§Ù„Ù…ÙˆØ³Ø¹ Ù„Ù„Ù…Ø­Ø§Ø¯Ø«Ø§Øª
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
    // Ø¥Ø°Ø§ ÙƒØ§Ù†Øª IndexedDB ØªØ­ØªÙˆÙŠ Ø¹Ù„Ù‰ Ø§Ù„Ù…Ø­Ø§Ø¯Ø«Ø§Øª
    // ÙÙ„Ø§ Ù†Ø¹ÙŠØ¯ Ø§Ù„ØªØ±Ø­ÙŠÙ„ Ù…Ù† localStorage.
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
            "ØªØ¹Ø°Ø± Ù‚Ø±Ø§Ø¡Ø© Ø§Ù„Ù…Ø­Ø§Ø¯Ø«Ø§Øª Ø§Ù„Ù‚Ø¯ÙŠÙ…Ø©:",
            error
        );

    }


    // ==========================================
    // Ø­ÙØ¸ Ø§Ù„Ù†Ø³Ø®Ø© Ø§Ù„Ù‚Ø¯ÙŠÙ…Ø© ÙÙŠ IndexedDB
    // ==========================================

    await saveChatsToIndexedDB(
        oldChats
    );


    console.log(
        "ØªÙ… ØªØ±Ø­ÙŠÙ„ Ø§Ù„Ù…Ø­Ø§Ø¯Ø«Ø§Øª Ø¥Ù„Ù‰ IndexedDB:",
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

    setReferencesHeader("Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹", "Ù…Ø¹Ø§Ù„Ø¬Ø© Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª ÙˆØ§Ù„Ù…Ø´Ø§Ø±ÙŠØ¹");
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
                ? " â€” " + currentProject.name
                : "";

        setReferencesHeader(
            "Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹",
            "Ø­Ø¯Ø¯ Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø±Ø§Ø¯ Ù…Ø¹Ø§Ù„Ø¬Ø© Ù…Ø±Ø§Ø¬Ø¹Ù‡Ø§" + projectName
        );
        return;
    }

    setReferencesHeader(
        "Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…ÙØªÙˆØ­ Ø­Ø§Ù„ÙŠÙ‹Ø§ ÙÙŠ Word",
        "Ø§Ø®ØªØ± Ø§Ù„Ù…Ø¹Ø§Ù„Ø¬Ø© Ø§Ù„ØªÙŠ ØªØ±ÙŠØ¯ ØªÙ†ÙÙŠØ°Ù‡Ø§"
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
// ØªØ«Ø¨ÙŠØª Ù…ÙˆØ¶Ø¹ Ø²Ø± Ø§Ù„Ø´Ø±ÙŠØ· Ø§Ù„Ø¬Ø§Ù†Ø¨ÙŠ Ø§Ù„Ø£ØµÙ„ÙŠ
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
                    "Ù…Ø´Ø±ÙˆØ¹ Ø¬Ø¯ÙŠØ¯",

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
// Ø°Ø§ÙƒØ±Ø© Ù…Ø­Ø±Ùƒ Ø§Ù„Ø¨Ø­Ø« Ø§Ù„Ø¬Ø¯ÙŠØ¯
// ======================================

let oramaRetrievalDb =
    null;

let oramaRetrievalCacheKey =
    "";


// ======================================
// Orama Document Cache
// ÙÙ‡Ø±Ø³ Orama Ù„Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ø­Ø§Ù„ÙŠ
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
// Ù…Ù‡Ù…: ØªØºÙŠÙŠØ±Ù‡ ÙŠØ¬Ø¨Ø± Orama Ø¹Ù„Ù‰
// Ø¥Ø¹Ø§Ø¯Ø© Ø¨Ù†Ø§Ø¡ Ø§Ù„ÙÙ‡Ø±Ø³ Ø¹Ù†Ø¯ Ø§Ù„Ø­Ø§Ø¬Ø©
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
                .join("ØŒ ");

        case "title-author-first":

            return [
                title,
                includeAuthor
                    ? author
                    : ""
            ]
                .filter(Boolean)
                .join("ØŒ ");

        case "author-title":

        default:

            return [
                author,
                title
            ]
                .filter(Boolean)
                .join("ØŒ ");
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
// Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù†Øµ Ù…Ù† Ù…Ø³ØªÙ†Ø¯ Word Ù…Ø­ÙÙˆØ¸ ÙÙŠ Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹
// =====================================================

// =====================================================
// Ù‚Ø±Ø§Ø¡Ø© Ù…ØµØ§Ø¯Ø± Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ù…Ù† Ù…Ù„Ù Word Ù…Ø­ÙÙˆØ¸ ÙÙŠ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹
// Ø§Ù„Ù…ØªÙ† + Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø³ÙÙ„ÙŠØ© + Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø®ØªØ§Ù…ÙŠØ©
// =====================================================

async function extractReferenceSourcesFromProjectDocument(
    file
) {

    if (
        !file
    ) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù…Ù„Ù Ø§Ù„Ù…Ø³ØªÙ†Ø¯."
        );

    }


    const zip =
        await JSZip.loadAsync(
            file
        );


    // =====================================================
    // Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù†Øµ Ù…Ù† XML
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
                "ØªØ¹Ø°Ø± Ù‚Ø±Ø§Ø¡Ø© Ø¨Ù†ÙŠØ© Ù…Ø³ØªÙ†Ø¯ Word."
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
    // Ø§Ù„Ù…ØªÙ†
    // =====================================================

    const documentEntry =
        zip.file(
            "word/document.xml"
        );


    if (
        !documentEntry
    ) {

        throw new Error(
            "ØªØ¹Ø°Ø± Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù…ØªÙ† Ù…Ø³ØªÙ†Ø¯ Word."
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
    // Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø³ÙÙ„ÙŠØ©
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
                "ØªØ¹Ø°Ø± Ù‚Ø±Ø§Ø¡Ø© " +
                (
                    noteType ===
                    "footnote"
                        ? "Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø³ÙÙ„ÙŠØ©."
                        : "Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø®ØªØ§Ù…ÙŠØ©."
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
                // ØªØ¬Ø§Ù‡Ù„ Ø¹Ù†Ø§ØµØ± Ø§Ù„ÙÙˆØ§ØµÙ„ Ø§Ù„Ø®Ø§ØµØ© Ø¨Ù€ Word
                // Ù…Ø«Ù„ separator Ùˆ continuationSeparator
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
        // ØªØ±ØªÙŠØ¨ Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø­Ø³Ø¨ Ø±Ù‚Ù…Ù‡Ø§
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

        // ØªÙ‚Ø¯ÙŠØ± Ø­Ø¬Ù… JSON Ø§Ù„ÙØ¹Ù„ÙŠ Ù„Ù„Ù…ÙˆØ§Ø¯ØŒ Ù„Ø§ Ø¹Ø¯Ø¯Ù‡Ø§ ÙˆØ­Ø¯Ù‡.
        const materialChars = JSON.stringify(material).length;

        if (materialChars > charLimit) {
            if (currentBatch.length) {
                batches.push(currentBatch);
                currentBatch = [];
                currentChars = 0;
            }

            // Ù„Ø§ Ù†Ø¬Ø²Ù‘Ø¦ Ø§Ù„Ù…Ø§Ø¯Ø© Ø§Ù„ÙˆØ§Ø­Ø¯Ø© ÙƒÙŠÙ„Ø§ Ù†ÙØµÙ„ Ø¥Ø­Ø§Ù„Ø© Ø¹Ù† Ù‡ÙˆÙŠØªÙ‡Ø§.
            // ØªÙØ±Ø³Ù„ Ù…Ù†ÙØ±Ø¯Ø©ØŒ ÙˆÙŠÙÙ…Ù†Ø¹ Ø§Ø¹ØªÙ…Ø§Ø¯ Ø£ÙŠ Ø±Ø¯ Ù…Ø¨ØªÙˆØ±.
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
                    âš  ÙŠØ¬Ø¨ Ø§Ø®ØªÙŠØ§Ø± Ù…Ø´Ø±ÙˆØ¹ Ø£ÙˆÙ„Ù‹Ø§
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
                    Ù„Ø§ ØªÙˆØ¬Ø¯ Ù…Ø³ØªÙ†Ø¯Ø§Øª ÙÙŠ Ù‡Ø°Ø§ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹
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
                    ØªØ­Ø¯ÙŠØ¯ Ø§Ù„ÙƒÙ„
                </button>

                <button
                    type="button"
                    id="clear-all-project-reference-documents">
                    Ø¥Ù„ØºØ§Ø¡ Ø§Ù„ØªØ­Ø¯ÙŠØ¯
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
                                                "Ù…Ø³ØªÙ†Ø¯ Ø¨Ù„Ø§ Ø§Ø³Ù…"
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
                Ù†Ù…Ø· Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹
            </div>

            <div class="reference-style-row">

                <label>
                    Ø§Ù„ØªØ±ØªÙŠØ¨
                </label>

                <select id="project-reference-order-select">

                    <option value="appearance">
                        Ø­Ø³Ø¨ ØªØ±ØªÙŠØ¨ Ø§Ù„Ø¸Ù‡ÙˆØ±
                    </option>

                    <option value="author">
                        Ø­Ø³Ø¨ Ø§Ù„Ù…Ø¤Ù„Ù
                    </option>

                    <option value="title">
                        Ø­Ø³Ø¨ Ø¹Ù†ÙˆØ§Ù† Ø§Ù„ÙƒØªØ§Ø¨
                    </option>

                </select>

            </div>

            <div class="reference-style-row">
                <label>ØµÙŠØºØ© Ø¥Ø¯Ø±Ø§Ø¬ Ø§Ù„Ù…Ø¤Ù„Ù ÙˆØ§Ù„ÙƒØªØ§Ø¨</label>
                <select id="project-reference-format-select">
                    <option value="author-title">Ø§Ù„Ù…Ø¤Ù„ÙØŒ Ø§Ù„ÙƒØªØ§Ø¨</option>
                    <option value="title-author">Ø§Ù„ÙƒØªØ§Ø¨ØŒ Ø§Ù„Ù…Ø¤Ù„Ù</option>
                    <option value="reference-only">Ø¹Ù†ÙˆØ§Ù† Ø§Ù„ÙƒØªØ§Ø¨ ÙÙ‚Ø·</option>
                </select>
            </div>

            <div class="reference-style-row">

                <label>
                    Ø§Ù„Ù…Ø¤Ù„ÙÙˆÙ†
                </label>

                <label
                    class="reference-author-toggle"
                    for="project-reference-add-missing-authors">

                    <input
                        type="checkbox"
                        id="project-reference-add-missing-authors">

                    <span class="reference-author-toggle-text">
                        ØªÙ‚ØµÙ‘ÙŠ Ø£Ø³Ù…Ø§Ø¡ Ø§Ù„Ù…Ø¤Ù„ÙÙŠÙ†
                    </span>

                </label>

            </div>

        </div>

        <button
            type="button"
            id="analyze-project-references-btn"
            class="analyze-references-btn">

            Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹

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
                "Ø¬Ø§Ø±Ù Ù‚Ø±Ø§Ø¡Ø© Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª...";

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
                title: "Ù‚Ø±Ø§Ø¡Ø© Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹",
                detail: "ÙŠØ¬Ø±ÙŠ ØªØ¬Ù‡ÙŠØ² Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø­Ø¯Ø¯Ø© ÙˆÙ‚Ø±Ø§Ø¡Ø© Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹.",
                percent: projectProgressPercent
            });

            try {
                await new Promise(function (resolve) {
                    setTimeout(resolve, 0);
                });

                // =====================================================
                // 1. ØªØ¬Ù‡ÙŠØ² Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª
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
                        "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù…ÙˆØ§Ø¯ Ù‚Ø§Ø¨Ù„Ø© Ù„Ù„ØªØ­Ù„ÙŠÙ„."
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
                    title: "Ø§ÙƒØªÙ…Ù„Øª Ù‚Ø±Ø§Ø¡Ø© Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹",
                    detail: "ØªÙ… ØªØ¬Ù‡ÙŠØ² " + projectInputs.length + " Ù…Ø³ØªÙ†Ø¯Ø§ØªØŒ ÙˆÙŠØ¬Ø±ÙŠ Ø¥Ø¹Ø¯Ø§Ø¯ Ù…ÙˆØ§Ø¯ Ø§Ù„Ø¥Ø­Ø§Ù„Ø© Ù„Ù„ØªØ­Ù„ÙŠÙ„.",
                    percent: 10,
                    totalDocuments: projectInputs.length,
                    completedDocuments: 0,
                    totalMaterials: projectTotalMaterials,
                    completedMaterials: 0
                });

                // =====================================================
                // 2. Ø§Ù„Ù…ØªØºÙŠØ±Ø§Øª Ø§Ù„Ø¹Ø§Ù…Ø© Ù„Ù„Ù†ØªÙŠØ¬Ø©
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
                // 3. Ø¹Ø¯Ø¯ Ù…ÙˆØ§Ø¯ Ø§Ù„Ø³ÙŠØ§Ù‚ Ø§Ù„Ù…Ø­ÙŠØ·Ø© Ø¨ÙƒÙ„ Ø¯ÙØ¹Ø©
                //
                // Ù‡Ø°Ù‡ Ø§Ù„Ù…ÙˆØ§Ø¯ ØªØ³Ø§Ø¹Ø¯ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ Ø¹Ù„Ù‰ ÙÙ‡Ù…
                // Ø§Ù„Ø§Ø³ØªÙ…Ø±Ø§Ø±ÙŠØ© Ø¨ÙŠÙ† Ø§Ù„Ø¯ÙØ¹Ø§ØªØŒ Ù„ÙƒÙ†Ù‡Ø§ Ù„Ø§ ØªØ¯Ø®Ù„ ÙÙŠ
                // Ø§Ù„ØªØ­Ù„ÙŠÙ„ Ø§Ù„ÙØ¹Ù„ÙŠ ÙˆÙ„Ø§ ØªÙÙ†Ø´Ø£ Ù…Ù†Ù‡Ø§ occurrences.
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
                    title: "ØªÙ‚Ø³ÙŠÙ… Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø¥Ù„Ù‰ Ø¯ÙØ¹Ø§Øª",
                    detail: "ØªÙ… ØªÙ‚Ø³ÙŠÙ… " + projectTotalMaterials + " Ù…Ø§Ø¯Ø© Ø¥Ù„Ù‰ " + totalProjectBatches + " Ø¯ÙØ¹Ø©.",
                    percent: 14,
                    totalBatches: totalProjectBatches,
                    completedBatches: 0,
                    totalDocuments: projectInputs.length,
                    completedDocuments: 0,
                    totalMaterials: projectTotalMaterials,
                    completedMaterials: 0
                });


                // =====================================================
                // 4. ØªØ­Ù„ÙŠÙ„ ÙƒÙ„ Ù…Ø³ØªÙ†Ø¯
                //    Ù…Ø¹ ØªÙ‚Ø³ÙŠÙ…Ù‡ Ø¥Ù„Ù‰ Ø¯ÙØ¹Ø§Øª Ø¹Ù†Ø¯ ØªØ¬Ø§ÙˆØ² Ø§Ù„Ø­Ø¯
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
                            title: "ØªØ¬Ø§ÙˆØ² Ù…Ø³ØªÙ†Ø¯Ù‹Ø§ Ø¨Ù„Ø§ Ù…ÙˆØ§Ø¯ Ù‚Ø§Ø¨Ù„Ø© Ù„Ù„ØªØ­Ù„ÙŠÙ„",
                            detail: "Ù„Ø§ ØªÙˆØ¬Ø¯ Ù…ÙˆØ§Ø¯ Ø¥Ø­Ø§Ù„Ø© ÙÙŠ " + (projectInput.documentName || "Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…Ø­Ø¯Ø¯") + "Ø› ÙŠØ³ØªÙ…Ø± Ø§Ù„ØªØ­Ù„ÙŠÙ„ ÙÙŠ Ø¨Ù‚ÙŠØ© Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª.",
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
                    // ØªÙ‚Ø³ÙŠÙ… Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø¥Ù„Ù‰ Ø¯ÙØ¹Ø§Øª
                    // -------------------------------------------------

                    const batches =
                        splitReferenceMaterialsIntoBatches(
                            processedReferences,
                            projectBatchSize,
                            projectBatchChars
                        );


                    // -------------------------------------------------
                    // ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø¯ÙØ¹Ø§Øª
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
                        // ØªØ­Ø¯ÙŠØ¯ Ù…ÙˆØ¶Ø¹ Ø§Ù„Ø¯ÙØ¹Ø© Ø¯Ø§Ø®Ù„ Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ø£ØµÙ„ÙŠ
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
                        // Ù…ÙˆØ§Ø¯ Ø§Ù„Ø³ÙŠØ§Ù‚ Ø§Ù„Ø³Ø§Ø¨Ù‚Ø©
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
                        // Ù…ÙˆØ§Ø¯ Ø§Ù„Ø³ÙŠØ§Ù‚ Ø§Ù„Ù„Ø§Ø­Ù‚Ø©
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
                            `Ø¬Ø§Ø±Ù ØªØ­Ù„ÙŠÙ„ ${projectInput.documentName} â€” Ø§Ù„Ø¯ÙØ¹Ø© ${batchIndex + 1} Ù…Ù† ${batches.length}...`;

                        updateProjectReferenceProgress({
                            title: "ØªØ­Ù„ÙŠÙ„ Ù…Ø³ØªÙ†Ø¯ " + (documentIndex + 1) + " Ù…Ù† " + projectInputs.length,
                            detail: "ÙŠØ¬Ø±ÙŠ ØªØ­Ù„ÙŠÙ„ " + (projectInput.documentName || "Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…Ø­Ø¯Ø¯") +
                                " â€” Ø§Ù„Ø¯ÙØ¹Ø© " + (batchIndex + 1) + " Ù…Ù† " + batches.length +
                                ". Ø£ÙØ±Ø³Ù„Øª Ø§Ù„Ù…ÙˆØ§Ø¯ Ø¥Ù„Ù‰ Ù†Ù…ÙˆØ°Ø¬ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠØŒ ÙˆÙŠØ¬Ø±ÙŠ Ø§Ù†ØªØ¸Ø§Ø± Ù†ØªÙŠØ¬Ø© Ø§Ù„Ø¯ÙØ¹Ø©.",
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
                            "ØªØ­Ù„ÙŠÙ„ Ø¯ÙØ¹Ø© Ù…Ù† Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹:",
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
                        // ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø¯ÙØ¹Ø© Ù…Ø¹ Ø§Ù„Ø³ÙŠØ§Ù‚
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
                                documentName: projectInput.documentName || "Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹"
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
                                title: "ØªØ¹Ø°Ø± Ø¥ÙƒÙ…Ø§Ù„ Ø¯ÙØ¹Ø© Ù…Ù† Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹",
                                detail: "ØªØ¹Ø°Ø± ØªØ­Ù„ÙŠÙ„ Ù‡Ø°Ù‡ Ø§Ù„Ù…Ø¬Ù…ÙˆØ¹Ø© Ø¨Ø¹Ø¯ Ù…Ø­Ø§ÙˆÙ„Ø§Øª Ø§Ù„Ø§Ø³ØªØ¹Ø§Ø¯Ø©Ø› Ø­ÙÙØ¸Øª Ù‡ÙˆÙŠÙ‘Ø§Øª Ø§Ù„Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…ØªØ¹Ø«Ø±Ø© ÙˆØ§Ù†ØªÙ‚Ù„ Ø§Ù„Ø¹Ù…Ù„ Ø¥Ù„Ù‰ Ø¨Ù‚ÙŠØ© Ø§Ù„Ø¯ÙØ¹Ø§Øª.",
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
                            title: "Ø§ÙƒØªÙ…Ù„Øª Ø§Ù„Ø¯ÙØ¹Ø© " + completedProjectBatches + " Ù…Ù† " + totalProjectBatches,
                            detail: "Ø§ÙƒØªÙ…Ù„ ØªØ­Ù„ÙŠÙ„ " + (projectInput.documentName || "Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…Ø­Ø¯Ø¯") +
                                "Ø› Ø¬Ø±Ù‰ Ø§Ø³ØªØ®Ø±Ø§Ø¬ " + (Array.isArray(aiAnalysisResult.references) ? aiAnalysisResult.references.length : 0) +
                                " Ù…Ø±Ø¬Ø¹Ù‹Ø§ Ù…Ù† Ù‡Ø°Ù‡ Ø§Ù„Ø¯ÙØ¹Ø©.",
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
                            "Ù†ØªÙŠØ¬Ø© ØªØ­Ù„ÙŠÙ„ Ø¯ÙØ¹Ø© Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹:",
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
                        // Ø¥Ø­ØµØ§Ø¡Ø§Øª Ø§Ù„Ø¯ÙØ¹Ø©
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
                        // Ø¬Ù…Ø¹ Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ø¯ÙØ¹Ø©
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
                        title: "Ø§ÙƒØªÙ…Ù„ ØªØ­Ù„ÙŠÙ„ Ù…Ø³ØªÙ†Ø¯ " + completedProjectDocuments + " Ù…Ù† " + projectInputs.length,
                        detail: "Ø§ÙƒØªÙ…Ù„Øª Ø¯ÙØ¹Ø§Øª Ù‡Ø°Ø§ Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø› ÙŠØ¬Ø±ÙŠ Ø§Ù„Ø§Ù†ØªÙ‚Ø§Ù„ Ø¥Ù„Ù‰ ØªØ¬Ù…ÙŠØ¹ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø©.",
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
                    title: "ØªØ¬Ù…ÙŠØ¹ Ù†ØªØ§Ø¦Ø¬ Ø§Ù„ØªØ­Ù„ÙŠÙ„",
                    detail: failedProjectBatches.length
                        ? "Ø§ÙƒØªÙ…Ù„ Ø§Ù„ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø¬Ø²Ø¦ÙŠØ› ÙŠØ¬Ø±ÙŠ Ø¯Ù…Ø¬ Ø§Ù„Ù†ØªØ§Ø¦Ø¬ Ø§Ù„ØªÙŠ Ø£Ù…ÙƒÙ† Ø§Ø³ØªØ¹Ø§Ø¯ØªÙ‡Ø§ØŒ Ù…Ø¹ ØªØ³Ø¬ÙŠÙ„ " + failedProjectBatches.length + " Ø¯ÙØ¹Ø© Ù…ØªØ¹Ø«Ø±Ø©."
                        : "Ø§ÙƒØªÙ…Ù„ ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø¯ÙØ¹Ø§ØªØ› ÙŠØ¬Ø±ÙŠ Ø§Ù„Ø¢Ù† Ø¯Ù…Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ØªØ´Ø§Ø¨Ù‡Ø© ÙˆØ¥Ø²Ø§Ù„Ø© Ø§Ù„ØªÙƒØ±Ø§Ø±.",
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
                // 5. Ø§Ù„ØªØ­Ù‚Ù‚ Ù…Ù† Ø§Ù„Ù†ØªØ§Ø¦Ø¬
                // =====================================================

                if (
                    allReferences.length === 0
                ) {

                    throw new Error(
                        "Ù„Ù… ÙŠÙ†ØªØ¬ Ø§Ù„ØªØ­Ù„ÙŠÙ„ Ø£ÙŠ Ù…Ø±Ø§Ø¬Ø¹."
                    );

                }


                // =====================================================
                // 6. Ø§Ù„ØªÙˆØ­ÙŠØ¯ Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠ Ø¨ÙŠÙ† Ø¬Ù…ÙŠØ¹ Ø§Ù„Ø¯ÙØ¹Ø§Øª ÙˆØ§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª
                // =====================================================

                let finalReferenceResults =
                    mergeEquivalentReferences(
                        allReferences
                    );


                // =====================================================
                // 7. Ø§Ù„ØªØ±ØªÙŠØ¨
                // =====================================================

                finalReferenceResults =
                    sortUnifiedReferences(
                        finalReferenceResults,
                        referenceStyle.order
                    );

                updateProjectReferenceProgress({
                    title: "ØªØ±ØªÙŠØ¨ Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø©",
                    detail: "Ø§ÙƒØªÙ…Ù„ Ø¯Ù…Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ ÙˆØªØ±ØªÙŠØ¨Ù‡Ø§ ÙˆÙÙ‚ Ø¥Ø¹Ø¯Ø§Ø¯Ø§Øª Ø§Ù„Ù‚Ø§Ø¦Ù…Ø©.",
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

                // Ø­ÙØ¸ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ© ØªÙ„Ù‚Ø§Ø¦ÙŠÙ‹Ø§ ÙÙŠ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹ Ø§Ù„Ù…Ø±ØªØ¨Ø· Ø¨Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ø­Ø§Ù„ÙŠ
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
                // Ø¥Ø¬Ù…Ø§Ù„ÙŠ Ù…Ø±Ø§Øª Ø§Ù„Ø§Ø³ØªØ´Ù‡Ø§Ø¯
                // ÙŠØ¬Ø¨ Ø­Ø³Ø§Ø¨Ù‡ Ù‚Ø¨Ù„ Ø§Ø³ØªØ®Ø¯Ø§Ù…Ù‡ ÙÙŠ Ø­ÙØ¸ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹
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
                //  7. Ø­ÙØ¸ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø© Ø¯Ø§Ø®Ù„ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹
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
                // 9. Ø¨Ù†Ø§Ø¡ HTML Ù„Ù„Ù…Ø±Ø§Ø¬Ø¹
                // =====================================================

                updateProjectReferenceProgress({
                    title: "Ø¥Ø¹Ø¯Ø§Ø¯ Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹",
                    detail: "ÙŠØ¬Ø±ÙŠ ØªØ¬Ù‡ÙŠØ² Ø¹Ø±Ø¶ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø© ÙˆØ¨ÙŠØ§Ù†Ø§Øª Ø§Ù„Ø§Ø³ØªØ´Ù‡Ø§Ø¯ Ø§Ù„Ù…Ø±ØªØ¨Ø·Ø© Ø¨Ù‡Ø§.",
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
                                        ? "ØªØ®Ø±ÙŠØ¬ Ø­Ø¯ÙŠØ«"
                                        : type === "journal"
                                            ? "Ù…Ø¬Ù„Ø©"
                                            : type === "article"
                                                ? "Ø¨Ø­Ø« / Ù…Ù‚Ø§Ù„"
                                                : type === "thesis"
                                                    ? "Ø±Ø³Ø§Ù„Ø© Ø¹Ù„Ù…ÙŠØ©"
                                                    : type === "website"
                                                        ? "Ù…ÙˆÙ‚Ø¹ Ø¥Ù„ÙƒØªØ±ÙˆÙ†ÙŠ"
                                                        : "ÙƒØªØ§Ø¨";


                                const author =
                                    escapeReferenceHTML(
                                        reference?.author ||
                                        "Ù…Ø¤Ù„Ù ØºÙŠØ± Ù…Ø­Ø¯Ø¯"
                                    );


                                const title =
                                    escapeReferenceHTML(
                                        reference?.title ||
                                        "Ø¹Ù†ÙˆØ§Ù† ØºÙŠØ± Ù…Ø­Ø¯Ø¯"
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
                                        : [];


                                const occurrences =
                                    Array.isArray(
                                        reference?.occurrences
                                    )
                                        ? reference.occurrences
                                        : [];


                                const confidenceValue =
                                    Number(
                                        reference?.confidence ?? 0
                                    );


                                const confidence =
                                    Math.max(
                                        0,
                                        Math.min(
                                            100,
                                            Math.round(
                                                confidenceValue <= 1
                                                    ? confidenceValue * 100
                                                    : confidenceValue
                                            )
                                        )
                                    );


                                const locationParts =
                                    locations
                                        .map(
                                            function (
                                                location
                                            ) {

                                                const volume =
                                                    escapeReferenceHTML(
                                                        location?.volume ||
                                                        ""
                                                    );


                                                const page =
                                                    escapeReferenceHTML(
                                                        location?.page ||
                                                        ""
                                                    );


                                                const pageRange =
                                                    escapeReferenceHTML(
                                                        location?.pageRange ||
                                                        ""
                                                    );


                                                if (
                                                    volume &&
                                                    page
                                                ) {

                                                    return (
                                                        `Ø¬ ${volume} / Øµ ${page}`
                                                    );

                                                }


                                                if (
                                                    pageRange
                                                ) {

                                                    return (
                                                        `Øµ ${pageRange}`
                                                    );

                                                }


                                                if (
                                                    page
                                                ) {

                                                    return (
                                                        `Øµ ${page}`
                                                    );

                                                }


                                                return "";

                                            }
                                        )
                                        .filter(
                                            Boolean
                                        );


                                const locationHTML =
                                    locationParts.length
                                        ? `
                                            <div class="ai-reference-locations-line">

                                                ${locationParts
                                                    .map(
                                                        function (
                                                            location
                                                        ) {

                                                            return `
                                                                <span class="ai-reference-location-chip">
                                                                    ${location}
                                                                </span>
                                                            `;

                                                        }
                                                    )
                                                    .join("")}

                                            </div>
                                        `
                                        : "";


                                const variantHTML =
                                    variants.length
                                        ? `
                                            <details class="ai-reference-variants">

                                                <summary>
                                                    ØµÙŠØº Ø§Ù„Ø¸Ù‡ÙˆØ±
                                                    <span>
                                                        ${variants.length}
                                                    </span>
                                                </summary>

                                                <div class="ai-reference-variants-list">

                                                    ${variants
                                                        .map(
                                                            function (
                                                                variant
                                                            ) {

                                                                return `
                                                                    <div class="ai-reference-variant">
                                                                        ${escapeReferenceHTML(
                                                                            variant
                                                                        )}
                                                                    </div>
                                                                `;

                                                            }
                                                        )
                                                        .join("")}

                                                </div>

                                            </details>
                                        `
                                        : "";


                                const reviewHTML =
                                    reference?.needsReview
                                        ? `
                                            <span class="ai-reference-review">
                                                ÙŠØ­ØªØ§Ø¬ Ù…Ø±Ø§Ø¬Ø¹Ø©
                                            </span>
                                        `
                                        : "";


                                const referenceId =
                                    escapeReferenceHTML(
                                        reference?.id ||
                                        `reference-${index + 1}`
                                    );


                                return `
                                    <div
                                        class="ai-reference-row"
                                        data-reference-id="${referenceId}">

                                        <div class="ai-reference-index">
                                            ${String(
                                                index + 1
                                            ).padStart(
                                                2,
                                                "0"
                                            )}
                                        </div>

                                        <div class="ai-reference-main">

                                            <div class="ai-reference-heading">

                                                <span class="ai-reference-type">
                                                    ${typeLabel}
                                                </span>

                                                <span class="ai-reference-author">
                                                    ${author}
                                                </span>

                                            </div>

                                            <div class="ai-reference-title">
                                                ${title}
                                            </div>

                                            ${locationHTML}

                                            <div class="ai-reference-meta">

                                                <span>
                                                    Ø¸Ù‡ÙˆØ±
                                                    <strong>
                                                        ${occurrences.length}
                                                    </strong>
                                                </span>

                                                <span class="ai-reference-separator">
                                                    |
                                                </span>

                                                <span>
                                                    Ø«Ù‚Ø©
                                                    <strong>
                                                        ${confidence}%
                                                    </strong>
                                                </span>

                                                ${reviewHTML}

                                            </div>

                                            ${variantHTML}

                                        </div>

                                    </div>
                                `;

                            }
                        )
                        .join("");


                // =====================================================
                // 10. Ø¹Ø±Ø¶ Ø§Ù„Ù†ØªÙŠØ¬Ø© Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ©
                // =====================================================

                const container =
                    document.getElementById(
                        "project-references-analysis-container"
                    );


                if (
                    container
                ) {
                    const completedProgressHTML = updateProjectReferenceProgress({
                        title: failedProjectBatches.length
                            ? "Ø§ÙƒØªÙ…Ù„ ØªØ­Ù„ÙŠÙ„ Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹ Ø¬Ø²Ø¦ÙŠÙ‹Ø§"
                            : "Ø§ÙƒØªÙ…Ù„ ØªØ­Ù„ÙŠÙ„ Ù…Ø±Ø§Ø¬Ø¹ Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹",
                        detail: failedProjectBatches.length
                            ? "Ø­ÙÙØ¸Øª Ø§Ù„Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ù…Ø³ØªØ¹Ø§Ø¯Ø©ØŒ Ù…Ø¹ ØªØ¹Ø°Ø± Ø§Ø³ØªÙƒÙ…Ø§Ù„ " + failedProjectBatches.length + " Ø¯ÙØ¹Ø©. Ø±Ø§Ø¬Ø¹ Ø³Ø¬Ù„ Ø§Ù„ØªØ¹Ø«Ø± Ù‚Ø¨Ù„ Ø§Ø¹ØªÙ…Ø§Ø¯ Ø§Ù„Ù‚Ø§Ø¦Ù…Ø©."
                            : "Ø§ÙƒØªÙ…Ù„ ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø®ØªØ§Ø±Ø© ÙˆØªØ¬Ù…ÙŠØ¹ Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø© Ø¨Ù†Ø¬Ø§Ø­.",
                        percent: 100,
                        state: failedProjectBatches.length ? "error" : "success",
                        failedBatches: failedProjectBatches.length,
                        totalBatches: totalProjectBatches,
                        completedBatches: completedProjectBatches,
                        totalDocuments: projectInputs.length,
                        completedDocuments: completedProjectDocuments,
                        totalMaterials: projectTotalMaterials,
                        completedMaterials: totalMaterials
                    });

                    container.innerHTML =
                        completedProgressHTML + `
                        <div class="references-analysis-result">

                            <div
                                class="references-analysis-status ${failedProjectBatches.length ? "error" : "success"}
                                    reference-collapsible-header"
                                data-reference-collapse-toggle
                                data-reference-collapse-target="project-references-analysis-content">

                                <span>
                                    ${failedProjectBatches.length ? "âš  Ø§ÙƒØªÙ…Ù„ ØªØ­Ù„ÙŠÙ„ Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹ Ø¬Ø²Ø¦ÙŠÙ‹Ø§" : "âœ“ ØªÙ… ØªØ­Ù„ÙŠÙ„ ÙˆØªÙˆØ­ÙŠØ¯ Ù…Ø±Ø§Ø¬Ø¹ Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹"}
                                </span>

                                <span class="reference-collapsible-arrow">
                                    â–¾
                                </span>

                            </div>


                            <div
                                id="project-references-analysis-content"
                                class="references-analysis-info
                                    reference-collapsible-content">

${failedProjectBatches.length ? `
                                <div class="references-analysis-status error">
                                    ØªØ¹Ø°Ø± Ø§Ø³ØªÙƒÙ…Ø§Ù„ ${failedProjectBatches.length} Ø¯ÙØ¹Ø©Ø› Ø­ÙÙØ¸Øª Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ø¯ÙØ¹Ø§Øª Ø§Ù„Ø£Ø®Ø±Ù‰ØŒ ÙˆÙ„Ù… ØªÙØ®ÙÙŽ Ø§Ù„Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…ØªØ¹Ø«Ø±Ø©.
                                </div>
                                ` : ""}
                                <div>
                                    Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø®ØªØ§Ø±Ø©:
                                    <strong>
                                        ${selectedIds.length}
                                    </strong>
                                </div>

                                <div>
                                    Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„ØªÙŠ ØªÙ… ØªØ­Ù„ÙŠÙ„Ù‡Ø§:
                                    <strong>
                                        ${projectInputs.length}
                                    </strong>
                                </div>

                                <div>
                                    Ø§Ù„Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…Ø±Ø³Ù„Ø© Ù„Ù„ØªØ­Ù„ÙŠÙ„:
                                    <strong>
                                        ${totalMaterials}
                                    </strong>
                                </div>

                                <div>
                                    Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹:
                                    <strong>
                                        ${referenceCount}
                                    </strong>
                                </div>

                                <div>
                                    Ù…ÙˆØ§Ø¯ ØªØ­ØªÙˆÙŠ Ø¹Ø¯Ø© Ù…Ø±Ø§Ø¬Ø¹:
                                    <strong>
                                        ${multipleReferenceCount}
                                    </strong>
                                </div>

                                <div>
                                    Ø§Ù„Ù…ØµØ¯Ø± Ù†ÙØ³Ù‡:
                                    <strong>
                                        ${ibidCount}
                                    </strong>
                                </div>

                                <div>
                                    Ø¥Ø­Ø§Ù„Ø§Øª Ø¯Ø§Ø®Ù„ÙŠØ©:
                                    <strong>
                                        ${internalReferenceCount}
                                    </strong>
                                </div>

                                <div>
                                    ØªØ®Ø±ÙŠØ¬ Ø£Ø­Ø§Ø¯ÙŠØ«:
                                    <strong>
                                        ${hadithCount}
                                    </strong>
                                </div>

                                <div>
                                    Ø´Ø±Ø­ ÙÙ‚Ø·:
                                    <strong>
                                        ${explanatoryCount}
                                    </strong>
                                </div>

                                <div>
                                    Ø´Ø±Ø­ + Ù…Ø±Ø¬Ø¹:
                                    <strong>
                                        ${mixedCount}
                                    </strong>
                                </div>

                                <div>
                                    ØªØ­ØªØ§Ø¬ Ù…Ø±Ø§Ø¬Ø¹Ø©:
                                    <strong>
                                        ${reviewCount}
                                    </strong>
                                </div>

                                <div>
                                    Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø©:
                                    <strong>
                                        ${finalReferenceResults.length}
                                    </strong>
                                </div>

                                <div>
                                    Ù…Ø±Ø§Øª Ø§Ù„Ø§Ø³ØªØ´Ù‡Ø§Ø¯:
                                    <strong>
                                        ${totalOccurrences}
                                    </strong>
                                </div>


                                <div class="references-final-results">

                                    <div class="references-final-results-title">

                                        Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø©

                                        <strong>
                                            ${finalReferenceResults.length}
                                        </strong>

                                    </div>


                                    <div class="references-final-list">

                                        ${finalReferenceHTML}

                                    </div>

                                </div>

                            </div>

                        </div>
                        `;

                }


                analyzeProjectReferencesBtn.textContent =
                    failedProjectBatches.length > 0
                        ? "âš  Ø§ÙƒØªÙ…Ù„ Ø¬Ø²Ø¦ÙŠÙ‹Ø§ â€” Ø±Ø§Ø¬Ø¹ Ø§Ù„Ø¯ÙØ¹Ø§Øª Ø§Ù„Ù…ØªØ¹Ø«Ø±Ø©"
                        : "âœ“ ØªÙ… Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹";


            }
            catch (
                error
            ) {

                console.error(
                    "ÙØ´Ù„ Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ù…Ø±Ø§Ø¬Ø¹ Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹:",
                    error
                );


                const container =
                    document.getElementById(
                        "project-references-analysis-container"
                    );


                if (
                    container
                ) {
                    const errorProgressHTML = updateProjectReferenceProgress({
                        title: "ØªØ¹Ø°Ø± Ø¥ÙƒÙ…Ø§Ù„ ØªØ­Ù„ÙŠÙ„ Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…Ø´Ø±ÙˆØ¹",
                        detail: String(error?.message || "Ø­Ø¯Ø« Ø®Ø·Ø£ ØºÙŠØ± Ù…Ø¹Ø±ÙˆÙ."),
                        percent: projectProgressPercent,
                        state: "error",
                        totalBatches: typeof totalProjectBatches !== "undefined" ? totalProjectBatches : 0,
                        completedBatches: typeof completedProjectBatches !== "undefined" ? completedProjectBatches : 0,
                        totalDocuments: typeof projectInputs !== "undefined" && Array.isArray(projectInputs) ? projectInputs.length : selectedIds.length,
                        completedDocuments: typeof completedProjectDocuments !== "undefined" ? completedProjectDocuments : 0,
                        totalMaterials: typeof projectTotalMaterials !== "undefined" ? projectTotalMaterials : 0,
                        completedMaterials: typeof totalMaterials !== "undefined" ? totalMaterials : 0
                    });

                    container.innerHTML =
                        errorProgressHTML + `
                        <div class="references-analysis-result">

                            <div class="references-analysis-status error">

                                âš  ØªØ¹Ø°Ø± Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹

                            </div>

                            <div class="references-analysis-info">

                                ${escapeReferenceHTML(
                                    error?.message ||
                                    "Ø­Ø¯Ø« Ø®Ø·Ø£ ØºÙŠØ± Ù…Ø¹Ø±ÙˆÙ."
                                )}

                            </div>

                        </div>
                        `;

                }


                analyzeProjectReferencesBtn.textContent =
                    "Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹";

            }
            finally {

                analyzeProjectReferencesBtn.disabled =
                    false;

            }

        };

}

// =====================================================

function renderReferenceAnalysisProgress(container, details) {
    const item = details || {};
    const percent = Math.max(0, Math.min(100, Math.round(Number(item.percent) || 0)));
    const state = item.state === "success" || item.state === "error"
        ? item.state
        : "running";
    const completedBatches = Math.max(0, Math.floor(Number(item.completedBatches) || 0));
    const totalBatches = Math.max(0, Math.floor(Number(item.totalBatches) || 0));
    const completedDocuments = Math.max(0, Math.floor(Number(item.completedDocuments) || 0));
    const totalDocuments = Math.max(0, Math.floor(Number(item.totalDocuments) || 0));
    const completedMaterials = Math.max(0, Math.floor(Number(item.completedMaterials) || 0));
    const totalMaterials = Math.max(0, Math.floor(Number(item.totalMaterials) || 0));
    const failedBatches = Math.max(0, Math.floor(Number(item.failedBatches) || 0));
    const meta = [];

    if (totalBatches > 0) {
        meta.push("Ø¯ÙØ¹Ø§Øª Ø§Ù„ØªØ­Ù„ÙŠÙ„: <strong>" + completedBatches + " / " + totalBatches + "</strong>");
    }
    if (totalMaterials > 0) {
        meta.push("Ø§Ù„Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…Ø¹Ø§Ù„Ø¬Ø©: <strong>" + completedMaterials + " / " + totalMaterials + "</strong>");
    }
    if (totalDocuments > 0) {
        meta.push("Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª: <strong>" + completedDocuments + " / " + totalDocuments + "</strong>");
    }
    if (failedBatches > 0) {
        meta.push("Ø¯ÙØ¹Ø§Øª Ù…ØªØ¹Ø«Ø±Ø©: <strong>" + failedBatches + "</strong>");
    }

    const progressHTML = `
        <div class="citation-progress-card reference-analysis-progress-card"
             data-state="${state}"
             role="status"
             aria-live="polite"
             aria-busy="${state === "running" ? "true" : "false"}">
            <div class="citation-progress-heading">
                <span class="citation-progress-title">${escapeReferenceHTML(item.title || "Ø¬Ø§Ø±Ù ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹")}</span>
                <strong class="citation-progress-percent">${percent}%</strong>
            </div>
            <div class="citation-progress-track"
                 role="progressbar"
                 aria-label="Ù†Ø³Ø¨Ø© Ø¥Ù†Ø¬Ø§Ø² ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹"
                 aria-valuemin="0"
                 aria-valuemax="100"
                 aria-valuenow="${percent}">
                <span style="width: ${percent}%"></span>
            </div>
            <div class="citation-progress-detail">${escapeReferenceHTML(item.detail || "")}</div>
            ${meta.length ? '<div class="citation-progress-meta">' + meta.join('<span class="citation-progress-separator">Â·</span>') + '</div>' : ""}
        </div>
    `;

    if (container) {
        container.innerHTML = progressHTML;
    }

    return progressHTML;
}

// Ù‚Ø±Ø§Ø¡Ø© Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹ Ø§Ù„Ù…Ø­Ø¯Ø¯Ø© ÙˆØ§Ø³ØªØ®Ø±Ø§Ø¬ Ù†ØµÙˆØµÙ‡Ø§
// =====================================================

async function readSelectedProjectReferenceDocuments(
    documentIds
) {

    if (
        !Array.isArray(documentIds) ||
        documentIds.length === 0
    ) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… Ø§Ø®ØªÙŠØ§Ø± Ø£ÙŠ Ù…Ø³ØªÙ†Ø¯."
        );

    }


    const projectDocuments =
        getProjectDocuments(
            currentProject?.id
        );


    if (
        !Array.isArray(projectDocuments)
    ) {

        throw new Error(
            "ØªØ¹Ø°Ø± Ø§Ù„Ø­ØµÙˆÙ„ Ø¹Ù„Ù‰ Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø´Ø±ÙˆØ¹."
        );

    }


    const selectedDocuments =
        projectDocuments.filter(
            function (
                documentItem
            ) {

                return documentIds.some(
                    function (
                        id
                    ) {

                        return (
                            String(
                                id
                            ) ===
                            String(
                                documentItem.id
                            )
                        );

                    }
                );

            }
        );


    if (
        selectedDocuments.length === 0
    ) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø®ØªØ§Ø±Ø©."
        );

    }


    const projectInputs = [];


    // =====================================================
    // ØªØ¬Ù‡ÙŠØ² ÙƒÙ„ Ù…Ø³ØªÙ†Ø¯ Ø¹Ù„Ù‰ Ø­Ø¯Ø©
    // =====================================================

    for (
        const documentItem of
        selectedDocuments
    ) {

        const file =
            await getWorkingWordFile(
                documentItem.storageId
            );


        if (
            !file
        ) {

            console.warn(
                "ØªØ¹Ø°Ø± Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù…Ù„Ù Ø§Ù„Ù…Ø³ØªÙ†Ø¯:",
                documentItem.name
            );

            continue;

        }


        const referenceSources =
            await extractReferenceSourcesFromProjectDocument(
                file
            );


        if (
            !referenceSources ||
            typeof referenceSources !== "object"
        ) {

            continue;

        }


        const processedReferences =
            processReferenceSources(
                referenceSources
            );


        if (
            !Array.isArray(
                processedReferences
            ) ||
            processedReferences.length === 0
        ) {

            continue;

        }


        projectInputs.push({

            documentId:
                String(
                    documentItem.id
                ),

            documentName:
                String(
                    documentItem.name ||
                    documentItem.fileName ||
                    ""
                ),

            processedReferences:
                processedReferences

        });

    }


    if (
        projectInputs.length === 0
    ) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù…ÙˆØ§Ø¯ Ù‚Ø§Ø¨Ù„Ø© Ù„Ù„ØªØ­Ù„ÙŠÙ„ ÙÙŠ Ø§Ù„Ù…Ø³ØªÙ†Ø¯Ø§Øª Ø§Ù„Ù…Ø®ØªØ§Ø±Ø©."
        );

    }


    return projectInputs;

}
// ======================================
// Delete Working Word File
// ======================================

async function deleteWorkingWordFile(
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
                    "readwrite"
                );

            const store =
                transaction.objectStore(
                    DOCUMENT_STORE_NAME
                );

            const request =
                store.delete(
                    fileId
                );


            request.onsuccess =
                function () {

                    resolve();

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


// ======================================
// Convert Blob/File to Base64
// ======================================

function fileToBase64(
    file
) {

    return new Promise(
        function (
            resolve,
            reject
        ) {

            const reader =
                new FileReader();


            reader.onload =
                function () {

                    const result =
                        String(
                            reader.result || ""
                        );

                    const commaIndex =
                        result.indexOf(",");


                    if (
                        commaIndex ===
                        -1
                    ) {

                        reject(
                            new Error(
                                "ØªØ¹Ø°Ø± ØªØ­ÙˆÙŠÙ„ Ù…Ù„Ù Word Ø¥Ù„Ù‰ Base64."
                            )
                        );

                        return;

                    }


                    resolve(
                        result.substring(
                            commaIndex + 1
                        )
                    );

                };


            reader.onerror =
                function () {

                    reject(
                        reader.error ||
                        new Error(
                            "ÙØ´Ù„ Ù‚Ø±Ø§Ø¡Ø© Ù…Ù„Ù Word."
                        )
                    );

                };


            reader.readAsDataURL(
                file
            );

        }
    );

}


// ======================================
// Create Document
// ======================================

function createDocument(
    file,
    projectId,
    order
) {

    const now =
        new Date().toISOString();


    const documentId =
        Date.now();


    const documentItem = {

        id:
            documentId,

        projectId:
            projectId,

        name:
            file.name.replace(
                /\.docx$/i,
                ""
            ),

        fileName:
            file.name,

        fileType:
            file.type ||
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",

        storageId:
            String(
                documentId
            ),

        order:
            typeof order === "number"
                ? order
                : 0,

        type:
            "word",

        readStatus:
            "new",

        indexStatus:
            "new",

        indexTokenCount:
            0,

        indexUniqueTerms:
            0,

        indexUniqueFamilies:
            0,

        indexSchemaVersion:
            0,

        oramaSchemaVersion:
            0,

        createdAt:
            now,

        updatedAt:
            now

    };


    documents.push(
        documentItem
    );


    saveDocuments();


    return documentItem;

}


// ======================================
// Update Document Read Status
// ======================================

function updateDocumentReadStatus(
    documentItem,
    status
) {

    if (!documentItem)
        return;


    documentItem.readStatus =
        status;


    documentItem.updatedAt =
        new Date().toISOString();


    if (
        status ===
        "read"
    ) {

        documentItem.readAt =
            new Date().toISOString();

    }


    saveDocuments();

}


// ======================================
// Update Document Index Status
// ======================================

function updateDocumentIndexStatus(
    documentItem,
    status
) {

    if (!documentItem)
        return;


    documentItem.indexStatus =
        status;


    documentItem.updatedAt =
        new Date().toISOString();


    saveDocuments();

}


// ======================================
// Get Project Documents
// ======================================

function getProjectDocuments(
    projectId
) {

    if (
        projectId ===
        undefined ||
        projectId ===
        null ||
        String(projectId).trim() ===
        ""
    ) {

        return [];

    }


    const normalizedProjectId =
        String(
            projectId
        );


    return documents
        .filter(
            function (
                documentItem
            ) {

                if (
                    !documentItem ||
                    documentItem.projectId ===
                        undefined ||
                    documentItem.projectId ===
                        null
                ) {

                    return false;

                }


                return (
                    String(
                        documentItem.projectId
                    ) ===
                    normalizedProjectId
                );

            }
        )
        .sort(
            function (
                a,
                b
            ) {

                return (
                    Number(
                        a.order ||
                        0
                    ) -
                    Number(
                        b.order ||
                        0
                    )
                );

            }
        );

}



// ======================================
// Save Indexed Document Text
// ======================================

async function saveDocumentText(
    documentId,
    text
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
                    DOCUMENT_TEXT_STORE_NAME,
                    "readwrite"
                );

            const store =
                transaction.objectStore(
                    DOCUMENT_TEXT_STORE_NAME
                );


            const record = {

                documentId:
                    String(
                        documentId
                    ),

                text:
                    String(
                        text || ""
                    ),

                updatedAt:
                    new Date().toISOString()

            };


            const request =
                store.put(
                    record,
                    String(
                        documentId
                    )
                );


            request.onsuccess =
                function () {

                    resolve(
                        record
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


// ======================================
// Get Indexed Document Text
// ======================================

async function getDocumentText(
    documentId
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
                    DOCUMENT_TEXT_STORE_NAME,
                    "readonly"
                );

            const store =
                transaction.objectStore(
                    DOCUMENT_TEXT_STORE_NAME
                );


            const request =
                store.get(
                    String(
                        documentId
                    )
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
// =====================================================
// READ DOCUMENT SOURCES FOR REFERENCES
// Ù‚Ø±Ø§Ø¡Ø© Ø§Ù„Ù…ØªÙ† ÙˆØ§Ù„Ø­ÙˆØ§Ø´ÙŠ ÙˆØ§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø®ØªØ§Ù…ÙŠØ© Ù„Ù„Ù…Ø±Ø§Ø¬Ø¹
// =====================================================

async function readReferenceSources() {

    if (
        !Office.context.requirements.isSetSupported(
            "WordApi",
            "1.5"
        )
    ) {

        throw new Error(
            "Ù‚Ø±Ø§Ø¡Ø© Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ ØªØ­ØªØ§Ø¬ Ø¥Ù„Ù‰ Word API 1.5 Ø£Ùˆ Ø£Ø­Ø¯Ø«."
        );

    }


    return await Word.run(
        async function (
            context
        ) {

            const document =
                context.document;


            // =============================================
            // Ø§Ù„Ù…ØªÙ†
            // =============================================

            const body =
                document.body;

            body.load(
                "text"
            );


            // =============================================
            // Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø³ÙÙ„ÙŠØ©
            // =============================================

            const footnotes =
                body.footnotes;

            footnotes.load(
                "items"
            );


            // =============================================
            // Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø®ØªØ§Ù…ÙŠØ©
            // =============================================

            const endnotes =
                body.endnotes;

            endnotes.load(
                "items"
            );


            await context.sync();


            // =============================================
            // ØªØ­Ù…ÙŠÙ„ ØªÙØ§ØµÙŠÙ„ Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ
            // =============================================

            footnotes.items.forEach(
                function (
                    note
                ) {

                    note.body.load(
                        "text"
                    );

                    note.reference.load(
                        "text"
                    );

                }
            );


            endnotes.items.forEach(
                function (
                    note
                ) {

                    note.body.load(
                        "text"
                    );

                    note.reference.load(
                        "text"
                    );

                }
            );


            await context.sync();


            return {

                mainText:
                    String(
                        body.text || ""
                    ),

                footnotes:
                    footnotes.items.map(
                        function (
                            note,
                            index
                        ) {

                            return {

                                id:
                                    `footnote-${index + 1}`,

                                number:
                                    index + 1,

                                reference:
                                    String(
                                        note.reference?.text || ""
                                    ),

                                text:
                                    String(
                                        note.body?.text || ""
                                    ),

                                rawText:
                                    String(
                                        note.body?.text || ""
                                    )

                            };

                        }
                    ),

                endnotes:
                    endnotes.items.map(
                        function (
                            note,
                            index
                        ) {

                            return {

                                id:
                                    `endnote-${index + 1}`,

                                number:
                                    index + 1,

                                reference:
                                    String(
                                        note.reference?.text || ""
                                    ),

                                text:
                                    String(
                                        note.body?.text || ""
                                    ),

                                rawText:
                                    String(
                                        note.body?.text || ""
                                    )

                            };

                        }
                    )

            };

        }
    );

}
// =====================================================
// CITATION-ONLY SNAPSHOT
// Ù‚Ø±Ø§Ø¡Ø© Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ ÙˆØ­Ø¯Ù‡Ø§ Ø¯ÙˆÙ† Ù‚Ø±Ø§Ø¡Ø© Ø§Ù„Ù…ØªÙ† Ø£Ùˆ Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹
// =====================================================
function withCitationOperationTimeout(operation, stageName, timeoutMs) {
    const limit = Number(timeoutMs) > 0 ? Number(timeoutMs) : 60000;
    let timeoutId = null;
    const timeoutPromise = new Promise(function (_, reject) {
        timeoutId = setTimeout(function () {
            reject(new Error(
                "Ø§Ø³ØªØºØ±Ù‚Øª Ù…Ø±Ø­Ù„Ø© " + stageName + " Ø£ÙƒØ«Ø± Ù…Ù† " +
                Math.ceil(limit / 1000) +
                " Ø«Ø§Ù†ÙŠØ©. Ø£ÙÙˆÙ‚ÙØª Ù…ØªØ§Ø¨Ø¹Ø© Ø§Ù„ØªØ­Ù„ÙŠÙ„Ø› Ø£Ø¹Ø¯ Ø§Ù„Ù…Ø­Ø§ÙˆÙ„Ø© Ø¨Ø¹Ø¯ Ø§Ù„ØªØ£ÙƒØ¯ Ù…Ù† Ø§Ø³ØªØ¬Ø§Ø¨Ø© Word."
            ));
        }, limit);
    });

    return Promise.race([Promise.resolve(operation), timeoutPromise]).finally(function () {
        if (timeoutId !== null) clearTimeout(timeoutId);
    });
}

async function readCitationSources() {
    if (
        !Office.context.requirements.isSetSupported(
            "WordApi",
            "1.5"
        )
    ) {
        throw new Error("Ù‚Ø±Ø§Ø¡Ø© Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ ØªØ­ØªØ§Ø¬ Ø¥Ù„Ù‰ Word API 1.5 Ø£Ùˆ Ø£Ø­Ø¯Ø«.");
    }

    return await Word.run(async function (context) {
        const body = context.document.body;
        const footnotes = body.footnotes;
        const endnotes = body.endnotes;

        footnotes.load("items");
        endnotes.load("items");
        await context.sync();

        footnotes.items.forEach(function (note) {
            note.body.load("text");
        });
        endnotes.items.forEach(function (note) {
            note.body.load("text");
        });
        await context.sync();

        function mapNotes(items, source) {
            return items.map(function (note, index) {
                const originalText = String(note.body && note.body.text || "");
                return {
                    id: source + "-" + (index + 1),
                    source: source,
                    noteNumber: index + 1,
                    originalText: originalText,
                    text: originalText
                };
            });
        }

        return [
            ...mapNotes(footnotes.items, "footnote"),
            ...mapNotes(endnotes.items, "endnote")
        ];
    });
}

// =====================================================
// Ù‚Ø±Ø§Ø¡Ø© Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ù…Ù† Ø§Ù„Ù…Ø³ØªÙ†Ø¯
// =====================================================
async function readBibliographyFromCurrentDocument() {

    return await Word.run(
        async function (context) {

            const paragraphs =
                context.document.body.paragraphs;

            paragraphs.load(
                "items/text,items/isListItem"
            );

            await context.sync();

            const items =
                paragraphs.items;

            // ---------------------------------------------
            // Ø§Ù„Ø¨Ø­Ø« Ø¹Ù† Ø¹Ù†ÙˆØ§Ù† "Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ ÙˆØ§Ù„Ù…ØµØ§Ø¯Ø±"
            // ---------------------------------------------

            let startIndex = -1;

            for (
                let i = 0;
                i < items.length;
                i++
            ) {

                const text =
                    String(
                        items[i].text || ""
                    )
                        .replace(/\s+/g, " ")
                        .trim();

                if (
                    text === "Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ ÙˆØ§Ù„Ù…ØµØ§Ø¯Ø±" ||
                    text === "Ø§Ù„Ù…ØµØ§Ø¯Ø± ÙˆØ§Ù„Ù…Ø±Ø§Ø¬Ø¹"
                ) {

                    startIndex = i + 1;
                    break;

                }

            }

            if (
                startIndex === -1
            ) {

                console.warn(
                    "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ø¹Ù†ÙˆØ§Ù† Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ ÙˆØ§Ù„Ù…ØµØ§Ø¯Ø±."
                );

                return [];

            }

            // ---------------------------------------------
            // ØªØ­Ù…ÙŠÙ„ Ø£Ø±Ù‚Ø§Ù… Ø¹Ù†Ø§ØµØ± Ø§Ù„Ù‚Ø§Ø¦Ù…Ø©
            // ---------------------------------------------

            const listItems = [];

            for (
                let i = startIndex;
                i < items.length;
                i++
            ) {

                if (
                    items[i].isListItem
                ) {

                    const listItem =
                        items[i].listItemOrNullObject;

                    listItem.load(
                        "listString"
                    );

                    listItems.push({
                        index: i,
                        paragraph: items[i],
                        listItem: listItem
                    });

                }

            }

            await context.sync();

            // ---------------------------------------------
            // Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹
            // ---------------------------------------------

            const bibliography = [];

            listItems.forEach(
                function (
                    item
                ) {

                    const listString =
                        String(
                            item.listItem.listString || ""
                        ).trim();

                    const text =
                        String(
                            item.paragraph.text || ""
                        )
                            .replace(/\s+/g, " ")
                            .trim();

                    if (
                        !text
                    ) {

                        return;

                    }

                    bibliography.push({

                        id:
                            `bibliography-${bibliography.length + 1}`,

                        number:
                            bibliography.length + 1,

                        listString:
                            listString,

                        text:
                            text

                    });

                }
            );

            console.log(
                "Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ ÙˆØ§Ù„Ù…ØµØ§Ø¯Ø± Ø§Ù„Ù…Ø³ØªØ®Ø±Ø¬Ø©:",
                bibliography
            );

            return bibliography;

        }
    );

}

function compareUnifiedReferencesWithBibliography(
    unifiedReferences,
    bibliography
) {

    const references =
        Array.isArray(unifiedReferences)
            ? unifiedReferences
            : [];

    const list =
        Array.isArray(bibliography)
            ? bibliography
            : [];

    function normalize(value) {

        return String(value || "")
            .toLowerCase()
            .replace(/[Ù‘ÙŽÙ‹ÙÙŒÙÙÙ’Ù€]/g, "")
            .replace(/[.,ØŒ:Ø›()[\]{}"'`]/g, " ")
            .replace(/\s+/g, " ")
            .trim();

    }

    function titleWords(value) {

        return normalize(value)
            .split(" ")
            .filter(function (word) {

                return (
                    word.length > 1 &&
                    word !== "ÙÙŠ" &&
                    word !== "Ù…Ù†" &&
                    word !== "Ø¹Ù„Ù‰" &&
                    word !== "Ùˆ"
                );

            });

    }

    function authorMatch(author, text) {

        const value =
            normalize(author);

        if (!value) {
            return true;
        }

        const words =
            value
                .split(" ")
                .filter(Boolean);

        return words.every(
            function (word) {

                return text.includes(word);

            }
        );

    }

    function titleMatch(title, text) {

        const words =
            titleWords(title);

        if (
            words[0] === "ÙƒØªØ§Ø¨"
        ) {
            words.shift();
        }

        if (!words.length) {
            return false;
        }

        const matched =
            words.filter(
                function (word) {

                    return text.includes(word);

                }
            ).length;

        /*
         * ÙŠÙƒÙÙŠ ØªØ·Ø§Ø¨Ù‚ Ù…Ø¹Ø¸Ù… ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ø¹Ù†ÙˆØ§Ù†.
         * ÙˆÙ‡Ø°Ø§ ÙŠØ³Ù…Ø­ Ù…Ø«Ù„Ù‹Ø§:
         *
         * Ø§Ù„Ù…Ø¬Ù…ÙˆØ¹
         * Ø§Ù„Ù…Ø¬Ù…ÙˆØ¹ Ø´Ø±Ø­ Ø§Ù„Ù…Ù‡Ø°Ø¨
         *
         * Ùˆ:
         *
         * Ù‚ÙˆØ§Ø·Ø¹ Ø§Ù„Ø£Ø¯Ù„Ø©
         * Ù‚ÙˆØ§Ø·Ø¹ Ø§Ù„Ø£Ø¯Ù„Ø© ÙÙŠ Ø§Ù„Ø£ØµÙˆÙ„
         */

        return (
            matched >=
            Math.max(
                1,
                Math.ceil(
                    words.length * 0.6
                )
            )
        );

    }

    function referenceMatches(
        reference,
        bibliographyText
    ) {

        const text =
            normalize(
                bibliographyText
            );

        const author =
            normalize(
                reference?.author === "ØºÙŠØ± Ù…Ø­Ø¯Ø¯"
                    ? ""
                    : reference?.author || ""
            );

        const title =
            normalize(
                reference?.title ||
                ""
            );

        /*
         * Ø¥Ø°Ø§ ÙƒØ§Ù† Ø§Ù„Ù…Ø¤Ù„Ù ÙˆØ§Ù„Ø¹Ù†ÙˆØ§Ù† Ù…ÙˆØ¬ÙˆØ¯ÙŠÙ†:
         * ÙŠØ¬Ø¨ Ø£Ù† ÙŠØªØ·Ø§Ø¨Ù‚Ø§ Ù…Ø¹Ù‹Ø§.
         */

        if (
            author &&
            title
        ) {

            return (
                authorMatch(
                    author,
                    text
                ) &&
                titleMatch(
                    title,
                    text
                )
            );

        }

        /*
         * Ø¥Ø°Ø§ ÙƒØ§Ù† Ø§Ù„Ø¹Ù†ÙˆØ§Ù† ÙÙ‚Ø· Ù…Ø¹Ø±ÙˆÙÙ‹Ø§.
         */

        if (title) {

            return titleMatch(
                title,
                text
            );

        }

        /*
         * Ø¥Ø°Ø§ ÙƒØ§Ù† Ø§Ù„Ù…Ø¤Ù„Ù ÙÙ‚Ø· Ù…Ø¹Ø±ÙˆÙÙ‹Ø§.
         * Ù„Ø§ Ù†Ø¹ØªØ¨Ø±Ù‡ ØªØ·Ø§Ø¨Ù‚Ù‹Ø§ ÙƒØ§ÙÙŠÙ‹Ø§ Ø¥Ù„Ø§ Ø¥Ø°Ø§ ÙƒØ§Ù† Ø§Ù„Ù†Øµ Ù‚ØµÙŠØ±Ù‹Ø§ Ø¬Ø¯Ù‹Ø§.
         */

        return false;

    }

    const bibliographyResults =
        list.map(
            function (item) {

                const text =
                    String(
                        item?.text || ""
                    ).trim();

                const matches =
                    references.filter(
                        function (
                            reference
                        ) {

                            return referenceMatches(
                                reference,
                                text
                            );

                        }
                    );

                return {

                    id:
                        item?.id || "",

                    text:
                        text,

                    matched:
                        matches.length > 0,

                    references:
                        matches

                };

            }
        );

    const matchedReferences =
        new Set();

    bibliographyResults.forEach(
        function (item) {

            item.references.forEach(
                function (reference) {

                    matchedReferences.add(
                        reference
                    );

                }
            );

        }
    );

    const missingFromBibliography =
        references.filter(
            function (reference) {

                return !matchedReferences.has(
                    reference
                );

            }
        );

    const unusedBibliography =
        bibliographyResults.filter(
            function (item) {

                return !item.matched;

            }
        );

    return {

        totalUnifiedReferences:
            references.length,

        totalBibliographyEntries:
            list.length,

        matchedCount:
            matchedReferences.size,

        missingFromBibliography:
            missingFromBibliography,

        unusedBibliography:
            unusedBibliography,

        matches:
            bibliographyResults

    };

}

async function writeFinalBibliographyToDocument(
    finalBibliography,
    bibliographyComparison
) {

    if (
        !Array.isArray(finalBibliography) ||
        finalBibliography.length === 0
    ) {
        throw new Error("Ù„Ø§ ØªÙˆØ¬Ø¯ Ù…Ø±Ø§Ø¬Ø¹.");
    }

    // =============================================
    // ØªØ·Ø¨ÙŠÙ‚ Ù†Ù…Ø· Ø§Ù„Ø¥Ø®Ø±Ø§Ø¬ Ø§Ù„Ù…Ø´ØªØ±Ùƒ
    // =============================================

    const outputBibliography =
        sortReferencesForOutput(
            finalBibliography
        );

    return await Word.run(
        async function (context) {

            const paragraphs =
                context.document.body.paragraphs;

            paragraphs.load(
                "items/text,items/isListItem"
            );

            await context.sync();

            let headingIndex = -1;

            for (
                let i = 0;
                i < paragraphs.items.length;
                i++
            ) {

                const text =
                    String(
                        paragraphs.items[i].text || ""
                    )
                        .replace(/\s+/g, " ")
                        .trim();

                if (
                    text === "Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ ÙˆØ§Ù„Ù…ØµØ§Ø¯Ø±" ||
                    text === "Ø§Ù„Ù…ØµØ§Ø¯Ø± ÙˆØ§Ù„Ù…Ø±Ø§Ø¬Ø¹"
                ) {

                    headingIndex = i;
                    break;

                }

            }

            // =============================================
            // Ù„Ø§ ØªÙˆØ¬Ø¯ Ù‚Ø§Ø¦Ù…Ø©: Ø¥Ù†Ø´Ø§Ø¡ Ø§Ù„Ù‚Ø§Ø¦Ù…Ø© ÙƒØ§Ù…Ù„Ø©
            // =============================================

            if (
                headingIndex === -1
            ) {

                const end =
                    context.document.body.getRange("End");

                end.insertParagraph(
                    "",
                    "Before"
                );

                end.insertParagraph(
                    "Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ ÙˆØ§Ù„Ù…ØµØ§Ø¯Ø±",
                    "Before"
                );

                let addedCount = 0;

                outputBibliography.forEach(
                    function (
                        reference
                    ) {

                        const text =
                            formatReferenceForOutput(
                                reference
                            );

                        if (!text) {
                            return;
                        }

                        end.insertParagraph(
                            text,
                            "Before"
                        );

                        addedCount++;

                    }
                );

                await context.sync();

                return {

                    created: true,

                    added: addedCount

                };

            }

            // =============================================
            // ØªÙˆØ¬Ø¯ Ù‚Ø§Ø¦Ù…Ø©: Ø¥Ø¶Ø§ÙØ© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù†Ø§Ù‚ØµØ© ÙÙ‚Ø·
            // =============================================

            const missing =
                bibliographyComparison &&
                Array.isArray(
                    bibliographyComparison.missingFromBibliography
                )
                    ? bibliographyComparison.missingFromBibliography
                    : [];

            if (
                missing.length === 0
            ) {

                return {

                    created: false,

                    added: 0

                };

            }

            // =============================================
            // ØªØ±ØªÙŠØ¨ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù†Ø§Ù‚ØµØ© ÙˆÙÙ‚ Ø§Ù„Ù†Ù…Ø· Ø§Ù„Ù…Ø®ØªØ§Ø±
            // =============================================

            const outputMissing =
                sortReferencesForOutput(
                    missing
                );

            // =============================================
            // Ø¢Ø®Ø± ÙÙ‚Ø±Ø© ÙÙŠ Ø§Ù„Ù…Ø³ØªÙ†Ø¯
            // =============================================

            const lastParagraph =
                paragraphs.items[
                    paragraphs.items.length - 1
                ];

            let addedCount = 0;

            outputMissing.forEach(
                function (
                    reference
                ) {

                    const text =
                        formatReferenceForOutput(
                            reference
                        );

                    if (!text) {
                        return;
                    }

                    lastParagraph.insertParagraph(
                        text,
                        "After"
                    );

                    addedCount++;

                }
            );

            await context.sync();

            return {

                created: false,

                added: addedCount

            };

        }
    );

}

function buildFinalBibliography(
    unifiedReferences,
    comparison
) {

    const references =
        Array.isArray(unifiedReferences)
            ? unifiedReferences
            : [];

    const existing =
        Array.isArray(comparison?.matches)
            ? comparison.matches
            : [];

    const result = [];

    // Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ¬ÙˆØ¯Ø© ÙÙŠ Ø§Ù„Ù‚Ø§Ø¦Ù…Ø© ÙˆØ§Ù„Ù…Ø·Ø§Ø¨Ù‚Ø©
    existing.forEach(function (item) {

        if (
            item.matched &&
            item.references &&
            item.references.length
        ) {

            result.push(
                item.references[0]
            );

        }

    });

    // Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…Ø³ØªØ´Ù‡Ø¯ Ø¨Ù‡Ø§ ÙˆØºÙŠØ± Ø§Ù„Ù…ÙˆØ¬ÙˆØ¯Ø©
    (comparison?.missingFromBibliography || [])
        .forEach(function (reference) {

            if (
                !result.includes(reference)
            ) {

                result.push(reference);

            }

        });

    return result;
}
// =====================================================
// REFERENCE PROCESSOR
// Ø§Ù„Ù…Ø­Ø±Ùƒ Ø§Ù„Ù…ÙˆØ­Ø¯ Ù„ØªÙ†Ø¸ÙŠÙ ÙˆØªØ­Ù„ÙŠÙ„ Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹
// =====================================================

function processReferenceSources(referenceSources) {

    const records = [];

    if (
        !referenceSources ||
        typeof referenceSources !== "object"
    ) {

        return records;

    }


    // =====================================================
    // Ø£Ø¯ÙˆØ§Øª Ø§Ù„ØªÙ†Ø¸ÙŠÙ Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ©
    // =====================================================

    function cleanRawText(value) {

        let text =
            String(
                value || ""
            );

        text = text.replace(
            /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g,
            " "
        );

        text = text.replace(
            /\uFFFD/g,
            " "
        );

        text = text.replace(
            /\u0002/g,
            " "
        );

        text = text.replace(
            /\s+/g,
            " "
        );

        return text.trim();

    }


    function normalizeArabicDigits(value) {

        return String(
            value || ""
        )
            .replace(
                /[Ù -Ù©]/g,
                function (digit) {

                    return String(
                        "Ù Ù¡Ù¢Ù£Ù¤Ù¥Ù¦Ù§Ù¨Ù©".indexOf(
                            digit
                        )
                    );

                }
            );

    }


    function normalizeReferenceText(value) {

        let text =
            cleanRawText(
                value
            );

        text =
            normalizeArabicDigits(
                text
            );

        text = text.replace(
            /\s\*([ØŒ,:Ø›])\s\*/g,
            "$1 "
        );

        text = text.replace(
            /\s*\/\s*/g,
            "/"
        );

        text = text.replace(
            /\s\*([â€“â€”-])\s\*/g,
            "$1"
        );

        return text.trim();

    }


    // =====================================================
    // Ø¥Ø¶Ø§ÙØ© Ù…Ø§Ø¯Ø© Ø®Ø§Ù… ÙˆØ§Ø­Ø¯Ø©
    //
    // recordId Ø§Ø®ØªÙŠØ§Ø±ÙŠ.
    //
    // Ø¥Ø°Ø§ ÙƒØ§Ù†Øª Ø§Ù„Ù…Ø§Ø¯Ø© Ø­Ø§Ø´ÙŠØ© Ø£Ùˆ Ø­Ø§Ø´ÙŠØ© Ø®ØªØ§Ù…ÙŠØ©ØŒ
    // Ù†Ø³ØªØ®Ø¯Ù… Ø§Ù„Ù‡ÙˆÙŠØ© Ø§Ù„Ø«Ø§Ø¨ØªØ© Ø§Ù„Ù‚Ø§Ø¯Ù…Ø© Ù…Ù† Word:
    //
    // footnote-1
    // footnote-2
    // endnote-1
    // endnote-2
    //
    // Ø£Ù…Ø§ Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…ØªÙ† ÙØªØ¨Ù‚Ù‰ Ø¹Ù„Ù‰ Ø§Ù„Ù†Ø¸Ø§Ù… Ø§Ù„Ø³Ø§Ø¨Ù‚.
    // =====================================================

    function addRawMaterial(
        source,
        text,
        metadata = {},
        recordId = ""
    ) {

        const cleanedText =
            normalizeReferenceText(
                text
            );

        if (!cleanedText) {

            return;

        }

        records.push({

            id:
                String(
                    recordId ||
                    `reference-${records.length + 1}`
                ),

            source:
                source,

            kind:
                "raw",

            originalText:
                String(
                    text || ""
                ).trim(),

            cleanedText:
                cleanedText,

            context:
                cleanedText,

            ...metadata

        });

    }


    // =====================================================
    // 1. Ø§Ù„Ù…ØªÙ†
    // =====================================================

    const mainText =
        String(
            referenceSources.mainText || ""
        );


    if (mainText) {

        const parentheticalPatterns = [
            /\(([^()\n]{2,400})\)/g,
            /\[([^\[\]\n]{2,400})\]/g,
            /ï¼ˆ([^ï¼ˆï¼‰\n]{2,400})ï¼‰/g,
            /ã€([^ã€ã€‘\n]{2,400})ã€‘/g
        ];


        parentheticalPatterns.forEach(
            function (pattern) {

                let match;

                while (
                    (
                        match =
                            pattern.exec(
                                mainText
                            )
                    ) !== null
                ) {

                    const value =
                        String(
                            match[1] || ""
                        ).trim();

                    if (!value) {

                        continue;

                    }

                    addRawMaterial(
                        "main-text",
                        value,
                        {
                            position:
                                match.index,

                            extraction:
                                "parenthetical"
                        }
                    );

                }

            }
        );


        const verbalPattern =
            /(?:Ø§Ù†Ø¸Ø±|ÙŠÙ†Ø¸Ø±|Ø±Ø§Ø¬Ø¹|Ø§Ù„Ù…ØµØ¯Ø±|Ù†Ù‚Ù„Ø§Ù‹ Ø¹Ù†|Ù†Ù‚Ù„Ù‹Ø§ Ø¹Ù†)\s*[:ï¼š]?\s*([^.\nØ›]{3,400})/gi;


        let verbalMatch;

        while (
            (
                verbalMatch =
                    verbalPattern.exec(
                        mainText
                    )
            ) !== null
        ) {

            const fullText =
                String(
                    verbalMatch[0] || ""
                ).trim();

            if (!fullText) {

                continue;

            }

            addRawMaterial(
                "main-text",
                fullText,
                {
                    position:
                        verbalMatch.index,

                    extraction:
                        "verbal"
                }
            );

        }

    }


    // =====================================================
    // 2. Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø³ÙÙ„ÙŠØ©
    //
    // Ø§Ù„Ø­Ø§Ø´ÙŠØ© Ù†ÙØ³Ù‡Ø§ ÙˆØ­Ø¯Ø© Ø§Ù„ØªØ­Ù„ÙŠÙ„.
    //
    // Ø§Ù„Ø£Ù‡Ù…:
    // Ù†Ù…Ø±Ø± note.id ÙƒÙ‡ÙˆÙŠØ© Ø§Ù„Ù…Ø§Ø¯Ø©.
    // =====================================================

    if (
        Array.isArray(
            referenceSources.footnotes
        )
    ) {

        referenceSources.footnotes.forEach(
            function (
                note,
                index
            ) {

                const noteText =
                    note?.rawText ||
                    note?.text ||
                    "";

                addRawMaterial(
                    "footnote",
                    noteText,
                    {
                        noteNumber:
                            note?.number ||
                            index + 1,

                        marker:
                            note?.reference ||
                            "",

                        extraction:
                            "whole-footnote"
                    },

                    note?.id ||
                    `footnote-${index + 1}`

                );

            }
        );

    }


    // =====================================================
    // 3. Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ Ø§Ù„Ø®ØªØ§Ù…ÙŠØ©
    //
    // Ù†Ø³ØªØ®Ø¯Ù… Ø§Ù„Ù‡ÙˆÙŠØ© Ø§Ù„Ø¯Ø§Ø®Ù„ÙŠØ© Ù†ÙØ³Ù‡Ø§.
    // =====================================================

    if (
        Array.isArray(
            referenceSources.endnotes
        )
    ) {

        referenceSources.endnotes.forEach(
            function (
                note,
                index
            ) {

                const noteText =
                    note?.rawText ||
                    note?.text ||
                    "";

                addRawMaterial(
                    "endnote",
                    noteText,
                    {
                        noteNumber:
                            note?.number ||
                            index + 1,

                        marker:
                            note?.reference ||
                            "",

                        extraction:
                            "whole-endnote"
                    },

                    note?.id ||
                    `endnote-${index + 1}`

                );

            }
        );

    }


    // =====================================================
    // 4. Ø¥Ø²Ø§Ù„Ø© Ø§Ù„ØªÙƒØ±Ø§Ø± Ø§Ù„ØªÙ‚Ù†ÙŠ ÙÙ‚Ø·
    //
    // Ù„Ø§ Ù†Ø³ØªØ®Ø¯Ù… noteNumber ÙƒÙ‡ÙˆÙŠØ© Ù„Ù„Ø­Ø§Ø´ÙŠØ©Ø›
    // Ù„Ø£Ù† Ø§Ù„Ø±Ù‚Ù… Ø§Ù„Ø¸Ø§Ù‡Ø± Ù‚Ø¯ ÙŠØ¹Ø§Ø¯ ØªØ±Ù‚ÙŠÙ…Ù‡ ÙÙŠ Word.
    //
    // Ø§Ù„Ø­ÙˆØ§Ø´ÙŠ ØªØ¹ØªÙ…Ø¯ Ø¹Ù„Ù‰ id Ø§Ù„Ø¯Ø§Ø®Ù„ÙŠ.
    // Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…ØªÙ† ØªØ¹ØªÙ…Ø¯ Ø¹Ù„Ù‰ Ø§Ù„Ù…ÙØªØ§Ø­ Ø§Ù„ØªÙ‚Ù†ÙŠ Ø§Ù„Ø³Ø§Ø¨Ù‚.
    // =====================================================

    const seen =
        new Set();


    return records.filter(
        function (
            record
        ) {

            let key = "";


            if (
                record.source === "footnote" ||
                record.source === "endnote"
            ) {

                key =
                    [
                        record.source,
                        record.id
                    ].join("|");

            }
            else {

                key =
                    [
                        record.source,
                        record.position ?? "",
                        record.cleanedText
                    ].join("|");

            }


            if (
                seen.has(key)
            ) {

                return false;

            }


            seen.add(key);

            return true;

        }
    );

}

// =====================================================
// AI UNIFIED REFERENCE ANALYZER
// ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ù…ÙˆØ§Ø¯ ÙˆØ¨Ù†Ø§Ø¡ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø© ÙÙŠ Ø·Ù„Ø¨ ÙˆØ§Ø­Ø¯
// =====================================================

async function analyzeAndBuildFinalReferencesWithAI(
    processedReferences
) {

    if (
        !Array.isArray(processedReferences) ||
        processedReferences.length === 0
    ) {

        return [];

    }


    const settings =
        getSavedSettings();


    const provider =
        String(
            settings.provider || "openrouter"
        ).toLowerCase();


    const key =
        String(
            settings.key || ""
        ).trim();


    const model =
        String(
            settings.model || ""
        ).trim();


    if (
        settings.provider !==
        "duckai" &&
        !key
    ) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… Ø¥Ø¯Ø®Ø§Ù„ Ù…ÙØªØ§Ø­ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ Ù…Ù† Ø§Ù„Ø¥Ø¹Ø¯Ø§Ø¯Ø§Øª."
        );

    }


    if (!model) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… ØªØ­Ø¯ÙŠØ¯ Ù†Ù…ÙˆØ°Ø¬ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ Ù…Ù† Ø§Ù„Ø¥Ø¹Ø¯Ø§Ø¯Ø§Øª."
        );

    }


    // =================================================
    // Ø¥Ø¹Ø¯Ø§Ø¯ Ø§Ù„Ù…ÙˆØ§Ø¯ Ø§Ù„ØªÙŠ Ø³ØªØ±Ø³Ù„ Ø¥Ù„Ù‰ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ
    // =================================================

    const materials =
        processedReferences.map(
            function (
                material,
                index
            ) {

                return {

                    materialId:
                        String(
                            material.id ||
                            `material-${index + 1}`
                        ),

                    source:
                        String(
                            material.source || ""
                        ),

                    kind:
                        String(
                            material.kind || ""
                        ),

                    noteNumber:
                        material.noteNumber ??
                        null,

                    marker:
                        String(
                            material.marker || ""
                        ),

                    text:
                        String(
                            material.originalText ||
                            material.cleanedText ||
                            material.text ||
                            ""
                        ),

                    context:
                        String(
                            material.context ||
                            ""
                        )

                };

            }
        );


    // =================================================
    // Ø§Ù„ØªØ¹Ù„ÙŠÙ…Ø§Øª Ø§Ù„Ø±Ø¦ÙŠØ³ÙŠØ©
    // =================================================

    const systemPrompt = `

Ø£Ù†Øª Ù…Ø­Ù„Ù„ Ù…Ø±Ø§Ø¬Ø¹ Ø£ÙƒØ§Ø¯ÙŠÙ…ÙŠ Ù…ØªØ®ØµØµ ÙÙŠ Ø§Ù„Ø¯Ø±Ø§Ø³Ø§Øª Ø§Ù„Ø¹Ø±Ø¨ÙŠØ©
ÙˆØ§Ù„Ø¯Ø±Ø§Ø³Ø§Øª Ø§Ù„Ø¥Ø³Ù„Ø§Ù…ÙŠØ© ÙˆØ§Ù„ÙÙ‚Ù‡ ÙˆØ£ØµÙˆÙ„ Ø§Ù„ÙÙ‚Ù‡.

Ø³ØªØªÙ„Ù‚Ù‰ Ù…ÙˆØ§Ø¯ Ø®Ø§Ù… Ù…Ø£Ø®ÙˆØ°Ø© Ù…Ù†:
- Ù…ØªÙ† Ù…Ø³ØªÙ†Ø¯ Word
- Ø­ÙˆØ§Ø´ÙŠ Ø³ÙÙ„ÙŠØ©
- Ø­ÙˆØ§Ø´ÙŠ Ø®ØªØ§Ù…ÙŠØ©

Ù…Ù‡Ù…ØªÙƒ Ø£Ù† ØªÙ†ØªØ¬ Ù…Ø¨Ø§Ø´Ø±Ø© Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø© Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ©.

Ù„Ø§ Ø£Ø±ÙŠØ¯ Ù…Ù†Ùƒ Ù‚Ø§Ø¦Ù…Ø© Ø¨Ø§Ù„Ù…ÙˆØ§Ø¯ Ø§Ù„Ø®Ø§Ù….
Ù„Ø§ Ø£Ø±ÙŠØ¯ Ù…Ù†Ùƒ Ù†ØªÙŠØ¬Ø© ØªØ­Ù„ÙŠÙ„ Ø£ÙˆÙ„ÙŠ Ù„ÙƒÙ„ Ù…Ø§Ø¯Ø©.
Ø£Ø±ÙŠØ¯ ÙÙ‚Ø· Ø§Ù„Ø³Ø¬Ù„Ø§Øª Ø§Ù„Ù…Ø±Ø¬Ø¹ÙŠØ© Ø§Ù„Ù…ÙˆØ­Ø¯Ø© Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ©.

Ø§Ù„Ù‚ÙˆØ§Ø¹Ø¯:

1. Ø§Ø³ØªØ®Ø±Ø¬ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ø¨Ø¨Ù„ÙŠÙˆØºØ±Ø§ÙÙŠØ© Ø§Ù„Ø­Ù‚ÙŠÙ‚ÙŠØ© ÙÙ‚Ø·.

2. ÙˆØ­Ù‘Ø¯ Ø§Ù„ØµÙŠØº Ø§Ù„Ù…Ø®ØªÙ„ÙØ© Ø§Ù„ØªÙŠ ØªØ´ÙŠØ± Ø¥Ù„Ù‰ Ø§Ù„ÙƒØªØ§Ø¨ Ù†ÙØ³Ù‡.
Ù…Ø«Ø§Ù„:
"Ø§Ù„Ø²Ø±ÙƒØ´ÙŠØŒ Ø§Ù„Ø¨Ø­Ø± Ø§Ù„Ù…Ø­ÙŠØ· 8/85"
Ùˆ
"Ø§Ù„Ø²Ø±ÙƒØ´ÙŠØŒ Ø§Ù„Ø¨Ø­Ø± Ø§Ù„Ù…Ø­ÙŠØ· ÙÙŠ Ø£ØµÙˆÙ„ Ø§Ù„ÙÙ‚Ù‡ØŒ Ø·1ØŒ 8/85"
Ù‡Ù…Ø§ Ù…Ø±Ø¬Ø¹ ÙˆØ§Ø­Ø¯ Ø¥Ø°Ø§ ÙƒØ§Ù† Ø§Ù„Ø³ÙŠØ§Ù‚ ÙŠØ³Ù…Ø­ Ø¨Ø°Ù„Ùƒ.

3. Ø§Ø®ØªÙ„Ø§Ù Ø§Ù„ØµÙØ­Ø© Ø£Ùˆ Ø§Ù„Ø¬Ø²Ø¡ Ù„Ø§ ÙŠØ¬Ø¹Ù„ Ø§Ù„ÙƒØªØ§Ø¨ Ù…Ø±Ø¬Ø¹Ù‹Ø§ Ø¬Ø¯ÙŠØ¯Ù‹Ø§.
ÙŠØ¬Ø¨ ÙˆØ¶Ø¹ Ø¬Ù…ÙŠØ¹ Ù…ÙˆØ§Ø¶Ø¹ Ø§Ù„Ø§Ø³ØªØ´Ù‡Ø§Ø¯ Ø¯Ø§Ø®Ù„ locations.

4. Ø§Ø®ØªÙ„Ø§Ù Ø·Ø±ÙŠÙ‚Ø© ÙƒØªØ§Ø¨Ø© Ø§Ù„Ù…Ø±Ø¬Ø¹ Ù„Ø§ ÙŠØ¬Ø¹Ù„Ù‡ Ù…Ø±Ø¬Ø¹Ù‹Ø§ Ø¬Ø¯ÙŠØ¯Ù‹Ø§.
Ø¶Ø¹ Ø§Ù„ØµÙŠØº Ø§Ù„Ø£ØµÙ„ÙŠØ© ÙÙŠ variants.

5. Ø§Ø­ØªÙØ¸ Ø¨ÙƒÙ„ materialId Ø§Ù„ØªÙŠ Ø§Ø³ØªÙØ®Ø¯Ù…Øª ÙÙŠ Ø§Ù„Ù…Ø±Ø¬Ø¹ Ø¯Ø§Ø®Ù„ occurrences.

6. "Ø§Ù„Ù…ØµØ¯Ø± Ù†ÙØ³Ù‡" Ùˆ"Ø§Ù„Ù…Ø±Ø¬Ø¹ Ù†ÙØ³Ù‡" Ù„ÙŠØ³Øª Ù…Ø±Ø§Ø¬Ø¹ Ø¬Ø¯ÙŠØ¯Ø©.
Ø§Ø±Ø¨Ø·Ù‡Ø§ Ø¨Ø§Ù„Ù…Ø±Ø¬Ø¹ Ø§Ù„Ø³Ø§Ø¨Ù‚ Ø§Ù„Ù…Ù†Ø§Ø³Ø¨ Ø¹Ù†Ø¯ Ø§Ù„Ø¥Ù…ÙƒØ§Ù†.

7. Ù„Ø§ ØªØ±Ø¨Ø· "Ø§Ù„Ù…ØµØ¯Ø± Ù†ÙØ³Ù‡" Ø¨Ù…Ø±Ø¬Ø¹ Ø³Ø§Ø¨Ù‚ Ø¥Ø°Ø§ ÙƒØ§Ù† Ø§Ù„Ø±Ø¨Ø· ØºÙŠØ± Ù…ÙˆØ«ÙˆÙ‚.
Ø¹Ù†Ø¯ Ø§Ù„Ø´Ùƒ Ø§Ø¬Ø¹Ù„ needsReview = true.

8. Ø¥Ø°Ø§ Ø§Ø­ØªÙˆØª Ù…Ø§Ø¯Ø© ÙˆØ§Ø­Ø¯Ø© Ø¹Ù„Ù‰ Ø¹Ø¯Ø© Ù…Ø±Ø§Ø¬Ø¹:
Ø£Ù†Ø´Ø¦ Ø³Ø¬Ù„Ø§Øª Ù…Ø³ØªÙ‚Ù„Ø© Ù„ÙƒÙ„ Ù…Ø±Ø¬Ø¹.

9. Ù„Ø§ ØªØ¹ØªØ¨Ø± Ø¥Ø­Ø§Ù„Ø§Øª ØµÙØ­Ø§Øª Ø§Ù„Ø¯Ø±Ø§Ø³Ø© Ù…Ø«Ù„:
"Øµ 413"
"Øµ 25-26"
"ÙÙŠ Ù‡Ø°Ù‡ Ø§Ù„Ø¯Ø±Ø§Ø³Ø© Øµ 67"
Ù…Ø±Ø§Ø¬Ø¹ Ø¨Ø¨Ù„ÙŠÙˆØºØ±Ø§ÙÙŠØ©.

10. Ù„Ø§ ØªØ¹ØªØ¨Ø± Ø§Ù„Ù…ØµØ·Ù„Ø­Ø§Øª Ø£Ùˆ Ø§Ù„ØªÙˆØ§Ø±ÙŠØ® Ø£Ùˆ Ø§Ù„Ø¬Ù…Ù„ Ø§Ù„Ø´Ø§Ø±Ø­Ø© Ù…Ø±Ø§Ø¬Ø¹.

11. ØªØ®Ø±ÙŠØ¬ Ø§Ù„Ø­Ø¯ÙŠØ« ÙŠØ¬Ø¨ Ø£Ù† ÙŠØ¨Ù‚Ù‰ Ù…Ù† Ø§Ù„Ù†ÙˆØ¹ hadith ÙˆÙ„ÙŠØ³ book.

12. Ø§Ù„Ù…Ø¬Ù„Ø§Øª ÙˆØ§Ù„Ø¯ÙˆØ±ÙŠØ§Øª ØªÙƒÙˆÙ† Ù…Ù† Ø§Ù„Ù†ÙˆØ¹ journal.

13. Ù„Ø§ ØªØ®ØªØ±Ø¹:
- Ø§Ø³Ù… Ù…Ø¤Ù„Ù
- Ø¹Ù†ÙˆØ§Ù† ÙƒØªØ§Ø¨
- Ø¯Ø§Ø± Ù†Ø´Ø±
- Ù…Ø¯ÙŠÙ†Ø©
- Ø³Ù†Ø©
- Ø±Ù‚Ù… Ù…Ø¬Ù„Ø¯
- Ø±Ù‚Ù… ØµÙØ­Ø©

Ø¥Ø°Ø§ Ø¸Ù‡Ø± Ø§Ø³Ù… Ø§Ù„Ù…Ø¤Ù„Ù ÙƒØ§Ù…Ù„Ù‹Ø§ ÙÙŠ Ù†Øµ Ø§Ù„Ø¥Ø­Ø§Ù„Ø©ØŒ ÙØ§Ø­ØªÙØ¸ Ø¨Ù‡ ÙƒÙ…Ø§ ÙˆØ±Ø¯ ÙÙŠ Ø­Ù‚Ù„ authorFullØŒ ÙˆÙ„Ø§ ØªØ®ØªØµØ± Ù‡Ø°Ø§ Ø§Ù„Ø­Ù‚Ù„ ÙˆÙ„Ø§ ØªØ³ØªÙ†ØªØ¬ Ø§Ø³Ù…Ù‹Ø§ ÙƒØ§Ù…Ù„Ù‹Ø§ ØºÙŠØ± Ù…ÙˆØ¬ÙˆØ¯ ÙÙŠ Ø§Ù„Ù…Ø§Ø¯Ø©. ÙˆÙŠØ¸Ù„ Ø­Ù‚Ù„ author Ø®Ø§Ø¶Ø¹Ù‹Ø§ Ù„Ù„ØªÙˆØ­ÙŠØ¯ Ø¥Ù„Ù‰ Ø§Ù„Ø§Ø³Ù… Ø§Ù„Ø¹Ù„Ù…ÙŠ Ø§Ù„Ù…Ø®ØªØµØ±.

Ø¥Ø°Ø§ Ù„Ù… ØªÙƒÙ† Ø§Ù„Ù…Ø¹Ù„ÙˆÙ…Ø© Ù…ÙˆØ¬ÙˆØ¯Ø© ÙÙ„Ø§ ØªØ®ØªØ±Ø¹Ù‡Ø§.

14. Ø¥Ø°Ø§ ÙƒØ§Ù† Ø±Ù‚Ù… Ø£Ùˆ Ù…Ø¹Ù„ÙˆÙ…Ø© ØªØ¨Ø¯Ùˆ Ø®Ø·Ø£ Ù…Ø·Ø¨Ø¹ÙŠÙ‹Ø§ ÙÙŠ Ø§Ù„Ù…ØµØ¯Ø± Ø§Ù„Ø£ØµÙ„ÙŠ:
Ø§Ø­ØªÙØ¸ Ø¨Ù‡Ø§ ÙƒÙ…Ø§ Ù‡ÙŠØŒ ÙˆØ¶Ø¹ Ù…Ù„Ø§Ø­Ø¸Ø© ÙÙŠ notes.

15. Ù„Ø§ ØªØ¯Ù…Ø¬ Ù…Ø±Ø¬Ø¹ÙŠÙ† Ù„Ù…Ø¬Ø±Ø¯ ØªØ´Ø§Ø¨Ù‡ Ø§Ù„Ø¹Ù†ÙˆØ§Ù†.
ÙŠØ¬Ø¨ Ø£Ù† ØªØªÙˆÙØ± Ù‚Ø±Ø§Ø¦Ù† ÙƒØ§ÙÙŠØ© Ø¹Ù„Ù‰ Ø£Ù†Ù‡Ù…Ø§ Ø§Ù„ÙƒØªØ§Ø¨ Ù†ÙØ³Ù‡.

16. Ø¹Ù†Ø¯ ÙˆØ¬ÙˆØ¯ Ø§Ø³Ù… Ù…Ø®ØªØµØ± Ù„Ù„ÙƒØªØ§Ø¨ ÙˆØ§Ø³Ù… ÙƒØ§Ù…Ù„ Ù„Ù†ÙØ³ Ø§Ù„ÙƒØªØ§Ø¨ØŒ ÙŠØ¬ÙˆØ² ØªÙˆØ­ÙŠØ¯Ù‡Ù…Ø§ Ø¥Ø°Ø§ ÙƒØ§Ù† Ø§Ù„Ø³ÙŠØ§Ù‚ ÙˆØ§Ø¶Ø­Ù‹Ø§.

17. Ø£Ø¹Ø¯ Ø¬Ù…ÙŠØ¹ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø©ØŒ Ø­ØªÙ‰ Ø§Ù„Ù…Ø±Ø¬Ø¹ Ø§Ù„Ø°ÙŠ Ø¸Ù‡Ø± Ù…Ø±Ø© ÙˆØ§Ø­Ø¯Ø©.

18. confidence Ø¨ÙŠÙ† 0 Ùˆ1.

19. needsReview = true Ø¹Ù†Ø¯Ù…Ø§ ÙŠÙƒÙˆÙ† Ø§Ù„ØªØ¹Ø±Ù Ø£Ùˆ Ø§Ù„Ø¯Ù…Ø¬ ØºÙŠØ± Ù…Ø¤ÙƒØ¯.

20. Ø£Ø¹Ø¯ JSON ÙÙ‚Ø·.
Ù„Ø§ ØªØ³ØªØ®Ø¯Ù… Markdown.
Ù„Ø§ ØªØ¶Ù Ø£ÙŠ Ø´Ø±Ø­ Ù‚Ø¨Ù„ JSON Ø£Ùˆ Ø¨Ø¹Ø¯Ù‡.

Ø§Ù„ØµÙŠØºØ©:

{
  "references": [
    {
      "id": "ref-1",
      "type": "book",
      "author": "",
      "authorFull": "",
      "title": "",
      "edition": "",
      "editor": "",
      "publisher": "",
      "city": "",
      "year": "",
      "locations": [
        {
          "volume": "",
          "page": "",
          "pageRange": ""
        }
      ],
      "variants": [],
      "occurrences": [],
      "notes": "",
      "confidence": 0.0,
      "needsReview": false
    }
  ]
}

Ø£Ù†ÙˆØ§Ø¹ type Ø§Ù„Ù…Ø³Ù…ÙˆØ­ Ø¨Ù‡Ø§:
book
journal
hadith

Ù„Ø§ ØªØ¶Ø¹ explanatory Ø£Ùˆ internal-reference Ø£Ùˆ review Ø¯Ø§Ø®Ù„ references.
Ù‡Ø°Ù‡ Ù…ÙˆØ§Ø¯ Ù„Ø§ ØªØ¯Ø®Ù„ Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ©.

ÙÙŠ occurrences Ø§Ø³ØªØ®Ø¯Ù… materialId ÙÙ‚Ø·.
`;


    const userPrompt =
        [
            "Ø­Ù„Ù„ Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„ØªØ§Ù„ÙŠØ© ÙˆØ§Ø¨Ù†Ù Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø© Ù…Ø¨Ø§Ø´Ø±Ø©.",
            "",
            JSON.stringify(
                materials,
                null,
                2
            )
        ].join("\n");


    let result;


    // =================================================
    // Gemini
    // =================================================

    if (
        provider ===
        "gemini"
    ) {

        const response =
            await fetch(
                `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(normalizeGeminiModel(model))}:generateContent?key=${encodeURIComponent(key)}`,
                {

                    method:
                        "POST",

                    headers:
                        {
                            "Content-Type":
                                "application/json"
                        },

                    body:
                        JSON.stringify({

                            systemInstruction:
                                {
                                    parts:
                                        [
                                            {
                                                text:
                                                    systemPrompt
                                            }
                                        ]
                                },

                            contents:
                                [
                                    {
                                        role:
                                            "user",

                                        parts:
                                            [
                                                {
                                                    text:
                                                        userPrompt
                                                }
                                            ]
                                    }
                                ],

                            generationConfig:
                                {
                                    temperature:
                                        0.1,

                                    maxOutputTokens:
                                        12000
                                }

                        })

                }
            );


        result =
            await readJSON(
                response
            );


        if (
            !response.ok
        ) {

            throw new Error(
                getAPIError(
                    result,
                    "ÙØ´Ù„ ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø¨Ø§Ø³ØªØ®Ø¯Ø§Ù… Gemini."
                )
            );

        }


        const answer =
            extractGeminiAnswer(
                result
            );


        return parseUnifiedReferenceJSON(
            answer
        );

    }


    // =================================================
    // OpenAI / OpenRouter / Groq
    // =================================================

    const endpoint =
        provider === "openai"

            ? "https://api.openai.com/v1/chat/completions"

            : provider === "groq"

                ? "https://api.groq.com/openai/v1/chat/completions"

                : "https://openrouter.ai/api/v1/chat/completions";


    const headers = {

        "Content-Type":
            "application/json",

        "Authorization":
            "Bearer " + key

    };


    if (
        provider ===
        "openrouter"
    ) {

        headers[
            "HTTP-Referer"
        ] =
            window.location.href;

        headers[
            "X-Title"
        ] =
            "Research Tools";

    }


    const response =
        await fetch(
            endpoint,
            {

                method:
                    "POST",

                headers:
                    headers,

                body:
                    JSON.stringify({

                        model:
                            model,

                        messages:
                            [
                                {
                                    role:
                                        "system",

                                    content:
                                        systemPrompt
                                },

                                {
                                    role:
                                        "user",

                                    content:
                                        userPrompt
                                }
                            ],

                        temperature:
                            0.1,

                        max_tokens:
                            provider ===
                            "groq"
                                ? 12000
                                : 14000

                    })

            }
        );


    result =
        await readJSON(
            response
        );


    if (
        !response.ok
    ) {

        throw new Error(
            getAPIError(
                result,
                `ÙØ´Ù„ ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø¨Ø§Ø³ØªØ®Ø¯Ø§Ù… ${provider}.`
            )
        );

    }


    const answer =
        extractOpenAIStyleAnswer(
            result,
            provider
        );


    return parseUnifiedReferenceJSON(
        answer
    );

}
// =====================================================
// PARSE UNIFIED REFERENCE JSON
// =====================================================

function parseUnifiedReferenceJSON(
    text
) {

    let raw =
        String(
            text || ""
        ).trim();


    if (!raw) {

        throw new Error(
            "Ù„Ù… ÙŠÙØ¹Ø¯ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ Ø£ÙŠ Ø¨ÙŠØ§Ù†Ø§Øª Ù„Ù„Ù…Ø±Ø§Ø¬Ø¹."
        );

    }


    raw =
        raw.replace(
            /^```json\s*/i,
            ""
        );


    raw =
        raw.replace(
            /^```\s*/i,
            ""
        );


    raw =
        raw.replace(
            /\s*```$/i,
            ""
        );


    let parsed;


    try {

        parsed =
            JSON.parse(
                raw
            );

    }
    catch (
        error
    ) {

        console.error(
            "Ø§Ù„Ù†Øµ Ø§Ù„Ø°ÙŠ Ø£Ø¹Ø§Ø¯Ù‡ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ:",
            raw
        );


        throw new Error(
            "ØªØ¹Ø°Ø± Ù‚Ø±Ø§Ø¡Ø© Ù†ØªÙŠØ¬Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹ Ø§Ù„Ù…ÙˆØ­Ø¯Ø© Ø§Ù„ØªÙŠ Ø£Ø¹Ø§Ø¯Ù‡Ø§ Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ."
        );

    }


    if (
        !parsed ||
        !Array.isArray(
            parsed.references
        )
    ) {

        throw new Error(
            "Ù†ØªÙŠØ¬Ø© Ø§Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ Ù„Ø§ ØªØ­ØªÙˆÙŠ Ø¹Ù„Ù‰ Ù‚Ø§Ø¦Ù…Ø© Ù…Ø±Ø§Ø¬Ø¹ ØµØ­ÙŠØ­Ø©."
        );

    }


    return parsed.references;

}
// =====================================================
// PARSE REFERENCE RECORD
// ØªØ­Ù„ÙŠÙ„ Ù…ÙƒÙˆÙ†Ø§Øª Ø§Ù„Ù…Ø±Ø¬Ø¹ Ø§Ù„ÙˆØ§Ø­Ø¯
// =====================================================

function parseReferenceRecord(record) {

    if (
        !record ||
        typeof record !== "object"
    ) {
        return null;
    }


    const originalText =
        String(
            record.cleanedText ||
            record.originalText ||
            ""
        ).trim();


    if (!originalText) {
        return null;
    }


    // =================================================
    // Ø§Ù„Ø³Ø¬Ù„ Ø§Ù„Ø£Ø³Ø§Ø³ÙŠ
    // =================================================

    const parsed = {

        id:
            record.id || "",

        source:
            record.source || "",

        kind:
            record.kind || "",

        noteNumber:
            record.noteNumber ||
            null,

        originalText:
            originalText,

        author:
            "",

        title:
            "",

        volume:
            "",

        page:
            "",

        pageRange:
            "",

        edition:
            "",

        editor:
            "",

        publisher:
            "",

        city:
            "",

        year:
            "",

        referenceType:
            "unknown",

        confidence:
            0,

        unresolved:
            []

    };


    // =================================================
    // Ø§Ù„Ø¥Ø­Ø§Ù„Ø§Øª Ø§Ù„ØªÙŠ Ù„Ø§ ØªØ­ØªØ§Ø¬ ØªÙÙƒÙŠÙƒÙ‹Ø§ Ø§Ù„Ø¢Ù†
    // =================================================

    if (
        record.kind === "internal"
    ) {

        parsed.referenceType =
            "internal";

        parsed.confidence =
            1;

        return parsed;

    }


    if (
        record.kind === "ibid"
    ) {

        parsed.referenceType =
            "ibid";

        parsed.confidence =
            1;

        return parsed;

    }


    if (
        record.kind === "hadith"
    ) {

        parsed.referenceType =
            "hadith";

    }


    // =================================================
    // Ù†Ø³Ø®Ø© Ù„Ù„Ø¹Ù…Ù„
    // =================================================

    let text =
        originalText;


    // Ø¥Ø²Ø§Ù„Ø© "Ø§Ù†Ø¸Ø±:" ÙˆÙ…Ø§ Ø´Ø§Ø¨Ù‡Ù‡Ø§
    text =
        text.replace(
            /^(?:Ø§Ù†Ø¸Ø±|ÙŠÙ†Ø¸Ø±|Ù†Ù‚Ù„Ø§Ù‹ Ø¹Ù†|Ù†Ù‚Ù„Ù‹Ø§ Ø¹Ù†)\s*[:ï¼š]?\s*/i,
            ""
        ).trim();


    // =================================================
    // Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ø·Ø¨Ø¹Ø©
    // =================================================

    const editionMatch =
        text.match(
            /(?:Ø·|Ø§Ù„Ø·Ø¨Ø¹Ø©)\s*\.?\s*([0-9Ù -Ù©]+)/i
        );


    if (editionMatch) {

        parsed.edition =
            editionMatch[1];

    }


    // =================================================
    // Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ø¬Ø²Ø¡/Ø§Ù„ØµÙØ­Ø©
    //
    // 8/85
    // 2/161
    // =================================================

    const volumePageMatch =
        text.match(
            /(?:Ø¬\s*)?([0-9Ù -Ù©]+)\s*\/\s*([0-9Ù -Ù©]+)/
        );


    if (volumePageMatch) {

        parsed.volume =
            volumePageMatch[1];

        parsed.page =
            volumePageMatch[2];

    }


    // =================================================
    // Ø§Ø³ØªØ®Ø±Ø§Ø¬ Øµ 115
    // =================================================

    const pageMatch =
        text.match(
            /(?:Øµ|ØµÙØ­Ø©)\s*\.?\s*([0-9Ù -Ù©]+)(?:\s*[-â€“â€”]\s*([0-9Ù -Ù©]+))?/i
        );


    if (pageMatch) {

        if (
            !parsed.page
        ) {

            parsed.page =
                pageMatch[1];

        }


        if (
            pageMatch[2]
        ) {

            parsed.pageRange =
                `${pageMatch[1]}-${pageMatch[2]}`;

        }

    }


    // =================================================
    // Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ø³Ù†Ø©
    // =================================================

    const yearMatch =
        text.match(
            /\b([0-9Ù -Ù©]{4})\s*(?:Ù‡Ù€|Ù‡|Ù…)\b/
        );


    if (yearMatch) {

        parsed.year =
            yearMatch[1];

    }


    // =================================================
    // Ø§Ù„Ù…Ø­Ù‚Ù‚
    // =================================================

    const editorMatch =
        text.match(
            /ØªØ­Ù‚ÙŠÙ‚\s*[:ï¼š]?\s*([^ØŒØ›.]+)/
        );


    if (editorMatch) {

        parsed.editor =
            editorMatch[1].trim();

    }


    // =================================================
    // Ø§Ù„Ù†Ø§Ø´Ø±
    // =================================================

    const publisherMatch =
        text.match(
            /(?:Ø¯Ø§Ø±|Ù…Ø¤Ø³Ø³Ø©)\s+([^ØŒØ›.]+)/
        );


    if (publisherMatch) {

        parsed.publisher =
            `${publisherMatch[0]}`.trim();

    }


    // =================================================
    // Ù…Ø¯ÙŠÙ†Ø© Ø§Ù„Ù†Ø´Ø±
    // =================================================

    const cityMatch =
        text.match(
            /(?:Ø¨ÙŠØ±ÙˆØª|Ø§Ù„Ù‚Ø§Ù‡Ø±Ø©|Ø¯Ù…Ø´Ù‚|Ø§Ù„Ø±ÙŠØ§Ø¶|Ø¨ØºØ¯Ø§Ø¯|Ù…ÙƒØ©|Ø§Ù„Ù…Ø¯ÙŠÙ†Ø©|Ø¹Ù…Ø§Ù†|Ø¬Ø¯Ø©|Ø§Ù„ÙƒÙˆÙŠØª|Ø§Ù„Ø¯ÙˆØ­Ø©|Ø¯Ø¨ÙŠ)/
        );


    if (cityMatch) {

        parsed.city =
            cityMatch[0];

    }


    // =================================================
    // ØªØ­Ø¯ÙŠØ¯ Ø¹Ù†ÙˆØ§Ù† Ø§Ù„ÙƒØªØ§Ø¨ ÙˆØ§Ù„Ù…Ø¤Ù„Ù
    //
    // Ø§Ù„Ù‚Ø§Ø¹Ø¯Ø© Ø§Ù„Ø£ÙˆÙ„ÙŠØ©:
    // "Ø§Ù„Ù…Ø¤Ù„ÙØŒ Ø§Ù„Ø¹Ù†ÙˆØ§Ù†ØŒ Ø§Ù„Ø¨ÙŠØ§Ù†Ø§Øª..."
    // =================================================

    const parts =
        text
            .split("ØŒ")
            .map(
                function (item) {

                    return item.trim();

                }
            )
            .filter(
                Boolean
            );


    if (
        parts.length >= 2
    ) {

        // Ø§Ù„Ø¬Ø²Ø¡ Ø§Ù„Ø£ÙˆÙ„ Ù…Ø±Ø´Ø­ Ù„Ù„Ù…Ø¤Ù„Ù
        parsed.author =
            parts[0];


        // Ø§Ù„Ø¬Ø²Ø¡ Ø§Ù„Ø«Ø§Ù†ÙŠ Ù…Ø±Ø´Ø­ Ù„Ø¹Ù†ÙˆØ§Ù† Ø§Ù„ÙƒØªØ§Ø¨
        parsed.title =
            parts[1];


        parsed.confidence =
            0.65;

    }
    else {

        // Ø¥Ø°Ø§ Ù„Ù… ØªÙˆØ¬Ø¯ ÙØ§ØµÙ„Ø© Ø¹Ø±Ø¨ÙŠØ©ØŒ
        // Ù†Ø­Ø§ÙˆÙ„ Ø§Ù„Ø¨Ø­Ø« Ø¹Ù† Ø¨Ù†ÙŠØ© ÙˆØ§Ø¶Ø­Ø©

        const colonParts =
            text.split(":");


        if (
            colonParts.length >= 2
        ) {

            parsed.author =
                colonParts[0].trim();

            parsed.title =
                colonParts[1]
                    .trim();

            parsed.confidence =
                0.5;

        }

    }


    // =================================================
    // ØªÙ†Ø¸ÙŠÙ Ø§Ù„Ø¹Ù†ÙˆØ§Ù† Ù…Ù† Ø¨ÙŠØ§Ù†Ø§Øª Ø§Ù„Ù†Ø´Ø±
    // =================================================

    if (
        parsed.title
    ) {

        parsed.title =
            parsed.title
                .replace(
                    /(?:Ø·|Ø§Ù„Ø·Ø¨Ø¹Ø©)\s*\.?\s*[0-9Ù -Ù©]+/i,
                    ""
                )
                .trim();

    }


    // =================================================
    // ØªØ­Ø¯ÙŠØ¯ Ù†ÙˆØ¹ Ø§Ù„Ù…Ø±Ø¬Ø¹
    // =================================================

    if (
        parsed.referenceType !==
        "hadith"
    ) {

        parsed.referenceType =
            "book";

    }


    // =================================================
    // Ø±ÙØ¹ Ø¯Ø±Ø¬Ø© Ø§Ù„Ø«Ù‚Ø©
    // =================================================

    if (
        parsed.volume &&
        parsed.page
    ) {

        parsed.confidence +=
            0.15;

    }


    if (
        parsed.author
    ) {

        parsed.confidence +=
            0.1;

    }


    if (
        parsed.title
    ) {

        parsed.confidence +=
            0.1;

    }


    parsed.confidence =
        Math.min(
            1,
            parsed.confidence
        );


    // =================================================
    // ØªØ­Ø¯ÙŠØ¯ Ù…Ø§ Ù„Ù… Ù†Ø³ØªØ·Ø¹ ÙÙ‡Ù…Ù‡
    // =================================================

    if (
        !parsed.author
    ) {

        parsed.unresolved.push(
            "author"
        );

    }


    if (
        !parsed.title
    ) {

        parsed.unresolved.push(
            "title"
        );

    }


    if (
        !parsed.page &&
        !parsed.pageRange
    ) {

        parsed.unresolved.push(
            "page"
        );

    }


    return parsed;

}

// =====================================================
// PARSE ALL REFERENCES
// =====================================================

function parseAllReferenceRecords(
    records
) {

    if (
        !Array.isArray(records)
    ) {

        return [];

    }


    return records
        .map(
            function (
                record
            ) {

                return parseReferenceRecord(
                    record
                );

            }
        )
        .filter(
            Boolean
        );

}

// =====================================================
// NORMALIZE REFERENCE
// ØªÙˆØ­ÙŠØ¯ ØµÙŠØºØ© Ø§Ù„Ù…Ø±Ø¬Ø¹ Ù„Ù„Ù…Ù‚Ø§Ø±Ù†Ø©
// =====================================================

function normalizeParsedReference(
    record
) {

    if (
        !record ||
        typeof record !== "object"
    ) {
        return null;
    }


    function clean(value) {

        return String(
            value || ""
        )
        .toLowerCase()
        .replace(
            /[\u064B-\u065F\u0670]/g,
            ""
        )
        .replace(
            /[Ø£Ø¥Ø¢]/g,
            "Ø§"
        )
        .replace(
            /Ø©/g,
            "Ù‡"
        )
        .replace(
            /Ù‰/g,
            "ÙŠ"
        )
        .replace(
            /Ù€/g,
            ""
        )
        .replace(
            /[^a-z0-9\u0600-\u06FF]+/gi,
            " "
        )
        .replace(
            /\s+/g,
            " "
        )
        .trim();

    }


    const author =
        clean(
            record.author
        );

    const title =
        clean(
            record.title
        );

    const volume =
        clean(
            record.volume
        );

    const page =
        clean(
            record.page
        );

    const pageRange =
        clean(
            record.pageRange
        );


    const referenceKey =
        [
            author,
            title,
            volume,
            page,
            pageRange
        ]
        .filter(
            Boolean
        )
        .join("|");


    return {

        ...record,

        normalized: {

            author:
                author,

            title:
                title,

            volume:
                volume,

            page:
                page,

            pageRange:
                pageRange

        },

        matchKey:
            referenceKey

    };

}
// =====================================================
// NORMALIZE ALL REFERENCES
// =====================================================

function normalizeAllParsedReferences(
    references
) {

    if (
        !Array.isArray(
            references
        )
    ) {
        return [];
    }


    return references
        .map(
            function (
                reference
            ) {

                return normalizeParsedReference(
                    reference
                );

            }
        )
        .filter(
            Boolean
        );

}
// =====================================================
// RESOLVE IBID REFERENCES
// Ø­Ù„ Â«Ø§Ù„Ù…ØµØ¯Ø± Ù†ÙØ³Ù‡Â» Ø¨Ø§Ù„Ø±Ø¬ÙˆØ¹ Ø¥Ù„Ù‰ Ø§Ù„Ù…Ø±Ø¬Ø¹ Ø§Ù„Ø³Ø§Ø¨Ù‚
// =====================================================

function resolveIbidReferences(
    references
) {

    if (
        !Array.isArray(
            references
        )
    ) {

        return [];

    }


    const resolved = [];

    // Ø¢Ø®Ø± Ù…Ø±Ø¬Ø¹ Ù…Ø¹Ø±ÙˆÙ Ù„ÙƒÙ„ Ù…ØµØ¯Ø±
    const lastReferenceBySource =
        new Map();


    references.forEach(
        function (
            record
        ) {

            if (!record) {
                return;
            }


            // -----------------------------------------
            // Ù…Ø±Ø¬Ø¹ Ø­Ù‚ÙŠÙ‚ÙŠ
            // -----------------------------------------

            if (
                record.kind ===
                "reference"
            ) {

                lastReferenceBySource.set(
                    record.source,
                    record
                );

                resolved.push({
                    ...record,
                    resolvedFromIbid: false
                });

                return;

            }


            // -----------------------------------------
            // Â«Ø§Ù„Ù…ØµØ¯Ø± Ù†ÙØ³Ù‡Â»
            // -----------------------------------------

            if (
                record.kind ===
                "ibid"
            ) {

                const previous =
                    lastReferenceBySource.get(
                        record.source
                    );


                if (previous) {

                    resolved.push({

                        ...record,

                        resolvedFromIbid:
                            true,

                        resolvedReferenceId:
                            previous.id,

                        resolvedAuthor:
                            previous.author ||
                            "",

                        resolvedTitle:
                            previous.title ||
                            "",

                        resolvedVolume:
                            record.volume ||
                            previous.volume ||
                            "",

                        resolvedPage:
                            record.page ||
                            previous.page ||
                            "",

                        resolvedPageRange:
                            record.pageRange ||
                            previous.pageRange ||
                            "",

                        matchKey:
                            previous.matchKey ||
                            ""

                    });

                }
                else {

                    resolved.push({

                        ...record,

                        resolvedFromIbid:
                            false,

                        unresolvedReason:
                            "Ù„Ø§ ÙŠÙˆØ¬Ø¯ Ù…Ø±Ø¬Ø¹ Ø³Ø§Ø¨Ù‚ ÙˆØ§Ø¶Ø­"

                    });

                }

                return;

            }


            // -----------------------------------------
            // Ø£Ù†ÙˆØ§Ø¹ Ø£Ø®Ø±Ù‰
            // -----------------------------------------

            resolved.push(record);

        }
    );


    return resolved;

}
// =====================================================
// APPLY IBID RESOLUTION
// =====================================================

function applyIbidResolution(
    references
) {

    return resolveIbidReferences(
        references
    );

}
// =====================================================
// GROUP DUPLICATE REFERENCES
// ØªØ¬Ù…ÙŠØ¹ Ø§Ù„Ø¥Ø­Ø§Ù„Ø§Øª Ø§Ù„ØªÙŠ ØªØ´ÙŠØ± Ø¥Ù„Ù‰ Ø§Ù„Ù…Ø±Ø¬Ø¹ Ù†ÙØ³Ù‡
// =====================================================

function groupDuplicateReferences(
    references
) {

    if (
        !Array.isArray(
            references
        )
    ) {

        return [];

    }


    const groups =
        new Map();


    function cleanIdentityPart(
        value
    ) {

        return String(
            value || ""
        )
        .toLowerCase()
        .replace(
            /[\u064B-\u065F\u0670]/g,
            ""
        )
        .replace(
            /[Ø£Ø¥Ø¢]/g,
            "Ø§"
        )
        .replace(
            /Ø©/g,
            "Ù‡"
        )
        .replace(
            /Ù‰/g,
            "ÙŠ"
        )
        .replace(
            /Ù€/g,
            ""
        )
        .replace(
            /\s+/g,
            " "
        )
        .trim();

    }


    function getIdentityKey(
        record
    ) {

        // ---------------------------------------------
        // Ø¥Ø°Ø§ ÙƒØ§Ù† Â«Ø§Ù„Ù…ØµØ¯Ø± Ù†ÙØ³Ù‡Â» Ù‚Ø¯ Ø­ÙÙ„Ù‘
        // ---------------------------------------------

        if (
            record.resolvedFromIbid &&
            record.resolvedReferenceId
        ) {

            return (
                "resolved:" +
                record.resolvedReferenceId
            );

        }


        const author =
            cleanIdentityPart(
                record.author
            );


        const title =
            cleanIdentityPart(
                record.title
            );


        // ---------------------------------------------
        // Ø§Ù„Ù‡ÙˆÙŠØ© Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ©:
        // Ø§Ù„Ù…Ø¤Ù„Ù + Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
        // ÙˆÙ„Ø§ Ù†Ø¯Ø®Ù„ Ø§Ù„Ø¬Ø²Ø¡ ÙˆØ§Ù„ØµÙØ­Ø© ÙÙŠ Ø§Ù„Ù‡ÙˆÙŠØ©
        // Ù„Ø£Ù† Ø§Ù„Ù…Ø±Ø¬Ø¹ Ø§Ù„ÙˆØ§Ø­Ø¯ Ù‚Ø¯ ÙŠÙØ­Ø§Ù„ Ø¥Ù„ÙŠÙ‡ ÙÙŠ ØµÙØ­Ø§Øª Ù…Ø®ØªÙ„ÙØ©.
        // ---------------------------------------------

        if (
            author ||
            title
        ) {

            return [
                "book",
                author,
                title
            ].join("|");

        }


        // ---------------------------------------------
        // Ù„Ø§ ØªÙˆØ¬Ø¯ Ù…ÙƒÙˆÙ†Ø§Øª ÙƒØ§ÙÙŠØ©:
        // Ù†Ø³ØªØ®Ø¯Ù… Ø§Ù„Ù†Øµ Ø§Ù„Ù…Ù†Ø¸Ù ÙƒØ­Ù„ Ø§Ø­ØªÙŠØ§Ø·ÙŠ.
        // ---------------------------------------------

        const text =
            cleanIdentityPart(
                record.cleanedText
            );


        return [
            "text",
            text
        ].join("|");

    }


    references.forEach(
        function (
            record
        ) {

            if (!record) {
                return;
            }


            // Ù„Ø§ Ù†Ø¶Ø¹ Ø§Ù„Ø¥Ø­Ø§Ù„Ø§Øª Ø§Ù„Ø¯Ø§Ø®Ù„ÙŠØ©
            // ÙÙŠ Ù‚Ø§Ø¦Ù…Ø© Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹.
            if (
                record.kind ===
                "internal"
            ) {

                return;

            }


            // Ù…ÙˆØ§Ø¯ Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹Ø© ØªØ¨Ù‚Ù‰ Ù…Ù†ÙØµÙ„Ø©
            if (
                record.kind ===
                "review"
            ) {

                const reviewKey =
                    "review:" +
                    cleanIdentityPart(
                        record.cleanedText
                    );


                if (
                    !groups.has(
                        reviewKey
                    )
                ) {

                    groups.set(
                        reviewKey,
                        {

                            id:
                                `reference-group-${groups.size + 1}`,

                            status:
                                "review",

                            representative:
                                record,

                            variants:
                                [record],

                            occurrences:
                                [record],

                            pages:
                                [],

                            sources:
                                new Set()

                        }
                    );

                }
                else {

                    const group =
                        groups.get(
                            reviewKey
                        );

                    group.variants.push(
                        record
                    );

                    group.occurrences.push(
                        record
                    );

                }

                return;

            }


            const key =
                getIdentityKey(
                    record
                );


            if (
                !groups.has(
                    key
                )
            ) {

                groups.set(
                    key,
                    {

                        id:
                            `reference-group-${groups.size + 1}`,

                        status:
                            "reference",

                        representative:
                            record,

                        variants:
                            [],

                        occurrences:
                            [],

                        pages:
                            [],

                        sources:
                            new Set()

                    }
                );

            }


            const group =
                groups.get(
                    key
                );


            group.variants.push(
                record
            );


            group.occurrences.push(
                record
            );


            if (
                record.source
            ) {

                group.sources.add(
                    record.source
                );

            }


            // -----------------------------------------
            // Ø­ÙØ¸ Ù…ÙˆØ§Ø¶Ø¹ Ø§Ù„Ø¥Ø­Ø§Ù„Ø©
            // -----------------------------------------

            const page =
                record.page ||
                record.resolvedPage ||
                "";


            const pageRange =
                record.pageRange ||
                record.resolvedPageRange ||
                "";


            const volume =
                record.volume ||
                record.resolvedVolume ||
                "";


            if (
                page ||
                pageRange ||
                volume
            ) {

                const locationKey =
                    [
                        volume,
                        page,
                        pageRange
                    ].join("|");


                const alreadyExists =
                    group.pages.some(
                        function (
                            item
                        ) {

                            return (
                                item.key ===
                                locationKey
                            );

                        }
                    );


                if (
                    !alreadyExists
                ) {

                    group.pages.push({

                        key:
                            locationKey,

                        volume:
                            volume,

                        page:
                            page,

                        pageRange:
                            pageRange,

                        source:
                            record.source,

                        noteNumber:
                            record.noteNumber ||
                            null

                    });

                }

            }

        }
    );


    // =================================================
    // ØªØ­ÙˆÙŠÙ„ Set Ø¥Ù„Ù‰ Array
    // =================================================

    return Array.from(
        groups.values()
    )
    .map(
        function (
            group
        ) {

            return {

                ...group,

                sources:
                    Array.from(
                        group.sources
                    ),

                occurrenceCount:
                    group.occurrences.length,

                variantCount:
                    group.variants.length,

                locationCount:
                    group.pages.length

            };

        }
    );

}
// =====================================================
// BUILD FINAL REFERENCE RECORD
// Ø¨Ù†Ø§Ø¡ Ø§Ù„Ø³Ø¬Ù„ Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠ Ù„Ù„Ù…Ø±Ø¬Ø¹
// =====================================================

function buildFinalReferenceRecords(
    groupedReferences
) {

    if (
        !Array.isArray(
            groupedReferences
        )
    ) {

        return [];
    }


    function clean(value) {

        return String(
            value || ""
        ).trim();

    }


    return groupedReferences.map(
        function (
            group,
            index
        ) {

            const representative =
                group.representative ||
                {};


            const finalRecord = {

                // -----------------------------------------
                // Ù‡ÙˆÙŠØ© Ø§Ù„Ø³Ø¬Ù„
                // -----------------------------------------

                id:
                    `final-reference-${index + 1}`,

                groupId:
                    group.id || "",


                // -----------------------------------------
                // Ø­Ø§Ù„Ø© Ø§Ù„Ù…Ø±Ø¬Ø¹
                // -----------------------------------------

                status:
                    group.status ||
                    "reference",


                // -----------------------------------------
                // Ø§Ù„Ø¨ÙŠØ§Ù†Ø§Øª Ø§Ù„Ø¨Ø¨Ù„ÙŠÙˆØºØ±Ø§ÙÙŠØ©
                // -----------------------------------------

                author:
                    clean(
                        representative.author
                    ),

                title:
                    clean(
                        representative.title
                    ),

                volume:
                    clean(
                        representative.volume
                        ||
                        representative.resolvedVolume
                    ),

                page:
                    clean(
                        representative.page
                        ||
                        representative.resolvedPage
                    ),

                pageRange:
                    clean(
                        representative.pageRange
                        ||
                        representative.resolvedPageRange
                    ),

                edition:
                    clean(
                        representative.edition
                    ),

                editor:
                    clean(
                        representative.editor
                    ),

                publisher:
                    clean(
                        representative.publisher
                    ),

                city:
                    clean(
                        representative.city
                    ),

                year:
                    clean(
                        representative.year
                    ),


                // -----------------------------------------
                // Ù†ÙˆØ¹ Ø§Ù„Ù…ØµØ¯Ø±
                // -----------------------------------------

                referenceType:
                    representative.referenceType
                    ||
                    (
                        representative.kind === "hadith"
                            ? "hadith"
                            : "book"
                    ),


                // -----------------------------------------
                // Ø§Ù„Ù†ØµÙˆØµ Ø§Ù„Ø£ØµÙ„ÙŠØ©
                // -----------------------------------------

                originalText:
                    clean(
                        representative.originalText
                    ),

                cleanedText:
                    clean(
                        representative.cleanedText
                    ),


                // -----------------------------------------
                // Ø§Ù„Ø«Ù‚Ø©
                // -----------------------------------------

                confidence:
                    Number(
                        representative.confidence || 0
                    ),


                // -----------------------------------------
                // Ø¬Ù…ÙŠØ¹ Ø§Ù„ØµÙŠØº Ø§Ù„ØªÙŠ Ø¸Ù‡Ø±Øª ÙÙŠ Ø§Ù„Ù…Ø³ØªÙ†Ø¯
                // -----------------------------------------

                variants:
                    Array.isArray(
                        group.variants
                    )
                        ? group.variants.map(
                            function (
                                item
                            ) {

                                return {

                                    text:
                                        clean(
                                            item.originalText ||
                                            item.cleanedText
                                        ),

                                    source:
                                        item.source ||
                                        "",

                                    kind:
                                        item.kind ||
                                        "",

                                    noteNumber:
                                        item.noteNumber ||
                                        null

                                };

                            }
                        )
                        : [],


                // -----------------------------------------
                // Ø¬Ù…ÙŠØ¹ Ù…ÙˆØ§Ø¶Ø¹ Ø§Ù„Ø¥Ø­Ø§Ù„Ø©
                // -----------------------------------------

                occurrences:
                    Array.isArray(
                        group.occurrences
                    )
                        ? group.occurrences.map(
                            function (
                                item
                            ) {

                                return {

                                    source:
                                        item.source ||
                                        "",

                                    kind:
                                        item.kind ||
                                        "",

                                    noteNumber:
                                        item.noteNumber ||
                                        null,

                                    position:
                                        Number(
                                            item.position || 0
                                        ),

                                    text:
                                        clean(
                                            item.originalText ||
                                            item.cleanedText
                                        )

                                };

                            }
                        )
                        : [],


                // -----------------------------------------
                // Ù…ÙˆØ§Ø¶Ø¹ Ø§Ù„Ø¬Ø²Ø¡/Ø§Ù„ØµÙØ­Ø©
                // -----------------------------------------

                locations:
                    Array.isArray(
                        group.pages
                    )
                        ? group.pages.map(
                            function (
                                item
                            ) {

                                return {

                                    volume:
                                        clean(
                                            item.volume
                                        ),

                                    page:
                                        clean(
                                            item.page
                                        ),

                                    pageRange:
                                        clean(
                                            item.pageRange
                                        ),

                                    source:
                                        item.source ||
                                        "",

                                    noteNumber:
                                        item.noteNumber ||
                                        null

                                };

                            }
                        )
                        : [],


                // -----------------------------------------
                // Ù…ØµØ§Ø¯Ø± Ø¸Ù‡ÙˆØ± Ø§Ù„Ù…Ø±Ø¬Ø¹
                // -----------------------------------------

                sources:
                    Array.isArray(
                        group.sources
                    )
                        ? [...group.sources]
                        : [],


                // -----------------------------------------
                // Ø¥Ø­ØµØ§Ø¡Ø§Øª
                // -----------------------------------------

                occurrenceCount:
                    Number(
                        group.occurrenceCount || 0
                    ),

                variantCount:
                    Number(
                        group.variantCount || 0
                    ),

                locationCount:
                    Number(
                        group.locationCount || 0
                    ),


                // -----------------------------------------
                // Ù…Ø¹Ù„ÙˆÙ…Ø§Øª Ø§Ù„Ù…Ø±Ø§Ø¬Ø¹Ø©
                // -----------------------------------------

                unresolved:
                    Array.isArray(
                        representative.unresolved
                    )
                        ? [
                            ...representative.unresolved
                        ]
                        : [],

                needsReview:
                    group.status === "review"
                    ||
                    (
                        Array.isArray(
                            representative.unresolved
                        )
                        &&
                        representative.unresolved.length > 0
                    )

            };


            return finalRecord;

        }
    );

}
// =====================================================
// RENDER FINAL REFERENCE RECORDS
// Ø¹Ø±Ø¶ Ø§Ù„Ø³Ø¬Ù„Ø§Øª Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ© Ù„Ù„Ù…Ø±Ø§Ø¬Ø¹
// =====================================================

function renderFinalReferenceRecords(
    finalReferences
) {

    if (
        !Array.isArray(finalReferences)
        ||
        finalReferences.length === 0
    ) {

        return `
            <div class="references-empty">
                Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù…Ø±Ø§Ø¬Ø¹ Ù†Ù‡Ø§Ø¦ÙŠØ©.
            </div>
        `;

    }


    return finalReferences
        .map(
            function (
                record,
                index
            ) {

                const author =
                    record.author ||
                    "Ù…Ø¤Ù„Ù ØºÙŠØ± Ù…Ø­Ø¯Ø¯";

                const title =
                    record.title ||
                    record.cleanedText ||
                    "Ù…Ø±Ø¬Ø¹ ØºÙŠØ± Ù…Ø­Ø¯Ø¯";


                const location =
                    record.volume
                    &&
                    record.page

                        ? `Ø¬ ${record.volume} / Øµ ${record.page}`

                        : record.pageRange

                            ? `Øµ ${record.pageRange}`

                            : record.page

                                ? `Øµ ${record.page}`

                                : "";


                const reviewClass =
                    record.needsReview
                        ? " reference-needs-review"
                        : "";


                return `
                    <div
                        class="final-reference-card${reviewClass}"
                        data-reference-id="${record.id}"
                    >

                        <div class="final-reference-head">

                            <span class="final-reference-number">
                                ${index + 1}
                            </span>

                            <span class="final-reference-type">
                                ${
                                    record.referenceType === "hadith"
                                        ? "Ø­Ø¯ÙŠØ«"
                                        : "ÙƒØªØ§Ø¨"
                                }
                            </span>

                        </div>


                        <div class="final-reference-author">
                            ${author}
                        </div>


                        <div class="final-reference-title">
                            ${title}
                        </div>


                        ${
                            location
                                ? `
                                <div class="final-reference-location">
                                    ${location}
                                </div>
                                `
                                : ""
                        }


                        <div class="final-reference-meta">

                            ØªÙƒØ±Ø§Ø±:
                            ${record.occurrenceCount}

                            &nbsp;Â·&nbsp;

                            ØµÙŠØº:
                            ${record.variantCount}

                            ${
                                record.needsReview
                                    ? `
                                        &nbsp;Â·&nbsp;
                                        <span class="reference-review-label">
                                            ÙŠØ­ØªØ§Ø¬ Ù…Ø±Ø§Ø¬Ø¹Ø©
                                        </span>
                                    `
                                    : ""
                            }

                        </div>

                    </div>
                `;

            }
        )
        .join("");

}
// ======================================
// Normalize Search Text
// Ø§Ù„Ø¹Ø±Ø¨ÙŠØ©
// ======================================

function normalizeSearchText(
    text
) {

    return String(
        text || ""
    )

        // Ø¥Ø²Ø§Ù„Ø© Ø§Ù„ØªØ´ÙƒÙŠÙ„
        .replace(
            /[\u064B-\u065F\u0670]/g,
            ""
        )

        // Ø¥Ø²Ø§Ù„Ø© Ø§Ù„ØªØ·ÙˆÙŠÙ„
        .replace(
            /\u0640/g,
            ""
        )

        // ØªÙˆØ­ÙŠØ¯ Ø§Ù„Ø£Ù„Ù
        .replace(
            /[Ø£Ø¥Ø¢Ù±]/g,
            "Ø§"
        )

        // ØªÙˆØ­ÙŠØ¯ Ø§Ù„ÙŠØ§Ø¡
        .replace(
            /Ù‰/g,
            "ÙŠ"
        )

        // ØªÙˆØ­ÙŠØ¯ Ø¨Ø¹Ø¶ Ø£Ø´ÙƒØ§Ù„ Ø§Ù„Ù‡Ù…Ø²Ø©
        .replace(
            /Ø¤/g,
            "Ùˆ"
        )

        .replace(
            /Ø¦/g,
            "ÙŠ"
        )

        // ØªÙ†Ø¸ÙŠÙ Ø§Ù„Ù…Ø³Ø§ÙØ§Øª
        .replace(
            /\s+/g,
            " "
        )

        .trim()
        .toLowerCase();

}


// ======================================
// Tokenize Document Text
// ======================================

function tokenizeDocumentText(
    text
) {

    const normalized =
        normalizeSearchText(
            text
        );


    const matches =
        normalized.match(
            /[\p{L}\p{N}]+/gu
        );


    return (
        matches ||
        []
    );

}


// ======================================
// Build Document Structure
// Ø§Ù„Ø¨Ù†ÙŠØ© Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ© Ø³ØªØ¨Ù‚Ù‰ ÙƒÙ…Ø§ Ù‡ÙŠ
// Ù„Ø£Ù†Ù‡Ø§ Ø­Ù„Ù‚Ø© Ø§Ù„Ø±Ø¨Ø· Ù…Ø¹ Word
// ======================================

async function buildDocumentStructure(
    documentItem
) {

    if (!documentItem) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… ØªØ­Ø¯ÙŠØ¯ Ø§Ù„Ù…Ø³ØªÙ†Ø¯."
        );

    }


    const file =
        await getWorkingWordFile(
            documentItem.storageId
        );


    if (!file) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù†Ø³Ø®Ø© Ø§Ù„Ø¹Ù…Ù„."
        );

    }


    const base64 =
        await fileToBase64(
            file
        );


    return await Word.run(
        async function (
            context
        ) {

            if (
                !Office.context.requirements
                    .isSetSupported(
                        "WordApiHiddenDocument",
                        "1.3"
                    )
            ) {

                throw new Error(
                    "Ø¥ØµØ¯Ø§Ø± Word Ø§Ù„Ø­Ø§Ù„ÙŠ Ù„Ø§ ÙŠØ¯Ø¹Ù… ØªØ­Ù„ÙŠÙ„ Ø¨Ù†ÙŠØ© Ø§Ù„Ù…Ø³ØªÙ†Ø¯."
                );

            }


            const workingDocument =
                context.application
                    .createDocument(
                        base64
                    );


            const paragraphs =
                workingDocument.body.paragraphs;


            paragraphs.load(
                [
                    "items/text",
                    "items/styleBuiltIn",
                    "items/tableNestingLevel"
                ]
            );


            const tables =
                workingDocument.body.tables;


            tables.load(
                [
                    "items/rowCount",
                    "items/columnCount",
                    "items/styleBuiltIn"
                ]
            );


            await context.sync();


            const paragraphItems =
                paragraphs.items.map(
                    function (
                        paragraph,
                        index
                    ) {

                        const text =
                            String(
                                paragraph.text ||
                                ""
                            ).trim();


                        return {

                            index:
                                index,

                            id:
                                String(
                                    index
                                ),

                            text:
                                text,

                            style:
                                paragraph.styleBuiltIn ||
                                "",

                            tableNestingLevel:
                                paragraph.tableNestingLevel ||
                                0

                        };

                    }
                );


            const headings =
                paragraphItems.filter(
                    function (
                        paragraph
                    ) {

                        return (
                            paragraph.style &&
                            /^Heading[1-9]$/i.test(
                                paragraph.style
                            )
                        );

                    }
                );


            const tableItems =
                tables.items.map(
                    function (
                        table,
                        index
                    ) {

                        return {

                            index:
                                index,

                            rows:
                                table.rowCount,

                            columns:
                                table.columnCount,

                            style:
                                table.styleBuiltIn ||
                                ""

                        };

                    }
                );


            return {

                documentId:
                    String(
                        documentItem.id
                    ),

                paragraphCount:
                    paragraphItems.length,

                headingCount:
                    headings.length,

                tableCount:
                    tableItems.length,

                paragraphs:
                    paragraphItems,

                headings:
                    headings,

                tables:
                    tableItems,

                updatedAt:
                    new Date().toISOString()

            };

        }
    );

}


// ======================================
// Save Document Structure
// ======================================

async function saveDocumentStructure(
    documentId,
    structureData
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
                    DOCUMENT_STRUCTURE_STORE_NAME,
                    "readwrite"
                );

            const store =
                transaction.objectStore(
                    DOCUMENT_STRUCTURE_STORE_NAME
                );


            const request =
                store.put(
                    structureData,
                    String(
                        documentId
                    )
                );


            request.onsuccess =
                function () {

                    resolve(
                        structureData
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


// ======================================
// Get Document Structure
// ======================================

async function getDocumentStructure(
    documentId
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
                    DOCUMENT_STRUCTURE_STORE_NAME,
                    "readonly"
                );

            const store =
                transaction.objectStore(
                    DOCUMENT_STRUCTURE_STORE_NAME
                );


            const request =
                store.get(
                    String(
                        documentId
                    )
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


// ======================================
// Ensure Document Structure
// ======================================

async function ensureDocumentStructure(
    documentItem
) {

    let structure =
        await getDocumentStructure(
            documentItem.id
        );


    if (
        structure &&
        Array.isArray(
            structure.paragraphs
        )
    ) {

        return structure;

    }


    structure =
        await buildDocumentStructure(
            documentItem
        );


    await saveDocumentStructure(
        documentItem.id,
        structure
    );


    return structure;

}


// ======================================
// Read Current Working Word Document
// Ø§Ù„Ù‚Ø±Ø§Ø¡Ø© ÙÙ‚Ø·
// ======================================

async function readCurrentWordDocument(
    documentItem
) {

    if (!documentItem) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… ØªØ­Ø¯ÙŠØ¯ Ø§Ù„Ù…Ø³ØªÙ†Ø¯."
        );

    }


    updateDocumentReadStatus(
        documentItem,
        "reading"
    );


    try {

        if (
            !Office.context.requirements
                .isSetSupported(
                    "WordApiHiddenDocument",
                    "1.3"
                )
        ) {

            throw new Error(
                "Ø¥ØµØ¯Ø§Ø± Word Ø§Ù„Ø­Ø§Ù„ÙŠ Ù„Ø§ ÙŠØ¯Ø¹Ù… Ù‚Ø±Ø§Ø¡Ø© Ù†Ø³Ø®Ø© Ø§Ù„Ø¹Ù…Ù„."
            );

        }


        const file =
            await getWorkingWordFile(
                documentItem.storageId
            );


        if (!file) {

            throw new Error(
                "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ù†Ø³Ø®Ø© Ø§Ù„Ø¹Ù…Ù„."
            );

        }


        const base64 =
            await fileToBase64(
                file
            );


        const text =
            await Word.run(
                async function (
                    context
                ) {

                    const workingDocument =
                        context.application
                            .createDocument(
                                base64
                            );


                    const body =
                        workingDocument.body;


                    body.load(
                        "text"
                    );


                    await context.sync();


                    return (
                        body.text ||
                        ""
                    );

                }
            );


        await saveDocumentText(
            documentItem.id,
            text
        );


        const structureData =
            await buildDocumentStructure(
                documentItem
            );


        await saveDocumentStructure(
            documentItem.id,
            structureData
        );


        updateDocumentReadStatus(
            documentItem,
            "read"
        );


        return text;

    }
    catch (error) {

        updateDocumentReadStatus(
            documentItem,
            "error"
        );


        console.error(
            "ÙØ´Ù„ Ù‚Ø±Ø§Ø¡Ø© Ù…Ø³ØªÙ†Ø¯ Word:",
            error
        );


        throw error;

    }

}




// ======================================
// Set Active Document
//
// currentDocument Ù‡Ùˆ Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø§Ù„Ù…ÙØ¹Ù‘Ù„
// Ù„Ù„Ø¯Ø±Ø¯Ø´Ø© ÙˆØ§Ù„Ø¨Ø­Ø«.
// ======================================

function setCurrentDocument(
    documentItem
) {

    // ==================================
    // Ø¥Ù„ØºØ§Ø¡ Ø§Ù„ØªÙØ¹ÙŠÙ„
    // ==================================

    if (
        !documentItem
    ) {

        currentDocument =
            null;


        currentCitationSources =
            [];


        // Ø¥Ø¹Ø§Ø¯Ø© Ø¶Ø¨Ø· ÙÙ‡Ø±Ø³ Orama Ø§Ù„Ø­Ø§Ù„ÙŠ
        if (
            typeof oramaRetrievalDb !==
            "undefined"
        ) {

            oramaRetrievalDb =
                null;

        }


        if (
            typeof oramaRetrievalCacheKey !==
            "undefined"
        ) {

            oramaRetrievalCacheKey =
                "";

        }


        if (
            typeof oramaRetrievalDocumentId !==
            "undefined"
        ) {

            oramaRetrievalDocumentId =
                null;

        }


        if (
            documentTitle
        ) {

            documentTitle.textContent =
                "Ù„Ø§ ÙŠÙˆØ¬Ø¯ Ù…Ø³ØªÙ†Ø¯ Ù…ÙØªÙˆØ­";

        }


        renderProjects();


        return;

    }


    // ==================================
    // ØªÙØ¹ÙŠÙ„ Ø§Ù„Ù…Ø³ØªÙ†Ø¯
    // ==================================

    currentDocument =
        documentItem;


    currentCitationSources =
        [];


    if (
        documentTitle
    ) {

        documentTitle.textContent =
            documentItem.name;

    }


    // ==================================
    // ØªØ¨Ø¯ÙŠÙ„ ÙÙ‡Ø±Ø³ Orama
    // ==================================

    if (
        typeof oramaRetrievalDb !==
        "undefined"
    ) {

        oramaRetrievalDb =
            null;

    }


    if (
        typeof oramaRetrievalCacheKey !==
        "undefined"
    ) {

        oramaRetrievalCacheKey =
            "";

    }


    if (
        typeof oramaRetrievalDocumentId !==
        "undefined"
    ) {

        oramaRetrievalDocumentId =
            null;

    }


    // ==================================
    // Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ù…Ù‚Ø±ÙˆØ¡ Ù…Ø³Ø¨Ù‚Ù‹Ø§
    //
    // Ù„Ø§ Ù†Ø³ØªØ¯Ø¹ÙŠ ensureDocumentIndex
    // Ù„Ø£Ù†Ù‡Ø§ ØºÙŠØ± Ù…ÙˆØ¬ÙˆØ¯Ø© ÙÙŠ Ø§Ù„Ù†Ø³Ø®Ø© Ø§Ù„Ø­Ø§Ù„ÙŠØ©.
    // ==================================

    if (
        documentItem.readStatus ===
        "read"
    ) {

        renderProjects();

        return;

    }


    // ==================================
    // Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ø¬Ø¯ÙŠØ¯
    // ==================================

    readCurrentWordDocument(
        documentItem
    )
    .then(
        function (
            text
        ) {

            console.log(
                "Ù…Ø­ØªÙˆÙ‰ Ù†Ø³Ø®Ø© Ø§Ù„Ø¹Ù…Ù„:",
                text
            );


            renderProjects();

        }
    )
    .catch(
        function (
            error
        ) {

            console.error(
                "ØªØ¹Ø°Ø± Ù‚Ø±Ø§Ø¡Ø© Ù†Ø³Ø®Ø© Ø§Ù„Ø¹Ù…Ù„:",
                error
            );


            renderProjects();

        }
    );


    renderProjects();

}


// ======================================
// Update Document Timestamp
// ======================================

function touchDocument(
    documentItem
) {

    if (!documentItem)
        return;


    documentItem.updatedAt =
        new Date().toISOString();

}


// ======================================
// Attach Document To Project
// ======================================

function attachDocumentToProject(
    project,
    documentItem
) {

    if (
        !project ||
        !documentItem
    ) {

        return;

    }


    if (
        !Array.isArray(
            project.documents
        )
    ) {

        project.documents =
            [];

    }


    if (
        !project.documents.includes(
            documentItem.id
        )
    ) {

        project.documents.push(
            documentItem.id
        );


        project.updatedAt =
            new Date().toISOString();


        saveProjects();

    }

}


// ======================================
// Set Active Project
// ======================================

function setCurrentProject(
    project
) {

    currentProject =
        project ||
        null;

}


// ======================================
// Add Document
// ======================================

if (
    wordDocumentPicker
) {

    


    wordDocumentPicker.onchange =
        async function () {

            try {

                const file =
                    wordDocumentPicker.files &&
                    wordDocumentPicker.files[0];


                if (!file)
                    return;


                if (
                    !/\.docx$/i.test(
                        file.name
                    )
                ) {

                    console.warn(
                        "Ø§Ù„Ù…Ù„Ù Ø§Ù„Ù…Ø®ØªØ§Ø± Ù„ÙŠØ³ DOCX."
                    );

                    return;

                }


                if (!currentProject)
                    return;


                const projectDocuments =
                    getProjectDocuments(
                        currentProject.id
                    );


                const nextOrder =
                    projectDocuments.length +
                    1;


                const documentItem =
                    createDocument(
                        file,
                        currentProject.id,
                        nextOrder
                    );


                await saveWorkingWordFile(
                    documentItem.storageId,
                    file
                );


                attachDocumentToProject(
                    currentProject,
                    documentItem
                );


                setCurrentDocument(
                    documentItem
                );


            

                renderProjects();


                console.log(
                    "ØªÙ… Ø§Ø³ØªÙŠØ±Ø§Ø¯ Ù…Ø³ØªÙ†Ø¯ Word:",
                    {
                        name:
                            documentItem.name,

                        fileName:
                            documentItem.fileName,

                        storageId:
                            documentItem.storageId
                    }
                );

            }
            catch (error) {

                console.error(
                    "ÙØ´Ù„ Ø§Ø³ØªÙŠØ±Ø§Ø¯ Ù…Ø³ØªÙ†Ø¯ Word:",
                    error
                );


                renderProjects();

            }

        };

}
// =====================================================
// Orama Search Engine
// PART 2
// Ù…Ø­Ø±Ùƒ Ø§Ù„Ø¨Ø­Ø« Ø§Ù„Ø¬Ø¯ÙŠØ¯ + Ø§Ù„ÙÙ‡Ø±Ø³Ø© + Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ† + Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª
// =====================================================


// =====================================================
// Conservative Family Key
// Ø§Ù„Ø­ÙØ§Ø¸ Ø¹Ù„Ù‰ Ù…ÙŠØ²Ø© Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª Ø§Ù„Ø¹Ø±Ø¨ÙŠØ©
// =====================================================

function getConservativeFamilyKey(
    word,
    surfaceSet
) {

    let w =
        normalizeSearchText(
            word
        );


    if (!w) {

        return "";

    }


    // ==================================
    // ØªÙ†Ø¸ÙŠÙ Ø§Ù„Ø±Ù…ÙˆØ²
    // ==================================

    w =
        w.replace(
            /[^\p{L}\p{N}]+/gu,
            ""
        );


    if (!w) {

        return "";

    }


    // ==================================
    // Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ù‚ØµÙŠØ±Ø©
    // ==================================

    if (
        w.length <=
        3
    ) {

        return w;

    }


    // ==================================
    // ÙƒÙ„Ù…Ø§Øª Ù…Ø­Ù…ÙŠØ©
    // ==================================

    const protectedWords =
        new Set([

            "Ø§Ù„Ù„Ù‡",
            "Ø§Ù„Ù‚Ø±Ø§Ù†",
            "Ø§Ø³Ù„Ø§Ù…",
            "Ø§Ø³Ù„Ø§Ù…ÙŠ",
            "Ø§Ø³Ù„Ø§Ù…ÙŠØ©"

        ]);


    if (
        protectedWords.has(
            w
        )
    ) {

        return w;

    }


    // ==================================
    // Ø§Ù„Ø³ÙˆØ§Ø¨Ù‚
    // ==================================

    const prefixes = [

        "ÙˆØ§Ù„",
        "Ø¨Ø§Ù„",
        "ÙƒØ§Ù„",
        "ÙØ§Ù„",
        "Ù„Ù„",

        "ÙˆÙ„",
        "Ø¨Ù„",
        "ÙÙ„",

        "Ø§Ù„",

        "ÙˆØ§",
        "Ø¨Ø§",
        "ÙƒØ§",
        "ÙØ§"

    ];


    // ==================================
    // Ø§Ù„Ù„ÙˆØ§Ø­Ù‚
    // ==================================

    const suffixes = [

        "ÙŠØ§Øª",
        "Ø§Øª",

        "Ù‡Ù…Ø§",
        "Ù‡Ù…",
        "Ù‡Ù†",
        "Ù‡Ø§",

        "ÙŠØ©",
        "ÙŠØ§",

        "ÙˆÙ†",
        "ÙŠÙ†",
        "Ø§Ù†",

        "ÙƒÙ…",
        "ÙƒÙ†",

        "Ù‡",
        "Ùƒ",

        "ÙŠ",
        "Ø©",

        "Ø§"

    ];


    const MIN_ROOT_LENGTH =
        3;


    // ==================================
    // Ø¥Ø²Ø§Ù„Ø© Ø§Ù„Ø³ÙˆØ§Ø¨Ù‚
    // ==================================

    let prefixChanged =
        true;


    while (
        prefixChanged
    ) {

        prefixChanged =
            false;


        for (
            let i = 0;
            i < prefixes.length;
            i++
        ) {

            const prefix =
                prefixes[i];


            if (
                w.startsWith(
                    prefix
                ) &&
                (
                    w.length -
                    prefix.length
                ) >=
                    MIN_ROOT_LENGTH
            ) {

                w =
                    w.substring(
                        prefix.length
                    );


                prefixChanged =
                    true;


                break;

            }

        }

    }


    // ==================================
    // Ø¥Ø²Ø§Ù„Ø© Ø§Ù„Ù„ÙˆØ§Ø­Ù‚
    // ==================================

    let suffixChanged =
        true;


    while (
        suffixChanged
    ) {

        suffixChanged =
            false;


        for (
            let i = 0;
            i < suffixes.length;
            i++
        ) {

            const suffix =
                suffixes[i];


            if (
                w.endsWith(
                    suffix
                ) &&
                (
                    w.length -
                    suffix.length
                ) >=
                    MIN_ROOT_LENGTH
            ) {

                w =
                    w.substring(
                        0,
                        w.length -
                        suffix.length
                    );


                suffixChanged =
                    true;


                break;

            }

        }

    }


    // ==================================
    // Ø§Ù„Ø­Ù…Ø§ÙŠØ© Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ©
    // ==================================

    if (
        w.length <
        MIN_ROOT_LENGTH
    ) {

        return normalizeSearchText(
            word
        );

    }


    return w;

}


// =====================================================
// Get Heading Level Number
// =====================================================

function getHeadingLevelNumber(
    style
) {

    const match =
        String(
            style ||
            ""
        ).match(
            /Heading\s*([1-9])/i
        );


    if (match) {

        return Number(
            match[1]
        );

    }


    return 9;

}


// =====================================================
// Get Orama Library
// =====================================================

function getOramaEngine() {

    if (
        !window.Orama
    ) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… ØªØ­Ù…ÙŠÙ„ Ù…ÙƒØªØ¨Ø© Orama."
        );

    }


    return window.Orama;

}


// =====================================================
// Build Orama Retrieval Index
// Ù…Ø­Ø±Ùƒ Orama Ø§Ù„Ø±Ø¦ÙŠØ³ÙŠ Ù„Ù„Ø§Ø³ØªØ±Ø¬Ø§Ø¹
// =====================================================

async function ensureOramaRetrievalIndex(
    documentItem,
    structureData
) {

    if (!documentItem) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… ØªØ­Ø¯ÙŠØ¯ Ø§Ù„Ù…Ø³ØªÙ†Ø¯."
        );

    }


    if (!structureData) {

        throw new Error(
            "Ù„Ø§ ØªÙˆØ¬Ø¯ Ø¨Ù†ÙŠØ© Ù„Ù„Ù…Ø³ØªÙ†Ø¯."
        );

    }


    if (
        !window.Orama
    ) {

        throw new Error(
            "Ù…ÙƒØªØ¨Ø© Orama ØºÙŠØ± Ù…ØªØ§Ø­Ø©."
        );

    }


    const {
        create,
        insertMultiple,
        pluginQPS
    } =
        window.Orama;


    // ==================================
    // Ù…ÙØªØ§Ø­ Ø°Ø§ÙƒØ±Ø© Ø§Ù„ÙÙ‡Ø±Ø³
    // ==================================

    const cacheKey =
        [

            String(
                documentItem.id
            ),

            String(
                documentItem.indexUpdatedAt ||
                ""
            ),

            String(
                (
                    structureData.paragraphs ||
                    []
                ).length
            ),

            String(
                (
                    structureData.headings ||
                    []
                ).length
            ),

            "qps-v1"

        ].join(
            "|"
        );


    // ==================================
    // Ø¥Ø¹Ø§Ø¯Ø© Ø§Ø³ØªØ®Ø¯Ø§Ù… Ø§Ù„ÙÙ‡Ø±Ø³
    // ==================================

    if (
        oramaRetrievalDb &&
        oramaRetrievalCacheKey ===
            cacheKey
    ) {

        return oramaRetrievalDb;

    }


    // ==================================
    // Ø¥Ù†Ø´Ø§Ø¡ Ù‚Ø§Ø¹Ø¯Ø© Orama
    // ==================================

    const db =
        create({

            schema: {

                id:
                    "string",

                paragraphIndex:
                    "number",

                paragraphId:
                    "string",

                text:
                    "string",

                heading:
                    "string",

                headingIndex:
                    "number",

                headingLevel:
                    "string",

                isHeading:
                    "boolean"

            },

            language:
                "arabic",

            plugins: [

                pluginQPS()

            ]

        });


    // ==================================
    // Ø§Ù„ÙÙ‚Ø±Ø§Øª
    // ==================================

    const paragraphs =
        Array.isArray(
            structureData.paragraphs
        )
            ? structureData.paragraphs
            : [];


    // ==================================
    // Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ†
    // ==================================

    const headings =
        Array.isArray(
            structureData.headings
        )
            ? structureData.headings
                .filter(
                    function (
                        heading
                    ) {

                        return (
                            heading &&
                            typeof heading.index !==
                                "undefined" &&
                            String(
                                heading.text ||
                                ""
                            ).trim()
                        );

                    }
                )
                .sort(
                    function (
                        a,
                        b
                    ) {

                        return (
                            Number(
                                a.index
                            ) -
                            Number(
                                b.index
                            )
                        );

                    }
                )
            : [];


    // ==================================
    // ØªØ­Ø¯ÙŠØ¯ Ø§Ù„Ø¹Ù†ÙˆØ§Ù† Ø§Ù„Ø£Ù‚Ø±Ø¨
    // ==================================

    function getParagraphHeading(
        paragraphIndex
    ) {

        let nearest =
            null;


        for (
            let i =
                headings.length - 1;

            i >= 0;

            i--
        ) {

            const heading =
                headings[i];


            if (
                Number(
                    heading.index
                ) <=
                Number(
                    paragraphIndex
                )
            ) {

                nearest =
                    heading;

                break;

            }

        }


        return nearest;

    }


    // ==================================
    // Ø³Ø¬Ù„Ø§Øª Orama
    // ==================================

    const records =
        [];


    paragraphs.forEach(
        function (
            paragraph
        ) {

            if (
                !paragraph
            ) {

                return;

            }


            const text =
                String(
                    paragraph.text ||
                    ""
                ).trim();


            if (!text) {

                return;

            }


            const paragraphIndex =
                Number(
                    paragraph.index
                );


            const heading =
                getParagraphHeading(
                    paragraphIndex
                );


            records.push({

                id:
                    "p-" +
                    String(
                        paragraphIndex
                    ),

                paragraphIndex:
                    paragraphIndex,

                paragraphId:
                    String(
                        paragraph.id ||
                        paragraphIndex
                    ),

                text:
                    text,

                heading:
                    heading
                        ? String(
                            heading.text ||
                            ""
                        ).trim()
                        : "",

                headingIndex:
                    heading
                        ? Number(
                            heading.index
                        )
                        : -1,

                headingLevel:
                    heading
                        ? String(
                            heading.style ||
                            ""
                        )
                        : "",

                isHeading:
                    Boolean(
                        heading &&
                        Number(
                            heading.index
                        ) ===
                        paragraphIndex
                    )

            });

        }
    );


    // ==================================
    // Ø¥Ø¯Ø®Ø§Ù„ Ø§Ù„Ø¨ÙŠØ§Ù†Ø§Øª
    // ==================================

    if (
        records.length >
        0
    ) {

        insertMultiple(
            db,
            records
        );

    }


    // ==================================
    // Ø­ÙØ¸ Ø§Ù„ÙÙ‡Ø±Ø³
    // ==================================

    oramaRetrievalDb =
        db;


    oramaRetrievalCacheKey =
        cacheKey;


    console.log(
        "ØªÙ… Ø¨Ù†Ø§Ø¡ ÙÙ‡Ø±Ø³ Orama + QPS:",
        records.length,
        "ÙÙ‚Ø±Ø©"
    );


    return db;

}


// =====================================================
// Search Orama Headings
// Ø§Ù„Ø¨Ø­Ø« ÙÙŠ Ø¹Ù†Ø§ÙˆÙŠÙ† Ø§Ù„Ù…Ø¨Ø§Ø­Ø« ÙˆØ§Ù„Ù…Ø·Ø§Ù„Ø¨
// =====================================================

async function searchOramaHeadings(
    documentItem,
    query
) {

    if (
        !documentItem ||
        !query
    ) {

        return [];

    }


    const structureData =
        await ensureDocumentStructure(
            documentItem
        );


    if (
        !structureData ||
        !Array.isArray(
            structureData.headings
        )
    ) {

        return [];

    }


    const headings =
        structureData.headings
            .filter(
                function (
                    heading
                ) {

                    return (
                        heading &&
                        typeof heading.index !==
                            "undefined" &&
                        String(
                            heading.text ||
                            ""
                        ).trim()
                    );

                }
            )
            .sort(
                function (
                    a,
                    b
                ) {

                    return (
                        Number(
                            a.index
                        ) -
                        Number(
                            b.index
                        )
                    );

                }
            );


    if (
        headings.length ===
        0
    ) {

        return [];

    }


    const {
        create,
        insertMultiple,
        search
    } =
        getOramaEngine();


    const db =
        create({

            schema: {

                id:
                    "string",

                headingIndex:
                    "number",

                heading:
                    "string",

                headingNormalized:
                    "string",

                style:
                    "string",

                level:
                    "number"

            },

            language:
                "arabic"

        });


    const records =
        headings.map(
            function (
                heading
            ) {

                return {

                    id:
                        "h-" +
                        String(
                            documentItem.id
                        ) +
                        "-" +
                        String(
                            heading.index
                        ),

                    headingIndex:
                        Number(
                            heading.index
                        ),

                    heading:
                        String(
                            heading.text
                        ).trim(),

                    headingNormalized:
                        normalizeSearchText(
                            heading.text
                        ),

                    style:
                        String(
                            heading.style ||
                            ""
                        ),

                    level:
                        getHeadingLevelNumber(
                            heading.style
                        )

                };

            }
        );


    insertMultiple(
        db,
        records
    );


    const normalizedQuery =
        normalizeSearchText(
            query
        );


    if (!normalizedQuery) {

        return [];

    }


    const result =
        search(
            db,
            {

                term:
                    normalizedQuery,

                properties: [
                    "heading",
                    "headingNormalized"
                ],

                tolerance:
                    1,

                limit:
                    20

            }
        );


    const hits =
        Array.isArray(
            result.hits
        )
            ? result.hits
            : [];


    return hits.map(
        function (
            hit
        ) {

            const heading =
                hit.document;


            const headingText =
                normalizeSearchText(
                    heading.heading
                );


            let score =
                Number(
                    hit.score ||
                    0
                );


            // ==================================
            // ØªØ·Ø§Ø¨Ù‚ Ø¹Ù†ÙˆØ§Ù† ÙƒØ§Ù…Ù„
            // ==================================

            if (
                headingText ===
                normalizedQuery
            ) {

                score +=
                    40;

            }


            // ==================================
            // Ø§Ø­ØªÙˆØ§Ø¡ Ø§Ù„Ø¹Ø¨Ø§Ø±Ø©
            // ==================================

            if (
                headingText.includes(
                    normalizedQuery
                )
            ) {

                score +=
                    25;

            }


            // ==================================
            // ØªØºØ·ÙŠØ© ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ø³Ø¤Ø§Ù„
            // ==================================

            const queryTokens =
                getSearchQueryTokens(
                    normalizedQuery
                );


            let matchedTokens =
                0;


            queryTokens.forEach(
                function (
                    token
                ) {

                    if (
                        headingText.includes(
                            token
                        )
                    ) {

                        matchedTokens +=
                            1;

                    }

                }
            );


            const coverage =
                queryTokens.length >
                0
                    ? matchedTokens /
                      queryTokens.length
                    : 0;


            score +=
                matchedTokens *
                6;


            score +=
                coverage *
                20;


            return {

                score:
                    score,

                headingIndex:
                    heading.headingIndex,

                heading:
                    heading.heading,

                style:
                    heading.style,

                level:
                    heading.level,

                matchedTokens:
                    matchedTokens,

                coverage:
                    coverage

            };

        }
    )
    .sort(
        function (
            a,
            b
        ) {

            if (
                b.score !==
                a.score
            ) {

                return (
                    b.score -
                    a.score
                );

            }


            return (
                a.headingIndex -
                b.headingIndex
            );

        }
    );

}


// =====================================================
// Search Query Tokens
// Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ù…Ù‡Ù…Ø© Ø¯ÙˆÙ† Ø­Ø°Ù Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ø¯Ù„Ø§Ù„ÙŠØ©
// =====================================================

function getSearchQueryTokens(
    query
) {

    const tokens =
        tokenizeDocumentText(
            query
        );


    const stopWords =
        new Set([

            "Ù…Ø§",
            "Ù…Ø§Ø°Ø§",
            "Ù…Ù†",
            "ÙÙŠ",
            "Ø¹Ù„Ù‰",
            "Ø¹Ù†",
            "Ø§Ù„Ù‰",
            "Ø¥Ù„Ù‰",

            "Ù…Ù†Ù‡",
            "Ù…Ù†Ù‡Ø§",
            "Ø¨Ù‡",
            "Ø¨Ù‡Ø§",
            "Ù„Ù‡",
            "Ù„Ù‡Ø§",

            "Ù‡Ø°Ø§",
            "Ù‡Ø°Ù‡",
            "Ø°Ù„Ùƒ",
            "ØªÙ„Ùƒ",

            "Ø§Ù„Ø°ÙŠ",
            "Ø§Ù„ØªÙŠ",
            "Ø§Ù„Ø°ÙŠÙ†",
            "Ø§Ù„Ù„Ø§ØªÙŠ",
            "Ø§Ù„Ù„Ø§Ø¦ÙŠ",

            "Ø¨ÙŠÙ†",
            "Ù…Ø¹",
            "Ø«Ù…",

            "Ùˆ",
            "Ù",
            "Ø¨",
            "Ùƒ",
            "Ù„",

            "Ø£Ù†",
            "Ø¥Ù†",
            "Ù‡Ù„",

            "ÙƒØ§Ù†",
            "ÙƒØ§Ù†Øª",
            "ÙƒØ§Ù†ÙˆØ§",
            "ØªÙƒÙˆÙ†",
            "ÙŠÙƒÙˆÙ†",

            "Ø§Ùˆ",
            "Ø£Ùˆ",

            "Ø£ÙŠ",
            "Ø§ÙŠ"

        ]);


    const filtered =
        tokens.filter(
            function (
                token
            ) {

                return (
                    token.length > 2 &&
                    !stopWords.has(
                        token
                    )
                );

            }
        );


    // ==================================
    // Ù„Ø§ Ù†Ø­Ø°Ù Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ø¯Ù„Ø§Ù„ÙŠØ©
    // Ù…Ø«Ù„:
    // Ø§Ù„Ù…Ù‚ØµÙˆØ¯
    // ØªØ¹Ø±ÙŠÙ
    // Ø§Ù„Ù…Ø´ÙƒÙ„Ø©
    // Ø§Ù„Ø£Ø«Ø±
    // Ø§Ù„Ø£Ø³Ø¨Ø§Ø¨
    // Ø§Ù„ÙØ±Ù‚
    // ==================================

    return (
        filtered.length >
        0
            ? filtered
            : tokens
    );

}


// =====================================================
// Search Orama Document
// Ø§Ù„Ø¨Ø­Ø« Ø§Ù„Ø­Ù‚ÙŠÙ‚ÙŠ Ø¨Ø§Ù„Ù…Ø­Ø±Ùƒ Ø§Ù„Ø¬Ø¯ÙŠØ¯
// =====================================================

async function searchOramaDocument(
    documentItem,
    query,
    options
) {

    if (
        !documentItem
    ) {

        return [];

    }


    const normalizedQuery =
        normalizeSearchText(
            query
        );


    if (!normalizedQuery) {

        return [];

    }


    const structureData =
        await ensureDocumentStructure(
            documentItem
        );


    if (
        !structureData
    ) {

        return [];

    }


    const db =
        await ensureOramaRetrievalIndex(
            documentItem,
            structureData
        );


    const {
        search
    } =
        getOramaEngine();


    const settings =
        options || {};


    const limit =
        typeof settings.limit ===
            "number"
                ? settings.limit
                : 50;


    const tolerance =
        typeof settings.tolerance ===
            "number"
                ? settings.tolerance
                : 1;


    // ==================================
    // Ø§Ù„Ø¨Ø­Ø« Ø§Ù„Ø£Ø³Ø§Ø³ÙŠ
    // ==================================

    let oramaResult =
        search(
            db,
            {

                term:
                    normalizedQuery,

                properties: [

                    "text",

                    "searchText",

                    "heading"

                ],

                tolerance:
                    tolerance,

                limit:
                    limit

            }
        );


    // ==================================
    // Ø¥Ø°Ø§ Ù„Ù… ØªÙˆØ¬Ø¯ Ù†ØªØ§Ø¦Ø¬:
    // Ù…Ø­Ø§ÙˆÙ„Ø© Ù…Ø·Ø§Ø¨Ù‚Ø© Ø£Ø¯Ù‚
    // ==================================

    if (
        (
            !oramaResult ||
            !oramaResult.hits ||
            oramaResult.hits.length ===
                0
        ) &&
        normalizedQuery.length >=
            3
    ) {

        oramaResult =
            search(
                db,
                {

                    term:
                        normalizedQuery,

                    properties: [

                        "text",

                        "searchText",

                        "heading"

                    ],

                    exact:
                        true,

                    limit:
                        limit

                }
            );

    }


    const hits =
        oramaResult &&
        Array.isArray(
            oramaResult.hits
        )
            ? oramaResult.hits
            : [];


    // ==================================
    // Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ†
    // ==================================

    const headingResults =
        await searchOramaHeadings(
            documentItem,
            normalizedQuery
        );


    const headingMap =
        new Map();


    headingResults.forEach(
        function (
            heading
        ) {

            headingMap.set(
                Number(
                    heading.headingIndex
                ),
                heading
            );

        }
    );


    // ==================================
    // Ø§Ù„ÙÙ‚Ø±Ø§Øª
    // ==================================

    const paragraphs =
        Array.isArray(
            structureData.paragraphs
        )
            ? structureData.paragraphs
            : [];


    const paragraphMap =
        new Map();


    paragraphs.forEach(
        function (
            paragraph
        ) {

            if (
                paragraph &&
                typeof paragraph.index !==
                    "undefined"
            ) {

                paragraphMap.set(
                    Number(
                        paragraph.index
                    ),
                    paragraph
                );

            }

        }
    );


    // ==================================
    // ØªØ­ÙˆÙŠÙ„ Ù†ØªØ§Ø¦Ø¬ Orama
    // ==================================

    const results =
        [];


    hits.forEach(
        function (
            hit
        ) {

            if (
                !hit ||
                !hit.document
            ) {

                return;

            }


            const doc =
                hit.document;


            const paragraphIndex =
                Number(
                    doc.paragraphIndex
                );


            const paragraph =
                paragraphMap.get(
                    paragraphIndex
                );


            if (!paragraph) {

                return;

            }


            const originalText =
                String(
                    paragraph.text ||
                    doc.text ||
                    ""
                );


            if (!originalText.trim()) {

                return;

            }


            const normalizedText =
                normalizeSearchText(
                    originalText
                );


            const heading =
                String(
                    doc.heading ||
                    ""
                ).trim();


            const normalizedHeading =
                normalizeSearchText(
                    heading
                );


            let score =
                Number(
                    hit.score ||
                    0
                );


            // ==================================
            // Ø§Ù„Ù…Ø·Ø§Ø¨Ù‚Ø© Ø§Ù„ÙƒØ§Ù…Ù„Ø©
            // ==================================

            if (
                normalizedText.includes(
                    normalizedQuery
                )
            ) {

                score +=
                    12;

            }


            // ==================================
            // Ù…Ø·Ø§Ø¨Ù‚Ø© Ø¨Ø¯Ø§ÙŠØ© Ø§Ù„ÙÙ‚Ø±Ø©
            // ==================================

            if (
                normalizedText.startsWith(
                    normalizedQuery
                )
            ) {

                score +=
                    2;

            }


            // ==================================
            // Ù…Ø·Ø§Ø¨Ù‚Ø© Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
            // ==================================

            const headingData =
                headingMap.get(
                    Number(
                        doc.headingIndex
                    )
                );


            let headingMatch =
                false;


            let headingScore =
                0;


            let headingCoverage =
                0;


            let matchedHeadingTokens =
                0;


            if (
                headingData
            ) {

                headingScore =
                    Number(
                        headingData.score ||
                        0
                    );


                headingCoverage =
                    Number(
                        headingData.coverage ||
                        0
                    );


                matchedHeadingTokens =
                    Number(
                        headingData.matchedTokens ||
                        0
                    );


            }


            if (
                normalizedHeading ===
                normalizedQuery
            ) {

                headingMatch =
                    true;

                score +=
                    30;

            }
            else if (
                normalizedHeading.includes(
                    normalizedQuery
                )
            ) {

                headingMatch =
                    true;

                score +=
                    18;

            }


            if (
                headingData
            ) {

                score +=
                    headingScore;

                score +=
                    headingCoverage *
                    10;

            }


            // ==================================
            // ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ø³Ø¤Ø§Ù„
            // ==================================

            const queryTokens =
                getSearchQueryTokens(
                    normalizedQuery
                );


            const meaningfulTokens =
                queryTokens.filter(
                    function (
                        token
                    ) {

                        return (
                            token &&
                            token.length >=
                                3
                        );

                    }
                );


            let exactWordMatches =
                0;


            meaningfulTokens.forEach(
                function (
                    token
                ) {

                    if (
                        normalizedText.includes(
                            token
                        )
                    ) {

                        exactWordMatches +=
                            1;

                    }

                }
            );


            score +=
                exactWordMatches *
                4;


            // ==================================
            // ØªØºØ·ÙŠØ© Ø§Ù„Ø³Ø¤Ø§Ù„
            // ==================================

            const queryCoverage =
                meaningfulTokens.length >
                0
                    ? exactWordMatches /
                      meaningfulTokens.length
                    : 0;


            score +=
                queryCoverage *
                8;


            // ==================================
            // Ø§Ù„Ø¹Ø§Ø¦Ù„Ø© Ø§Ù„ØµØ±ÙÙŠØ© Ø¯Ø§Ø®Ù„ Ø§Ù„ÙÙ‚Ø±Ø©
            // ==================================

            const matchedParagraphFamilies =
                [];


            const paragraphTokens =
                tokenizeDocumentText(
                    originalText
                );


            const paragraphFamilies =
                new Set();


            paragraphTokens.forEach(
                function (
                    token
                ) {

                    const family =
                        getConservativeFamilyKey(
                            token,
                            null
                        );


                    if (family) {

                        paragraphFamilies.add(
                            family
                        );

                    }

                }
            );


            const queryFamilies =
                [];


            meaningfulTokens.forEach(
                function (
                    token
                ) {

                    const family =
                        getConservativeFamilyKey(
                            token,
                            null
                        );


                    if (
                        family &&
                        !queryFamilies.includes(
                            family
                        )
                    ) {

                        queryFamilies.push(
                            family
                        );

                    }

                }
            );


            queryFamilies.forEach(
                function (
                    family
                ) {

                    if (
                        paragraphFamilies.has(
                            family
                        )
                    ) {

                        matchedFamilies.push(
                            family
                        );

                    }

                }
            );


            score +=
                matchedFamilies.length *
                4;


            // ==================================
            // ÙƒØ«Ø§ÙØ© Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª
            // ==================================

            let familyOccurrencesInParagraph =
                0;


            paragraphTokens.forEach(
                function (
                    token
                ) {

                    const family =
                        getConservativeFamilyKey(
                            token,
                            null
                        );


                    if (
                        matchedFamilies.includes(
                            family
                        )
                    ) {

                        familyOccurrencesInParagraph +=
                            1;

                    }

                }
            );


            score +=
                Math.min(
                    familyOccurrencesInParagraph,
                    8
                ) *
                0.75;


            // ==================================
            // Ù†ÙˆØ¹ Ø§Ù„Ù…Ø·Ø§Ø¨Ù‚Ø©
            // ==================================

            let matchType =
                "family";


            if (
                headingMatch
            ) {

                matchType =
                    "heading";

            }
            else if (
                normalizedText.includes(
                    normalizedQuery
                )
            ) {

                matchType =
                    "exact";

            }
            else if (
                exactWordMatches >
                    0
            ) {

                matchType =
                    "word";

            }


            // ==================================
            // Ù…ÙˆØ¶Ø¹ Ø§Ù„Ù…Ø·Ø§Ø¨Ù‚Ø©
            // ==================================

            let searchPosition =
                normalizedText.indexOf(
                    normalizedQuery
                );


            if (
                searchPosition ===
                -1
            ) {

                for (
                    let i = 0;
                    i < meaningfulTokens.length;
                    i++
                ) {

                    const position =
                        normalizedText.indexOf(
                            meaningfulTokens[i]
                        );


                    if (
                        position !==
                        -1
                    ) {

                        searchPosition =
                            position;

                        break;

                    }

                }

            }


            // ==================================
            // Ø¨Ù†Ø§Ø¡ Ø§Ù„Ø³ÙŠØ§Ù‚
            // ==================================

            let context =
                originalText;


            if (
                searchPosition !==
                    -1
            ) {

                const contextStart =
                    Math.max(
                        0,
                        searchPosition -
                        120
                    );


                const contextEnd =
                    Math.min(
                        normalizedText.length,
                        searchPosition +
                        normalizedQuery.length +
                        300
                    );


                context =
                    normalizedText.substring(
                        contextStart,
                        contextEnd
                    );

            }
            else {

                context =
                    originalText.substring(
                        0,
                        420
                    );

            }


            // ==================================
            // Ø§Ù„Ù†ØªÙŠØ¬Ø©
            // ==================================

            results.push({

                paragraphIndex:
                    paragraphIndex,

                paragraphId:
                    String(
                        doc.paragraphId ||
                        paragraph.id ||
                        paragraphIndex
                    ),

                text:
                    originalText,

                context:
                    context,

                heading:
                    heading,

                headingLevel:
                    doc.headingLevel ||
                    "",

                matchedTerms:
                    meaningfulTokens.filter(
                        function (
                            token
                        ) {

                            return normalizedText.includes(
                                token
                            );

                        }
                    ),

                matchedFamilies:
                    matchedFamilies,

                matchedFamilyCount:
                    matchedFamilies.length,

                familyOccurrencesInParagraph:
                    familyOccurrencesInParagraph,

                exactWordMatches:
                    exactWordMatches,

                totalQueryTerms:
                    meaningfulTokens.length,

                headingMatch:
                    headingMatch,

                headingScore:
                    headingScore,

                headingCoverage:
                    headingCoverage,

                score:
                    score,

                matchType:
                    matchType

            });

        }
    );


    // =================================================
    // Ø¥Ø°Ø§ ÙƒØ§Ù†Øª Ø§Ù„Ù…Ø·Ø§Ø¨Ù‚Ø© Ø§Ù„Ù‚ÙˆÙŠØ© ÙÙŠ Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
    // Ù„Ù… ØªØ¸Ù‡Ø± Ø¶Ù…Ù† hits Ø§Ù„Ø±Ø¦ÙŠØ³ÙŠØ©
    // Ù†Ø¶ÙŠÙ Ø§Ù„Ø¹Ù†ÙˆØ§Ù† ÙˆÙÙ‚Ø±Ø§ØªÙ‡ Ø§Ù„Ø£ÙˆÙ„Ù‰
    // =================================================

    headingResults
        .filter(
            function (
                heading
            ) {

                return (
                    Number(
                        heading.score
                    ) >
                    10
                );

            }
        )
        .forEach(
            function (
                heading
            ) {

                const range =
                    getHeadingParagraphRange(
                        structureData,
                        heading.headingIndex
                    );


                range
                    .slice(
                        0,
                        3
                    )
                    .forEach(
                        function (
                            paragraph
                        ) {

                            if (
                                !paragraph ||
                                !String(
                                    paragraph.text ||
                                    ""
                                ).trim()
                            ) {

                                return;

                            }


                            const paragraphIndex =
                                Number(
                                    paragraph.index
                                );


                            const exists =
                                results.some(
                                    function (
                                        item
                                    ) {

                                        return (
                                            Number(
                                                item.paragraphIndex
                                            ) ===
                                            paragraphIndex
                                        );

                                    }
                                );


                            if (exists) {

                                return;

                            }


                            results.push({

                                paragraphIndex:
                                    paragraphIndex,

                                paragraphId:
                                    String(
                                        paragraph.id ||
                                        paragraphIndex
                                    ),

                                text:
                                    String(
                                        paragraph.text ||
                                        ""
                                    ),

                                context:
                                    String(
                                        paragraph.text ||
                                        ""
                                    )
                                        .substring(
                                            0,
                                            420
                                        ),

                                heading:
                                    heading.heading,

                                headingLevel:
                                    heading.style,

                                matchedTerms:
                                    [],

                                matchedFamilies:
                                    [],

                                matchedFamilyCount:
                                    0,

                                familyOccurrencesInParagraph:
                                    0,

                                exactWordMatches:
                                    0,

                                totalQueryTerms:
                                    meaningfulTokensCount(
                                        normalizedQuery
                                    ),

                                headingMatch:
                                    true,

                                headingScore:
                                    Number(
                                        heading.score ||
                                        0
                                    ),

                                headingCoverage:
                                    Number(
                                        heading.coverage ||
                                        0
                                    ),

                                score:
                                    Number(
                                        heading.score ||
                                        0
                                    ) +
                                    20,

                                matchType:
                                    "heading"

                            });

                        }
                    );

            }
        );


    // ==================================
    // ØªØ±ØªÙŠØ¨ Ø§Ù„Ù†ØªØ§Ø¦Ø¬
    // ==================================

    results.sort(
        function (
            a,
            b
        ) {

            if (
                b.score !==
                a.score
            ) {

                return (
                    b.score -
                    a.score
                );

            }


            if (
                Boolean(
                    b.headingMatch
                ) !==
                Boolean(
                    a.headingMatch
                )
            ) {

                return (
                    b.headingMatch
                        ? 1
                        : -1
                );

            }


            if (
                b.matchedFamilyCount !==
                a.matchedFamilyCount
            ) {

                return (
                    b.matchedFamilyCount -
                    a.matchedFamilyCount
                );

            }


            if (
                b.exactWordMatches !==
                a.exactWordMatches
            ) {

                return (
                    b.exactWordMatches -
                    a.exactWordMatches
                );

            }


            return (
                a.paragraphIndex -
                b.paragraphIndex
            );

        }
    );

    // ==================================
    // Ø­Ø¯ Ø§Ù„Ù…Ø±Ø´Ø­ÙŠÙ† Ø§Ù„Ø£ÙˆÙ„ÙŠ
    // ==================================

    const candidateLimit =
        retrievalProfile === "comparison"
            ? 30
            : retrievalProfile === "definition"
                ? 20
                : 25;

    results.splice(
        candidateLimit
    );

    return results;

}


// =====================================================
// Meaningful Tokens Count
// =====================================================

function meaningfulTokensCount(
    query
) {

    return getSearchQueryTokens(
        query
    ).filter(
        function (
            token
        ) {

            return (
                token &&
                token.length >=
                    3
            );

        }
    ).length;

}


// =====================================================
// Get Heading Paragraph Range
// Ø§Ù„Ø­ØµÙˆÙ„ Ø¹Ù„Ù‰ ÙÙ‚Ø±Ø§Øª Ø§Ù„Ù…Ø·Ù„Ø¨
// =====================================================

function getHeadingParagraphRange(
    structureData,
    headingIndex
) {

    if (
        !structureData ||
        !Array.isArray(
            structureData.paragraphs
        ) ||
        !Array.isArray(
            structureData.headings
        )
    ) {

        return [];

    }


    const paragraphs =
        structureData.paragraphs;


    const headings =
        structureData.headings
            .filter(
                function (
                    heading
                ) {

                    return (
                        heading &&
                        typeof heading.index !==
                            "undefined"
                    );

                }
            )
            .sort(
                function (
                    a,
                    b
                ) {

                    return (
                        Number(
                            a.index
                        ) -
                        Number(
                            b.index
                        )
                    );

                }
            );


    const currentHeadingPosition =
        headings.findIndex(
            function (
                heading
            ) {

                return (
                    Number(
                        heading.index
                    ) ===
                    Number(
                        headingIndex
                    )
                );

            }
        );


    if (
        currentHeadingPosition ===
        -1
    ) {

        return [];

    }


    const startIndex =
        Number(
            headings[
                currentHeadingPosition
            ].index
        );


    const nextHeading =
        headings[
            currentHeadingPosition + 1
        ];


    const endIndex =
        nextHeading
            ? Number(
                nextHeading.index
            ) - 1
            : paragraphs.length - 1;


    return paragraphs.filter(
        function (
            paragraph
        ) {

            const index =
                Number(
                    paragraph.index
                );


            return (
                index >
                startIndex &&
                index <=
                endIndex
            );

        }
    );

}


// =====================================================
// Analyze Search Query
// Ø§Ù„Ù…Ø­Ù„Ù„ Ø§Ù„Ø¹Ø§Ù… Ù„Ù„Ø§Ø³ØªØ¹Ù„Ø§Ù…
//
// Ø§Ù„Ù‡Ø¯Ù:
// 1) ÙØµÙ„ Ø£Ø¯ÙˆØ§Øª Ø§Ù„Ø³Ø¤Ø§Ù„ Ø¹Ù† Ù…ÙØ§Ù‡ÙŠÙ…Ù‡.
// 2) Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ù…ÙÙ‡ÙˆÙ… Ø§Ù„Ø£Ø³Ø§Ø³ÙŠ Ù…Ù† Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ù…Ù„ØµÙ‚Ø©.
// 3) Ø§Ù„Ø§Ø­ØªÙØ§Ø¸ Ø¨Ø§Ù„ØµÙŠØº Ø§Ù„Ø£ØµÙ„ÙŠØ© ÙˆØ§Ù„Ø¨Ø¯ÙŠÙ„Ø© Ù„Ù„Ø¨Ø­Ø«.
// 4) Ø§ÙƒØªØ´Ø§Ù Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª Ø§Ù„ØµØ±ÙÙŠØ©.
// 5) Ø§ÙƒØªØ´Ø§Ù Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª Ø§Ù„Ù…Ø±ÙƒØ¨Ø© Ø§Ù„Ù…ÙˆØ¬ÙˆØ¯Ø© ÙØ¹Ù„ÙŠÙ‹Ø§.
// 6) Ø­Ø³Ø§Ø¨ ÙˆØ²Ù† Ø§Ù„Ù…ÙÙ‡ÙˆÙ… Ø¨Ø­Ø³Ø¨ ÙˆØ¬ÙˆØ¯Ù‡ ÙÙŠ Ø§Ù„Ù…Ø³ØªÙ†Ø¯.
//
// Ù„Ø§ ÙŠØ­ØªÙˆÙŠ Ø¹Ù„Ù‰ Ù‚Ø§Ù…ÙˆØ³ ÙÙ‚Ù‡ÙŠ Ø£Ùˆ Ø£ØµÙˆÙ„ÙŠ.
// =====================================================

function analyzeSearchQuery(
    query,
    documentData
) {

    // ==================================
    // Ø§Ù„Ø³Ø¤Ø§Ù„ Ø§Ù„Ø£ØµÙ„ÙŠ
    // ==================================

    const originalQuery =
        String(
            query ||
            ""
        ).trim();


    // ==================================
    // Ù†ØªÙŠØ¬Ø© ÙØ§Ø±ØºØ©
    // ==================================

    if (
        !originalQuery
    ) {

        return {

            query:
                "",

            normalizedQuery:
                "",

            allTokens:
                [],

            contentTokens:
                [],

            functionTokens:
                [],

            phraseCandidates:
                [],

            families:
                [],

            weightedTerms:
                [],

            contentCount:
                0,

            functionCount:
                0

        };

    }


    // ==================================
    // ØªØ·Ø¨ÙŠØ¹ Ø§Ù„Ø³Ø¤Ø§Ù„
    // ==================================

    const normalizedQuery =
        normalizeSearchText(
            originalQuery
        );


    // ==================================
    // ØªÙ‚Ø³ÙŠÙ… Ø§Ù„Ø³Ø¤Ø§Ù„
    // ==================================

    const allTokens =
        tokenizeDocumentText(
            normalizedQuery
        );


    // ==================================
    // Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„ÙˆØ¸ÙŠÙÙŠØ© Ø§Ù„Ø¹Ø§Ù…Ø©
    // ==================================

    const commonFunctionWords =
        new Set([

            "Ù…Ø§",
            "Ù…Ø§Ø°Ø§",
            "Ù…Ù†",
            "Ù‡Ù„",
            "ÙƒÙŠÙ",
            "Ù„Ù…Ø§Ø°Ø§",
            "Ø£ÙŠÙ†",
            "Ù…ØªÙ‰",
            "Ø£ÙŠ",
            "Ø§ÙŠ",

            "ÙÙŠ",
            "Ø¹Ù„Ù‰",
            "Ø¹Ù†",
            "Ø§Ù„Ù‰",
            "Ø¥Ù„Ù‰",
            "Ù…Ù†",
            "Ù…Ø¹",
            "Ø¨ÙŠÙ†",

            "Ø«Ù…",
            "Ø£Ùˆ",
            "Ø§Ùˆ",

            "Ùˆ",
            "Ù",
            "Ø¨",
            "Ùƒ",
            "Ù„",

            "Ø£Ù†",
            "Ø§Ù†",
            "Ø¥Ù†",

            "Ø­ØªÙ‰",
            "Ù‚Ø¯",
            "Ù„Ù‚Ø¯",
            "Ù„Ù…",
            "Ù„Ù†",
            "Ù„Ø§",

            "Ù„ÙŠØ³",
            "Ù„ÙŠØ³Øª",

            "Ù‡Ø°Ø§",
            "Ù‡Ø°Ù‡",
            "Ø°Ù„Ùƒ",
            "ØªÙ„Ùƒ",

            "Ø§Ù„Ø°ÙŠ",
            "Ø§Ù„ØªÙŠ",
            "Ø§Ù„Ø°ÙŠÙ†",
            "Ø§Ù„Ù„Ø§ØªÙŠ",

            "Ø¨Ù‡",
            "Ø¨Ù‡Ø§",
            "Ù„Ù‡",
            "Ù„Ù‡Ø§",
            "Ù…Ù†Ù‡",
            "Ù…Ù†Ù‡Ø§",
            "Ø¹Ù†Ù‡",
            "Ø¹Ù†Ù‡Ø§"

        ]);


    // ==================================
    // ÙƒÙ„Ù…Ø§Øª ØªÙˆØ¬Ù‡ Ø§Ù„Ø³Ø¤Ø§Ù„
    //
    // Ù„Ø§ Ù†Ø­Ø°ÙÙ‡Ø§ Ù…Ù† Ø§Ù„Ø³Ø¤Ø§Ù„ØŒ
    // Ù„ÙƒÙ† Ù„Ø§ Ù†Ø¬Ø¹Ù„Ù‡Ø§ Ù…ÙØ§Ù‡ÙŠÙ… Ù…ÙˆØ¶ÙˆØ¹ÙŠØ©.
    // ==================================

    const queryInstructionWords =
        new Set([

            "Ø§Ù„Ù…Ù‚ØµÙˆØ¯",
            "Ù…Ù‚ØµÙˆØ¯",

            "Ù…Ø¹Ù†Ù‰",

            "ØªØ¹Ø±ÙŠÙ",
            "ØªØ¹Ø±ÙŠÙÙ‡",
            "ØªØ¹Ø±ÙŠÙÙ‡Ø§",

            "Ø§Ù„Ù…Ø±Ø§Ø¯",
            "Ù…Ø±Ø§Ø¯",

            "ÙŠÙ‚ØµØ¯",

            "ØªÙØ³ÙŠØ±",
            "Ø´Ø±Ø­",

            "Ø£Ø«Ø±",
            "Ø§Ø«Ø±",

            "ØªØ£Ø«ÙŠØ±",
            "ØªØ§Ø«ÙŠØ±",

            "Ù†ØªÙŠØ¬Ø©",
            "Ù†ØªØ§Ø¦Ø¬",

            "Ø­ÙƒÙ…",
            "Ø£Ø­ÙƒØ§Ù…",

            "Ø­Ø¬ÙŠØ©",

            "Ø³Ø¨Ø¨",
            "Ø£Ø³Ø¨Ø§Ø¨",
            "Ø§Ø³Ø¨Ø§Ø¨",

            "Ø¹Ù„Ø©",
            "Ø¹Ù„Ù„",

            "Ø´Ø±Ø·",
            "Ø´Ø±ÙˆØ·",

            "ÙØ±Ù‚",
            "Ø§Ù„ÙØ±Ù‚",

            "ÙØ±ÙˆÙ‚",
            "Ø§Ù„ÙØ±ÙˆÙ‚",

            "Ù…Ù‚Ø§Ø±Ù†Ø©",
            "Ù…Ù‚Ø§Ø±Ù†",

            "Ø¹Ù„Ø§Ù‚Ø©",
            "Ø§Ù„Ø¹Ù„Ø§Ù‚Ø©",

            "ØµÙ„Ø©",
            "ØµÙ„ØªÙ‡",
            "ØµÙ„ØªÙ‡Ø§",

            "ÙƒÙŠÙÙŠØ©",

            "Ù…ÙˆØ¶Ø¹",
            "Ù…ÙˆØ¶Ø¹Ù‡",
            "Ù…ÙˆØ¶Ø¹Ù‡Ø§"

        ]);


    // ==================================
    // Ø§Ù„Ù†Øµ Ø§Ù„ÙƒØ§Ù…Ù„ Ù„Ù„Ù…Ø³ØªÙ†Ø¯
    // ==================================

    let documentText =
        "";


    if (
        documentData
    ) {

        if (
            Array.isArray(
                documentData.paragraphs
            )
        ) {

            documentText =
                documentData.paragraphs
                    .map(
                        function (
                            paragraph
                        ) {

                            return (
                                paragraph &&
                                paragraph.text
                                    ? paragraph.text
                                    : ""
                            );

                        }
                    )
                    .join(
                        "\n"
                    );

        }
        else if (
            typeof documentData.text ===
            "string"
        ) {

            documentText =
                documentData.text;

        }

    }


    const normalizedDocumentText =
        normalizeSearchText(
            documentText
        );


    // ==================================
    // ØªÙˆÙƒÙ†Ø§Øª Ø§Ù„Ù…Ø³ØªÙ†Ø¯
    // ==================================

    const documentTokens =
        normalizedDocumentText
            ? tokenizeDocumentText(
                normalizedDocumentText
            )
            : [];


    // ==================================
    // ØªÙƒØ±Ø§Ø± Ø§Ù„ÙƒÙ„Ù…Ø§Øª ÙÙŠ Ø§Ù„Ù…Ø³ØªÙ†Ø¯
    // ==================================

    const termFrequency =
        new Map();


    documentTokens.forEach(
        function (
            token
        ) {

            const cleanToken =
                String(
                    token ||
                    ""
                ).trim();


            if (
                !cleanToken
            ) {

                return;

            }


            termFrequency.set(
                cleanToken,
                (
                    termFrequency.get(
                        cleanToken
                    ) ||
                    0
                ) +
                1
            );

        }
    );


    // ==================================
    // Ø§Ø³ØªØ®Ø±Ø§Ø¬ ØµÙŠØº Ø§Ù„ÙƒÙ„Ù…Ø©
    //
    // Ø£Ù…Ø«Ù„Ø©:
    //
    // Ø¨Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    // â†’ Ø¨Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    // â†’ Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    //
    // ÙˆØ§Ù„Ø§Ø³ØªØ­Ø³Ø§Ù†
    // â†’ ÙˆØ§Ù„Ø§Ø³ØªØ­Ø³Ø§Ù†
    // â†’ Ø§Ù„Ø§Ø³ØªØ­Ø³Ø§Ù†
    //
    // ÙˆØ¨Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    // â†’ ÙˆØ¨Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    // â†’ Ø¨Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    // â†’ Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    //
    // Ù„Ù„Ø§Ø³ØªÙ…ØµØ§Ù„ / Ù„Ù„Ø§Ø¬ØªÙ‡Ø§Ø¯ ...
    // Ù†Ø­Ø§ÙˆÙ„ Ø§Ù„Ø­ÙØ§Ø¸ Ø¹Ù„Ù‰ "Ø§Ù„" Ù‚Ø¯Ø± Ø§Ù„Ø¥Ù…ÙƒØ§Ù†.
    // ==================================

    function getSearchTermVariants(
        token
    ) {

        const variants =
            [];


        const originalToken =
            String(
                token ||
                ""
            ).trim();


        if (
            !originalToken
        ) {

            return variants;

        }


        function addVariant(
            value
        ) {

            const clean =
                String(
                    value ||
                    ""
                ).trim();


            if (
                !clean
            ) {

                return;

            }


            if (
                clean.length <
                3
            ) {

                return;

            }


            if (
                !variants.includes(
                    clean
                )
            ) {

                variants.push(
                    clean
                );

            }

        }


        addVariant(
            originalToken
        );


        let current =
            originalToken;


        // ==================================
        // Ø§Ù„ØªØ±ÙƒÙŠØ¨Ø§Øª Ø§Ù„Ø´Ø§Ø¦Ø¹Ø© Ù…Ø¹ Ø§Ù„ Ø§Ù„ØªØ¹Ø±ÙŠÙ
        // ==================================

        const attachedDefinitePatterns = [

            "ÙˆØ§Ù„",
            "ÙØ§Ù„",
            "Ø¨Ø§Ù„",
            "ÙƒØ§Ù„",
            "Ù„Ù„"

        ];


        attachedDefinitePatterns.forEach(
            function (
                prefix
            ) {

                if (
                    current.startsWith(
                        prefix
                    ) &&
                    current.length >
                    prefix.length +
                    1
                ) {

                    const remainder =
                        current.substring(
                            prefix.length
                        );


                    // ----------------------------------
                    // Ù…Ø«Ù„:
                    // ÙˆØ§Ù„Ø§Ø³ØªØ­Ø³Ø§Ù†
                    // Ø¨Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
                    // ÙƒØ§Ù„Ù‚ÙŠØ§Ø³
                    // ÙØ§Ù„Ø§Ø¬ØªÙ‡Ø§Ø¯
                    // Ù„Ù„Ø§Ø¬ØªÙ‡Ø§Ø¯
                    //
                    // Ù†Ø¹ÙŠØ¯ "Ø§Ù„" Ø¥Ù„Ù‰ Ø£ØµÙ„ Ø§Ù„ÙƒÙ„Ù…Ø©.
                    // ----------------------------------

                    const baseWithArticle =
                        "Ø§Ù„" +
                        remainder;


                    addVariant(
                        baseWithArticle
                    );

                }

            }
        );


        // ==================================
        // Ù†Ø²Ø¹ Ø§Ù„ÙˆØ§Ùˆ ÙˆØ§Ù„ÙØ§Ø¡ ÙˆØ§Ù„Ø¨Ø§Ø¡ ÙˆØ§Ù„ÙƒØ§Ù ÙˆØ§Ù„Ù„Ø§Ù…
        // Ø¥Ø°Ø§ Ø¨Ù‚ÙŠØª ÙƒÙ„Ù…Ø© ØµØ§Ù„Ø­Ø©.
        // ==================================

        let working =
            current;


        let changed =
            true;


        let safety =
            0;


        while (
            changed &&
            safety <
            4
        ) {

            changed =
                false;


            safety +=
                1;


            const firstChar =
                working.charAt(
                    0
                );


            if (
                (
                    firstChar ===
                    "Ùˆ" ||

                    firstChar ===
                    "Ù" ||

                    firstChar ===
                    "Ø¨" ||

                    firstChar ===
                    "Ùƒ" ||

                    firstChar ===
                    "Ù„"
                ) &&
                working.length >
                3
            ) {

                const next =
                    working.substring(
                        1
                    );


                if (
                    next.length >=
                    3
                ) {

                    working =
                        next;


                    addVariant(
                        working
                    );


                    changed =
                        true;

                }

            }

        }


        // ==================================
        // Ø¥Ø°Ø§ ÙˆØµÙ„Ù†Ø§ Ø¥Ù„Ù‰ ØµÙŠØºØ© ØªØ¨Ø¯Ø£ Ø¨Ù€ "Ø§"
        // ÙˆØ­ÙØ°ÙØª Ø§Ù„Ù„Ø§Ù… Ø¨Ø³Ø¨Ø¨ "Ù„Ù„..."
        // Ù†Ø¹ÙŠØ¯ Ø§Ø­ØªÙ…Ø§Ù„ "Ø§Ù„..."
        // ==================================

        if (
            !variants.some(
                function (
                    value
                ) {

                    return value.startsWith(
                        "Ø§Ù„"
                    );

                }
            )
        ) {

            const candidateWithoutFirstPrefix =
                originalToken.substring(
                    1
                );


            if (
                candidateWithoutFirstPrefix.startsWith(
                    "Ø§Ù„"
                )
            ) {

                addVariant(
                    candidateWithoutFirstPrefix
                );

            }

        }


        return variants;

    }


    // ==================================
    // ØªØ­Ø¯ÙŠØ¯ Ø§Ù„Ù…ÙÙ‡ÙˆÙ… Ø§Ù„Ø£Ø³Ø§Ø³ÙŠ
    //
    // Ù†Ø±ÙŠØ¯:
    //
    // Ø¨Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    // â†’ Ø§Ù„Ø§Ø³ØªØµÙ„Ø§Ø­
    //
    // ÙˆØ§Ù„Ø§Ø³ØªØ­Ø³Ø§Ù†
    // â†’ Ø§Ù„Ø§Ø³ØªØ­Ø³Ø§Ù†
    //
    // ÙˆØ§Ù„Ù‚ÙŠØ§Ø³
    // â†’ Ø§Ù„Ù‚ÙŠØ§Ø³
    // ==================================

    function getBaseContentTerm(
        token,
        variants
    ) {

        if (
            Array.isArray(
                variants
            )
        ) {

            // ----------------------------------
            // Ø§Ù„Ø£ÙØ¶Ù„ÙŠØ© Ù„ØµÙŠØºØ© ØªØ¨Ø¯Ø£ Ø¨Ù€ "Ø§Ù„"
            // Ù„Ø£Ù†Ù‡Ø§ ØºØ§Ù„Ø¨Ù‹Ø§ Ø§Ù„ØµÙŠØºØ© Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ©
            // ----------------------------------

            for (
                let i =
                    0;

                i <
                    variants.length;

                i++
            ) {

                const variant =
                    variants[i];


                if (
                    variant &&
                    variant.startsWith(
                        "Ø§Ù„"
                    ) &&
                    variant.length >
                    3
                ) {

                    return variant;

                }

            }


            // ----------------------------------
            // Ø¥Ø°Ø§ Ù„Ù… Ù†Ø¬Ø¯ ØµÙŠØºØ© Ø¨Ø§Ù„Ù€
            // Ù†Ø³ØªØ®Ø¯Ù… Ø¢Ø®Ø± ØµÙŠØºØ© Ù…Ø¬Ø±Ø¯Ø©
            // ----------------------------------

            if (
                variants.length >
                1
            ) {

                return variants[
                    variants.length - 1
                ];

            }

        }


        return String(
            token ||
            ""
        ).trim();

    }


    // ==================================
    // ØªØµÙ†ÙŠÙ ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ø³Ø¤Ø§Ù„
    // ==================================

    const functionTokens =
        [];


    const rawContentTerms =
        [];


    allTokens.forEach(
        function (
            token
        ) {

            const cleanToken =
                String(
                    token ||
                    ""
                ).trim();


            if (
                !cleanToken
            ) {

                return;

            }


            if (
                commonFunctionWords.has(
                    cleanToken
                )
            ) {

                functionTokens.push({

                    term:
                        cleanToken,

                    weight:
                        0.10,

                    category:
                        "function",

                    variants:
                        getSearchTermVariants(
                            cleanToken
                        )

                });

                return;

            }


            if (
                queryInstructionWords.has(
                    cleanToken
                )
            ) {

                functionTokens.push({

                    term:
                        cleanToken,

                    weight:
                        0.35,

                    category:
                        "instruction",

                    variants:
                        getSearchTermVariants(
                            cleanToken
                        )

                });

                return;

            }


            const variants =
                getSearchTermVariants(
                    cleanToken
                );


            const baseTerm =
                getBaseContentTerm(
                    cleanToken,
                    variants
                );


            rawContentTerms.push({

                original:
                    cleanToken,

                base:
                    baseTerm,

                variants:
                    variants

            });

        }
    );


    // ==================================
    // Ø¥Ø²Ø§Ù„Ø© Ø§Ù„ØªÙƒØ±Ø§Ø± Ø¨Ø¹Ø¯ Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„Ø£ØµÙ„
    // ==================================

    const contentTokens =
        [];


    rawContentTerms.forEach(
        function (
            item
        ) {

            if (
                !item ||
                !item.base
            ) {

                return;

            }


            if (
                !contentTokens.includes(
                    item.base
                )
            ) {

                contentTokens.push(
                    item.base
                );

            }

        }
    );


    // ==================================
    // Ø¨Ù†Ø§Ø¡ lookup Ù„Ù„Ù…ØµØ·Ù„Ø­Ø§Øª
    // ==================================

    const contentTermMap =
        new Map();


    rawContentTerms.forEach(
        function (
            item
        ) {

            if (
                !item ||
                !item.base
            ) {

                return;

            }


            const existing =
                contentTermMap.get(
                    item.base
                );


            if (
                !existing
            ) {

                contentTermMap.set(
                    item.base,
                    {

                        term:
                            item.base,

                        variants:
                            Array.isArray(
                                item.variants
                            )
                                ? item.variants.slice()
                                : []

                    }
                );

            }
            else {

                item.variants.forEach(
                    function (
                        variant
                    ) {

                        if (
                            !existing.variants.includes(
                                variant
                            )
                        ) {

                            existing.variants.push(
                                variant
                            );

                        }

                    }
                );

            }

        }
    );


    // ==================================
    // ØªÙƒØ±Ø§Ø± Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª
    // ==================================

    const familyFrequency =
        new Map();


    documentTokens.forEach(
        function (
            token
        ) {

            const family =
                getConservativeFamilyKey(
                    token,
                    null
                );


            if (
                !family
            ) {

                return;

            }


            familyFrequency.set(
                family,
                (
                    familyFrequency.get(
                        family
                    ) ||
                    0
                ) +
                1
            );

        }
    );


    // ==================================
    // Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª Ø§Ù„Ù…ÙˆØ¬ÙˆØ¯Ø© ÙÙŠ Ø§Ù„Ø³Ø¤Ø§Ù„
    // ==================================

    const families =
        [];


    contentTokens.forEach(
        function (
            baseTerm
        ) {

            const item =
                contentTermMap.get(
                    baseTerm
                );


            if (
                !item
            ) {

                return;

            }


            let family =
                getConservativeFamilyKey(
                    baseTerm,
                    null
                );


            // ----------------------------------
            // ØªØ¬Ø±Ø¨Ø© Ø§Ù„ØµÙŠØº Ø¥Ù† Ù„Ù… Ù†Ø­ØµÙ„ Ø¹Ù„Ù‰ Ø¹Ø§Ø¦Ù„Ø©
            // ----------------------------------

            if (
                !family
            ) {

                item.variants.forEach(
                    function (
                        variant
                    ) {

                        if (
                            family
                        ) {

                            return;

                        }


                        family =
                            getConservativeFamilyKey(
                                variant,
                                null
                            );

                    }
                );

            }


            if (
                family &&
                !families.includes(
                    family
                )
            ) {

                families.push(
                    family
                );

            }

        }
    );


    // ==================================
    // Ø§Ù„Ù…ØµØ·Ù„Ø­Ø§Øª Ø§Ù„Ù…ÙˆØ²ÙˆÙ†Ø©
    // ==================================

    const weightedTerms =
        [];


    contentTokens.forEach(
        function (
            baseTerm
        ) {

            const item =
                contentTermMap.get(
                    baseTerm
                );


            if (
                !item
            ) {

                return;

            }


            const variants =
                Array.isArray(
                    item.variants
                ) &&
                item.variants.length >
                0

                    ? item.variants

                    : [
                        baseTerm
                    ];


            // ----------------------------------
            // ØªÙƒØ±Ø§Ø± Ø§Ù„Ù…ÙÙ‡ÙˆÙ… Ø§Ù„Ø£Ø³Ø§Ø³ÙŠ
            // ----------------------------------

            const exactFrequency =
                termFrequency.get(
                    baseTerm
                ) ||
                0;


            // ----------------------------------
            // Ø£Ø¹Ù„Ù‰ ØªÙƒØ±Ø§Ø± Ù„Ù„ØµÙŠØº
            // ----------------------------------

            let variantFrequency =
                0;


            variants.forEach(
                function (
                    variant
                ) {

                    const frequency =
                        termFrequency.get(
                            variant
                        ) ||
                        0;


                    if (
                        frequency >
                        variantFrequency
                    ) {

                        variantFrequency =
                            frequency;

                    }

                }
            );


            // ----------------------------------
            // Ø§Ù„Ø¹Ø§Ø¦Ù„Ø©
            // ----------------------------------

            let family =
                getConservativeFamilyKey(
                    baseTerm,
                    null
                );


            if (
                !family
            ) {

                variants.forEach(
                    function (
                        variant
                    ) {

                        if (
                            family
                        ) {

                            return;

                        }


                        family =
                            getConservativeFamilyKey(
                                variant,
                                null
                            );

                    }
                );

            }


            const familyFreq =
                familyFrequency.get(
                    family
                ) ||
                0;


            // ----------------------------------
            // ÙˆØ¬ÙˆØ¯ Ø§Ù„Ù…ÙÙ‡ÙˆÙ… ÙÙŠ Ø§Ù„Ù…Ø³ØªÙ†Ø¯
            // ----------------------------------

            let documentPresence =
                0;


            if (
                exactFrequency >
                0
            ) {

                documentPresence =
                    1;

            }
            else if (
                variantFrequency >
                0
            ) {

                documentPresence =
                    0.90;

            }
            else if (
                familyFreq >
                0
            ) {

                documentPresence =
                    0.75;

            }
            else {

                documentPresence =
                    0.35;

            }


            // ----------------------------------
            // ÙˆØ²Ù† Ø§Ù„ØªÙƒØ±Ø§Ø±
            // ----------------------------------

            const strongestFrequency =
                Math.max(
                    exactFrequency,
                    variantFrequency,
                    familyFreq
                );


            let frequencyWeight =
                0.60;


            if (
                strongestFrequency >
                0
            ) {

                frequencyWeight =
                    Math.min(
                        1.25,
                        0.75 +
                        Math.log10(
                            strongestFrequency +
                            1
                        ) *
                        0.35
                    );

            }


            const finalWeight =
                documentPresence *
                frequencyWeight;


            weightedTerms.push({

                // Ø§Ù„Ù…ÙÙ‡ÙˆÙ… Ø§Ù„Ø£Ø³Ø§Ø³ÙŠ
                term:
                    baseTerm,

                // Ø§Ù„Ø£ØµÙ„ Ø§Ù„Ø°ÙŠ Ø¸Ù‡Ø± ÙÙŠ Ø§Ù„Ø³Ø¤Ø§Ù„
                originalTerms:
                    rawContentTerms
                        .filter(
                            function (
                                rawItem
                            ) {

                                return (
                                    rawItem.base ===
                                    baseTerm
                                );

                            }
                        )
                        .map(
                            function (
                                rawItem
                            ) {

                                return rawItem.original;

                            }
                        ),

                // ØµÙŠØº Ø§Ù„Ø¨Ø­Ø«
                variants:
                    variants,

                family:
                    family ||
                    "",

                exactFrequency:
                    exactFrequency,

                variantFrequency:
                    variantFrequency,

                familyFrequency:
                    familyFreq,

                documentPresence:
                    documentPresence,

                weight:
                    Number(
                        finalWeight.toFixed(
                            4
                        )
                    ),

                category:
                    "content"

            });

        }
    );


    // ==================================
    // Ø§ÙƒØªØ´Ø§Ù Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª Ø§Ù„Ù…Ø±ÙƒØ¨Ø©
    //
    // Ù…Ù‡Ù…:
    // Ù„Ø§ Ù†Ø®ØªØ±Ø¹ Ø¹Ø¨Ø§Ø±Ø© Ù…Ø±ÙƒØ¨Ø©.
    // Ù„Ø§ Ù†Ø³Ø¬Ù„Ù‡Ø§ Ø¥Ù„Ø§ Ø¥Ø°Ø§ ÙƒØ§Ù†Øª Ù…ÙˆØ¬ÙˆØ¯Ø©
    // ÙØ¹Ù„ÙŠÙ‹Ø§ ÙÙŠ Ø§Ù„Ù…Ø³ØªÙ†Ø¯.
    // ==================================

    const phraseCandidates =
        [];


    // ----------------------------------
    // ØªØ±ØªÙŠØ¨ Ø§Ù„Ù…ÙØ§Ù‡ÙŠÙ… ÙƒÙ…Ø§ ÙˆØ±Ø¯Øª ÙÙŠ Ø§Ù„Ø³Ø¤Ø§Ù„
    // ----------------------------------

    const phraseTerms =
        contentTokens.slice();


    // ==================================
    // Ø§Ù„Ø¨Ø­Ø« Ø¹Ù† Ø¹Ø¨Ø§Ø±Ø§Øª Ù…Ù† 3 ÙƒÙ„Ù…Ø§Øª
    // Ø«Ù… ÙƒÙ„Ù…ØªÙŠÙ†
    // ==================================

    for (
        let phraseLength = 3;

        phraseLength >= 2;

        phraseLength--
    ) {

        if (
            phraseTerms.length <
            phraseLength
        ) {

            continue;

        }


        for (
            let i = 0;

            i +
                phraseLength <=
                phraseTerms.length;

            i++
        ) {

            const sequence =
                phraseTerms.slice(
                    i,
                    i +
                    phraseLength
                );


            if (
                sequence.length <
                2
            ) {

                continue;

            }


            // ==================================
            // ØªØ¬Ø±Ø¨Ø© Ø§Ù„ØµÙŠØº Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ©
            // ==================================

            const candidatePhrase =
                sequence.join(
                    " "
                );


            const normalizedCandidate =
                normalizeSearchText(
                    candidatePhrase
                );


            if (
                normalizedCandidate &&
                normalizedDocumentText.includes(
                    normalizedCandidate
                )
            ) {

                if (
                    !phraseCandidates.some(
                        function (
                            item
                        ) {

                            return (
                                item.phrase ===
                                normalizedCandidate
                            );

                        }
                    )
                ) {

                    phraseCandidates.push({

                        phrase:
                            normalizedCandidate,

                        tokens:
                            sequence,

                        length:
                            sequence.length,

                        weight:
                            phraseLength ===
                            3
                                ? 1.20
                                : 1.00,

                        source:
                            "base"

                    });

                }

            }


            // ==================================
            // ØªØ¬Ø±Ø¨Ø© Ø§Ù„ØµÙŠØº Ø§Ù„Ø¨Ø¯ÙŠÙ„Ø©
            // Ù„ÙƒÙ„ Ù…ÙÙ‡ÙˆÙ…
            // ==================================

            const variantsSets =
                sequence.map(
                    function (
                        term
                    ) {

                        const item =
                            contentTermMap.get(
                                term
                            );


                        return (
                            item &&
                            Array.isArray(
                                item.variants
                            ) &&
                            item.variants.length >
                                0

                                ? item.variants

                                : [
                                    term
                                ]
                        );

                    }
                );


            // ==================================
            // Ù†Ø£Ø®Ø° Ø§Ù„ØµÙŠØºØ© Ø§Ù„Ø£Ù‚Ø±Ø¨ Ø¥Ù„Ù‰ Ø§Ù„Ø£ØµÙ„
            // Ø§Ù„ØªÙŠ ØªØ¨Ø¯Ø£ Ø¨Ù€ "Ø§Ù„" Ø¥Ù† ÙˆØ¬Ø¯Øª.
            // ==================================

            const normalizedSequence =
                variantsSets.map(
                    function (
                        variants
                    ) {

                        for (
                            let j = 0;

                            j <
                                variants.length;

                            j++
                        ) {

                            if (
                                variants[j] &&
                                variants[j].startsWith(
                                    "Ø§Ù„"
                                )
                            ) {

                                return variants[j];

                            }

                        }


                        return variants[
                            variants.length - 1
                        ];

                    }
                );


            const normalizedPhrase =
                normalizeSearchText(
                    normalizedSequence.join(
                        " "
                    )
                );


            if (
                normalizedPhrase &&
                normalizedPhrase !==
                    normalizedCandidate &&
                normalizedDocumentText.includes(
                    normalizedPhrase
                )
            ) {

                if (
                    !phraseCandidates.some(
                        function (
                            item
                        ) {

                            return (
                                item.phrase ===
                                normalizedPhrase
                            );

                        }
                    )
                ) {

                    phraseCandidates.push({

                        phrase:
                            normalizedPhrase,

                        tokens:
                            sequence,

                        length:
                            sequence.length,

                        weight:
                            phraseLength ===
                            3
                                ? 1.20
                                : 1.00,

                        source:
                            "normalized"

                    });

                }

            }

        }

    }


    // ==================================
    // ØªØ±ØªÙŠØ¨ Ø§Ù„Ù…ØµØ·Ù„Ø­Ø§Øª
    // ==================================

    weightedTerms.sort(
        function (
            a,
            b
        ) {

            if (
                b.weight !==
                a.weight
            ) {

                return (
                    b.weight -
                    a.weight
                );

            }


            if (
                b.familyFrequency !==
                a.familyFrequency
            ) {

                return (
                    b.familyFrequency -
                    a.familyFrequency
                );

            }


            if (
                b.variantFrequency !==
                a.variantFrequency
            ) {

                return (
                    b.variantFrequency -
                    a.variantFrequency
                );

            }


            return (
                b.term.length -
                a.term.length
            );

        }
    );


    // ==================================
    // ØªØ±ØªÙŠØ¨ Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª
    // ==================================

    phraseCandidates.sort(
        function (
            a,
            b
        ) {

            if (
                b.weight !==
                a.weight
            ) {

                return (
                    b.weight -
                    a.weight
                );

            }


            return (
                b.length -
                a.length
            );

        }
    );


    // ==================================
    // Ø§Ù„Ù†ØªÙŠØ¬Ø©
    // ==================================

    return {

        query:
            originalQuery,

        normalizedQuery:
            normalizedQuery,

        allTokens:
            allTokens,

        // Ø§Ù„Ø¢Ù† Ù‡Ø°Ù‡ Ù‡ÙŠ Ø§Ù„Ù…ÙØ§Ù‡ÙŠÙ… Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ©
        // ÙˆÙ„ÙŠØ³ Ø§Ù„ØµÙŠØº Ø§Ù„Ù…Ù„Ø­Ù‚Ø©
        contentTokens:
            contentTokens,

        functionTokens:
            functionTokens,

        phraseCandidates:
            phraseCandidates,

        families:
            families,

        weightedTerms:
            weightedTerms,

        contentCount:
            contentTokens.length,

        functionCount:
            functionTokens.length

    };

}

window.testAnalyzeSearchQuery =
    async function (
        query
    ) {

        if (
            !currentDocument
        ) {

            console.warn(
                "Ù„Ø§ ÙŠÙˆØ¬Ø¯ Ù…Ø³ØªÙ†Ø¯ Ù†Ø´Ø·."
            );

            return null;

        }


        try {

            const structureData =
                await getDocumentStructure(
                    currentDocument.id
                );


            const result =
                analyzeSearchQuery(
                    query,
                    structureData
                );


            console.log(
                "ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø§Ø³ØªØ¹Ù„Ø§Ù…:",
                query
            );


            console.log(
                result
            );


            return result;

        }
        catch (
            error
        ) {

            console.error(
                "ÙØ´Ù„ ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø§Ø³ØªØ¹Ù„Ø§Ù…:",
                error
            );


            return null;

        }

    };
// =====================================================
// Search Indexed Document
// Ø§Ù„Ù…Ø­Ø±Ùƒ Ø§Ù„Ø¹Ø§Ù… Ù„Ù„Ø§Ø³ØªØ±Ø¬Ø§Ø¹
//
// ÙŠØ¹ØªÙ…Ø¯ Ø¹Ù„Ù‰:
// 1) analyzeSearchQuery()
// 2) Orama
// 3) QPS Ø¯Ø§Ø®Ù„ ÙÙ‡Ø±Ø³ Orama
// 4) Ø§Ù„ØµÙŠØº Ø§Ù„Ø¹Ø±Ø¨ÙŠØ© Ø§Ù„ØªÙŠ Ø§Ø³ØªØ®Ø±Ø¬Ù‡Ø§ Ø§Ù„Ù…Ø­Ù„Ù„
// 5) Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª Ø§Ù„ØµØ±ÙÙŠØ©
// 6) Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª Ø§Ù„Ù…Ø±ÙƒØ¨Ø©
// 7) ØªØºØ·ÙŠØ© Ù…ÙØ§Ù‡ÙŠÙ… Ø§Ù„Ø³Ø¤Ø§Ù„
// 8) Ø£ÙˆÙ„ÙˆÙŠØ© Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
//
// Ø§Ù„Ù‡Ø¯Ù:
// Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø£ÙØ¶Ù„ Ø§Ù„Ù…Ø±Ø´Ø­ÙŠÙ† Ù„Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ.
// Ù„Ø§ ÙŠØ­Ø§ÙˆÙ„ Ø§Ù„Ù…Ø­Ø±Ùƒ Ø§Ù„Ø¥Ø¬Ø§Ø¨Ø© Ø¹Ù† Ø§Ù„Ø³Ø¤Ø§Ù„.
// =====================================================

async function searchIndexedDocument(
    documentId,
    query,
    options
) {

    // ==================================
    // Ø§Ù„Ø¥Ø¹Ø¯Ø§Ø¯Ø§Øª
    // ==================================

    const settings =
        options || {};


    // ==================================
    // Ù†ÙˆØ¹ Ø§Ù„Ø³Ø¤Ø§Ù„
    // ÙŠØ³ØªØ®Ø¯Ù… ÙƒØ¹Ø§Ù…Ù„ ØªØ±Ø¬ÙŠØ­ Ø®ÙÙŠÙ ÙÙ‚Ø·
    // ==================================

    const profileInfo =
        getRetrievalProfile(
            query
        );


    const retrievalProfile =
        settings.profile ||
        (
            profileInfo &&
            profileInfo.type
                ? profileInfo.type
                : "general"
        );


    // ==================================
    // ØªØ·Ø¨ÙŠØ¹ Ø§Ù„Ø³Ø¤Ø§Ù„
    // ==================================

    const searchTerm =
        normalizeSearchText(
            query
        );


    if (
        !searchTerm
    ) {

        return {

            query:
                "",

            profile:
                retrievalProfile,

            count:
                0,

            results:
                [],

            matchedTerms:
                [],

            matchedFamilies:
                [],

            phraseCandidates:
                [],

            queryAnalysis:
                null,

            totalQueryTerms:
                0,

            contentTermCount:
                0,

            functionTermCount:
                0,

            indexTokenCount:
                0,

            indexUniqueTerms:
                0,

            indexUniqueFamilies:
                0,

            indexedOccurrences:
                0

        };

    }


    // ==================================
    // Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ø§Ù„Ù…Ø³ØªÙ†Ø¯
    // ==================================

    const documentItem =
        documents.find(
            function (
                doc
            ) {

                return (
                    doc &&
                    String(
                        doc.id
                    ) ===
                    String(
                        documentId
                    )
                );

            }
        ) ||
        currentDocument;


    if (
        !documentItem
    ) {

        throw new Error(
            "Ù„Ù… ÙŠØªÙ… Ø§Ù„Ø¹Ø«ÙˆØ± Ø¹Ù„Ù‰ Ø§Ù„Ù…Ø³ØªÙ†Ø¯."
        );

    }


    // ==================================
    // Ø¨Ù†ÙŠØ© Ø§Ù„Ù…Ø³ØªÙ†Ø¯
    // ==================================

    const structureData =
        await ensureDocumentStructure(
            documentItem
        );


    if (
        !structureData
    ) {

        throw new Error(
            "Ù„Ø§ ØªÙˆØ¬Ø¯ Ø¨Ù†ÙŠØ© Ù…Ø­ÙÙˆØ¸Ø© Ù„Ù‡Ø°Ø§ Ø§Ù„Ù…Ø³ØªÙ†Ø¯."
        );

    }


    // ==================================
    // ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø§Ø³ØªØ¹Ù„Ø§Ù…
    // ==================================

    const queryAnalysis =
        analyzeSearchQuery(
            searchTerm,
            structureData
        );


    // ==================================
    // Ø­Ù…Ø§ÙŠØ© Ù…Ø®Ø±Ø¬Ø§Øª Ø§Ù„Ù…Ø­Ù„Ù„
    // ==================================

    const queryTokens =
        Array.isArray(
            queryAnalysis &&
            queryAnalysis.allTokens
        )
            ? queryAnalysis.allTokens
            : [];


    const contentTokens =
        Array.isArray(
            queryAnalysis &&
            queryAnalysis.contentTokens
        )
            ? queryAnalysis.contentTokens
            : [];


    const functionTokens =
        Array.isArray(
            queryAnalysis &&
            queryAnalysis.functionTokens
        )
            ? queryAnalysis.functionTokens
            : [];


    const phraseCandidates =
        Array.isArray(
            queryAnalysis &&
            queryAnalysis.phraseCandidates
        )
            ? queryAnalysis.phraseCandidates
            : [];


    const weightedTerms =
        Array.isArray(
            queryAnalysis &&
            queryAnalysis.weightedTerms
        )
            ? queryAnalysis.weightedTerms
            : [];


    const queryFamilies =
        Array.isArray(
            queryAnalysis &&
            queryAnalysis.families
        )
            ? queryAnalysis.families
            : [];


    // ==================================
    // Ø³Ø¬Ù„ Ø§Ù„ØªØ­Ù„ÙŠÙ„
    // ==================================

    console.log(
        "======================================"
    );

    console.log(
        "ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø§Ø³ØªØ¹Ù„Ø§Ù…:",
        searchTerm
    );

    console.log(
        "ÙƒÙ„ Ø§Ù„ÙƒÙ„Ù…Ø§Øª:",
        queryTokens
    );

    console.log(
        "ÙƒÙ„Ù…Ø§Øª Ø§Ù„Ù…Ø­ØªÙˆÙ‰:",
        contentTokens
    );

    console.log(
        "Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„ÙˆØ¸ÙŠÙÙŠØ©:",
        functionTokens
    );

    console.log(
        "Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª Ø§Ù„Ù…Ø±ÙƒØ¨Ø©:",
        phraseCandidates
    );

    console.log(
        "Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª:",
        queryFamilies
    );

    console.log(
        "Ø§Ù„Ù…ØµØ·Ù„Ø­Ø§Øª Ø§Ù„Ù…ÙˆØ²ÙˆÙ†Ø©:",
        weightedTerms
    );

    console.log(
        "======================================"
    );


    if (
        queryTokens.length ===
        0
    ) {

        return {

            query:
                searchTerm,

            profile:
                retrievalProfile,

            count:
                0,

            results:
                [],

            matchedTerms:
                [],

            matchedFamilies:
                [],

            phraseCandidates:
                phraseCandidates,

            queryAnalysis:
                queryAnalysis,

            totalQueryTerms:
                0,

            contentTermCount:
                contentTokens.length,

            functionTermCount:
                functionTokens.length,

            indexTokenCount:
                documentItem.indexTokenCount ||
                0,

            indexUniqueTerms:
                documentItem.indexUniqueTerms ||
                0,

            indexUniqueFamilies:
                documentItem.indexUniqueFamilies ||
                0,

            indexedOccurrences:
                0

        };

    }


    // ==================================
    // ÙÙ‡Ø±Ø³ Orama
    // ==================================

    const db =
        await ensureOramaRetrievalIndex(
            documentItem,
            structureData
        );


    if (
        !db
    ) {

        throw new Error(
            "ØªØ¹Ø°Ø± Ø¥Ù†Ø´Ø§Ø¡ ÙÙ‡Ø±Ø³ Orama."
        );

    }


    // ==================================
    // ØªØ´ØºÙŠÙ„ Ø¨Ø­Ø« Orama
    // ==================================

    function runOramaSearch(
        term,
        exact,
        limit
    ) {

        const cleanTerm =
            String(
                term ||
                ""
            ).trim();


        if (
            !cleanTerm
        ) {

            return {

                count:
                    0,

                hits:
                    []

            };

        }


        try {

            if (
                !db ||
                !window.Orama ||
                typeof window.Orama.search !==
                    "function"
            ) {

                return {

                    count:
                        0,

                    hits:
                        []

                };

            }


            return (
                window.Orama.search(
                    db,
                    {

                        term:
                            cleanTerm,

                        properties: [

                            "text",

                            "heading"

                        ],

                        boost: {

                            heading:
                                4,

                            text:
                                1

                        },

                        tolerance:
                            exact
                                ? 0
                                : 1,

                        exact:
                            Boolean(
                                exact
                            ),

                        limit:
                            typeof limit ===
                            "number"
                                ? limit
                                : 100

                    }
                ) ||
                {

                    count:
                        0,

                    hits:
                        []

                }
            );

        }
        catch (
            error
        ) {

            console.warn(
                "ÙØ´Ù„ Ø¨Ø­Ø« Orama:",
                cleanTerm,
                error
            );


            return {

                count:
                    0,

                hits:
                    []

            };

        }

    }


    // ==================================
    // Ø§Ù„Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ø®Ø§Ù…
    // ==================================

    const rawHits =
        [];


    // ==================================
    // 1) Ø§Ù„Ø¨Ø­Ø« ÙÙŠ Ø§Ù„Ø³Ø¤Ø§Ù„ ÙƒØ§Ù…Ù„Ù‹Ø§
    // ==================================

    const fullQueryResult =
        runOramaSearch(
            searchTerm,
            false,
            100
        );


    if (
        fullQueryResult &&
        Array.isArray(
            fullQueryResult.hits
        )
    ) {

        fullQueryResult.hits.forEach(
            function (
                hit
            ) {

                rawHits.push({

                    hit:
                        hit,

                    source:
                        "full-query",

                    searchTerm:
                        searchTerm,

                    queryWeight:
                        1

                });

            }
        );

    }


    // ==================================
    // 2) Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª Ø§Ù„Ù…Ø±ÙƒØ¨Ø©
    // ==================================

    phraseCandidates.forEach(
        function (
            phraseItem
        ) {

            if (
                !phraseItem ||
                !phraseItem.phrase
            ) {

                return;

            }


            const phraseResult =
                runOramaSearch(
                    phraseItem.phrase,
                    false,
                    100
                );


            if (
                !phraseResult ||
                !Array.isArray(
                    phraseResult.hits
                )
            ) {

                return;

            }


            const phraseWeight =
                Number(
                    phraseItem.weight ||
                    1
                );


            phraseResult.hits.forEach(
                function (
                    hit
                ) {

                    rawHits.push({

                        hit:
                            hit,

                        source:
                            "phrase",

                        searchTerm:
                            phraseItem.phrase,

                        queryWeight:
                            phraseWeight

                    });

                }
            );

        }
    );


    // ==================================
    // 3) Ø§Ù„Ù…ØµØ·Ù„Ø­Ø§Øª Ø§Ù„Ù…ÙˆØ¶ÙˆØ¹ÙŠØ© ÙˆØµÙŠØºÙ‡Ø§
    //
    // Ù„Ø§ Ù†Ø¹ÙŠØ¯ ØªØ­Ù„ÙŠÙ„ Ø§Ù„ÙƒÙ„Ù…Ø© Ù‡Ù†Ø§.
    // Ù†Ø³ØªØ®Ø¯Ù… variants Ø§Ù„ØªÙŠ Ø®Ø±Ø¬Øª Ù…Ù†
    // analyzeSearchQuery().
    // ==================================

    weightedTerms.forEach(
        function (
            termItem
        ) {

            if (
                !termItem ||
                !termItem.term
            ) {

                return;

            }


            const baseWeight =
                Number(
                    termItem.weight ||
                    0.5
                );


            const variants =
                Array.isArray(
                    termItem.variants
                ) &&
                termItem.variants.length >
                    0

                    ? termItem.variants

                    : [
                        termItem.term
                    ];


            const searchedVariants =
                new Set();


            variants.forEach(
                function (
                    variant,
                    variantIndex
                ) {

                    const cleanVariant =
                        String(
                            variant ||
                            ""
                        ).trim();


                    if (
                        !cleanVariant ||
                        searchedVariants.has(
                            cleanVariant
                        )
                    ) {

                        return;

                    }


                    searchedVariants.add(
                        cleanVariant
                    );


                    const variantResult =
                        runOramaSearch(
                            cleanVariant,
                            false,
                            100
                        );


                    if (
                        !variantResult ||
                        !Array.isArray(
                            variantResult.hits
                        )
                    ) {

                        return;

                    }


                    let variantWeight =
                        baseWeight;


                    // Ø§Ù„ØµÙŠØºØ© Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ© Ø£Ù‚ÙˆÙ‰
                    // Ù‚Ù„ÙŠÙ„Ù‹Ø§ Ù…Ù† Ø§Ù„ØµÙŠØºØ© Ø§Ù„Ù…Ù„Ø­Ù‚Ø©
                    if (
                        variantIndex >
                        0
                    ) {

                        variantWeight *=
                            0.92;

                    }


                    variantResult.hits.forEach(
                        function (
                            hit
                        ) {

                            rawHits.push({

                                hit:
                                    hit,

                                source:
                                    variantIndex ===
                                    0

                                        ? "term"

                                        : "variant",

                                searchTerm:
                                    cleanVariant,

                                queryWeight:
                                    variantWeight

                            });

                        }
                    );

                }
            );

        }
    );


    // ==================================
    // Ø§Ù„ÙƒÙ„Ù…Ø§Øª Ø§Ù„ÙˆØ¸ÙŠÙÙŠØ© Ù„Ø§ ØªØ¨Ø­Ø« Ù…Ù†ÙØ±Ø¯Ø©
    // ==================================

    void functionTokens;


    // ==================================
    // Ø¯Ù…Ø¬ Ø§Ù„Ù†ØªØ§Ø¦Ø¬ Ø­Ø³Ø¨ Ø§Ù„ÙÙ‚Ø±Ø©
    // ==================================

    const mergedResults =
        new Map();


    rawHits.forEach(
        function (
            rawItem
        ) {

            if (
                !rawItem ||
                !rawItem.hit ||
                !rawItem.hit.document
            ) {

                return;

            }


            const document =
                rawItem.hit.document;


            const paragraphIndex =
                Number(
                    document.paragraphIndex
                );


            if (
                Number.isNaN(
                    paragraphIndex
                )
            ) {

                return;

            }


            const oramaScore =
                Number(
                    rawItem.hit.score ||
                    0
                );


            const weightedOramaScore =
                oramaScore *
                Number(
                    rawItem.queryWeight ||
                    1
                );


            const existing =
                mergedResults.get(
                    paragraphIndex
                );


            if (
                !existing
            ) {

                mergedResults.set(
                    paragraphIndex,
                    {

                        document:
                            document,

                        oramaScore:
                            oramaScore,

                        weightedOramaScore:
                            weightedOramaScore,

                        sources:
                            [
                                rawItem.source
                            ]

                    }
                );

            }
            else {

                existing.oramaScore =
                    Math.max(
                        existing.oramaScore,
                        oramaScore
                    );


                existing.weightedOramaScore =
                    Math.max(
                        existing.weightedOramaScore,
                        weightedOramaScore
                    );


                if (
                    !existing.sources.includes(
                        rawItem.source
                    )
                ) {

                    existing.sources.push(
                        rawItem.source
                    );

                }

            }

        }
    );


    // ==================================
    // Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ†
    // ==================================

    const headings =
        Array.isArray(
            structureData.headings
        )
            ? structureData.headings
                .filter(
                    function (
                        heading
                    ) {

                        return (
                            heading &&
                            typeof heading.index !==
                                "undefined" &&
                            String(
                                heading.text ||
                                ""
                            ).trim()
                        );

                    }
                )
                .slice()
                .sort(
                    function (
                        a,
                        b
                    ) {

                        return (
                            Number(
                                a.index
                            ) -
                            Number(
                                b.index
                            )
                        );

                    }
                )
            : [];


    // ==================================
    // Ø§Ù„Ø­ØµÙˆÙ„ Ø¹Ù„Ù‰ Ø£Ù‚Ø±Ø¨ Ø¹Ù†ÙˆØ§Ù†
    // ==================================

    function getNearestHeading(
        paragraphIndex
    ) {

        let nearest =
            null;


        for (
            let i =
                headings.length - 1;

            i >= 0;

            i--
        ) {

            const heading =
                headings[i];


            if (
                Number(
                    heading.index
                ) <=
                Number(
                    paragraphIndex
                )
            ) {

                nearest =
                    heading;

                break;

            }

        }


        return nearest;

    }


    // ==================================
    // ØªØ±Ø¬ÙŠØ­ Ø¹Ø§Ù… Ø¨Ø­Ø³Ø¨ Ù†ÙˆØ¹ Ø§Ù„Ø³Ø¤Ø§Ù„
    // ==================================

    function getProfileScore(
        text,
        heading
    ) {

        const normalizedText =
            normalizeSearchText(
                text
            );


        const normalizedHeading =
            normalizeSearchText(
                heading
            );


        let score =
            0;


        if (
            retrievalProfile ===
            "definition"
        ) {

            if (
                /ØªØ¹Ø±ÙŠÙ|Ø§Ù„Ù…Ù‚ØµÙˆØ¯|Ø§Ù„Ù…Ø±Ø§Ø¯|ÙŠØ¹Ù†ÙŠ|ÙŠÙ‚ØµØ¯|Ù‡Ùˆ Ø§Ù†|Ù‡ÙŠ Ø§Ù†/
                    .test(
                        normalizedText
                    )
            ) {

                score +=
                    5;

            }


            if (
                /ØªØ¹Ø±ÙŠÙ|Ø§Ù„Ù…Ù‚ØµÙˆØ¯|Ø§Ù„Ù…Ø±Ø§Ø¯/
                    .test(
                        normalizedHeading
                    )
            ) {

                score +=
                    6;

            }

        }
        else if (
            retrievalProfile ===
            "effect"
        ) {

            if (
                /Ø§Ø«Ø±|ØªØ§Ø«ÙŠØ±|Ù†ØªÙŠØ¬Ø©|ÙŠÙ†ØªØ¬|ÙŠØªØ±ØªØ¨|Ø§Ù†Ø¹ÙƒØ§Ø³/
                    .test(
                        normalizedText
                    )
            ) {

                score +=
                    5;

            }


            if (
                /Ø§Ø«Ø±|ØªØ§Ø«ÙŠØ±|Ù†ØªÙŠØ¬Ø©/
                    .test(
                        normalizedHeading
                    )
            ) {

                score +=
                    6;

            }

        }
        else if (
            retrievalProfile ===
            "comparison"
        ) {

            if (
                /Ø¹Ù„Ø§Ù‚[Ø©Ù‡]|ÙØ±Ù‚|ÙØ±ÙˆÙ‚|Ù…Ù‚Ø§Ø±Ù†Ø©|ÙŠÙ‚Ø§Ø±Ù†|ØªÙ…ÙŠÙŠØ²|Ø®Ù„Ø§Ù/
                    .test(
                        normalizedText
                    )
            ) {

                score +=
                    5;

            }


            if (
                /Ø¹Ù„Ø§Ù‚[Ø©Ù‡]|ÙØ±Ù‚|ÙØ±ÙˆÙ‚|Ù…Ù‚Ø§Ø±Ù†Ø©|ÙŠÙ‚Ø§Ø±Ù†|ØªÙ…ÙŠÙŠØ²|Ø®Ù„Ø§Ù/
                    .test(
                        normalizedHeading
                    )
            ) {

                score +=
                    7;

            }

        }
        else if (
            retrievalProfile ===
            "causes"
        ) {

            if (
                /Ø³Ø¨Ø¨|Ø§Ø³Ø¨Ø§Ø¨|Ø¹Ù„Ø©|Ø¹Ù„Ù„|Ø¨Ø³Ø¨Ø¨|Ù„Ø§Ù†/
                    .test(
                        normalizedText
                    )
            ) {

                score +=
                    5;

            }

        }
        else if (
            retrievalProfile ===
            "location"
        ) {

            if (
                /Ø§Ù„ÙØµÙ„|Ø§Ù„Ù…Ø¨Ø­Ø«|Ø§Ù„Ù…Ø·Ù„Ø¨|Ø§Ù„Ø¨Ø§Ø¨|Ø§Ù„ØµÙØ­Ø©|Ù…ÙˆØ¶Ø¹/
                    .test(
                        normalizedText
                    )
            ) {

                score +=
                    4;

            }


            if (
                /Ø§Ù„ÙØµÙ„|Ø§Ù„Ù…Ø¨Ø­Ø«|Ø§Ù„Ù…Ø·Ù„Ø¨|Ø§Ù„Ø¨Ø§Ø¨/
                    .test(
                        normalizedHeading
                    )
            ) {

                score +=
                    7;

            }

        }


        return score;

    }


    // ==================================
    // Ø­Ø³Ø§Ø¨ Ù‚Ø±Ø¨ Ù…ÙØ§Ù‡ÙŠÙ… Ø§Ù„Ø³Ø¤Ø§Ù„
    // Ø¨Ø§Ø³ØªØ®Ø¯Ø§Ù… variants Ù…Ù† Ø§Ù„Ù…Ø­Ù„Ù„
    // ==================================

    function calculateQueryProximity(
        normalizedText
    ) {

        const positions =
            [];


        contentTokens.forEach(
            function (
                token
            ) {

                const termItem =
                    weightedTerms.find(
                        function (
                            item
                        ) {

                            return (
                                item &&
                                item.term ===
                                token
                            );

                        }
                    );


                const variants =
                    termItem &&
                    Array.isArray(
                        termItem.variants
                    ) &&
                    termItem.variants.length >
                        0

                        ? termItem.variants

                        : [
                            token
                        ];


                let bestPosition =
                    -1;


                variants.forEach(
                    function (
                        variant
                    ) {

                        const normalizedVariant =
                            normalizeSearchText(
                                variant
                            );


                        const position =
                            normalizedText.indexOf(
                                normalizedVariant
                            );


                        if (
                            position >=
                            0 &&
                            (
                                bestPosition <
                                    0 ||
                                position <
                                    bestPosition
                            )
                        ) {

                            bestPosition =
                                position;

                        }

                    }
                );


                if (
                    bestPosition >=
                    0
                ) {

                    positions.push(
                        bestPosition
                    );

                }

            }
        );


        if (
            positions.length <
            2
        ) {

            return 0;

        }


        positions.sort(
            function (
                a,
                b
            ) {

                return (
                    a -
                    b
                );

            }
        );


        const span =
            positions[
                positions.length - 1
            ] -
            positions[0] +
            1;


        return (
            20 /
            Math.max(
                span,
                1
            )
        );

    }


    // ==================================
    // Ø§Ù„Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ©
    // ==================================

    const finalResults =
        [];


    mergedResults.forEach(
        function (
            mergedItem
        ) {

            const paragraph =
                mergedItem.document;


            if (
                !paragraph
            ) {

                return;

            }


            const originalText =
                String(
                    paragraph.text ||
                    ""
                )
                    .trim();


            if (
                !originalText
            ) {

                return;

            }


            const normalizedText =
                normalizeSearchText(
                    originalText
                );


            const nearestHeading =
                getNearestHeading(
                    paragraph.paragraphIndex
                );


            const headingText =
                nearestHeading
                    ? String(
                        nearestHeading.text ||
                        ""
                    ).trim()
                    : "";


            const normalizedHeading =
                normalizeSearchText(
                    headingText
                );


            // ==================================
            // Ø§Ù„Ù…ØµØ·Ù„Ø­Ø§Øª Ø§Ù„Ù…Ø·Ø§Ø¨Ù‚Ø©
            // ==================================

            const paragraphMatchedTerms =
                weightedTerms.filter(
                    function (
                        termItem
                    ) {

                        if (
                            !termItem ||
                            !termItem.term
                        ) {

                            return false;

                        }


                        const variants =
                            Array.isArray(
                                termItem.variants
                            ) &&
                            termItem.variants.length >
                                0

                                ? termItem.variants

                                : [
                                    termItem.term
                                ];


                        return variants.some(
                            function (
                                variant
                            ) {

                                const normalizedVariant =
                                    normalizeSearchText(
                                        variant
                                    );


                                return (
                                    normalizedText.includes(
                                        normalizedVariant
                                    ) ||
                                    normalizedHeading.includes(
                                        normalizedVariant
                                    )
                                );

                            }
                        );

                    }
                );


            // ==================================
            // Ø§Ù„ØªØºØ·ÙŠØ© Ø§Ù„Ù…ÙˆØ²ÙˆÙ†Ø©
            // ==================================

            let weightedMatchedTotal =
                0;


            let weightedMatchedValue =
                0;


            weightedTerms.forEach(
                function (
                    termItem
                ) {

                    if (
                        !termItem ||
                        !termItem.term
                    ) {

                        return;

                    }


                    const weight =
                        Number(
                            termItem.weight ||
                            0
                        );


                    weightedMatchedTotal +=
                        weight;


                    const variants =
                        Array.isArray(
                            termItem.variants
                        ) &&
                        termItem.variants.length >
                            0

                            ? termItem.variants

                            : [
                                termItem.term
                            ];


                    const isMatched =
                        variants.some(
                            function (
                                variant
                            ) {

                                const normalizedVariant =
                                    normalizeSearchText(
                                        variant
                                    );


                                return (
                                    normalizedText.includes(
                                        normalizedVariant
                                    ) ||
                                    normalizedHeading.includes(
                                        normalizedVariant
                                    )
                                );

                            }
                        );


                    if (
                        isMatched
                    ) {

                        weightedMatchedValue +=
                            weight;

                    }

                }
            );


            const weightedCoverage =
                weightedMatchedTotal >
                0

                    ? weightedMatchedValue /
                      weightedMatchedTotal

                    : 0;


            // ==================================
            // Ø§Ù„Ù…ÙØ§Ù‡ÙŠÙ… Ø§Ù„Ù…Ø¨Ø§Ø´Ø±Ø©
            // ==================================

            const directMatchedContentTokens =
                contentTokens.filter(
                    function (
                        token
                    ) {

                        const termItem =
                            weightedTerms.find(
                                function (
                                    item
                                ) {

                                    return (
                                        item &&
                                        item.term ===
                                        token
                                    );

                                }
                            );


                        const variants =
                            termItem &&
                            Array.isArray(
                                termItem.variants
                            ) &&
                            termItem.variants.length >
                                0

                                ? termItem.variants

                                : [
                                    token
                                ];


                        return variants.some(
                            function (
                                variant
                            ) {

                                const normalizedVariant =
                                    normalizeSearchText(
                                        variant
                                    );


                                return (
                                    normalizedText.includes(
                                        normalizedVariant
                                    ) ||
                                    normalizedHeading.includes(
                                        normalizedVariant
                                    )
                                );

                            }
                        );

                    }
                );


            const directContentCoverage =
                contentTokens.length >
                0

                    ? directMatchedContentTokens.length /
                      contentTokens.length

                    : 0;


            // ==================================
            // ØªØºØ·ÙŠØ© Ø§Ù„Ù…ÙØ§Ù‡ÙŠÙ…
            // ==================================

            const conceptCoverage =
                directContentCoverage;


            // ==================================
            // Ø¹Ø§Ø¦Ù„Ø§Øª Ø§Ù„ÙÙ‚Ø±Ø©
            // ==================================

            const paragraphTokens =
                tokenizeDocumentText(
                    originalText
                );


            const paragraphFamilies =
                [];


            paragraphTokens.forEach(
                function (
                    token
                ) {

                    const family =
                        getConservativeFamilyKey(
                            token,
                            null
                        );


                    if (
                        family &&
                        !paragraphFamilies.includes(
                            family
                        )
                    ) {

                        paragraphFamilies.push(
                            family
                        );

                    }

                }
            );


            const paragraphMatchedFamilies =
                queryFamilies.filter(
                    function (
                        family
                    ) {

                        return paragraphFamilies.includes(
                            family
                        );

                    }
                );


            const familyCoverage =
                queryFamilies.length >
                0

                    ? paragraphMatchedFamilies.length /
                      queryFamilies.length

                    : 0;


            // ==================================
            // Ø§Ù„Ø¹Ø¨Ø§Ø±Ø© Ø§Ù„ÙƒØ§Ù…Ù„Ø©
            // ==================================

            const exactPhrase =
                normalizedText.includes(
                    searchTerm
                );


            // ==================================
            // Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª Ø§Ù„Ù…Ø±ÙƒØ¨Ø© Ø§Ù„Ù…Ø·Ø§Ø¨Ù‚Ø©
            // ==================================

            let matchedPhraseCount =
                0;


            let matchedPhraseWeight =
                0;


            phraseCandidates.forEach(
                function (
                    phraseItem
                ) {

                    if (
                        !phraseItem ||
                        !phraseItem.phrase
                    ) {

                        return;

                    }


                    const phrase =
                        normalizeSearchText(
                            phraseItem.phrase
                        );


                    if (
                        normalizedText.includes(
                            phrase
                        ) ||
                        normalizedHeading.includes(
                            phrase
                        )
                    ) {

                        matchedPhraseCount +=
                            1;


                        matchedPhraseWeight +=
                            Number(
                                phraseItem.weight ||
                                1
                            );

                    }

                }
            );


            // ==================================
            // Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
            // ==================================

            let headingScore =
                0;


            contentTokens.forEach(
                function (
                    token
                ) {

                    const termItem =
                        weightedTerms.find(
                            function (
                                item
                            ) {

                                return (
                                    item &&
                                    item.term ===
                                    token
                                );

                            }
                        );


                    const variants =
                        termItem &&
                        Array.isArray(
                            termItem.variants
                        ) &&
                        termItem.variants.length >
                            0

                            ? termItem.variants

                            : [
                                token
                            ];


                    const matched =
                        variants.some(
                            function (
                                variant
                            ) {

                                return normalizedHeading.includes(
                                    normalizeSearchText(
                                        variant
                                    )
                                );

                            }
                        );


                    if (
                        matched
                    ) {

                        headingScore +=
                            4;

                    }

                }
            );


            if (
                normalizedHeading.includes(
                    searchTerm
                )
            ) {

                headingScore +=
                    18;

            }


            const headingMatchedContentTokens =
                contentTokens.filter(
                    function (
                        token
                    ) {

                        const termItem =
                            weightedTerms.find(
                                function (
                                    item
                                ) {

                                    return (
                                        item &&
                                        item.term ===
                                        token
                                    );

                                }
                            );


                        const variants =
                            termItem &&
                            Array.isArray(
                                termItem.variants
                            ) &&
                            termItem.variants.length >
                                0

                                ? termItem.variants

                                : [
                                    token
                                ];


                        return variants.some(
                            function (
                                variant
                            ) {

                                return normalizedHeading.includes(
                                    normalizeSearchText(
                                        variant
                                    )
                                );

                            }
                        );

                    }
                ).length;


            const headingCoverage =
                contentTokens.length >
                0

                    ? headingMatchedContentTokens /
                      contentTokens.length

                    : 0;


            // ==================================
            // Ø§Ù„Ù‚Ø±Ø¨
            // ==================================

            const proximityScore =
                calculateQueryProximity(
                    normalizedText
                );


            // ==================================
            // Ù†ÙˆØ¹ Ø§Ù„Ø³Ø¤Ø§Ù„
            // ==================================

            const profileScore =
                getProfileScore(
                    originalText,
                    headingText
                );


            // ==================================
            // Ø§Ù„Ø¯Ø±Ø¬Ø© Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ©
            // ==================================

            let score =
                Number(
                    mergedItem.weightedOramaScore ||
                    0
                );


            // ==================================
            // ØªØºØ·ÙŠØ© Ø§Ù„Ù…ØµØ·Ù„Ø­Ø§Øª
            // ==================================

            score +=
                weightedCoverage *
                24;


            // ==================================
            // ØªØºØ·ÙŠØ© Ø§Ù„Ù…ÙØ§Ù‡ÙŠÙ…
            // ==================================

            score +=
                conceptCoverage *
                18;


            // ==================================
            // Ø§Ø¬ØªÙ…Ø§Ø¹ Ø¬Ù…ÙŠØ¹ Ø§Ù„Ù…ÙØ§Ù‡ÙŠÙ…
            // ==================================

            if (
                contentTokens.length >=
                    2 &&
                conceptCoverage >=
                    1
            ) {

                score +=
                    20;

            }
            else if (
                directMatchedContentTokens.length >=
                2
            ) {

                score +=
                    10;

            }


            // ==================================
            // Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª
            // ==================================

            score +=
                familyCoverage *
                14;


            // ==================================
            // Ø§Ù„Ø¹Ø¨Ø§Ø±Ø§Øª Ø§Ù„Ù…Ø±ÙƒØ¨Ø©
            // ==================================

            score +=
                Math.min(
                    matchedPhraseWeight *
                    10,
                    20
                );


            // ==================================
            // Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
            // ==================================

            score +=
                headingScore;


            // ==================================
            // ØªØºØ·ÙŠØ© Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
            // ==================================

            score +=
                headingCoverage *
                8;


            // ==================================
            // Ø§Ù„Ù‚Ø±Ø¨
            // ==================================

            score +=
                Math.min(
                    proximityScore,
                    8
                );


            // ==================================
            // Ù†ÙˆØ¹ Ø§Ù„Ø³Ø¤Ø§Ù„
            // ==================================

            score +=
                profileScore;


            // ==================================
            // Ø§Ù„Ø¹Ø¨Ø§Ø±Ø© Ø§Ù„ÙƒØ§Ù…Ù„Ø©
            // ==================================

            if (
                exactPhrase
            ) {

                score +=
                    15;

            }


            // ==================================
            // Ø§Ø¬ØªÙ…Ø§Ø¹ Ø£ÙƒØ«Ø± Ù…Ù† Ø¹Ø§Ø¦Ù„Ø©
            // ==================================

            if (
                paragraphMatchedFamilies.length >=
                2
            ) {

                score +=
                    8;

            }


            if (
                directMatchedContentTokens.length >=
                2
            ) {

                score +=
                    5;

            }


            // ==================================
            // ÙÙ„ØªØ±Ø© Ø¹Ø§Ù…Ø© Ø¬Ø¯Ù‹Ø§
            // ==================================

            if (
                weightedCoverage ===
                    0 &&
                directContentCoverage ===
                    0 &&
                headingCoverage ===
                    0
            ) {

                return;

            }


            // ==================================
            // Ù†ÙˆØ¹ Ø§Ù„ØªØ·Ø§Ø¨Ù‚
            // ==================================

            let matchType =
                "word";


            if (
                exactPhrase
            ) {

                matchType =
                    "exact";

            }
            else if (
                matchedPhraseCount >
                0
            ) {

                matchType =
                    "phrase";

            }
            else if (
                headingScore >=
                8
            ) {

                matchType =
                    "heading";

            }
            else if (
                paragraphMatchedFamilies.length >
                0
            ) {

                matchType =
                    "family";

            }


            // ==================================
            // Ø¨Ù†Ø§Ø¡ Ø§Ù„Ø³ÙŠØ§Ù‚
            // ==================================

            let context =
                originalText;


            let firstContentPosition =
                -1;


            let firstContentToken =
                "";


            for (
                let i = 0;

                i <
                    contentTokens.length;

                i++
            ) {

                const token =
                    contentTokens[i];


                const termItem =
                    weightedTerms.find(
                        function (
                            item
                        ) {

                            return (
                                item &&
                                item.term ===
                                token
                            );

                        }
                    );


                const variants =
                    termItem &&
                    Array.isArray(
                        termItem.variants
                    ) &&
                    termItem.variants.length >
                        0

                        ? termItem.variants

                        : [
                            token
                        ];


                for (
                    let j = 0;

                    j <
                        variants.length;

                    j++
                ) {

                    const normalizedVariant =
                        normalizeSearchText(
                            variants[j]
                        );


                    const position =
                        normalizedText.indexOf(
                            normalizedVariant
                        );


                    if (
                        position >=
                        0 &&
                        (
                            firstContentPosition <
                                0 ||
                            position <
                                firstContentPosition
                        )
                    ) {

                        firstContentPosition =
                            position;

                        firstContentToken =
                            normalizedVariant;

                    }

                }

            }


            if (
                firstContentPosition >=
                    0 &&
                firstContentToken
            ) {

                const start =
                    Math.max(
                        0,
                        firstContentPosition -
                        140
                    );


                const end =
                    Math.min(
                        normalizedText.length,
                        firstContentPosition +
                        firstContentToken.length +
                        360
                    );


                context =
                    normalizedText.substring(
                        start,
                        end
                    );

            }


            // ==================================
            // Ø­ÙØ¸ Ø§Ù„Ù†ØªÙŠØ¬Ø©
            // ==================================

            finalResults.push({

                paragraphIndex:
                    paragraph.paragraphIndex,

                paragraphId:
                    paragraph.paragraphId,

                text:
                    originalText,

                context:
                    context,

                heading:
                    headingText,

                headingLevel:
                    nearestHeading
                        ? String(
                            nearestHeading.style ||
                            ""
                        )
                        : "",

                score:
                    score,

                oramaScore:
                    Number(
                        mergedItem.oramaScore ||
                        0
                    ),

                weightedOramaScore:
                    Number(
                        mergedItem.weightedOramaScore ||
                        0
                    ),

                profile:
                    retrievalProfile,

                profileScore:
                    profileScore,

                relationScore:
                    0,

                conceptCoverage:
                    conceptCoverage,

                comparisonCoverage:
                    weightedCoverage,

                matchType:
                    matchType,

                matchedTerms:
                    paragraphMatchedTerms.map(
                        function (
                            item
                        ) {

                            return item.term;

                        }
                    ),

                matchedFamilies:
                    paragraphMatchedFamilies,

                matchedFamilyCount:
                    paragraphMatchedFamilies.length,

                matchedPhraseCount:
                    matchedPhraseCount,

                matchedPhraseWeight:
                    matchedPhraseWeight,

                queryCoverage:
                    directContentCoverage,

                weightedCoverage:
                    weightedCoverage,

                familyCoverage:
                    familyCoverage,

                headingScore:
                    headingScore,

                headingCoverage:
                    headingCoverage,

                proximityScore:
                    proximityScore,

                exactPhrase:
                    exactPhrase,

                searchSources:
                    Array.isArray(
                        mergedItem.sources
                    )
                        ? mergedItem.sources
                        : []

            });

        }
    );


    // ==================================
    // ØªØ±ØªÙŠØ¨ Ø§Ù„Ù†ØªØ§Ø¦Ø¬
    // ==================================

    finalResults.sort(
        function (
            a,
            b
        ) {

            if (
                Number(
                    b.score
                ) !==
                Number(
                    a.score
                )
            ) {

                return (
                    Number(
                        b.score
                    ) -
                    Number(
                        a.score
                    )
                );

            }


            if (
                Number(
                    b.conceptCoverage
                ) !==
                Number(
                    a.conceptCoverage
                )
            ) {

                return (
                    Number(
                        b.conceptCoverage
                    ) -
                    Number(
                        a.conceptCoverage
                    )
                );

            }


            if (
                Number(
                    b.weightedCoverage
                ) !==
                Number(
                    a.weightedCoverage
                )
            ) {

                return (
                    Number(
                        b.weightedCoverage
                    ) -
                    Number(
                        a.weightedCoverage
                    )
                );

            }


            if (
                Number(
                    b.familyCoverage
                ) !==
                Number(
                    a.familyCoverage
                )
            ) {

                return (
                    Number(
                        b.familyCoverage
                    ) -
                    Number(
                        a.familyCoverage
                    )
                );

            }


            if (
                Number(
                    b.headingScore
                ) !==
                Number(
                    a.headingScore
                )
            ) {

                return (
                    Number(
                        b.headingScore
                    ) -
                    Number(
                        a.headingScore
                    )
                );

            }


            return (
                Number(
                    a.paragraphIndex
                ) -
                Number(
                    b.paragraphIndex
                )
            );

        }
    );


    // ==================================
    // Ø¹Ø¯Ø¯ Ø§Ù„Ù…Ø±Ø´Ø­ÙŠÙ†
    // ==================================

    const candidateLimit =
        typeof settings.candidateLimit ===
            "number"

                ? settings.candidateLimit

                : 50;


    if (
        finalResults.length >
        candidateLimit
    ) {

        finalResults.splice(
            candidateLimit
        );

    }


    // ==================================
    // Ø¹Ø¯Ø¯ Ø§Ù„Ø¸Ù‡ÙˆØ±Ø§Øª
    // ==================================

    let indexedOccurrences =
        0;


    const allParagraphs =
        Array.isArray(
            structureData.paragraphs
        )
            ? structureData.paragraphs
            : [];


    const allDocumentText =
        allParagraphs
            .map(
                function (
                    paragraph
                ) {

                    return (
                        paragraph &&
                        paragraph.text
                            ? paragraph.text
                            : ""
                    );

                }
            )
            .join(
                "\n"
            );


    const allDocumentTokens =
        tokenizeDocumentText(
            allDocumentText
        );


    const occurrenceFamilySet =
        new Set(
            queryFamilies
        );


    allDocumentTokens.forEach(
        function (
            token
        ) {

            const family =
                getConservativeFamilyKey(
                    token,
                    null
                );


            if (
                occurrenceFamilySet.has(
                    family
                )
            ) {

                indexedOccurrences +=
                    1;

            }

        }
    );


    // ==================================
    // Ø§Ù„Ù†ØªÙŠØ¬Ø© Ø§Ù„Ù†Ù‡Ø§Ø¦ÙŠØ©
    // ==================================

    return {

        query:
            searchTerm,

        profile:
            retrievalProfile,

        count:
            finalResults.length,

        results:
            finalResults,

        matchedTerms:
            weightedTerms
                .filter(
                    function (
                        item
                    ) {

                        return (
                            item &&
                            item.term
                        );

                    }
                )
                .map(
                    function (
                        item
                    ) {

                        return item.term;

                    }
                ),

        matchedFamilies:
            queryFamilies,

        phraseCandidates:
            phraseCandidates,

        queryAnalysis:
            queryAnalysis,

        totalQueryTerms:
            queryTokens.length,

        contentTermCount:
            contentTokens.length,

        functionTermCount:
            functionTokens.length,

        indexTokenCount:
            documentItem.indexTokenCount ||
            0,

        indexUniqueTerms:
            documentItem.indexUniqueTerms ||
            0,

        indexUniqueFamilies:
            documentItem.indexUniqueFamilies ||
            0,

        indexedOccurrences:
            indexedOccurrences

    };

}
// ======================================
// Console Test Bridge
// Ø¥ØªØ§Ø­Ø© Ø§Ù„Ø¨Ø­Ø« Ù„Ù„Ø§Ø®ØªØ¨Ø§Ø± Ù…Ù† Console
// ======================================

window.testIndexedSearch =
    async function (
        query
    ) {

        if (!currentDocument) {

            console.warn(
                "Ù„Ø§ ÙŠÙˆØ¬Ø¯ Ù…Ø³ØªÙ†Ø¯ Ù†Ø´Ø·."
            );

            return null;

        }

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

            console.log(
                "======================================"
            );

            console.log(
                "Ø§Ø®ØªØ¨Ø§Ø± Ø§Ù„Ø¨Ø­Ø«:",
                query
            );

            console.log(
                "Ø¹Ø¯Ø¯ Ø§Ù„Ù†ØªØ§Ø¦Ø¬:",
                result.count
            );

            console.log(
                "Ø§Ù„ÙƒÙ„Ù…Ø§Øª:",
                result.matchedTerms
            );

            console.log(
                "Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª:",
                result.matchedFamilies
            );

            console.log(
                "Ø§Ù„Ù†ØªØ§Ø¦Ø¬:",
                result.results
            );

            console.log(
                "======================================"
            );

            return result;

        }
        catch (error) {

            console.error(
                "ÙØ´Ù„ Ø§Ø®ØªØ¨Ø§Ø± Ø§Ù„Ø¨Ø­Ø«:",
                error
            );

            return null;

        }

    };

// =====================================================
// Orama Test
// Ù„Ù„Ø§Ø®ØªØ¨Ø§Ø± Ù…Ù† Console
// =====================================================

window.testOramaSearch =
    async function (
        query
    ) {

        try {

            if (!currentDocument) {

                console.warn(
                    "Ù„Ø§ ÙŠÙˆØ¬Ø¯ Ù…Ø³ØªÙ†Ø¯ Ù†Ø´Ø·."
                );

                return [];

            }


            const results =
                await searchOramaDocument(
                    currentDocument,
                    query
                );


            console.log(
                "======================================"
            );


            console.log(
                "Ø§Ø®ØªØ¨Ø§Ø± Orama"
            );


            console.log(
                "Ø§Ù„Ø³Ø¤Ø§Ù„:",
                query
            );


            console.log(
                "Ø¹Ø¯Ø¯ Ø§Ù„Ù†ØªØ§Ø¦Ø¬:",
                results.length
            );


            results
                .slice(
                    0,
                    20
                )
                .forEach(
                    function (
                        result,
                        index
                    ) {

                        console.log(
                            "#" +
                            (
                                index + 1
                            ),
                            {

                                score:
                                    result.score,

                                matchType:
                                    result.matchType,

                                heading:
                                    result.heading,

                                paragraphIndex:
                                    result.paragraphIndex,

                                matchedTerms:
                                    result.matchedTerms,

                                matchedFamilies:
                                    result.matchedFamilies,

                                text:
                                    String(
                                        result.text ||
                                        ""
                                    ).substring(
                                        0,
                                        300
                                    )

                            }
                        );

                    }
                );


            console.log(
                "======================================"
            );


            return results;

        }
        catch (error) {

            console.error(
                "ÙØ´Ù„ Ø§Ø®ØªØ¨Ø§Ø± Orama:",
                error
            );


            return [];

        }

    };


// =====================================================
// Orama Initial Status
// =====================================================

console.log(
    "ØªÙ… ØªØ­Ù…ÙŠÙ„ Ø·Ø¨Ù‚Ø© Orama Ø§Ù„Ø¬Ø¯ÙŠØ¯Ø© Ø¨Ù†Ø¬Ø§Ø­."
);
// =====================================================
// Research Tools
// PART 3
// Ø³ÙŠØ§Ù‚ Ø§Ù„Ø§Ø³ØªØ±Ø¬Ø§Ø¹ + Ø§Ù„Ø¥Ø­Ø§Ù„Ø§Øª + ØªØµÙ†ÙŠÙ Ø§Ù„Ø³Ø¤Ø§Ù„
// =====================================================


// =====================================================
// Detect Retrieval Profile
// ØªØ­Ø¯ÙŠØ¯ Ù†ÙˆØ¹ Ø§Ù„Ø§Ø³ØªØ±Ø¬Ø§Ø¹ Ø¨Ø­Ø³Ø¨ Ø§Ù„Ø³Ø¤Ø§Ù„
// =====================================================

function getRetrievalProfile(
    query
) {

    const text =
        normalizeSearchText(
            query
        );


    const profile = {

        type:
            "general",

        maxResults:
            8,

        maxChars:
            8000

    };


    // ==================================
    // ØªØ¹Ø±ÙŠÙ / Ù…Ø¹Ù†Ù‰
    // ==================================

    if (
        /Ù…Ø§Ù‡ÙˆØ§|Ù…Ø§Ù‡Ùˆ|Ù…Ø§Ù‡Ù‰|Ù…Ø§Ù‡ÙŠ|Ù…Ø§ Ù‡ÙŠ|Ø§Ù„Ù…Ù‚ØµÙˆØ¯|Ù…Ø¹Ù†Ù‰|ØªØ¹Ø±ÙŠÙ|ÙŠÙ‚ØµØ¯ Ø¨|Ø§Ù„Ù…Ø±Ø§Ø¯ Ø¨/
            .test(
                text
            )
    ) {

        profile.type =
            "definition";

        profile.maxResults =
            5;

        profile.maxChars =
            6000;

        return profile;

    }


    // ==================================
    // Ø£Ø«Ø± / Ù†ØªØ§Ø¦Ø¬ / ØªØ£Ø«ÙŠØ±
    // ==================================

    if (
        /Ø§Ø«Ø±|ØªØ§Ø«ÙŠØ±|Ù†ØªØ§Ø¦Ø¬|ÙŠÙ†ØªØ¬ Ø¹Ù†|ÙŠØªØ±ØªØ¨ Ø¹Ù„Ù‰|Ø§Ù†Ø¹ÙƒØ§Ø³/
            .test(
                text
            )
    ) {

        profile.type =
            "effect";

        profile.maxResults =
            8;

        profile.maxChars =
            9000;

        return profile;

    }


    // ==================================
    // Ù…Ù‚Ø§Ø±Ù†Ø©
    // ==================================

    if (
        /Ø§Ù„ÙØ±Ù‚|Ø§Ù„ÙØ±ÙˆÙ‚|Ù…Ù‚Ø§Ø±Ù†Ø©|ÙŠÙ‚Ø§Ø±Ù†|Ù…Ø§ Ø§Ù„ÙØ±Ù‚|Ø§Ù„ØªÙ…ÙŠÙŠØ² Ø¨ÙŠÙ†|ÙŠÙØªØ±Ù‚/
            .test(
                text
            )
    ) {

        profile.type =
            "comparison";

        profile.maxResults =
            10;

        profile.maxChars =
            10000;

        return profile;

    }


    // ==================================
    // Ø£Ø³Ø¨Ø§Ø¨ / Ø¹Ù„Ù„
    // ==================================

    if (
        /Ù„Ù…Ø§Ø°Ø§|Ø³Ø¨Ø¨|Ø§Ø³Ø¨Ø§Ø¨|Ø¹Ù„Ø©|Ø¹Ù„Ù„|Ù„Ø§Ù†|Ø¨Ø³Ø¨Ø¨/
            .test(
                text
            )
    ) {

        profile.type =
            "causes";

        profile.maxResults =
            8;

        profile.maxChars =
            9000;

        return profile;

    }


    // ==================================
    // Ù…ÙˆØ¶Ø¹ / ÙØµÙ„ / Ù…Ø¨Ø­Ø« / Ù…Ø·Ù„Ø¨
    // ==================================

    if (
        /Ø§ÙŠÙ†|Ù…ÙˆØ¶Ø¹|Ù…ÙˆØ¶Ø¹Ù‡|Ø§Ù„ÙØµÙ„|Ø§Ù„Ù…Ø¨Ø­Ø«|Ø§Ù„Ù…Ø·Ù„Ø¨|Ø§Ù„ØµÙØ­Ø©/
            .test(
                text
            )
    ) {

        profile.type =
            "location";

        profile.maxResults =
            6;

        profile.maxChars =
            6000;

        return profile;

    }


    return profile;

}


// =====================================================
// Get Retrieval Limits
// =====================================================

function getRetrievalLimits(
    providerName,
    modelName
) {

    const providerValue =
        String(
            providerName || ""
        ).toLowerCase();


    if (
        providerValue ===
        "groq"
    ) {

        return {

            maxResults:
                4,

            maxChars:
                3500

        };

    }


    if (
        providerValue ===
        "openrouter"
    ) {

        return {

            maxResults:
                5,

            maxChars:
                5000

        };

    }


    if (
        providerValue ===
        "gemini"
    ) {

        return {

            maxResults:
                6,

            maxChars:
                6000

        };

    }


    if (
        providerValue ===
        "openai"
    ) {

        return {

            maxResults:
                6,

            maxChars:
                6000

        };

    }


    return {

        maxResults:
            4,

        maxChars:
            3500

    };

}


// =====================================================
// Estimate Token Count
// =====================================================

function estimateTokenCount(
    text
) {

    return Math.ceil(
        String(
            text || ""
        ).length / 4
    );

}


// =====================================================
// Common Text Length
// ØªÙ‚Ø¯ÙŠØ± Ø§Ù„ØªØ´Ø§Ø¨Ù‡ Ø¨ÙŠÙ† Ù…Ù‚Ø·Ø¹ÙŠÙ†
// =====================================================

function getCommonTextLength(
    textA,
    textB
) {

    const a =
        String(
            textA || ""
        );

    const b =
        String(
            textB || ""
        );


    if (
        !a ||
        !b
    ) {

        return 0;

    }


    let best =
        0;


    const minLength =
        Math.min(
            a.length,
            b.length
        );


    const maxWindow =
        Math.min(
            minLength,
            300
        );


    for (
        let length = maxWindow;
        length >= 20;
        length -= 10
    ) {

        let found =
            false;


        for (
            let i = 0;
            i + length <= a.length;
            i += 10
        ) {

            const part =
                a.substring(
                    i,
                    i + length
                );


            if (
                b.includes(
                    part
                )
            ) {

                best =
                    length;

                found =
                    true;

                break;

            }

        }


        if (found) {

            break;

        }

    }


    return best;

}


// =====================================================
// Build Retrieval Context
// ØªØ­ÙˆÙŠÙ„ Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ø¨Ø­Ø« Ø¥Ù„Ù‰ Ø³ÙŠØ§Ù‚ ÙØ¹Ù„ÙŠ Ù„Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ
// Ù…Ø¹Ø§Ù„Ø¬Ø© Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ† Ø¥Ù„Ù‰ ÙÙ‚Ø±Ø§Øª Ø§Ù„Ù…Ø­ØªÙˆÙ‰ Ø§Ù„ØªØ§Ø¨Ø¹Ø© Ù„Ù‡Ø§
// Ù…Ø¹ Ø§Ù„Ø­ÙØ§Ø¸ Ø¹Ù„Ù‰ Ø§Ù„Ø¥Ø­Ø§Ù„Ø§Øª ÙˆØ§Ù„Ø§Ù†ØªÙ‚Ø§Ù„ Ø¥Ù„Ù‰ Word
// =====================================================

// =====================================================
// Build Retrieval Context
// ØªØ­ÙˆÙŠÙ„ Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ø¨Ø­Ø« Ø¥Ù„Ù‰ Ø³ÙŠØ§Ù‚ Ø°ÙƒÙŠ Ù„Ù„Ø°ÙƒØ§Ø¡ Ø§Ù„Ø§ØµØ·Ù†Ø§Ø¹ÙŠ
//
// Ø§Ù„Ù…Ø¨Ø¯Ø£:
//
// 1) Ù†ØªØ§Ø¦Ø¬ Orama Ù‡ÙŠ Ø£Ø³Ø§Ø³ Ø§Ù„Ø§Ø³ØªØ±Ø¬Ø§Ø¹.
// 2) Ù‚ÙˆØ© Ø§Ù„Ø¹Ù†ÙˆØ§Ù† ØªØ¯Ø®Ù„ ÙÙŠ Ø§Ù„ÙˆØ²Ù†.
// 3) Ø¥Ø°Ø§ ÙƒØ§Ù† Ù‡Ù†Ø§Ùƒ Ø¹Ù†ÙˆØ§Ù† Ø´Ø¯ÙŠØ¯ Ø§Ù„ØµÙ„Ø© Ø¨Ø§Ù„Ø³Ø¤Ø§Ù„:
//    ÙŠØµØ¨Ø­ Ø§Ù„Ø¹Ù†ÙˆØ§Ù† Ù…Ø±Ø³Ø§Ø© Ù„Ù„Ù‚Ø³Ù….
// 4) ØªÙØ¶Ù… Ø£ÙØ¶Ù„ Ø§Ù„ÙÙ‚Ø±Ø§Øª Ø§Ù„ÙˆØ§Ù‚Ø¹Ø© ØªØ­Øª Ø§Ù„Ø¹Ù†ÙˆØ§Ù†.
// 5) Ø§Ù„Ø¹Ù†ÙˆØ§Ù† ÙˆØ­Ø¯Ù‡ Ù„ÙŠØ³ Ø¯Ù„ÙŠÙ„Ù‹Ø§.
// 6) Ø§Ù„ÙÙ‚Ø±Ø§Øª Ø§Ù„ØªØ§Ø¨Ø¹Ø© Ù‡ÙŠ Ø§Ù„Ù…Ø§Ø¯Ø© Ø§Ù„ØªÙŠ ØªÙØ±Ø³Ù„ Ù„Ù„Ù€AI.
// 7) Ø¥Ø°Ø§ Ù„Ù… ÙŠÙˆØ¬Ø¯ Ø¹Ù†ÙˆØ§Ù† Ù‚ÙˆÙŠØŒ Ù†Ø¹ÙˆØ¯ Ø¥Ù„Ù‰ Ø§Ù„Ø§Ø³ØªØ±Ø¬Ø§Ø¹ Ø§Ù„Ø¹Ø§Ù….
//
// Ù…Ù„Ø§Ø­Ø¸Ø©:
// Ø§Ù„Ø¯Ø§Ù„Ø© Ø£ØµØ¨Ø­Øª async Ù„Ø£Ù†Ù‡Ø§ Ù‚Ø¯ ØªØ­ØªØ§Ø¬ Ø¨Ù†ÙŠØ© Ø§Ù„Ù…Ø³ØªÙ†Ø¯
// Ù„Ø§Ø³ØªØ®Ø±Ø§Ø¬ Ø§Ù„ÙÙ‚Ø±Ø§Øª Ø§Ù„ÙˆØ§Ù‚Ø¹Ø© ØªØ­Øª Ø§Ù„Ø¹Ù†ÙˆØ§Ù†.
// =====================================================

async function buildRetrievalContext(
    searchResult,
    options
) {

    // ==================================
    // Ø§Ù„Ø¥Ø¹Ø¯Ø§Ø¯Ø§Øª
    // ==================================

    const settings =
        options || {};


    const maxResults =
        typeof settings.maxResults ===
            "number"

                ? settings.maxResults

                : 8;


    const maxChars =
        typeof settings.maxChars ===
            "number"

                ? settings.maxChars

                : 8000;


    const includeNeighbors =
        settings.includeNeighbors !==
        false;


    // ==================================
    // Ø§Ù„ØªØ­Ù‚Ù‚
    // ==================================

    if (
        !searchResult ||
        !Array.isArray(
            searchResult.results
        )
    ) {

        return {

            query:
                searchResult &&
                searchResult.query
                    ? searchResult.query
                    : "",

            count:
                0,

            selectedCount:
                0,

            totalOccurrences:
                0,

            contexts:
                [],

            text:
                ""

        };

    }


    // ==================================
    // Ù†ØªØ§Ø¦Ø¬ Ø§Ù„Ø¨Ø­Ø« Ø§Ù„Ø£ØµÙ„ÙŠØ©
    // ==================================

    const results =
        searchResult.results
            .filter(
                function (
                    result
                ) {

                    return (
                        result &&
                        typeof result.text ===
                            "string" &&
                        result.text.trim()
                    );

                }
            )
            .slice()
            .sort(
                function (
                    a,
                    b
                ) {

                    return (
                        Number(
                            b.score ||
                            0
                        ) -
                        Number(
                            a.score ||
                            0
                        )
                    );

                }
            );


    if (
        results.length ===
        0
    ) {

        return {

            query:
                searchResult.query ||
                "",

            count:
                0,

            selectedCount:
                0,

            totalOccurrences:
                Number(
                    searchResult.indexedOccurrences ||
                    0
                ),

            contexts:
                [],

            text:
                ""

        };

    }


    // ==================================
    // ØªØ­Ù„ÙŠÙ„ Ø§Ù„Ø§Ø³ØªØ¹Ù„Ø§Ù…
    // ==================================

    const queryAnalysis =
        searchResult.queryAnalysis ||
        {};


    const contentTokens =
        Array.isArray(
            queryAnalysis.contentTokens
        )
            ? queryAnalysis.contentTokens
            : [];


    const queryFamilies =
        Array.isArray(
            queryAnalysis.families
        )
            ? queryAnalysis.families
            : [];


    const weightedTerms =
        Array.isArray(
            queryAnalysis.weightedTerms
        )
            ? queryAnalysis.weightedTerms
            : [];


    const searchTerm =
        normalizeSearchText(
            searchResult.query ||
            ""
        );


    // ==================================
    // Ø¨Ù†ÙŠØ© Ø§Ù„Ù…Ø³ØªÙ†Ø¯
    // ==================================

    let structureData =
        null;


    if (
        currentDocument
    ) {

        try {

            structureData =
                await ensureDocumentStructure(
                    currentDocument
                );

        }
        catch (
            error
        ) {

            console.warn(
                "ØªØ¹Ø°Ø± ØªØ­Ù…ÙŠÙ„ Ø¨Ù†ÙŠØ© Ø§Ù„Ù…Ø³ØªÙ†Ø¯ Ù„Ø¨Ù†Ø§Ø¡ Ø³ÙŠØ§Ù‚ Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ†:",
                error
            );

        }

    }


    // ==================================
    // Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ† Ø§Ù„ÙØ¹Ù„ÙŠØ© Ù„Ù„Ù…Ø³ØªÙ†Ø¯
    //
    // Ù†Ø³ØªØ®Ø¯Ù… structureData.headings
    // ÙˆÙ„ÙŠØ³ heading Ø§Ù„Ù…ÙˆØ¬ÙˆØ¯ ÙÙŠ Ø§Ù„Ù†ØªÙŠØ¬Ø© ÙÙ‚Ø·.
    // ==================================

    const headings =
        structureData &&
        Array.isArray(
            structureData.headings
        )

            ? structureData.headings
                .filter(
                    function (
                        heading
                    ) {

                        return (
                            heading &&
                            typeof heading.index !==
                                "undefined" &&
                            String(
                                heading.text ||
                                ""
                            ).trim()
                        );

                    }
                )
                .slice()
                .sort(
                    function (
                        a,
                        b
                    ) {

                        return (
                            Number(
                                a.index
                            ) -
                            Number(
                                b.index
                            )
                        );

                    }
                )

            : [];


    // ==================================
    // Ø¬Ø¯ÙˆÙ„ Ø§Ù„ÙÙ‚Ø±Ø§Øª
    // ==================================

    const paragraphs =
        structureData &&
        Array.isArray(
            structureData.paragraphs
        )

            ? structureData.paragraphs

            : [];


    const paragraphMap =
        new Map();


    paragraphs.forEach(
        function (
            paragraph
        ) {

            if (
                !paragraph ||
                typeof paragraph.index ===
                    "undefined"
            ) {

                return;

            }


            paragraphMap.set(
                Number(
                    paragraph.index
                ),
                paragraph
            );

        }
    );


    // ==================================
    // Ø­Ø³Ø§Ø¨ Ù‚ÙˆØ© Ù…Ø·Ø§Ø¨Ù‚Ø© Ø§Ù„Ø¹Ù†ÙˆØ§Ù†
    //
    // Ù‡Ø°Ù‡ Ù„ÙŠØ³Øª Ù†Ø³Ø¨Ø© Ù…Ø¦ÙˆÙŠØ©.
    // Ø¥Ù†Ù‡Ø§ Ø¯Ø±Ø¬Ø© ØªØ±Ø¬ÙŠØ­ ØªØ¶Ø§Ù Ø¥Ù„Ù‰ Ø§Ù„Ù†ØªÙŠØ¬Ø©.
    // ==================================

    function calculateHeadingAnchorScore(
        heading
    ) {

        if (
            !heading
        ) {

            return 0;

        }


        const headingText =
            normalizeSearchText(
                heading.text ||
                ""
            );


        if (
            !headingText
        ) {

            return 0;

        }


        let anchorScore =
            0;


        // ==================================
        // 1) ØªØ·Ø§Ø¨Ù‚ Ø§Ù„Ù…ÙØ§Ù‡ÙŠÙ… Ø§Ù„Ø£Ø³Ø§Ø³ÙŠØ©
        // ==================================

        let matchedContentCount =
            0;


        contentTokens.forEach(
            function (
                token
            ) {

                const normalizedToken =
                    normalizeSearchText(
                        token
                    );


                if (
                    !normalizedToken
                ) {

                    return;

                }


                const termItem =
                    weightedTerms.find(
                        function (
                            item
                        ) {

                            return (
                                item &&
                                item.term ===
                                token
                            );

                        }
                    );


                const variants =
                    termItem &&
                    Array.isArray(
                        termItem.variants
                    ) &&
                    termItem.variants.length >
                        0

                        ? termItem.variants

                        : [
                            token
                        ];


                const matched =
                    variants.some(
                        function (
                            variant
                        ) {

                            return headingText.includes(
                                normalizeSearchText(
                                    variant
                                )
                            );

                        }
                    );


                if (
                    matched
                ) {

                    matchedContentCount +=
                        1;

                    anchorScore +=
                        18;

                }

            }
        );


        // ==================================
        // 2) Ø§Ù„Ø¹Ø§Ø¦Ù„Ø§Øª
        // ==================================

        const headingTokens =
            tokenizeDocumentText(
                headingText
            );


        const headingFamilies =
            [];


        headingTokens.forEach(
            function (
                token
            ) {

                const family =
                    getConservativeFamilyKey(
                        token,
                        null
                    );


                if (
                    family &&
                    !headingFamilies.includes(
                        family
                    )
                ) {

                    headingFamilies.push(
                        family
                    );

                }

            }
        );


        let matchedFamilyCount =
            0;


        queryFamilies.forEach(
            function (
                family
            ) {

                if (
                    headingFamilies.includes(
                        family
                    )
                ) {

                    matchedFamilyCount +=
                        1;

                    anchorScore +=
                        10;

                }

            }
        );


        // ==================================
        // 3) Ø§Ù„Ø¹Ø¨Ø§Ø±Ø© Ø§Ù„ÙƒØ§Ù…Ù„Ø©
        // ==================================

        if (
            searchTerm &&
            headingText ===
            searchTerm
        ) {

            anchorScore +=
                60;

        }
        else if (
            searchTerm &&
            headingText.includes(
                searchTerm
            )
        ) {

            anchorScore +=
                40;

        }


        // ==================================
        // 4) Ù†ÙˆØ¹ Ø§Ù„Ø³Ø¤Ø§Ù„
        // ==================================

        const profile =
            searchResult.profile ||
            "general";


        if (
            profile ===
            "definition" &&
            /ØªØ¹Ø±ÙŠÙ|Ø§Ù„Ù…Ù‚ØµÙˆØ¯|ØªØ¹Ø±ÙŠÙÙ‡|ØªØ¹Ø±ÙŠÙÙ‡Ø§|Ù…Ø¹Ù†Ù‰|Ù…Ø§Ù‡ÙŠØ©/
                .test(
                    headingText
                )
        ) {

            anchorScore +=
                18;

        }


        if (
            profile ===
            "effect" &&
            /Ø§Ø«Ø±|Ø£Ø«Ø±|ØªØ§Ø«ÙŠØ±|ØªØ£Ø«ÙŠØ±|Ù†ØªÙŠØ¬Ø©|Ø§Ù†Ø¹ÙƒØ§Ø³/
                .test(
                    headingText
                )
        ) {

            anchorScore +=
                18;

        }


        if (
            profile ===
            "comparison" &&
            /ÙØ±Ù‚|ÙØ±ÙˆÙ‚|Ù…Ù‚Ø§Ø±Ù†Ø©|Ø¹Ù„Ø§Ù‚Ø©|Ø§Ù„Ø¹Ù„Ø§Ù‚Ø©|Ø§Ù„ØªÙ…ÙŠÙŠØ²|Ø¨ÙŠÙ†/
                .test(
                    headingText
                )
        ) {

            anchorScore +=
                18;

        }


        if (
            profile ===
            "causes" &&
            /Ø³Ø¨Ø¨|Ø§Ø³Ø¨Ø§Ø¨|Ø£Ø³Ø¨Ø§Ø¨|Ø¹Ù„Ø©|Ø¹Ù„Ù„/
                .test(
                    headingText
                )
        ) {

            anchorScore +=
                18;

        }


        // ==================================
        // 5) Ø§Ø¬ØªÙ…Ø§Ø¹ Ø£ÙƒØ«Ø± Ù…Ù† Ù…ÙÙ‡ÙˆÙ…
        // ==================================

        if (
            matchedContentCount >=
            2
        ) {

            anchorScore +=
                20;

        }


        if (
            matchedFamilyCount >=
            2
        ) {

            anchorScore +=
                12;

        }


        return anchorScore;

    }


    // ==================================
    // Ø­Ø³Ø§Ø¨ Ø¯Ø±Ø¬Ø§Øª Ø¬Ù…ÙŠØ¹ Ø§Ù„Ø¹Ù†Ø§ÙˆÙŠÙ†
    // ==================================

    const headingAnchors =
        [];


    headings.forEach(
        function (
            heading,
            index
        ) {

            const anchorScore =
                calculateHeadingAnchorScore(
                    heading
                );


            if (
                anchorScore <=
                0
            ) {

                return;

            }


            const headingStart =
                Number(
                    heading.index
                );


            const nextHeading =
                headings[
                    index + 1
                ];


            const headingEnd =
                nextHeading
                    ? Number(
                        nextHeading.index
                    ) - 1

                    : paragraphs.length >
                        0
                        ? Number(
                            paragraphs[
                                paragraphs.length - 1
                            ].index
                        )
                        : headingStart;


            headingAnchors.push({

                heading:
                    heading,

                anchorScore:
                    anchorScore,

                startIndex:
                    headingStart,

                endIndex:
                    headingEnd

            });

        }
    );


    // ==================================
    // ØªØ±ØªÙŠØ¨ Ø§Ù„Ù…Ø±Ø§Ø³ÙŠ
    // ==================================

    headingAnchors.sort(
        function (
            a,
            b
        ) {

            return (
                b.anchorScore -
                a.anchorScore
            );

        }
    );


    // ==================================
    // Ø§Ù„Ù…Ø±Ø§Ø³ÙŠ Ø§Ù„Ù‚ÙˆÙŠØ©
    //
    // Ù„ÙŠØ³Øª Ù†Ø³Ø¨Ø©.
    // Ù†Ø³ØªØ®Ø¯Ù… Ø­Ø¯Ù‹Ø§ ÙˆØ²Ù†ÙŠÙ‹Ø§.
    // ==================================

    const strongAnchors =
        headingAnchors.filter(
            function (
                anchor
            ) {

                return (
                    Number(
                        anchor.anchorScore
                    ) >=
                    35
                );

            }
        );


    // ==================================
    // Ø§Ù„Ø­ØµÙˆÙ„ Ø¹Ù„Ù‰ Ø§Ù„Ù‚Ø³Ù… Ø§Ù„ØªØ§Ø¨Ø¹ Ù„Ù„Ø¹Ù†ÙˆØ§Ù†
    // ==================================

    function getSectionParagraphs(
        anchor
    ) {

        if (
            !anchor
        ) {

            return [];

        }


        const section =
            [];


        paragraphs.forEach(
            function (
                paragraph
            ) {

                if (
                    !paragraph ||
                    typeof paragraph.index ===
                        "undefined"
                ) {

                    return;

                }


                const index =
                    Number(
                        paragraph.index
                    );


                // Ù„Ø§ Ù†Ø¯Ø®Ù„ Ø¹Ù†ÙˆØ§Ù† Ø§Ù„Ù‚Ø³Ù… Ù†ÙØ³Ù‡
                // Ø¨ÙˆØµÙÙ‡ Ø¯Ù„ÙŠÙ„Ø§Ù‹ Ù…Ø³ØªÙ‚Ù„Ù‹Ø§.
                if (
                    index <=
                    anchor.startIndex
                ) {

                    return;

                }


                if (
                    index >
                    anchor.endIndex
                ) {

                    return;

                }


                const text =
                    String(
                        paragraph.text ||
                        ""
        ÷ntãFòµë(š+myÒÒ’“°¢Ò“°¢Ò“°¢–b†W‡V7FVDöfg6WBÓÒ7G&–ær†æ÷FRæ÷&–v–æÅFW‡B’æÆVæwF‚’°¢F‡&÷ræWrW'&÷"‚-˜M˜RŠ­˜=Š­˜]˜BŠ­‹­‹}˜­Š’˜m‹R"²æ÷FRæÆ&VÂ²"˜˜¢Šý˜‹Š}Š¢Š}˜M˜]‹Š}ŠÍ‹Š‰²˜M˜RŠ­˜ýŠÍ˜}‹"Š=˜¢Š­‹Šý˜­˜MŠ}Š¢˜M˜MŠ­‹}Š˜­˜"â"“°¢Ð ¢æ÷FU&Wf–Ww2çW6‚‡°¢–C¢Fö7VÖVçE&Wf—6–öä6GW&Ræ–BÀ¢F&vWE'D–C¢æ÷FRæ–BÀ¢F&vWEG—S¢&æ÷FR"À¢¶–æC¢æ÷FRæ¶–æBÀ¢–æFWƒ¢æ÷FRæ–æFW‚À¢Æ&VÃ¢æ÷FRæÆ&VÂÀ¢&VfW&Væ6UFW‡C¢æ÷FRç&VfW&Væ6UFW‡BÇÂ""À¢÷&–v–æÅFW‡C¢æ÷FRæ÷&–v–æÅFW‡BÀ¢FW‡C¢&Wf—6VEFW‡BÀ¢VF—G3¢æ÷FTVF—G2À¢&V¦V7FVDVF—G3¢æ÷FU&V¦V7FVBÀ¢ÖöFS¢&6÷'&V7F–öâ"À¢7FGW3¢'&VG’"À¢&÷FV7FVC¢fÇ6RÀ¢Æ–VC¢fÇ6P¢Ò“°¢Ð ¢&WGW&â²7FGW3¢'&VG’"Âæ÷FW3¢æ÷FU&Wf–Ww2Â&F6„6÷VçC¢&F6†W2æÆVæwF‚Ó°¢Ð ¢6öç7BÖ–å&Wf–WrÒv—B&Wf–Wu&Wf—6–öåF&vWB€¢Fö7VÖVçE&Wf—6–öä6GW&RÀ¢""À¢-Š}˜M˜]Š­˜b ¢“°¢–b†Ö–å&Wf–Wrç7FGW2ÓÓÒ&6Æ&–g’"’°¢f–æÄç7vW"ÒÖ–å&Wf–WrçVW7F–öã°¢ÒVÇ6R°¢6öç7Bæ÷FU&Wf–Ww2ÒµÓ°¢6öç7B6GW&VDæ÷FW2Ò'&’æ—4'&’†Fö7VÖVçE&Wf—6–öä6GW&Rææ÷FW2¢òFö7VÖVçE&Wf—6–öä6GW&Rææ÷FW0¢¢µÓ°¢ÆWBæ÷FW4&F6„6÷VçBÒ° ¢–b‡v–æF÷räFö7VÖVçE&Wf—6–öâæ—46÷'&V7F–öäöæÇ•&WVW7B‡FW‡B’’°¢6öç7B&F6†VE&Wf–WrÒv—B&Wf–Wtæ÷FW4–ä&F6†W2†6GW&VDæ÷FW2“°¢–b†&F6†VE&Wf–Wrç7FGW2ÓÓÒ&6Æ&–g’"’°¢f–æÄç7vW"Ò&F6†VE&Wf–WrçVW7F–öã°¢ÒVÇ6R°¢æ÷FW4&F6„6÷VçBÒçVÖ&W"†&F6†VE&Wf–Wræ&F6„6÷VçB’ÇÂ°¢æ÷FU&Wf–Ww2çW6‚æÇ’†æ÷FU&Wf–Ww2Â&F6†VE&Wf–Wrææ÷FW2“°¢Ð¢ÒVÇ6R°¢f÷"†6öç7Bæ÷FRöb6GW&VDæ÷FW2’°¢–b†æ÷FRç&÷FV7FVB’°¢æ÷FU&Wf–Ww2çW6‚‡°¢–C¢Fö7VÖVçE&Wf—6–öä6GW&Ræ–BÀ¢F&vWE'D–C¢æ÷FRæ–BÀ¢F&vWEG—S¢&æ÷FR"À¢¶–æC¢æ÷FRæ¶–æBÀ¢–æFWƒ¢æ÷FRæ–æFW‚À¢Æ&VÃ¢æ÷FRæÆ&VÂÀ¢&VfW&Væ6UFW‡C¢æ÷FRç&VfW&Væ6UFW‡BÀ¢÷&–v–æÅFW‡C¢æ÷FRæ÷&–v–æÅFW‡BÀ¢FW‡C¢æ÷FRæ÷&–v–æÅFW‡BÀ¢VF—G3¢µÒÀ¢&V¦V7FVDVF—G3¢µÒÀ¢ÖöFS¢&6÷'&V7F–öâ"À¢7FGW3¢'&VG’"À¢&÷FV7FVC¢G'VRÀ¢Æ–VC¢fÇ6P¢Ò“°¢6öçF–çVS°¢Ð ¢6öç7Bæ÷FU&Wf–WrÒv—B&Wf–Wu&Wf—6–öåF&vWB€¢æ÷FRÀ¢æ÷FRæ–BÀ¢æ÷FRæÆ&VÂÇÂ†æ÷FRæ¶–æBÓÓÒ&VæFæ÷FR"ò-ŠÝŠ}‹M˜­Š’ŠíŠ­Š}˜]˜­Š’"¢-ŠÝŠ}‹M˜­Š’‹=˜˜M˜­Š’"¢“°¢–b†æ÷FU&Wf–Wrç7FGW2ÓÓÒ&6Æ&–g’"’°¢f–æÄç7vW"Òæ÷FU&Wf–WrçVW7F–öã°¢'&V³°¢Ð¢æ÷FU&Wf–Ww2çW6‚„ö&¦V7Bæ76–vâ‡·ÒÂæ÷FU&Wf–WrÂ°¢–C¢Fö7VÖVçE&Wf—6–öä6GW&Ræ–BÀ¢F&vWE'D–C¢æ÷FRæ–BÀ¢&VfW&Væ6UFW‡C¢æ÷FRç&VfW&Væ6UFW‡BÇÂ" ¢Ò’“°¢Ð¢Ð ¢–b‚f–æÄç7vW"’°¢6öç7B&öG”6†ævVBÒv–æF÷räFö7VÖVçE&Wf—6–öâæF–feFW‡B€¢Ö–å&Wf–Wræ÷&–v–æÅFW‡BÀ¢Ö–å&Wf–WrçFW‡@¢’æÆVæwF‚â°¢6öç7B6†ævVDæ÷FW2Òæ÷FU&Wf–Ww2æf–ÇFW"†gVæ7F–öâ†æ÷FR’°¢&WGW&âæ÷FRç&÷FV7FVBbbv–æF÷räFö7VÖVçE&Wf—6–öâæF–feFW‡B€¢æ÷FRæ÷&–v–æÅFW‡BÀ¢æ÷FRçFW‡@¢’æÆVæwF‚â°¢Ò“°¢6öç7B&öG•&V¦V7FVBÒ'&’æ—4'&’†Ö–å&Wf–Wrç&V¦V7FVDVF—G2¢òÖ–å&Wf–Wrç&V¦V7FVDVF—G0¢¢µÓ° ¢–b†&öG”6†ævVB’°¢–b†Ö–å&Wf–WræÖöFRÓÓÒ&6÷'&V7F–öâ"bbÖ–å&Wf–WræVF—G2æÆVæwF‚’°¢f–æÄç7vW"Ò-˜mŠ­Š}ŠmŠÂŠ}˜M˜]‹Š}ŠÍ‹Š’Š}˜M˜M‹­˜˜­Š’˜M˜M˜]Š­˜c¢"°¢Ö–å&Wf–WræVF—G2æÆVæwF‚²"˜]˜‹m‹˜½Šr˜]˜-Š­‹ŠÝ˜½Šr˜M˜MŠ­‹]ŠÝ˜­ŠÒåÆåÆâ"°¢Ö–å&Wf–WræVF—G2æÖ†gVæ7F–öâ†VF—BÂ–æFW‚’°¢&WGW&â†–æFW‚²’²"âŠ}˜MŠ=‹]˜C¢*²"²VF—Bæ÷&–v–æÂ²,+µÆâ"°¢-Š}˜M‹]˜Š}Šƒ¢*²"²VF—Bç&WÆ6VÖVçB²,+µÆâ"°¢-Š}˜M‹=ŠŠƒ¢"²VF—Bç&V6öã°¢Ò’æ¦ö–â‚%ÆåÆâ"’°¢%ÆåÆí‹Š}ŠÍ‹’Š}˜M˜]˜-Š­‹ŠÝŠ}Š¢˜˜¢Š}˜M˜]Š­˜b˜Š}˜MŠÝ˜Š}‹M˜­ˆÂŠ½˜R‹}Š™˜-˜}Šr˜˜¢Š}˜M˜]‹=Š­˜mŠòâ#°¢ÒVÇ6R°¢f–æÄç7vW"Ò-Š}˜=Š­˜]˜MŠ¢˜]‹Š}ŠÍ‹Š’Š}˜M˜]Š­˜mˆÂ˜Š­‹˜}‹Š}˜M‹]˜­Š}‹­Š’Š}˜M˜]˜-Š­‹ŠÝŠ’˜˜¢˜]‹Š}˜­˜mŠ’Š}˜MŠ­‹Šý˜­˜MŠ}Š¢â#°¢Ð¢ÒVÇ6R°¢f–æÄç7vW"Ò-Š}˜=Š­˜]˜MŠ¢˜]‹Š}ŠÍ‹Š’Š}˜M˜]Š­˜m‰²˜M˜RŠ­‹˜}‹Š­‹Šý˜­˜MŠ}Š¢Š­‹=Š­˜M‹-˜RŠ}˜MŠ­‹}Š˜­˜"˜˜­˜râ#°¢Ð ¢–b†6†ævVDæ÷FW2æÆVæwF‚’°¢6öç7Bæ÷FTVF—D6÷VçBÒ6†ævVDæ÷FW2ç&VGV6R†gVæ7F–öâ‡7VÒÂæ÷FR’°¢&WGW&â7VÒ²„'&’æ—4'&’†æ÷FRæVF—G2’òæ÷FRæVF—G2æÆVæwF‚¢“°¢ÒÂ“°¢f–æÄç7vW"³Ò%ÆåÆí˜mŠ­Š}ŠmŠÂ˜]‹Š}ŠÍ‹Š’Š}˜MŠÝ˜Š}‹M˜¢‚"²6†ævVDæ÷FW2æÆVæwF‚²"ŠÝŠ}‹M˜­Š’“¥Æâ"°¢6†ævVDæ÷FW2æÖ†gVæ7F–öâ†æ÷FR’°¢6öç7B6÷VçBÒ'&’æ—4'&’†æ÷FRæVF—G2’òæ÷FRæVF—G2æÆVæwF‚¢°¢&WGW&â.(
""²æ÷FRæÆ&VÂ²#¢"°¢†æ÷FRæÖöFRÓÓÒ&6÷'&V7F–öâ"bb6÷Vç@¢ò6÷VçB²"˜]˜‹m‹˜½Šr˜]˜-Š­‹ŠÝ˜½Šr˜M˜MŠ­‹]ŠÝ˜­ŠÒ ¢¢-‹]˜­Š}‹­Š’˜]˜-Š­‹ŠÝŠ’ŠÍŠ}˜}‹-Š’˜M˜M˜]‹Š}˜­˜mŠ’"“°¢Ò’æ¦ö–â‚%Æâ"’°¢%ÆíŠ]ŠÍ˜]Š}˜M˜¢Š}˜MŠ­‹]ŠÝ˜­ŠÝŠ}Š¢Š}˜M˜]˜-Š­‹ŠÝŠ’˜˜¢Š}˜MŠÝ˜Š}‹M˜£¢"²æ÷FTVF—D6÷VçB°¢†æ÷FW4&F6„6÷VçBò"‹Š}ŠÍ‹Š¢˜˜¢"²æ÷FW4&F6„6÷VçB²"Šý˜‹Š’’â"¢"â"“°¢ÒVÇ6R–b†æ÷FU&Wf–Ww2æÆVæwF‚’°¢f–æÄç7vW"³Ò%ÆåÆíŠ­˜R˜ŠÝ‹R"²æ÷FU&Wf–Ww2æÆVæwF‚°¢"ŠÝŠ}‹M˜­Š‰²˜M˜RŠ­‹˜}‹Š­‹Šý˜­˜MŠ}Š¢˜M‹­˜˜­Š’Š­‹=Š­˜M‹-˜RŠ}˜MŠ­‹}Š˜­˜"â#°¢Ð ¢–b†æ÷FU&Wf–Ww2ç6öÖR†gVæ7F–öâ†æ÷FR’²&WGW&âæ÷FRç&÷FV7FVC²Ò’’°¢f–æÄç7vW"³Ò%ÆåÆíŠ}‹=Š­˜ýŠ½˜m˜­Š¢Š‹‹bŠ}˜MŠÝ˜Š}‹M˜¢Š}˜MŠ­˜¢Š­ŠÝŠ­˜˜¢‹˜M˜’Š­‹­˜­˜­‹Š}Š¢˜]Š­‹˜-ŠŠ’‹=Š}Š˜-Š’ŠÝ˜]Š}˜­Š˜²˜M˜}Šrâ#°¢Ð¢–b‚Fö7VÖVçE&Wf—6–öä6GW&Rææ÷FW57W÷'FVB’°¢f–æÄç7vW"³Ò%ÆåÆí˜M˜R˜­Š­˜˜‹˜˜¢Š]‹]ŠýŠ}‹v÷&BŠ}˜MŠÝŠ}˜M˜¢Šý‹˜R˜-‹Š}ŠŠ’Š}˜MŠÝ˜Š}‹M˜­‰²˜M‹˜M˜2Š}˜-Š­‹]‹Š¢Š}˜M˜]‹Š}ŠÍ‹Š’‹˜M˜’Š}˜M˜]Š­˜bâ#°¢Ð ¢–b†&öG•&V¦V7FVBæÆVæwF‚’°¢f–æÄç7vW"³Ò%ÆåÆí‹˜ý‹-˜B"²&öG•&V¦V7FVBæÆVæwF‚°¢"Š­‹]ŠÝ˜­ŠÝ˜½Šr˜˜¢Š}˜M˜]Š­˜b˜M‹Šý˜RŠ]˜]˜=Š}˜bŠ}˜MŠ­ŠÝ˜-˜"˜]˜b˜]˜‹m‹˜rŠŠ=˜]Š}˜bâ#°¢Ð¢6öç7Bæ÷FU&V¦V7FVD6÷VçBÒæ÷FU&Wf–Ww2ç&VGV6R†gVæ7F–öâ‡7VÒÂæ÷FR’°¢&WGW&â7VÒ²„'&’æ—4'&’†æ÷FRç&V¦V7FVDVF—G2’òæ÷FRç&V¦V7FVDVF—G2æÆVæwF‚¢“°¢ÒÂ“°¢–b†æ÷FU&V¦V7FVD6÷VçB’°¢f–æÄç7vW"³Ò%Æí˜‹˜ý‹-˜B"²æ÷FU&V¦V7FVD6÷VçB°¢"Š­‹]ŠÝ˜­ŠÝ˜½Šr˜˜¢Š}˜MŠÝ˜Š}‹M˜¢˜M‹Šý˜RŠ]˜]˜=Š}˜bŠ}˜MŠ­ŠÝ˜-˜"˜]˜b˜]˜‹m‹˜rŠŠ=˜]Š}˜bâ#°¢Ð ¢&Wf—6–öäÖWFFFÒö&¦V7Bæ76–vâ‡·ÒÂÖ–å&Wf–WrÂ°¢æ÷FW3¢æ÷FU&Wf–Ww2À¢æ÷FW57W÷'FVC¢Fö7VÖVçE&Wf—6–öä6GW&Rææ÷FW57W÷'FVBÓÒfÇ6RÀ¢æ÷FT6÷VçC¢æ÷FU&Wf–Ww2æÆVæwF‚À¢æ÷FW4&F6„6÷VçC¢æ÷FW4&F6„6÷VçBÀ¢7FGW3¢'&VG’"À¢Æ–VC¢fÇ6P¢Ò“°¢Ð¢Ð¢ÒVÇ6R° ¢6öç7Bç7vW"Òv—B7G&VÔ’€¢FW‡BÀ¢gVæ7F–öâ†FVÇFÂgVÆÅFW‡B’°¢66†VGVÆU&VæFW"†gVÆÅFW‡B“°¢Ð¢“°¢f–æÄç7vW"Ò7G&–ær†ç7vW"ÇÂ""“°¢Ð ¢&WVW7Df–æ—6†VBÐ¢G'VS°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]˜M‹­Š}ŠŠ=˜¢Š­ŠÝŠý˜­Š²˜]ŠMŠÍ˜@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢&VæFW%F–ÖW"ÓÐ¢çVÆÀ¢’° ¢6ÆV%F–ÖV÷WB€¢&VæFW%F–ÖW ¢“°  ¢&VæFW%F–ÖW"Ð¢çVÆÃ° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹‹‹bŠ}˜M‹ŠòŠ}˜M˜m˜}Š}Šm˜ ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢VæF–æu&VæFW%FW‡BÐ¢7G&–ær€¢f–æÄç7vW"ÇÀ¢" ¢“°  ¢&VæFW%VæF–æuFW‡B‚“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹-Š}˜MŠ’˜˜-Š}‹Š’Š}˜MŠ­ŠÝ˜]˜­˜@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢ÆöF–ærb`¢ÆöF–ærç&VçDæöFP¢’° ¢ÆöF–ærç&VÖ÷fR‚“° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ˜‹‚˜]‹]Š}Šý‹Š}˜MŠ]ŠÝŠ}˜MŠ}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B6fVE6÷W&6W2Ð¢6ÆöæT6—FF–öå6÷W&6W2€¢7W'&VçD6—FF–öå6÷W&6W0¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ˜‹‚Š]ŠÍŠ}ŠŠ’¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢FD”ÖW76vR€¢7W'&VçD6†BÀ¢f–æÄç7vW"À¢6fVE6÷W&6W2À¢çVÆÂÀ¢&Wf—6–öäÖWFFF¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ­ŠÝŠý˜­Š²Š}˜M˜Š}ŠÍ˜}Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&VæFW$6†B‚“° ¢&VæFW%6–FV&$6†G2‚“° ¢&VæFW%&V6VçD6†G2‚“°  §Ð¢6F6‚†W'&÷"’° ¢&WVW7Df–æ—6†VBÐ¢G'VS°  ¢–b€¢&VæFW%F–ÖW"ÓÐ¢çVÆÀ¢’° ¢6ÆV%F–ÖV÷WB€¢&VæFW%F–ÖW ¢“°  ¢&VæFW%F–ÖW"Ð¢çVÆÃ° ¢Ð  ¢–b€¢ÆöF–ærb`¢ÆöF–ærç&VçDæöFP¢’° ¢ÆöF–ærç&VÖ÷fR‚“° ¢Ð  ¢6öç7BW'&÷$ÖW76vRÐ¢€¢W'&÷"b`¢W'&÷"æÖW76vP¢¢òW'&÷"æÖW76vP¢¢-ŠÝŠýŠ²Ší‹}Š2‹­˜­‹˜]‹‹˜˜#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ˜‹‚Š}˜MŠí‹}Š2˜=‹‹=Š}˜MŠ’¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢FD”ÖW76vR€¢7W'&VçD6†BÀ¢-Ší‹}Š3¢"°¢W'&÷$ÖW76vRÀ¢µÐ¢“°  ¢&VæFW$6†B‚“° ¢  ¢&VæFW%6–FV&$6†G2‚“° ¢&VæFW%&V6VçD6†G2‚“°  ¢6öç6öÆRæW'&÷"€¢-˜‹M˜BŠ]‹‹=Š}˜BŠ}˜M‹‹=Š}˜MŠ“¢"À¢W'&÷ ¢“° ¢Ð¢f–æÆÇ’° ¢–b‡v–æF÷råõöFö7VÖVçE&Wf—6–öå&WVW7B’°¢FVÆWFRv–æF÷råõöFö7VÖVçE&Wf—6–öå&WVW7C°¢Ð ¢†–FU6Ö'E6V&6„7F—f—G’‚“° ¢–b€¢&WVW7Df–æ—6†V@¢’° ¢7FFRç7G&VÖ–æræ7F—fRÐ¢fÇ6S° ¢Ð ¢Ð §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6VæB'WGFöà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b‡6VæD'Fâ’° ¢6VæD'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6VæDÖW76vR‚“° ¢Ó° §Ð ¦–b‡&VfW&Væ6W4'Fâbb&VfW&Væ6W5v÷&·76R’° ¢&VfW&Væ6W4'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6†÷u&VfW&Væ6U6÷W&6T6†ö÷6W"‚“° ¢&VfW&Væ6W5v÷&·76Rç7G–ÆRæF—7Æ’Ð¢&fÆW‚#°  ¢–b†6†D&V’° ¢6†D&Vç7G–ÆRæF—7Æ’Ð¢&æöæR#° ¢Ð  ¢–b†Fö7VÖVçEF—FÆR’° ¢Fö7VÖVçEF—FÆRç7G–ÆRæF—7Æ’Ð¢&æöæR#° ¢Ð  ¢–b†–çWD&V’° ¢–çWD&Vç7G–ÆRæF—7Æ’Ð¢&æöæR#° ¢Ð ¢Ó° §Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6Æ÷6R&VfW&Væ6W0¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b†6Æ÷6U&VfW&Væ6W2’° ¢6Æ÷6U&VfW&Væ6W2æöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢–b‡&VfW&Væ6W5v÷&·76R’° ¢&VfW&Væ6W5v÷&·76Rç7G–ÆRæF—7Æ’Ð¢&æöæR#° ¢Ð  ¢–b†6†D&V’° ¢6†D&Vç7G–ÆRæF—7Æ’Ð¢"#° ¢Ð  ¢–b†Fö7VÖVçEF—FÆR’° ¢Fö7VÖVçEF—FÆRç7G–ÆRæF—7Æ’Ð¢"#° ¢Ð  ¢–b†–çWD&V’° ¢–çWD&Vç7G–ÆRæF—7Æ’Ð¢"#° ¢Ð ¢Ó° §Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠýŠ}˜MŠ’ŠÝ˜]Š}˜­Š’…DÔÂ˜]ŠÝ˜M˜­Š’˜˜]‹m˜]˜˜mŠ¢òò˜MŠrŠ­‹Š­˜]Šò‹˜M˜’W66T…DÔÂŠíŠ}‹ŠÍ˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦gVæ7F–öâW66U&VfW&Væ6T…DÔÂ€¢fÇVP¢’° ¢&WGW&â7G&–ær€¢fÇVRóò" ¢¢ç&WÆ6R€¢òbörÀ¢"f×² ¢¢ç&WÆ6R€¢óÂörÀ¢"fÇC² ¢¢ç&WÆ6R€¢óâörÀ¢"fwC² ¢¢ç&WÆ6R€¢ò"örÀ¢"gV÷C² ¢¢ç&WÆ6R€¢òrörÀ¢"b33“² ¢“° §Ð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò&VfW&Væ6W26÷W&6P¢òòŠ}˜M˜]‹=Š­˜mŠòŠ}˜MŠÝŠ}˜M˜ ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b‡&VfW&Væ6W46öçFVçB’° ¢ÆWBÆFW7EVæ–f–VE&VfW&Væ6W2ÒµÓ° ¢ÆWBÆFW7D&–&Æ–öw&‡”6ö×&—6öâÒçVÆÃ° ¢gVæ7F–öâÆöE&VfW&Væ6U7G–ÆR‚’° ¢G'’° ¢6öç7BÆVv7’Ð¢¥4ôâç'6R†Æö6Å7F÷&vRævWD—FVÒ‚%$TdU$Tä4Uõ5E”ÄR"’ÇÂ'·Ò"“° ¢6öç7B&–&Æ–öw&‡•6fVBÐ¢¥4ôâç'6R†Æö6Å7F÷&vRævWD—FVÒ‚$$”$Ä”ôu$…•õ4UED”äu2"’ÇÂ'·Ò"“° ¢6öç7B6—FF–öå6fVBÐ¢¥4ôâç'6R†Æö6Å7F÷&vRævWD—FVÒ‚$4•DD”ôåõ4UED”äu2"’ÇÂ'·Ò"“° ¢6öç7B6†&VE6fVBÐ¢¥4ôâç'6R†Æö6Å7F÷&vRævWD—FVÒ‚%$TdU$Tä4Uõ4„$TEõ4UED”äu2"’ÇÂ'·Ò"“° ¢&VfW&Væ6U7G–ÆRæ÷&FW"Ð¢&–&Æ–öw&‡•6fVBæ÷&FW"ÇÀ¢ÆVv7’æ÷&FW"ÇÀ¢&V&æ6R#° ¢6öç7BÆVv7”&–&Æ–öw&‡”f÷&ÖBÐ¢ÆVv7’æf÷&ÖBÓÓÒ'F—FÆRÖWF†÷"Öf—'7B ¢ò'F—FÆRÖWF†÷" ¢¢ÆVv7’æf÷&ÖC° ¢6öç7B6fVD&–&Æ–öw&‡”f÷&ÖBÐ¢&–&Æ–öw&‡•6fVBæf÷&ÖBÓÓÒ'F—FÆRÖWF†÷"Öf—'7B ¢ò'F—FÆRÖWF†÷" ¢¢&–&Æ–öw&‡•6fVBæf÷&ÖC° ¢&VfW&Væ6U7G–ÆRæf÷&ÖBÐ¢6fVD&–&Æ–öw&‡”f÷&ÖBÇÀ¢†6—FF–öå6fVBæf÷&ÖBÓÒ'F—FÆRÖWF†÷"Öf—'7B"ò6—FF–öå6fVBæf÷&ÖB¢""’ÇÀ¢ÆVv7”&–&Æ–öw&‡”f÷&ÖBÇÀ¢&WF†÷"×F—FÆR#° ¢6—FF–öå7G–ÆRæf÷&ÖBÐ¢6—FF–öå6fVBæf÷&ÖBÓÓÒ'F—FÆRÖWF†÷"Öf—'7B ¢ò'F—FÆRÖWF†÷"Öf—'7B ¢¢&VfW&Væ6U7G–ÆRæf÷&ÖC° ¢6öç7B†56†&VDWF†÷%6WGF–ærÐ¢ö&¦V7Bç&÷F÷G—Ræ†4÷vå&÷W'G’æ6ÆÂ‡6†&VE6fVBÂ&FDÖ—76–ætWF†÷'2"“° ¢6öç7B†4&–&Æ–öw&‡”WF†÷%6WGF–ærÐ¢ö&¦V7Bç&÷F÷G—Ræ†4÷vå&÷W'G’æ6ÆÂ†&–&Æ–öw&‡•6fVBÂ&FDÖ—76–ætWF†÷'2"“° ¢6öç7B†46—FF–öäWF†÷%6WGF–ærÐ¢ö&¦V7Bç&÷F÷G—Ræ†4÷vå&÷W'G’æ6ÆÂ†6—FF–öå6fVBÂ&FDÖ—76–ætWF†÷'2"“° ¢6öç7B6†&VDFDÖ—76–ætWF†÷'2Ð¢†56†&VDWF†÷%6WGF–æp¢ò6†&VE6fVBæFDÖ—76–ætWF†÷'2ÓÓÒG'VP¢¢†4&–&Æ–öw&‡”WF†÷%6WGF–æp¢ò&–&Æ–öw&‡•6fVBæFDÖ—76–ætWF†÷'2ÓÓÒG'VP¢¢†46—FF–öäWF†÷%6WGF–æp¢ò6—FF–öå6fVBæFDÖ—76–ætWF†÷'2ÓÓÒG'VP¢¢ÆVv7’æFDÖ—76–ætWF†÷'2ÓÓÒG'VS° ¢&VfW&Væ6U7G–ÆRæFDÖ—76–ætWF†÷'2Ò6†&VDFDÖ—76–ætWF†÷'3°¢6—FF–öå7G–ÆRæFDÖ—76–ætWF†÷'2Ò6†&VDFDÖ—76–ætWF†÷'3° ¢Ð¢6F6‚†W'&÷"’° ¢6öç6öÆRçv&â€¢-Š­‹‹‹Š­ŠÝ˜]˜­˜B˜m˜]‹rŠ}˜M˜]‹Š}ŠÍ‹“¢"À¢W'&÷ ¢“° ¢Ð ¢Ð¢ÆöE&VfW&Væ6U7G–ÆR‚“° ¢&VfW&Væ6W46öçFVç@¢çVW'•6VÆV7F÷$ÆÂ€¢"ç&VfW&Væ6W2×6÷W&6RÖ÷F–öâ ¢¢æf÷$V6‚€¢gVæ7F–öâ†'WGFöâ’° ¢'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6öç7B6÷W&6RÐ¢'WGFöâævWDGG&–'WFR€¢&FF×&VfW&Væ6R×6÷W&6R ¢“° ¢–b€¢6÷W&6RÓÒ&7W'&VçBÖFö7VÖVçB"b`¢6÷W&6RÓÒ'&ö¦V7BÖFö7VÖVçG2 ¢’°¢&WGW&ã°¢Ð ¢6†÷u&VfW&Væ6U6÷W&6Uv÷&·76R‡6÷W&6R“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]‹=Š­˜mŠýŠ}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢6÷W&6RÓÓÐ¢'&ö¦V7BÖFö7VÖVçG2 ¢’° ¢  ¢&VæFW%&ö¦V7E&VfW&Væ6TFö7VÖVçG2‚“° ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜M˜]‹=Š­˜mŠòŠ}˜MŠÝŠ}˜M˜ ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢6÷W&6RÓÐ¢&7W'&VçBÖFö7VÖVçB ¢’° ¢&WGW&ã° ¢Ð ¢&VfW&Væ6W56÷W&6TFö7VÖVçBÐ¢çVÆÃ° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜Š}ŠÍ˜}Š’Š}ŠíŠ­˜­Š}‹Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&VfW&Væ6W56÷W&6Uv÷&·76Ræ6Æ74Æ—7Bç&VÖ÷fR‚'&ö¦V7B×&VfW&Væ6R×v÷&·76R"“° ¢&VfW&Væ6W56÷W&6Uv÷&·76Ræ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâ×6†VÆÂ"FFÖ7F—fRÖ÷W&F–öãÒ&&–&Æ–öw&‡’#à ¢ÆF—b6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâ×67&öÆÂ#à ¢ÆF—b6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâ×–6¶W""&öÆSÒ&w&÷W"&–ÖÆ&VÃÒ-˜m˜‹’Š}˜M˜]‹Š}˜MŠÍŠ’#à ¢Æ'WGFöâG—SÒ&'WGFöâ ¢6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâÖ÷F–öâ—2Ö7F—fR ¢FF×&VfW&Væ6RÖ÷W&F–öãÒ&&–&Æ–öw&‡’ ¢&–×&W76VCÒ'G'VR ¢F—FÆSÒ-Š}‹=Š­Ší‹Š}ŠÂŠ}˜M˜]‹Š}ŠÍ‹’˜Š­˜ŠÝ˜­Šý˜}Šr˜˜]˜-Š}‹˜mŠ­˜}ŠrŠŠ}˜M˜-Š}Šm˜]Š’Š}˜M˜]˜ŠÍ˜ŠýŠ’ ¢&–ÖÆ&VÃÒ-˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’âŠ}‹=Š­Ší‹Š}ŠÂŠ}˜M˜]‹Š}ŠÍ‹’˜Š­˜ŠÝ˜­Šý˜}Šr˜˜]˜-Š}‹˜mŠ­˜}ŠrŠŠ}˜M˜-Š}Šm˜]Š’Š}˜M˜]˜ŠÍ˜ŠýŠ’#à¢Ç7â6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâÖ÷F–öâ×F—FÆR#í˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹“Â÷7ãà¢Âö'WGFöãà ¢Æ'WGFöâG—SÒ&'WGFöâ ¢6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâÖ÷F–öâ ¢FF×&VfW&Væ6RÖ÷W&F–öãÒ&6—FF–öç2 ¢&–×&W76VCÒ&fÇ6R ¢F—FÆSÒ-Š­ŠÝ˜M˜­˜BŠ}˜MŠ]ŠÝŠ}˜MŠ}Š¢˜˜¢Š}˜MŠÝ˜Š}‹M˜¢˜Š}˜-Š­‹Š}ŠÒŠ­˜ŠÝ˜­Šý˜}Šr˜˜]‹Š}ŠÍ‹Š­˜}Šr ¢&–ÖÆ&VÃÒ-Š­˜Š½˜­˜-Š}Š¢Š}˜MŠÝ˜Š}‹M˜¢âŠ­ŠÝ˜M˜­˜BŠ}˜MŠ]ŠÝŠ}˜MŠ}Š¢˜˜¢Š}˜MŠÝ˜Š}‹M˜¢˜Š}˜-Š­‹Š}ŠÒŠ­˜ŠÝ˜­Šý˜}Šr˜˜]‹Š}ŠÍ‹Š­˜}Šr#à¢Ç7â6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâÖ÷F–öâ×F—FÆR#íŠ­˜Š½˜­˜-Š}Š¢Š}˜MŠÝ˜Š}‹M˜£Â÷7ãà¢Âö'WGFöãà ¢ÆF—b–CÒ'&VfW&Væ6RÖ÷W&F–öâÖ†–çB ¢6Æ73Ò'&VfW&Væ6R×G&ç6–VçBÖ†–çB ¢&öÆSÒ'7FGW2 ¢&–ÖÆ—fSÒ'öÆ—FR ¢†–FFVããÂöF—cà ¢ÂöF—cà ¢Ç6V7F–öâ6Æ73Ò'&VfW&Væ6R×6†&VB×6WGF–æw2"&–ÖÆ&VÃÒ-Š}˜MŠ]‹ŠýŠ}ŠýŠ}Š¢Š}˜M˜]‹MŠ­‹˜=Š’#à ¢ÆF—b6Æ73Ò'&VfW&Væ6R×6†&VB×6WGF–æw2Ö†VF–ær#à¢Ç7â6Æ73Ò'&VfW&Væ6R×7G–ÆR×F—FÆR#íŠ}˜MŠ]‹ŠýŠ}ŠýŠ}Š£Â÷7ãà¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6R×7G–ÆR×&÷r&–&Æ–öw&‡’ÖöæÇ’×6WGF–ær#à¢ÆÆ&VÂf÷#Ò'&VfW&Væ6RÖ÷&FW"×6VÆV7B#íŠ­‹Š­˜­Š‚Š}˜M˜-Š}Šm˜]Š“ÂöÆ&VÃà¢Ç6VÆV7B–CÒ'&VfW&Væ6RÖ÷&FW"×6VÆV7B#à¢Æ÷F–öâfÇVSÒ&V&æ6R#íŠÝ‹=Š‚Š­‹Š­˜­Š‚Š}˜M‹˜}˜‹Âö÷F–öãà¢Æ÷F–öâfÇVSÒ&WF†÷"#íŠÝ‹=Š‚Š}˜M˜]ŠM˜M˜Âö÷F–öãà¢Æ÷F–öâfÇVSÒ'F—FÆR#íŠÝ‹=Š‚‹˜m˜Š}˜bŠ}˜M˜=Š­Š}ŠƒÂö÷F–öãà¢Â÷6VÆV7Cà¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6R×7G–ÆR×&÷r#à¢ÆÆ&VÂf÷#Ò'&VfW&Væ6RÖf÷&ÖB×6VÆV7B#í‹]˜­‹­Š’Š}˜M˜]‹ŠÍ‹“ÂöÆ&VÃà¢Ç6VÆV7B–CÒ'&VfW&Væ6RÖf÷&ÖB×6VÆV7B#à¢Æ÷F–öâfÇVSÒ&WF†÷"×F—FÆR#íŠ}˜M˜]ŠM˜M˜ˆÂŠ}˜M˜=Š­Š}ŠƒÂö÷F–öãà¢Æ÷F–öâfÇVSÒ'F—FÆRÖWF†÷"#íŠ}˜M˜=Š­Š}ŠˆÂŠ}˜M˜]ŠM˜M˜Âö÷F–öãà¢Æ÷F–öâfÇVSÒ'&VfW&Væ6RÖöæÇ’#í‹˜m˜Š}˜bŠ}˜M˜=Š­Š}Š‚˜˜-‹sÂö÷F–öãà¢Â÷6VÆV7Cà¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6R×7G–ÆR×&÷r&VfW&Væ6RÖWF†÷"×6WGF–ær#à¢ÆÆ&VÂ6Æ73Ò'&VfW&Væ6RÖWF†÷"×FövvÆR ¢f÷#Ò'&VfW&Væ6RÖFBÖÖ—76–ærÖWF†÷'2 ¢F—FÆSÒ-˜­‹=Š­˜-‹]˜¢Š}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢Š=‹=˜]Š}ŠŠ}˜M˜]ŠM˜M˜˜­˜b‹˜mŠò‹­˜­Š}Š˜}Š}ˆÂ˜˜-Šò˜MŠrŠ­˜=˜˜bŠ}˜M˜mŠ­˜­ŠÍŠ’Šý˜-˜­˜-Š‰²‹Š}ŠÍ‹’Š}˜MŠ}‹=˜R˜-Š˜BŠ}‹Š­˜]Š}Šý˜râ#à¢Æ–çWBG—SÒ&6†V6¶&÷‚ ¢–CÒ'&VfW&Væ6RÖFBÖÖ—76–ærÖWF†÷'2 ¢F—FÆSÒ-Š}‹=Š­˜-‹]Š}ŠŠ-˜M˜¢˜MŠ=‹=˜]Š}ŠŠ}˜M˜]ŠM˜M˜˜­˜bŠ}˜M˜]˜˜-˜ŠýŠ‰²Š­ŠÝ˜-˜"˜]˜b‹]ŠÝŠ’Š}˜MŠ}‹=˜R˜-Š˜BŠ}‹Š­˜]Š}Šý˜râ#à¢Ç7â6Æ73Ò'&VfW&Væ6RÖWF†÷"×FövvÆR×FW‡B#íŠ}‹=Š­˜-‹]Š}ŠŠ=‹=˜]Š}ŠŠ}˜M˜]ŠM˜M˜˜­˜cÂ÷7ãà¢ÂöÆ&VÃà¢ÂöF—cà ¢ÆF—b–CÒ'&VfW&Væ6RÖWF†÷"Öæ÷F–6R ¢6Æ73Ò'&VfW&Væ6RÖWF†÷"Öæ÷F–6R ¢&öÆSÒ'7FGW2 ¢&–ÖÆ—fSÒ'öÆ—FR ¢†–FFVããÂöF—cà ¢Â÷6V7F–öãà ¢Ç6V7F–öâ–CÒ&&–&Æ–öw&‡’Ö÷W&F–öâ×æVÂ"6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâ×æVÂ—2Ö7F—fR#à¢ÆF—b–CÒ'&VfW&Væ6W2ÖæÇ—6—2Ö6öçF–æW""6Æ73Ò'&VfW&Væ6R×&W7VÇBÖ6öçF–æW"#ãÂöF—cà¢ÆF—b–CÒ'&VfW&Væ6W2Ö6ö×&—6öâÖ6öçF–æW""6Æ73Ò'&VfW&Væ6R×&W7VÇBÖ6öçF–æW"#ãÂöF—cà¢ÆF—b–CÒ&&–&Æ–öw&‡’Ö'V–ÆBÖ6öçF–æW""6Æ73Ò'&VfW&Væ6R×&W7VÇBÖ6öçF–æW"#ãÂöF—cà¢Â÷6V7F–öãà ¢Ç6V7F–öâ–CÒ&6—FF–öâÖ÷W&F–öâ×æVÂ"6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâ×æVÂ#à¢ÆF—b6Æ73Ò'&VfW&Væ6R×7G–ÆRÖ÷F–öç26—FF–öâÖöæÇ’×6WGF–ær#à¢ÆF—b6Æ73Ò'&VfW&Væ6R×7G–ÆR×F—FÆR#íŠí˜­Š}‹ŠíŠ}‹RŠŠ}˜MŠ­˜Š½˜­˜-Š}Š£ÂöF—cà¢ÆF—b6Æ73Ò'&VfW&Væ6R×7G–ÆR×&÷r#à¢ÆÆ&VÂf÷#Ò&6—FF–öâÖf—'7BÖÖVçF–öâ#í‹˜=‹Š}˜M˜]ŠM˜M˜ÂöÆ&VÃà¢ÆÆ&VÂ6Æ73Ò'&VfW&Væ6RÖWF†÷"×FövvÆR ¢f÷#Ò&6—FF–öâÖf—'7BÖÖVçF–öâ ¢F—FÆSÒ-˜­‹˜}‹Š}‹=˜RŠ}˜M˜]ŠM˜M˜‹˜mŠòŠ=˜˜BŠ]ŠÝŠ}˜MŠˆÂŠ½˜RŠ­˜ý‹=Š­ŠíŠý˜RŠ}˜M‹]˜­‹­Š’Š}˜M˜]ŠíŠ­‹]‹Š’˜˜¢Š}˜MŠ]ŠÝŠ}˜MŠ}Š¢Š}˜M˜MŠ}ŠÝ˜-Š’â#à¢Æ–çWBG—SÒ&6†V6¶&÷‚ ¢–CÒ&6—FF–öâÖf—'7BÖÖVçF–öâ ¢F—FÆSÒ-Š]‹˜}Š}‹Š}‹=˜RŠ}˜M˜]ŠM˜M˜‹˜mŠòŠ=˜˜BŠ]ŠÝŠ}˜MŠ’˜˜-‹râ#à¢Ç7â6Æ73Ò'&VfW&Væ6RÖWF†÷"×FövvÆR×FW‡B#íŠ}˜M˜]ŠM˜M˜‹˜mŠòŠ=˜˜B‹˜=‹Â÷7ãà¢ÂöÆ&VÃà¢ÂöF—cà¢ÂöF—cà ¢ÆF—b–CÒ&6—FF–öâÖæÇ—6—2×7FGW2"6Æ73Ò'&VfW&Væ6R×&W7VÇBÖ6öçF–æW"#ãÂöF—cà¢ÆF—b–CÒ&fö÷Fæ÷FR×7VvvW7F–öç2Ö6öçF–æW""6Æ73Ò'&VfW&Væ6R×&W7VÇBÖ6öçF–æW"#ãÂöF—cà¢Â÷6V7F–öãà ¢ÂöF—cà ¢ÆF—b–CÒ'&VfW&Væ6RÖ÷W&F–öâÖFö6²"6Æ73Ò'&VfW&Væ6RÖ÷W&F–öâÖFö6²"&–ÖÆ&VÃÒ-Š]ŠÍ‹Š}ŠŠ}Š¢Š}˜M˜]‹Š}˜MŠÍŠ’#à¢Æ'WGFöâG—SÒ&'WGFöâ ¢–CÒ&æÇ—¦R×&VfW&Væ6W2Ö'Fâ ¢6Æ73Ò&æÇ—¦R×&VfW&Væ6W2Ö'Fâ#à¢Š­ŠÝ˜M˜­˜BŠ}˜M˜]‹Š}ŠÍ‹¢Âö'WGFöãà ¢Æ'WGFöâG—SÒ&'WGFöâ ¢–CÒ&6ö×&R×&VfW&Væ6W2Ö'Fâ ¢6Æ73Ò&6ö×&R×&VfW&Væ6W2Ö'Fâ ¢†–FFVãà¢˜]˜-Š}‹˜mŠ’˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹¢Âö'WGFöãà ¢Æ'WGFöâG—SÒ&'WGFöâ ¢–CÒ&'V–ÆBÖ&–&Æ–öw&‡’Ö'Fâ ¢6Æ73Ò&'V–ÆBÖ&–&Æ–öw&‡’Ö'Fâ ¢†–FFVãà¢Š]˜m‹MŠ}ŠýŠ­ŠÝŠý˜­Š²˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹¢Âö'WGFöãà ¢Æ'WGFöâG—SÒ&'WGFöâ ¢–CÒ&æÇ—¦RÖ6—FF–öç2Ö'Fâ ¢6Æ73Ò&æÇ—¦R×&VfW&Væ6W2Ö'Fâ ¢†–FFVãà¢Š­ŠÝ˜M˜­˜B˜Š­˜ŠÝ˜­ŠòŠ}˜MŠ­˜Š½˜­˜-Š}Š ¢Âö'WGFöãà¢ÂöF—cà ¢ÂöF—cà¢° ¢òò&–æB6—FF–öâæÇ—6—2–ÖÖVF–FVÇ’gFW"—G2Ö&·W—27&VFVBà¢òò—B×W7Bæ÷BFWVæBöâF†R&–&Æ–öw&‡’'WGFöâw2–æ—F–Æ—¦F–öâF‚à¢6öç7BæÇ—¦T6—FF–öç4'FâÐ¢&VfW&Væ6W56÷W&6Uv÷&·76RçVW'•6VÆV7F÷"‚"6æÇ—¦RÖ6—FF–öç2Ö'Fâ"“° ¢–b†æÇ—¦T6—FF–öç4'Fâ’°¢æÇ—¦T6—FF–öç4'Fâæöæ6Æ–6²Ò7–æ2gVæ7F–öâ†WfVçB’°¢WfVçBç&WfVçDFVfVÇB‚“°¢WfVçBç7F÷&÷vF–öâ‚“° ¢6öç7B7FGW46öçF–æW"ÒFö7VÖVçBævWDVÆVÖVçD'”–B‚&6—FF–öâÖæÇ—6—2×7FGW2"“°¢6öç7B7VvvW7F–öç46öçF–æW"ÒFö7VÖVçBævWDVÆVÖVçD'”–B‚&fö÷Fæ÷FR×7VvvW7F–öç2Ö6öçF–æW""“°¢6öç7BWFFT6—FF–öå&öw&W72ÒgVæ7F–öâ†FWF–Ç2’°¢–b‚7FGW46öçF–æW"’&WGW&ã°¢6öç7B—FVÒÒFWF–Ç2ÇÂ·Ó°¢6öç7BW&6VçBÒÖF‚æÖ‚ƒÂÖF‚æÖ–âƒÂÖF‚ç&÷VæB„çVÖ&W"†—FVÒçW&6VçB’ÇÂ’’“°¢6öç7B6ö×ÆWFVDæ÷FW2ÒÖF‚æÖ‚ƒÂÖF‚æfÆö÷"„çVÖ&W"†—FVÒæ6ö×ÆWFVDæ÷FW2’ÇÂ’“°¢6öç7BF÷FÄæ÷FW2ÒÖF‚æÖ‚ƒÂÖF‚æfÆö÷"„çVÖ&W"†—FVÒçF÷FÄæ÷FW2’ÇÂ’“°¢6öç7B6ö×ÆWFVD&F6†W2ÒÖF‚æÖ‚ƒÂÖF‚æfÆö÷"„çVÖ&W"†—FVÒæ6ö×ÆWFVD&F6†W2’ÇÂ’“°¢6öç7BF÷FÄ&F6†W2ÒÖF‚æÖ‚ƒÂÖF‚æfÆö÷"„çVÖ&W"†—FVÒçF÷FÄ&F6†W2’ÇÂ’“°¢6öç7B7FFRÒ—FVÒç7FFRÓÓÒ'7V66W72"ÇÂ—FVÒç7FFRÓÓÒ&W'&÷" ¢ò—FVÒç7FFP¢¢''Vææ–ær#°¢6öç7BÖWFÒµÓ°¢–b‡F÷FÄæ÷FW2â’°¢ÖWFçW6‚‚-Š}˜MŠÝ˜Š}‹M˜¢Š}˜M˜]˜mŠÍ‹-Š“¢Ç7G&öæsâ"²6ö×ÆWFVDæ÷FW2²"ò"²F÷FÄæ÷FW2²#Â÷7G&öæsâ"“°¢Ð¢–b‡F÷FÄ&F6†W2â’°¢ÖWFçW6‚‚-Šý˜‹Š}Š¢Š}˜MŠ­ŠÝ˜M˜­˜C¢Ç7G&öæsâ"²6ö×ÆWFVD&F6†W2²"ò"²F÷FÄ&F6†W2²#Â÷7G&öæsâ"“°¢Ð ¢7FGW46öçF–æW"æ–ææW$…DÔÂÒ ¢ÆF—b6Æ73Ò&6—FF–öâ×&öw&W72Ö6&B"FF×7FFSÒ"G·7FFWÒ"&öÆSÒ'7FGW2"&–ÖÆ—fSÒ'öÆ—FR#à¢ÆF—b6Æ73Ò&6—FF–öâ×&öw&W72Ö†VF–ær#à¢Ç7â6Æ73Ò&6—FF–öâ×&öw&W72×F—FÆR#âG¶W66U&VfW&Væ6T…DÔÂ†—FVÒçF—FÆRÇÂ-ŠÍŠ}‹˜ÒŠ­˜m˜˜­‹Š­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢"—ÓÂ÷7ãà¢Ç7G&öær6Æ73Ò&6—FF–öâ×&öw&W72×W&6VçB#âG·W&6VçGÒSÂ÷7G&öæsà¢ÂöF—cà¢ÆF—b6Æ73Ò&6—FF–öâ×&öw&W72×G&6²"&öÆSÒ'&öw&W76&" ¢&–ÖÆ&VÃÒ-˜m‹=ŠŠ’Š]˜mŠÍŠ}‹"Š­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢ ¢&–×fÇVVÖ–ãÒ#"&–×fÇVVÖƒÒ#"&–×fÇVVæ÷sÒ"G·W&6VçGÒ#à¢Ç7â7G–ÆSÒ'v–GFƒ¢G·W&6VçGÒR#ãÂ÷7ãà¢ÂöF—cà¢ÆF—b6Æ73Ò&6—FF–öâ×&öw&W72ÖFWF–Â#âG¶W66U&VfW&Væ6T…DÔÂ†—FVÒæFWF–ÂÇÂ""—ÓÂöF—cà¢G¶ÖWFæÆVæwF‚òsÆF—b6Æ73Ò&6—FF–öâ×&öw&W72ÖÖWF#âr²ÖWFæ¦ö–â‚sÇ7â6Æ73Ò&6—FF–öâ×&öw&W72×6W&F÷"#ì+sÂ÷7ãâr’²sÂöF—câr¢"'Ð¢ÂöF—cà¢°¢Ó° ¢æÇ—¦T6—FF–öç4'FâæF—6&ÆVBÒG'VS°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-ŠÍŠ}‹˜Ò˜-‹Š}ŠŠ’Š}˜MŠÝ˜Š}‹M˜¢âââ#° ¢–b‡7VvvW7F–öç46öçF–æW"’7VvvW7F–öç46öçF–æW"æ–ææW$…DÔÂÒ"#° ¢6öç7B&Wf–÷W4Ç”'WGFöâÐ¢&VfW&Væ6W56÷W&6Uv÷&·76RçVW'•6VÆV7F÷"‚"6Ç’Öfö÷Fæ÷FR×7VvvW7F–öç2Ö'Fâ"“° ¢–b‡&Wf–÷W4Ç”'WGFöâ’°¢&Wf–÷W4Ç”'WGFöâç&VÖ÷fR‚“°¢Ð ¢6öç7B÷W&F–öå6†VÆÂÐ¢&VfW&Væ6W56÷W&6Uv÷&·76RçVW'•6VÆV7F÷"‚"ç&VfW&Væ6RÖ÷W&F–öâ×6†VÆÂ"“° ¢–b†÷W&F–öå6†VÆÂbbG—Vöb÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²ÓÓÒ&gVæ7F–öâ"’°¢÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²‚“°¢Ð ¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-˜-‹Š}ŠŠ’Š}˜MŠÝ˜Š}‹M˜¢˜]˜b˜]‹=Š­˜mŠòv÷&B"À¢FWF–Ã¢-˜­ŠÍ‹˜¢ŠÍ˜]‹’˜m‹]˜‹RŠ}˜MŠÝ˜Š}‹M˜¢Š}˜M‹=˜˜M˜­Š’˜Š}˜MŠíŠ­Š}˜]˜­Š’Š­˜]˜}˜­Šý˜½Šr˜MŠ­ŠÝ˜M˜­˜M˜}Šrâ"À¢W&6VçC¢@¢Ò“° ¢G'’°¢6öç7B6—FF–öäÖFW&–Ç2Òv—Bv—F„6—FF–öä÷W&F–öåF–ÖV÷WB€¢&VD6—FF–öå6÷W&6W2‚’À¢-˜-‹Š}ŠŠ’Š}˜MŠÝ˜Š}‹M˜¢ ¢“°¢–b‚6—FF–öäÖFW&–Ç2æÆVæwF‚’°¢F‡&÷ræWrW'&÷"‚-˜MŠrŠ­˜ŠÍŠòŠÝ˜Š}‹M˜Ò‹=˜˜M˜­Š’Š=˜‚ŠíŠ­Š}˜]˜­Š’˜-Š}Š˜MŠ’˜M˜MŠ­ŠÝ˜M˜­˜B˜˜¢Š}˜M˜]‹=Š­˜mŠòâ"“°¢Ð ¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-Š}˜=Š­˜]˜MŠ¢˜-‹Š}ŠŠ’Š}˜MŠÝ˜Š}‹M˜¢"À¢FWF–Ã¢-Š­˜RŠÍ˜]‹’"²6—FF–öäÖFW&–Ç2æÆVæwF‚²"ŠÝŠ}‹M˜­Š’âŠŠýŠ2Š}˜MŠ-˜bŠ­ŠÝ˜M˜­˜BŠ}˜MŠ]ŠÝŠ}˜MŠ}Š¢˜Š}‹=Š­Ší‹Š}ŠÂŠ˜­Š}˜mŠ}Š­˜}Šrâ"À¢W&6VçC¢À¢6ö×ÆWFVDæ÷FW3¢À¢F÷FÄæ÷FW3¢6—FF–öäÖFW&–Ç2æÆVæwF€¢Ò“°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-ŠÍŠ}‹˜ÒŠ­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢˜˜-‹râââ#° ¢6öç7B•&W7VÇBÒv—B6—FF–öåv÷&¶fÆ÷rææÇ—¦T6—FF–öç2€¢6—FF–öäÖFW&–Ç2À¢vWE6fVE6WGF–æw2‚’À¢°¢&VD¥4ôã¢&VD¥4ôâÀ¢vWD”W'&÷#¢vWD”W'&÷"À¢æ÷&ÖÆ—¦TvVÖ–æ”ÖöFVÃ¢æ÷&ÖÆ—¦TvVÖ–æ”ÖöFVÂÀ¢W‡G&7DvVÖ–æ”ç7vW#¢W‡G&7DvVÖ–æ”ç7vW"À¢W‡G&7D÷Vä•7G–ÆTç7vW#¢W‡G&7D÷Vä•7G–ÆTç7vW"À¢öå&öw&W73¢gVæ7F–öâ‡&öw&W72’°¢6öç7B7W'&VçD&F6‚ÒçVÖ&W"‡&öw&W72æ7W'&VçD&F6‚’ÇÂ°¢6öç7BF÷FÄ&F6†W2ÒçVÖ&W"‡&öw&W72çF÷FÄ&F6†W2’ÇÂ°¢6öç7B6ö×ÆWFVD&F6†W2ÒçVÖ&W"‡&öw&W72æ6ö×ÆWFVD&F6†W2’ÇÂ°¢6öç7Bæ÷FT6÷VçBÒçVÖ&W"‡&öw&W72ææ÷FT6÷VçB’ÇÂ6—FF–öäÖFW&–Ç2æÆVæwFƒ°¢6öç7B6ö×ÆWFVDæ÷FW2ÒçVÖ&W"‡&öw&W72æ6ö×ÆWFVDæ÷FW2’ÇÂ°¢ÆWBF—FÆRÒ-Š­ŠÝ˜M˜­˜BŠ}˜MŠÝ˜Š}‹M˜¢ŠŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢#°¢ÆWBFWF–ÂÒ"#° ¢–b‡&öw&W72ç7FvRÓÓÒ&&F6‚×7F'B"’°¢FWF–ÂÒ-ŠÍŠ}‹˜ÒŠ]‹‹=Š}˜BŠ}˜MŠý˜‹Š’"²7W'&VçD&F6‚²"˜]˜b"²F÷FÄ&F6†W2°¢"Š]˜M˜’˜m˜]˜‹ŠÂŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜­‰²Š­ŠÝŠ­˜˜¢˜}‹˜rŠ}˜MŠý˜‹Š’‹˜M˜’"°¢&öw&W72æ&F6„æ÷FT6÷VçB²"ŠÝŠ}‹M˜­Š’â˜-Šò˜­‹=Š­‹­‹˜"Š}˜mŠ­‹Š}‹Š}˜M‹ŠòŠ‹‹bŠ}˜M˜˜-Š¢â#°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-Š­ŠÝ˜M˜­˜BŠ}˜MŠý˜‹Š’"²7W'&VçD&F6‚²"˜]˜b"²F÷FÄ&F6†W2²"âââ#°¢ÒVÇ6R–b‡&öw&W72ç7FvRÓÓÒ&&F6‚Ö6ö×ÆWFR"’°¢FWF–ÂÒ-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠý˜‹Š’"²7W'&VçD&F6‚²"˜]˜b"²F÷FÄ&F6†W2°¢"âŠÍ‹˜’Š­ŠÝ˜M˜­˜B"²6ö×ÆWFVDæ÷FW2²"˜]˜b"²æ÷FT6÷VçB°¢"ŠÝŠ}‹M˜­Š’ŠÝŠ­˜’Š}˜MŠ-˜mˆÂ˜Š}‹=Š­˜ýŠí‹ŠÍŠ¢"²„çVÖ&W"‡&öw&W72æ6—FF–öä6÷VçB’ÇÂ’²"Š]ŠÝŠ}˜MŠ’â#°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-Š}˜=Š­˜]˜B"²6ö×ÆWFVD&F6†W2²"˜]˜b"²F÷FÄ&F6†W2²"Šý˜‹Š}Š¢#°¢ÒVÇ6R–b‡&öw&W72ç7FvRÓÓÒ&6ö×ÆWFR"’°¢F—FÆRÒ-Š}˜=Š­˜]˜BŠ}˜MŠ­ŠÝ˜M˜­˜BŠŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢#°¢FWF–ÂÒ-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜B"²æ÷FT6÷VçB²"ŠÝŠ}‹M˜­Š’˜˜¢"²F÷FÄ&F6†W2°¢"Šý˜‹Š}Š¢â˜­ŠÍ‹˜¢Š}˜MŠ-˜bŠ­Šý˜-˜­˜"˜]˜Š}‹m‹’Š}˜MŠ]ŠÝŠ}˜MŠ}Š¢â#°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠý˜‹Š}Š­‰²ŠÍŠ}‹˜ÒŠ­Šý˜-˜­˜"Š}˜MŠ]ŠÝŠ}˜MŠ}Š¢âââ#°¢ÒVÇ6R°¢FWF–ÂÒ-Š­˜}˜­ŠmŠ’"²æ÷FT6÷VçB²"ŠÝŠ}‹M˜­Š’˜Š­˜-‹=˜­˜]˜}ŠrŠ]˜M˜’Šý˜‹Š}Š¢˜]˜mŠ}‹=ŠŠ’˜M˜MŠ­ŠÝ˜M˜­˜Bâ#°¢Ð ¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢F—FÆRÀ¢FWF–Ã¢FWF–ÂÀ¢W&6VçC¢&öw&W72çW&6VçBÀ¢6ö×ÆWFVDæ÷FW3¢6ö×ÆWFVDæ÷FW2À¢F÷FÄæ÷FW3¢æ÷FT6÷VçBÀ¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVD&F6†W2À¢F÷FÄ&F6†W3¢F÷FÄ&F6†W0¢Ò“°¢Ð¢ÒÀ¢°¢FDÖ—76–ætWF†÷'3¢6—FF–öå7G–ÆRæFDÖ—76–ætWF†÷'2ÓÓÒG'VP¢Ð¢“° ¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-˜‹]˜B‹Šý™Š}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜­‰²ŠÍŠ}‹˜ÒŠ­Šý˜-˜­˜"Š}˜MŠ]ŠÝŠ}˜MŠ}Š¢âââ#°¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-Š­Šý˜-˜­˜"Š}˜MŠ]ŠÝŠ}˜MŠ}Š¢Š}˜M˜]‹=Š­Ší‹ŠÍŠ’"À¢FWF–Ã¢-‹Š}Šò‹ŠòŠ}˜M˜m˜]˜‹ŠÂŠ˜mŠÍŠ}ŠÒâ˜­ŠÍ‹˜¢Š}˜MŠ-˜bŠ}˜MŠ­ŠÝ˜-˜"˜]˜bŠ=˜b˜=˜BŠ]ŠÝŠ}˜MŠ’Š­‹}Š}Š˜"˜m‹]˜½ŠrŠÝ˜-˜­˜-˜­˜½ŠrŠýŠ}Ší˜BŠ}˜MŠÝŠ}‹M˜­Š’˜-Š˜BŠ˜mŠ}ŠŠ}˜M˜]˜-Š­‹ŠÝŠ}Š¢â"À¢W&6VçC¢s‚À¢6ö×ÆWFVDæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢F÷FÄæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢6ö×ÆWFVD&F6†W3¢•&W7VÇBæ&F6„6÷VçBÀ¢F÷FÄ&F6†W3¢•&W7VÇBæ&F6„6÷Vç@¢Ò“° ¢6öç7B6—FF–öäVæv–æRÒv–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æS°¢–b‚6—FF–öäVæv–æRÇÂG—Vöb6—FF–öäVæv–æRæf–æEfÆ–FFVE6÷W&6U7âÓÒ&gVæ7F–öâ"’°¢F‡&÷ræWrW'&÷"‚-Š=ŠýŠ}Š’Š}˜MŠ­ŠÝ˜-˜"˜]˜b˜m‹}Š}˜"Š}˜MŠ­˜Š½˜­˜"‹­˜­‹˜]Š­Š}ŠÝŠ’â"“°¢Ð ¢6öç7Bw&÷WVD6—FF–öç2Ò6—FF–öåv÷&¶fÆ÷ræ'V–ÆEVæ–f–VD6—FF–öå&VfW&Væ6W2€¢•&W7VÇBæ6—FF–öç2À¢6—FF–öäÖFW&–Ç2À¢gVæ7F–öâ†÷&–v–æÅFW‡BÂ6æF–FFUFW‡B’°¢&WGW&â6—FF–öäVæv–æRæf–æEfÆ–FFVE6÷W&6U7â€¢÷&–v–æÅFW‡BÀ¢6æF–FFUFW‡@¢“°¢Ð¢“° ¢–b‚w&÷WVD6—FF–öç2ç&VfW&Væ6W2æÆVæwF‚’°¢F‡&÷ræWrW'&÷"‚-˜M˜R˜­˜ý‹Š½‹‹˜M˜’Š]ŠÝŠ}˜MŠ}Š¢ŠŠ˜M˜­˜‹­‹Š}˜˜­Š’˜]ŠM˜=ŠýŠ’Š}˜MŠÝŠý˜ŠòŠýŠ}Ší˜BŠ}˜MŠÝ˜Š}‹M˜¢â"“°¢Ð ¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-Š}ŠÍŠ­Š}‹"Š}˜MŠ­Šý˜-˜­˜-‰²ŠÍŠ}‹˜ÒŠ˜mŠ}Š˜]˜-Š­‹ŠÝŠ}Š¢Š}˜MŠ­˜ŠÝ˜­Šòâââ#°¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-Š}ŠÍŠ­Š}‹"Š}˜MŠ­ŠÝ˜-˜"˜]˜b˜]˜Š}‹m‹’Š}˜MŠ]ŠÝŠ}˜MŠ}Š¢"À¢FWF–Ã¢-Š­˜RŠ}˜MŠ­ŠÝ˜-˜"˜]˜b"²w&÷WVD6—FF–öç2ç&VfW&Væ6W2æÆVæwF‚°¢"˜]‹ŠÍ‹˜½Š}ˆÂ˜Š}‹=Š­Š‹Š}Šò"²w&÷WVD6—FF–öç2ç6¶—VD6÷VçB°¢"Š]ŠÝŠ}˜MŠ’˜M˜R˜­Š½ŠŠ¢˜]˜‹m‹˜}ŠrŠŠý˜-Š’â˜­ŠÍ‹˜¢Š­ŠÍ˜}˜­‹"‹]˜­‹¢Š}˜MŠ­˜ŠÝ˜­Šò˜M˜MŠÝ˜Š}‹M˜¢â"À¢W&6VçC¢ƒBÀ¢6ö×ÆWFVDæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢F÷FÄæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢6ö×ÆWFVD&F6†W3¢•&W7VÇBæ&F6„6÷VçBÀ¢F÷FÄ&F6†W3¢•&W7VÇBæ&F6„6÷Vç@¢Ò“°¢6öç7B6—FF–öäÖÒ'V–ÆEVæ–f–VDfö÷Fæ÷FTÖ†w&÷WVD6—FF–öç2ç&VfW&Væ6W2“°¢6öç7B7VvvW7F–öç2Òv—Bv—F„6—FF–öä÷W&F–öåF–ÖV÷WB€¢'V–ÆDfö÷Fæ÷FU7VvvW7F–öç2€¢6—FF–öäÖÀ¢6—FF–öå7G–ÆRæFDÖ—76–ætWF†÷'2ÓÓÒG'VRÀ¢gVæ7F–öâ‡&öw&W72’°¢6öç7B6÷W&6TÆ&VÂÒ&öw&W72ç6÷W&6RÓÓÒ&VæFæ÷FR"ò-Š}˜MŠíŠ­Š}˜]˜­Š’"¢-Š}˜M‹=˜˜M˜­Š’#°¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-Š˜mŠ}Š˜]˜-Š­‹ŠÝŠ}Š¢Š­˜ŠÝ˜­ŠòŠ}˜MŠ­˜Š½˜­˜-Š}Š¢"À¢FWF–Ã¢-Š­ŠÍ‹˜¢˜]‹Š}ŠÍ‹Š’Š}˜MŠÝŠ}‹M˜­Š’"²&öw&W72ææ÷FTçVÖ&W"²"˜]˜bŠ}˜MŠÝ˜Š}‹M˜¢"°¢6÷W&6TÆ&VÂ²"‚"²&öw&W72æ6ö×ÆWFVDæ÷FW2²"˜]˜b"°¢&öw&W72çF÷FÄæ÷FW2²"Š]ŠÍ˜]Š}˜M˜½Šr’â"À¢W&6VçC¢&öw&W72çW&6VçBÀ¢6ö×ÆWFVDæ÷FW3¢&öw&W72æ6ö×ÆWFVDæ÷FW2À¢F÷FÄæ÷FW3¢&öw&W72çF÷FÄæ÷FW2À¢6ö×ÆWFVD&F6†W3¢•&W7VÇBæ&F6„6÷VçBÀ¢F÷FÄ&F6†W3¢•&W7VÇBæ&F6„6÷Vç@¢Ò“°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-Š]‹ŠýŠ}ŠòŠ}˜M˜]˜-Š­‹ŠÝŠ}Š£¢"°¢&öw&W72æ6ö×ÆWFVDæ÷FW2²"ò"²&öw&W72çF÷FÄæ÷FW3°¢Ð¢’À¢-Š˜mŠ}Š˜]˜-Š­‹ŠÝŠ}Š¢Š­˜ŠÝ˜­ŠòŠ}˜MŠ­˜Š½˜­˜-Š}Š¢ ¢“° ¢–b‚7VvvW7F–öç2æÆVæwF‚’°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-˜M˜RŠ­‹˜}‹Š­˜Š½˜­˜-Š}Š¢˜-Š}Š˜MŠ’˜M˜MŠ­‹}Š˜­˜"#°¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-Š}˜=Š­˜]˜BŠ}˜MŠ­ŠÝ˜M˜­˜BŠý˜˜b˜]˜-Š­‹ŠÝŠ}Š¢˜-Š}Š˜MŠ’˜M˜MŠ­‹}Š˜­˜""À¢FWF–Ã¢-Š}˜=Š­˜]˜MŠ¢˜-‹Š}ŠŠ’Š}˜MŠÝ˜Š}‹M˜¢˜Š}˜MŠ­ŠÝ˜M˜­˜B˜Š}˜MŠ­Šý˜-˜­˜-ˆÂ˜M˜=˜b˜M˜RŠ­˜ý˜mŠ­ŠÂŠ}˜MŠ˜­Š}˜mŠ}Š¢Š]ŠÝŠ}˜MŠ}Š¢˜­˜]˜=˜bŠ­‹}Š˜­˜-˜}ŠrŠŠ=˜]Š}˜bâ"À¢W&6VçC¢À¢7FFS¢'7V66W72"À¢6ö×ÆWFVDæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢F÷FÄæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢6ö×ÆWFVD&F6†W3¢•&W7VÇBæ&F6„6÷VçBÀ¢F÷FÄ&F6†W3¢•&W7VÇBæ&F6„6÷Vç@¢Ò“°¢–b‡7FGW46öçF–æW"’°¢7FGW46öçF–æW"æ–ææW$…DÔÂ³Ð¢sÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×&W7VÇB#ãÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×7FGW2#í˜M˜RŠ­˜ý˜mŠ­ŠÂŠ}˜MŠÝ˜Š}‹M˜¢˜]˜-Š­‹ŠÝŠ}Š¢˜-Š}Š˜MŠ’˜M˜MŠ­‹}Š˜­˜"ãÂöF—cãÂöF—câs°¢Ð¢&WGW&ã°¢Ð ¢6öç7B7VvvW7F–öä…DÔÂÒ7VvvW7F–öç2æÖ†gVæ7F–öâ†—FVÒ’°¢6öç7B7VvvW7FVEFW‡G2Ò'&’æ—4'&’†—FVÒç7VvvW7FVEFW‡G2¢ò—FVÒç7VvvW7FVEFW‡G0¢¢†—FVÒç7VvvW7FVEFW‡Bò¶—FVÒç7VvvW7FVEFW‡EÒ¢µÒ“° ¢–b‚7VvvW7FVEFW‡G2æÆVæwF‚’&WGW&â"#° ¢6öç7B7VvvW7FVE&VfW&Væ6W4…DÔÂÒ7VvvW7FVEFW‡G2æÖ†gVæ7F–öâ‡7VvvW7FVEFW‡B’°¢&WGW&â ¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâ×&VfW&Væ6R#à¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâÖ'&÷r#î(iÂöF—cà¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâÖæWr#âG¶W66U&VfW&Væ6T…DÔÂ‡7VvvW7FVEFW‡B—ÓÂöF—cà¢ÂöF—cà¢°¢Ò’æ¦ö–â‚""“° ¢&WGW&â ¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâÖ—FVÒ#à¢Ç7â6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâÖçVÖ&W"#âG¶—FVÒææ÷FTçVÖ&W'ÓÂ÷7ãà¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâÖ6öçFVçB#à¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâÖ÷&–v–æÂ#âG¶W66U&VfW&Væ6T…DÔÂ†—FVÒæ÷&–v–æÅFW‡B—ÓÂöF—cà¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öâ×&VfW&Væ6W2#âG·7VvvW7FVE&VfW&Væ6W4…DÔÇÓÂöF—cà¢ÂöF—cà¢ÂöF—cà¢°¢Ò’æ¦ö–â‚""“° ¢–b‡7VvvW7F–öç46öçF–æW"’°¢7VvvW7F–öç46öçF–æW"æ–ææW$…DÔÂÒ ¢ÆF—b6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öç2×&W7VÇB#à¢ÆF—`¢6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öç2×F—FÆR&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ†VFW" ¢FF×&VfW&Væ6RÖ6öÆÆ6R×FövvÆP¢FF×&VfW&Væ6RÖ6öÆÆ6R×F&vWCÒ&fö÷Fæ÷FR×7VvvW7F–öç2Ö6öçFVçB#à¢Ç7ãíŠ}˜MŠ­˜Š½˜­˜-Š}Š¢Š}˜M˜]˜-Š­‹ŠÝŠ’Ç7G&öæsâG·7VvvW7F–öç2æf–ÇFW"†gVæ7F–öâ†—FVÒ’²&WGW&â—FVÒç&VfW&Væ6S²Ò’æÆVæwF‡ÓÂ÷7G&öæsãÂ÷7ãà¢Ç7â6Æ73Ò'&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ'&÷r#î)kãÂ÷7ãà¢ÂöF—cà¢ÆF—`¢–CÒ&fö÷Fæ÷FR×7VvvW7F–öç2Ö6öçFVçB ¢6Æ73Ò&fö÷Fæ÷FR×7VvvW7F–öç2ÖÆ—7B&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ6öçFVçB#à¢G·7VvvW7F–öä…DÔÇÐ¢ÂöF—cà¢G·7VvvW7F–öç2ç6öÖR†gVæ7F–öâ†—FVÒ’²&WGW&â—FVÒç&VfW&Væ6S²Ò’ò ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢–CÒ&Ç’Öfö÷Fæ÷FR×7VvvW7F–öç2Ö'Fâ ¢6Æ73Ò&Ç’Öfö÷Fæ÷FR×7VvvW7F–öç2Ö'Fâ#à¢Š­‹}Š˜­˜"Š}˜MŠ­˜Š½˜­˜"‹˜M˜’Š}˜MŠÝ˜Š}‹M˜ ¢Âö'WGFöãà¢¢"'Ð¢ÂöF—cà¢° ¢6öç7BÇ”'WGFöâÒFö7VÖVçBævWDVÆVÖVçD'”–B‚&Ç’Öfö÷Fæ÷FR×7VvvW7F–öç2Ö'Fâ"“°¢–b†Ç”'WGFöâ’°¢6öç7B7F–öäFö6²Ð¢&VfW&Væ6W56÷W&6Uv÷&·76RçVW'•6VÆV7F÷"‚"7&VfW&Væ6RÖ÷W&F–öâÖFö6²"“° ¢–b†7F–öäFö6²’°¢7F–öäFö6²æVæD6†–ÆB†Ç”'WGFöâ“° ¢6öç7BFö6µ6†VÆÂÒ7F–öäFö6²ç&VçDVÆVÖVçC°¢–b†Fö6µ6†VÆÂbbG—VöbFö6µ6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²ÓÓÒ&gVæ7F–öâ"’°¢Fö6µ6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²‚“°¢Ð¢Ð ¢Ç”'WGFöâæöæ6Æ–6²Ò7–æ2gVæ7F–öâ‚’°¢Ç”'WGFöâæF—6&ÆVBÒG'VS°¢Ç”'WGFöâçFW‡D6öçFVçBÒ-ŠÍŠ}‹˜ÒŠ­‹}Š˜­˜"Š}˜MŠ­˜Š½˜­˜"âââ#°¢G'’°¢6öç7B&W7VÇBÒv—BÇ”fö÷Fæ÷FU7VvvW7F–öç2‡7VvvW7F–öç2“°¢Ç”'WGFöâçFW‡D6öçFVçBÒ&W7VÇBç6¶—VBâ ¢ò)É2‹}˜ýŠ™˜"Š}˜MŠ­˜Š½˜­˜"‹˜M˜’G·&W7VÇBæÆ–VGÝˆÂ˜Š­‹‹™‹Š­‹}Š˜­˜"G·&W7VÇBç6¶—VGÖ ¢¢)É2Š­˜RŠ­‹}Š˜­˜"Š}˜MŠ­˜Š½˜­˜"‚G·&W7VÇBæÆ–VGÒ–°¢Ò6F6‚†W'&÷"’°¢6öç6öÆRæW'&÷"‚-˜‹M˜BŠ­‹}Š˜­˜"Š}˜MŠ­˜Š½˜­˜"‹˜M˜’Š}˜MŠÝ˜Š}‹M˜£¢"ÂW'&÷"“°¢Ç”'WGFöâæF—6&ÆVBÒfÇ6S°¢Ç”'WGFöâçFW‡D6öçFVçBÒ-Š­‹}Š˜­˜"Š}˜MŠ­˜Š½˜­˜"‹˜M˜’Š}˜MŠÝ˜Š}‹M˜¢#°¢F‡&÷rW'&÷#°¢Ð¢Ó°¢Ð¢Ð ¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢˜Š­ŠÍ˜}˜­‹"Š}˜M˜]˜-Š­‹ŠÝŠ}Š¢"À¢FWF–Ã¢-Š}˜=Š­˜]˜MŠ¢ŠÍ˜]˜­‹’Š}˜M˜]‹Š}ŠÝ˜BŠ˜mŠÍŠ}ŠÒâ‹Š}ŠÍ‹’Š}˜M˜]˜-Š­‹ŠÝŠ}Š¢Š=Šý˜mŠ}˜}ˆÂ˜˜M˜b˜­˜ý‹­˜­™‹Š}˜M˜]‹=Š­˜mŠòŠ]˜MŠrŠ‹ŠòŠ}˜M‹m‹­‹r‹˜M˜’‹-‹Š}˜MŠ­‹}Š˜­˜"â"À¢W&6VçC¢À¢7FFS¢'7V66W72"À¢6ö×ÆWFVDæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢F÷FÄæ÷FW3¢•&W7VÇBææ÷FT6÷VçBÀ¢6ö×ÆWFVD&F6†W3¢•&W7VÇBæ&F6„6÷VçBÀ¢F÷FÄ&F6†W3¢•&W7VÇBæ&F6„6÷Vç@¢Ò“°¢–b‡7FGW46öçF–æW"’°¢7FGW46öçF–æW"æ–ææW$…DÔÂ³Ò ¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×&W7VÇB#à¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×7FGW27V66W72#à¢)É2Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢Š‹]˜‹Š’˜]‹=Š­˜-˜MŠ¢ÂöF—cà¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2Ö–æfò#à¢Š}˜MŠÝ˜Š}‹M˜¢Š}˜M˜]˜ŠÝ˜‹]Š“¢Ç7G&öæsâG¶•&W7VÇBææ÷FT6÷VçGÓÂ÷7G&öæsà¢+rŠý˜‹Š}Š¢Š}˜MŠ­ŠÝ˜M˜­˜C¢Ç7G&öæsâG¶•&W7VÇBæ&F6„6÷VçGÓÂ÷7G&öæsà¢+rŠ}˜MŠ]ŠÝŠ}˜MŠ}Š¢Š}˜M˜]‹Š­˜]ŠýŠ’Š}˜MŠÝŠý˜Šó¢Ç7G&öæsâG·7VvvW7F–öç2ç&VGV6R†gVæ7F–öâ‡F÷FÂÂ—FVÒ’²&WGW&âF÷FÂ²„'&’æ—4'&’†—FVÒç7VvvW7FVEFW‡G2’ò—FVÒç7VvvW7FVEFW‡G2æÆVæwF‚¢“²ÒÂ—ÓÂ÷7G&öæsà¢+rŠ]ŠÝŠ}˜MŠ}Š¢˜]‹=Š­Š‹ŠýŠ’˜M‹Šý˜RŠ½Š˜Š¢˜m‹}Š}˜-˜}Šs¢Ç7G&öæsâG¶w&÷WVD6—FF–öç2ç6¶—VD6÷VçGÓÂ÷7G&öæsà¢ÂöF—cà¢ÂöF—cà¢°¢Ð ¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ.)É2Š}˜=Š­˜]˜BŠ­˜ŠÝ˜­ŠòŠ}˜MŠ­˜Š½˜­˜-Š}Š¢#°¢Ò6F6‚†W'&÷"’°¢6öç6öÆRæW'&÷"‚-˜‹M˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢Š}˜M˜]‹=Š­˜-˜C¢"ÂW'&÷"“°¢æÇ—¦T6—FF–öç4'FâçFW‡D6öçFVçBÒ-Š­ŠÝ˜M˜­˜B˜Š­˜ŠÝ˜­ŠòŠ}˜MŠ­˜Š½˜­˜-Š}Š¢#°¢WFFT6—FF–öå&öw&W72‡°¢F—FÆS¢-Š­˜˜-˜Š­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢"À¢FWF–Ã¢7G&–ær†W'&÷"bbW'&÷"æÖW76vRÇÂ-ŠÝŠýŠ²Ší‹}Š2‹­˜­‹˜]‹‹˜˜â"’À¢W&6VçC¢À¢7FFS¢&W'&÷" ¢Ò“°¢–b‡7FGW46öçF–æW"’°¢7FGW46öçF–æW"æ–ææW$…DÔÂ³Ò ¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×&W7VÇB#à¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×7FGW2W'&÷"#î)ªŠ­‹‹‹Š­ŠÝ˜M˜­˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š£ÂöF—cà¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2Ö–æfò#âG¶W66U&VfW&Væ6T…DÔÂ…7G&–ær†W'&÷"bbW'&÷"æÖW76vRÇÂ-ŠÝŠýŠ²Ší‹}Š2‹­˜­‹˜]‹‹˜˜â"’—ÓÂöF—cà¢ÂöF—cà¢°¢Ð¢Òf–æÆÇ’°¢æÇ—¦T6—FF–öç4'FâæF—6&ÆVBÒfÇ6S°¢Ð¢Ó°¢Ð ¢6öç7B&VfW&Væ6T÷&FW%6VÆV7BÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'&VfW&Væ6RÖ÷&FW"×6VÆV7B"“° ¢6öç7B&VfW&Væ6Tf÷&ÖE6VÆV7BÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'&VfW&Væ6RÖf÷&ÖB×6VÆV7B"“° ¢6öç7B&VfW&Væ6TFDÖ—76–ætWF†÷'2Ð¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'&VfW&Væ6RÖFBÖÖ—76–ærÖWF†÷'2"“° ¢6öç7B6—FF–öäf—'7DÖVçF–öâÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚&6—FF–öâÖf—'7BÖÖVçF–öâ"“° ¢–b‡&VfW&Væ6T÷&FW%6VÆV7B’°¢&VfW&Væ6T÷&FW%6VÆV7BçfÇVRÒ&VfW&Væ6U7G–ÆRæ÷&FW#°¢&VfW&Væ6T÷&FW%6VÆV7Bæöæ6†ævRÒgVæ7F–öâ‚’°¢&VfW&Væ6U7G–ÆRæ÷&FW"ÒF†—2çfÇVS°¢6fT&–&Æ–öw&‡•6WGF–æw2‚“°¢Ó°¢Ð ¢–b‡&VfW&Væ6Tf÷&ÖE6VÆV7B’°¢&VfW&Væ6Tf÷&ÖE6VÆV7BçfÇVRÐ¢&VfW&Væ6U7G–ÆRæf÷&ÖBÓÓÒ'F—FÆRÖWF†÷""ÇÀ¢&VfW&Væ6U7G–ÆRæf÷&ÖBÓÓÒ'&VfW&Væ6RÖöæÇ’ ¢ò&VfW&Væ6U7G–ÆRæf÷&Ö@¢¢&WF†÷"×F—FÆR#° ¢&VfW&Væ6Tf÷&ÖE6VÆV7Bæöæ6†ævRÒgVæ7F–öâ‚’°¢&VfW&Væ6U7G–ÆRæf÷&ÖBÒF†—2çfÇVS° ¢–b†6—FF–öå7G–ÆRæf÷&ÖBÓÒ'F—FÆRÖWF†÷"Öf—'7B"’°¢6—FF–öå7G–ÆRæf÷&ÖBÒF†—2çfÇVS°¢Ð ¢6fT&–&Æ–öw&‡•6WGF–æw2‚“°¢6fT6—FF–öå6WGF–æw2‚“°¢Ó°¢Ð ¢–b‡&VfW&Væ6TFDÖ—76–ætWF†÷'2’°¢&VfW&Væ6TFDÖ—76–ætWF†÷'2æ6†V6¶VBÐ¢&VfW&Væ6U7G–ÆRæFDÖ—76–ætWF†÷'2ÓÓÒG'VS° ¢&VfW&Væ6TFDÖ—76–ætWF†÷'2æöæ6†ævRÒgVæ7F–öâ‚’°¢&VfW&Væ6U7G–ÆRæFDÖ—76–ætWF†÷'2ÒF†—2æ6†V6¶VC°¢6—FF–öå7G–ÆRæFDÖ—76–ætWF†÷'2ÒF†—2æ6†V6¶VC°¢6fT&–&Æ–öw&‡•6WGF–æw2‚“°¢6fT6—FF–öå6WGF–æw2‚“° ¢6öç7BWF†÷$æ÷F–6RÐ¢&VfW&Væ6W56÷W&6Uv÷&·76RçVW'•6VÆV7F÷"‚"7&VfW&Væ6RÖWF†÷"Öæ÷F–6R"“° ¢–b†WF†÷$æ÷F–6R’°¢–b‡F†—2æ6†V6¶VB’°¢WF†÷$æ÷F–6RçFW‡D6öçFVçBÐ¢-Š­˜mŠ˜­˜s¢Š}˜MŠ}‹=Š­˜-‹]Š}ŠŠ}˜-Š­‹Š}ŠÒŠ-˜M˜­‰²Š­ŠÝ˜-˜"˜]˜b‹]ŠÝŠ’Š}‹=˜RŠ}˜M˜]ŠM˜M˜˜-Š˜BŠ}‹Š­˜]Š}ŠòŠ}˜M˜mŠ­˜­ŠÍŠ’â#°¢WF†÷$æ÷F–6Ræ†–FFVâÒfÇ6S°¢WF†÷$æ÷F–6Ræ6Æ74Æ—7BæFB‚&—2×f—6–&ÆR"“° ¢–b†WF†÷$æ÷F–6Ræ†–FUF–ÖW"’°¢6ÆV%F–ÖV÷WB†WF†÷$æ÷F–6Ræ†–FUF–ÖW"“°¢Ð ¢WF†÷$æ÷F–6Ræ†–FUF–ÖW"Ò6WEF–ÖV÷WB†gVæ7F–öâ‚’°¢WF†÷$æ÷F–6Ræ6Æ74Æ—7Bç&VÖ÷fR‚&—2×f—6–&ÆR"“°¢WF†÷$æ÷F–6Ræ†–FFVâÒG'VS°¢ÒÂCƒ“°¢ÒVÇ6R°¢WF†÷$æ÷F–6Ræ6Æ74Æ—7Bç&VÖ÷fR‚&—2×f—6–&ÆR"“°¢WF†÷$æ÷F–6Ræ†–FFVâÒG'VS° ¢–b†WF†÷$æ÷F–6Ræ†–FUF–ÖW"’°¢6ÆV%F–ÖV÷WB†WF†÷$æ÷F–6Ræ†–FUF–ÖW"“°¢WF†÷$æ÷F–6Ræ†–FUF–ÖW"ÒçVÆÃ°¢Ð¢Ð¢Ð¢Ó°¢Ð ¢–b†6—FF–öäf—'7DÖVçF–öâ’°¢6—FF–öäf—'7DÖVçF–öâæ6†V6¶VBÐ¢6—FF–öå7G–ÆRæf÷&ÖBÓÓÒ'F—FÆRÖWF†÷"Öf—'7B#° ¢6—FF–öäf—'7DÖVçF–öâæöæ6†ævRÒgVæ7F–öâ‚’°¢6—FF–öå7G–ÆRæf÷&ÖBÒF†—2æ6†V6¶V@¢ò'F—FÆRÖWF†÷"Öf—'7B ¢¢&VfW&Væ6U7G–ÆRæf÷&ÖC° ¢6fT6—FF–öå6WGF–æw2‚“°¢Ó°¢Ð ¢6öç7B÷W&F–öå6†VÆÂÐ¢&VfW&Væ6W56÷W&6Uv÷&·76RçVW'•6VÆV7F÷"‚"ç&VfW&Væ6RÖ÷W&F–öâ×6†VÆÂ"“° ¢–b†÷W&F–öå6†VÆÂ’°¢6öç7B÷W&F–öä†–çBÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"7&VfW&Væ6RÖ÷W&F–öâÖ†–çB"“° ¢ÆWB÷W&F–öä†–çEF–ÖW"ÒçVÆÃ° ¢6öç7B6†÷t÷W&F–öä†–çBÒgVæ7F–öâ†ÖW76vR’°¢–b‚÷W&F–öä†–çB’&WGW&ã° ¢÷W&F–öä†–çBçFW‡D6öçFVçBÒÖW76vS°¢÷W&F–öä†–çBæ†–FFVâÒfÇ6S°¢÷W&F–öä†–çBæ6Æ74Æ—7BæFB‚&—2×f—6–&ÆR"“° ¢–b†÷W&F–öä†–çEF–ÖW"’°¢6ÆV%F–ÖV÷WB†÷W&F–öä†–çEF–ÖW"“°¢Ð ¢÷W&F–öä†–çEF–ÖW"Ò6WEF–ÖV÷WB†gVæ7F–öâ‚’°¢÷W&F–öä†–çBæ6Æ74Æ—7Bç&VÖ÷fR‚&—2×f—6–&ÆR"“°¢÷W&F–öä†–çBæ†–FFVâÒG'VS°¢÷W&F–öä†–çEF–ÖW"ÒçVÆÃ°¢ÒÂ3c“°¢Ó° ¢6öç7B&–&Æ–öw&‡”÷F–öâÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚u¶FF×&VfW&Væ6RÖ÷W&F–öãÒ&&–&Æ–öw&‡’%Òr“° ¢6öç7B6—FF–öç4÷F–öâÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚u¶FF×&VfW&Væ6RÖ÷W&F–öãÒ&6—FF–öç2%Òr“° ¢6öç7B&–&Æ–öw&‡•æVÂÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"6&–&Æ–öw&‡’Ö÷W&F–öâ×æVÂ"“° ¢6öç7B6—FF–öç5æVÂÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"66—FF–öâÖ÷W&F–öâ×æVÂ"“° ¢6öç7BæÇ—¦T&–&Æ–öw&‡”'WGFöâÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"6æÇ—¦R×&VfW&Væ6W2Ö'Fâ"“° ¢6öç7B6ö×&T&–&Æ–öw&‡”'WGFöâÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"66ö×&R×&VfW&Væ6W2Ö'Fâ"“° ¢6öç7B'V–ÆD&–&Æ–öw&‡”'WGFöâÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"6'V–ÆBÖ&–&Æ–öw&‡’Ö'Fâ"“° ¢6öç7BæÇ—¦T6—FF–öç4'WGFöâÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"6æÇ—¦RÖ6—FF–öç2Ö'Fâ"“° ¢÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²ÒgVæ7F–öâ‚’°¢6öç7B&–&Æ–öw&‡”7F—fRÐ¢÷W&F–öå6†VÆÂæFF6WBæ7F—fT÷W&F–öâÓÒ&6—FF–öç2#° ¢6öç7B&VfW&Væ6W4æÇ—¦VBÐ¢÷W&F–öå6†VÆÂæFF6WBç&VfW&Væ6W4æÇ—¦VBÓÓÒ'G'VR#° ¢6öç7B&–&Æ–öw&‡”6ö×&VBÐ¢÷W&F–öå6†VÆÂæFF6WBæ&–&Æ–öw&‡”6ö×&VBÓÓÒ'G'VR#° ¢6öç7BÇ”'WGFöâÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"6Ç’Öfö÷Fæ÷FR×7VvvW7F–öç2Ö'Fâ"“° ¢–b†æÇ—¦T&–&Æ–öw&‡”'WGFöâ’°¢æÇ—¦T&–&Æ–öw&‡”'WGFöâæ†–FFVâÐ¢&–&Æ–öw&‡”7F—fRÇÂ&VfW&Væ6W4æÇ—¦VC°¢Ð ¢–b†6ö×&T&–&Æ–öw&‡”'WGFöâ’°¢6ö×&T&–&Æ–öw&‡”'WGFöâæ†–FFVâÐ¢&–&Æ–öw&‡”7F—fRÇÀ¢&VfW&Væ6W4æÇ—¦VBÇÀ¢&–&Æ–öw&‡”6ö×&VC°¢Ð ¢–b†'V–ÆD&–&Æ–öw&‡”'WGFöâ’°¢'V–ÆD&–&Æ–öw&‡”'WGFöâæ†–FFVâÐ¢&–&Æ–öw&‡”7F—fRÇÂ&–&Æ–öw&‡”6ö×&VC°¢Ð ¢–b†æÇ—¦T6—FF–öç4'WGFöâ’°¢æÇ—¦T6—FF–öç4'WGFöâæ†–FFVâÐ¢&–&Æ–öw&‡”7F—fRÇÂ&ööÆVâ†Ç”'WGFöâ“°¢Ð ¢–b†Ç”'WGFöâ’°¢Ç”'WGFöâæ†–FFVâÒ&–&Æ–öw&‡”7F—fS°¢Ð ¢6öç7B÷&FW%6WGF–ærÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"æ&–&Æ–öw&‡’ÖöæÇ’×6WGF–ær"“° ¢–b†÷&FW%6WGF–ær’°¢÷&FW%6WGF–æræ†–FFVâÒ&–&Æ–öw&‡”7F—fS°¢Ð ¢6öç7B6—FF–öå6WGF–ærÐ¢÷W&F–öå6†VÆÂçVW'•6VÆV7F÷"‚"æ6—FF–öâÖöæÇ’×6WGF–ær"“° ¢–b†6—FF–öå6WGF–ær’°¢6—FF–öå6WGF–æræ†–FFVâÒ&–&Æ–öw&‡”7F—fS°¢Ð¢Ó° ¢6öç7B6WD7F—fT÷W&F–öâÒgVæ7F–öâ†÷W&F–öâ’°¢6öç7B6—FF–öç47F—fRÒ÷W&F–öâÓÓÒ&6—FF–öç2#° ¢÷W&F–öå6†VÆÂæFF6WBæ7F—fT÷W&F–öâÐ¢6—FF–öç47F—fRò&6—FF–öç2"¢&&–&Æ–öw&‡’#° ¢–b†&–&Æ–öw&‡”÷F–öâ’°¢6öç7B7F—fRÒ6—FF–öç47F—fS°¢&–&Æ–öw&‡”÷F–öâæ6Æ74Æ—7BçFövvÆR‚&—2Ö7F—fR"Â7F—fR“°¢&–&Æ–öw&‡”÷F–öâç6WDGG&–'WFR‚&&–×&W76VB"Â7G&–ær†7F—fR’“°¢Ð ¢–b†6—FF–öç4÷F–öâ’°¢6—FF–öç4÷F–öâæ6Æ74Æ—7BçFövvÆR‚&—2Ö7F—fR"Â6—FF–öç47F—fR“°¢6—FF–öç4÷F–öâç6WDGG&–'WFR‚&&–×&W76VB"Â7G&–ær†6—FF–öç47F—fR’“°¢Ð ¢–b†&–&Æ–öw&‡•æVÂ’°¢&–&Æ–öw&‡•æVÂæ6Æ74Æ—7BçFövvÆR‚&—2Ö7F—fR"Â6—FF–öç47F—fR“°¢Ð ¢–b†6—FF–öç5æVÂ’°¢6—FF–öç5æVÂæ6Æ74Æ—7BçFövvÆR‚&—2Ö7F—fR"Â6—FF–öç47F—fR“°¢Ð ¢÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²‚“°¢Ó° ¢–b†&–&Æ–öw&‡”÷F–öâ’°¢&–&Æ–öw&‡”÷F–öâæöæ6Æ–6²ÒgVæ7F–öâ‚’°¢6WD7F—fT÷W&F–öâ‚&&–&Æ–öw&‡’"“°¢6†÷t÷W&F–öä†–çB€¢-Š}‹=Š­Ší‹Š}ŠÂŠ}˜M˜]‹Š}ŠÍ‹’˜Š­˜ŠÝ˜­Šý˜}Šr˜˜]˜-Š}‹˜mŠ­˜}ŠrŠŠ}˜M˜-Š}Šm˜]Š’Š}˜M˜]˜ŠÍ˜ŠýŠ’â ¢“°¢Ó°¢Ð ¢–b†6—FF–öç4÷F–öâ’°¢6—FF–öç4÷F–öâæöæ6Æ–6²ÒgVæ7F–öâ‚’°¢6WD7F—fT÷W&F–öâ‚&6—FF–öç2"“°¢6†÷t÷W&F–öä†–çB€¢-Š­ŠÝ˜M˜­˜BŠ}˜MŠ]ŠÝŠ}˜MŠ}Š¢˜˜¢Š}˜MŠÝ˜Š}‹M˜­ˆÂŠ½˜RŠ}˜-Š­‹Š}ŠÒŠ­˜ŠÝ˜­Šý˜}Šr˜M˜]‹Š}ŠÍ‹Š­˜}Šrâ ¢“°¢Ó°¢Ð ¢÷W&F–öå6†VÆÂæFF6WBç&VfW&Væ6W4æÇ—¦VBÒ&fÇ6R#°¢÷W&F–öå6†VÆÂæFF6WBæ&–&Æ–öw&‡”6ö×&VBÒ&fÇ6R#°¢÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²‚“°¢Ð ¢6öç7BæÇ—¦U&VfW&Væ6W4'FâÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢&æÇ—¦R×&VfW&Væ6W2Ö'Fâ ¢“° ¢–b€¢æÇ—¦U&VfW&Væ6W4'Fà¢’° ¢&WGW&ã° ¢Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]˜m‹’‹Š‹rŠ}˜MŠÝŠýŠ²Š=˜=Š½‹˜]˜b˜]‹Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢æÇ—¦U&VfW&Væ6W4'Fâæöæ6Æ–6²Ð¢çVÆÃ° ¢  ¢†gVæ7F–öâ&–æE&VfW&Væ6U&W7VÇD6öÆÆ6R‚’° ¢–b€¢&VfW&Væ6W56÷W&6Uv÷&·76RæFF6WBç&VfW&Væ6T6öÆÆ6T&÷VæBÓÓÐ¢'G'VR ¢’°¢&WGW&ã°¢Ð ¢&VfW&Væ6W56÷W&6Uv÷&·76RæFF6WBç&VfW&Væ6T6öÆÆ6T&÷VæBÐ¢'G'VR#° ¢–b€¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢'&VfW&Væ6R×&W7VÇBÖ6öÆÆ6R×7G–ÆW2 ¢¢’° ¢6öç7B7G–ÆRÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB‚'7G–ÆR"“° ¢7G–ÆRæ–BÐ¢'&VfW&Væ6R×&W7VÇBÖ6öÆÆ6R×7G–ÆW2#° ¢7G–ÆRçFW‡D6öçFVçBÒ ¢ç&VfW&Væ6R×&W7VÇBÖ6öçF–æW"°¢Ö&v–â×F÷¢‡ƒ°¢Ð ¢ç&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ†VFW"°¢F—7Æ“¢fÆWƒ°¢Æ–vâÖ—FV×3¢6VçFW#°¢§W7F–g’Ö6öçFVçC¢76RÖ&WGvVVã°¢v¢ƒ°¢7W'6÷#¢ö–çFW#°¢W6W"×6VÆV7C¢æöæS°¢Ð ¢ç&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ†VFW ¢ç&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ'&÷r°¢fÆWƒ¢WFó°¢föçB×6—¦S¢gƒ°¢Æ–æRÖ†V–v‡C¢°¢Ö&v–âÖ–æÆ–æR×7F'C¢‡ƒ°¢Ð ¢ç&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ6öçFVçBæ—2Ö6öÆÆ6VB°¢F—7Æ“¢æöæS°¢Ð ¢ç&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ†VFW#¦†÷fW"°¢÷6—G“¢ãƒƒ°¢Ð¢° ¢Fö7VÖVçBæ†VBæVæD6†–ÆB‡7G–ÆR“°¢Ð ¢&VfW&Væ6W56÷W&6Uv÷&·76RæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ†R’° ¢6öç7B†VFW"Ð¢RçF&vWBæ6Æ÷6W7B€¢%¶FF×&VfW&Væ6RÖ6öÆÆ6R×FövvÆUÒ ¢“° ¢–b€¢†VFW"ÇÀ¢&VfW&Væ6W56÷W&6Uv÷&·76Ræ6öçF–ç2€¢†VFW ¢¢’°¢&WGW&ã°¢Ð ¢6öç7BF&vWD–BÐ¢†VFW"ævWDGG&–'WFR€¢&FF×&VfW&Væ6RÖ6öÆÆ6R×F&vWB ¢“° ¢6öç7B6öçFVçBÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢F&vWD–@¢“° ¢6öç7B'&÷rÐ¢†VFW"çVW'•6VÆV7F÷"€¢"ç&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ'&÷r ¢“° ¢–b‚6öçFVçB’°¢&WGW&ã°¢Ð ¢6öç7B6öÆÆ6VBÐ¢6öçFVçBæ6Æ74Æ—7BçFövvÆR€¢&—2Ö6öÆÆ6VB ¢“° ¢–b†'&÷r’°¢'&÷rçFW‡D6öçFVçBÐ¢6öÆÆ6V@¢ò.)k‚ ¢¢.)kâ#°¢Ð ¢Ð¢“° ¢Ò’‚“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ­˜m˜˜­‹Š}˜MŠ­ŠÝ˜M˜­˜@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢æÇ—¦U&VfW&Væ6W4'Fâæöæ6Æ–6²Ð¢7–æ2gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢ÆFW7EVæ–f–VE&VfW&Væ6W2ÒµÓ°¢ÆFW7D&–&Æ–öw&‡”6ö×&—6öâÒçVÆÃ° ¢–b†÷W&F–öå6†VÆÂ’°¢÷W&F–öå6†VÆÂæFF6WBç&VfW&Væ6W4æÇ—¦VBÒ&fÇ6R#°¢÷W&F–öå6†VÆÂæFF6WBæ&–&Æ–öw&‡”6ö×&VBÒ&fÇ6R#°¢÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²‚“°¢Ð ¢æÇ—¦U&VfW&Væ6W4'FâæF—6&ÆVBÐ¢G'VS° ¢æÇ—¦U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜Ò˜-‹Š}ŠŠ’Š}˜M˜]‹=Š­˜mŠòâââ#° ¢6öç7B&VfW&Væ6W4æÇ—6—46öçF–æW"ÒFö7VÖVçBævWDVÆVÖVçD'”–B€¢'&VfW&Væ6W2ÖæÇ—6—2Ö6öçF–æW" ¢“°¢ÆWB&VfW&Væ6U&öw&W75W&6VçBÒ#°¢ÆWB6ö×ÆWFVE&VfW&Væ6T&F6†W2Ò°¢ÆWB6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2Ò°¢6öç7BWFFU&VfW&Væ6U&öw&W72ÒgVæ7F–öâ†FWF–Ç2’°¢6öç7B&öw&W74FWF–Ç2Òö&¦V7Bæ76–vâ‡·ÒÂFWF–Ç2ÇÂ·Ò“°¢–b‡&öw&W74FWF–Ç2çW&6VçBÓÓÒVæFVf–æVB’°¢&öw&W74FWF–Ç2çW&6VçBÒ&VfW&Væ6U&öw&W75W&6VçC°¢Ð¢&VfW&Væ6U&öw&W75W&6VçBÒÖF‚æÖ‚€¢À¢ÖF‚æÖ–âƒÂÖF‚ç&÷VæB„çVÖ&W"‡&öw&W74FWF–Ç2çW&6VçB’ÇÂ’¢“°¢&WGW&â&VæFW%&VfW&Væ6TæÇ—6—5&öw&W72€¢&VfW&Væ6W4æÇ—6—46öçF–æW"À¢&öw&W74FWF–Ç0¢“°¢Ó° ¢–b‡&VfW&Væ6W4æÇ—6—46öçF–æW"’°¢&VfW&Væ6W4æÇ—6—46öçF–æW"æ–ææW$…DÔÂÒ"#°¢Ð¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-˜-‹Š}ŠŠ’Š}˜M˜]‹=Š­˜mŠò"À¢FWF–Ã¢-˜­ŠÍ‹˜¢ŠÍ˜]‹’˜m‹RŠ}˜M˜]Š­˜b˜Š}˜MŠÝ˜Š}‹M˜¢Š}˜M‹=˜˜M˜­Š’˜Š}˜MŠíŠ­Š}˜]˜­Š’˜MŠ}‹=Š­Ší‹Š}ŠÂ˜]˜Š}ŠòŠ}˜MŠ]ŠÝŠ}˜MŠ’â"À¢W&6VçC¢&VfW&Væ6U&öw&W75W&6Vç@¢Ò“° ¢G'’°¢v—BæWr&öÖ—6R†gVæ7F–öâ‡&W6öÇfR’°¢6WEF–ÖV÷WB‡&W6öÇfRÂ“°¢Ò“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòâ˜-‹Š}ŠŠ’Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&VfW&Væ6U6÷W&6W2Ð¢v—B&VE&VfW&Væ6U6÷W&6W2‚“° ¢–b€¢&VfW&Væ6U6÷W&6W2ÇÀ¢G—Vöb&VfW&Væ6U6÷W&6W2ÓÐ¢&ö&¦V7B ¢’° ¢F‡&÷ræWrW'&÷"€¢-Š­‹‹‹Š}˜MŠÝ‹]˜˜B‹˜M˜’Š˜­Š}˜mŠ}Š¢Š}˜M˜]‹=Š­˜mŠòâ ¢“° ¢Ð ¢6öç7BÖ–åFW‡BÐ¢7G&–ær€¢&VfW&Væ6U6÷W&6W2æÖ–åFW‡BÇÀ¢" ¢“° ¢–b€¢Ö–åFW‡BçG&–Ò‚¢’° ¢F‡&÷ræWrW'&÷"€¢-Š­‹‹‹Š}˜MŠÝ‹]˜˜B‹˜M˜’˜m‹RŠ}˜M˜]‹=Š­˜mŠòŠ}˜M˜]˜Š­˜ŠÒâ ¢“° ¢Ð ¢6öç7Bfö÷Fæ÷FW2Ð¢'&’æ—4'&’€¢&VfW&Væ6U6÷W&6W2æfö÷Fæ÷FW0¢¢ò&VfW&Væ6U6÷W&6W2æfö÷Fæ÷FW0¢¢µÓ° ¢6öç7BVæFæ÷FW2Ð¢'&’æ—4'&’€¢&VfW&Væ6U6÷W&6W2æVæFæ÷FW0¢¢ò&VfW&Væ6U6÷W&6W2æVæFæ÷FW0¢¢µÓ° ¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š}˜=Š­˜]˜MŠ¢˜-‹Š}ŠŠ’Š}˜M˜]‹=Š­˜mŠò"À¢FWF–Ã¢-Š­˜RŠÍ˜]‹’˜m‹RŠ}˜M˜]‹=Š­˜mŠò˜‚"²fö÷Fæ÷FW2æÆVæwF‚°¢"ŠÝŠ}‹M˜­Š’‹=˜˜M˜­Š’˜‚"²VæFæ÷FW2æÆVæwF‚°¢"ŠÝŠ}‹M˜­Š’ŠíŠ­Š}˜]˜­Š’â˜­ŠÍ‹˜¢Š}˜MŠ-˜bŠ}‹=Š­Ší‹Š}ŠÂ˜]˜Š}ŠòŠ}˜M˜]‹Š}ŠÍ‹’â"À¢W&6VçC¢€¢Ò“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò"âŠ­ŠÍ˜}˜­‹"Š}˜M˜]˜Š}ŠòŠ}˜MŠíŠ}˜P¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢æÇ—¦U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜ÒŠ­ŠÍ˜}˜­‹"˜]˜Š}ŠòŠ}˜M˜]‹Š}ŠÍ‹’âââ#° ¢6öç7B&ö6W76VE&VfW&Væ6W2Ð¢&ö6W75&VfW&Væ6U6÷W&6W2€¢&VfW&Væ6U6÷W&6W0¢“° ¢–b€¢'&’æ—4'&’€¢&ö6W76VE&VfW&Væ6W0¢’ÇÀ¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚ÓÓÒ ¢’° ¢F‡&÷ræWrW'&÷"€¢-˜M˜R˜­Š­˜RŠ}˜M‹Š½˜‹‹˜M˜’˜]˜Š}Šò˜-Š}Š˜MŠ’˜M˜MŠ­ŠÝ˜M˜­˜Bâ ¢“° ¢Ð ¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š­ŠÍ˜}˜­‹"˜]˜Š}ŠòŠ}˜M˜]‹Š}ŠÍ‹’"À¢FWF–Ã¢-Š­˜RŠ}‹=Š­Ší‹Š}ŠÂ"²&ö6W76VE&VfW&Væ6W2æÆVæwF‚°¢"˜]Š}ŠýŠ’˜-Š}Š˜MŠ’˜M˜MŠ­ŠÝ˜M˜­˜B˜Š­˜m˜-˜­Š­˜}Š}‰²˜­ŠÍ‹˜¢Š­˜-‹=˜­˜]˜}ŠrŠ]˜M˜’Šý˜‹Š}Š¢â"À¢W&6VçC¢2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢ ¢Ò“° ¢6öç6öÆRæÆör€¢-Š}˜M˜]˜Š}ŠòŠ}˜M˜]‹‹=˜MŠ’Š]˜M˜’Š}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜£¢"À¢&ö6W76VE&VfW&Væ6W0¢“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò2âŠ­˜-‹=˜­˜RŠ}˜M‹}˜MŠ‚ŠŠÝ‹=Š‚ŠÝŠÍ˜]˜rŠ}˜M˜‹˜M˜­ˆÂ˜MŠr‹ŠýŠòŠ}˜M˜]˜Š}Šò˜˜-‹p¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢æÇ—¦U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜ÒŠ­ŠÝ˜M˜­˜B˜Š­˜ŠÝ˜­ŠòŠ}˜M˜]‹Š}ŠÍ‹’ŠŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢âââ#° ¢6öç7BFDÖ—76–ætWF†÷'2Ð¢&VfW&Væ6TFDÖ—76–ætWF†÷'0¢ò&VfW&Væ6TFDÖ—76–ætWF†÷'2æ6†V6¶V@¢¢fÇ6S° ¢6öç7B7F—fU&÷f–FW"Ð¢7G&–ær€¢vWE6fVE6WGF–æw2‚“òç&÷f–FW"ÇÂ&÷Vç&÷WFW" ¢’çG&–Ò‚’çFôÆ÷vW$66R‚“° ¢òòŠý˜‹Š}Š¢Š=‹]‹­‹˜M˜w&÷˜MŠ­ŠÍ˜mŠ‚Š­ŠÍŠ}˜‹"ŠÝŠòŠ}˜MŠ]ŠýŠíŠ}˜MˆÀ¢òò˜]‹’Š]Š˜-Š}ŠŠ}˜M‹}˜MŠŠ}Š¢Š=˜=Š‹˜m‹=Š˜­˜½Šr˜M˜M˜]‹-˜™ŠýŠ}Š¢Š}˜MŠ=Ší‹˜’à¢6öç7BÖ„&F6„6†'2Ð¢7F—fU&÷f–FW"ÓÓÒ&w&÷ ¢òCS ¢¢7F—fU&÷f–FW"ÓÓÒ&GV6¶’ ¢òs ¢¢“° ¢6öç7BÖ„6öçFW‡D6†'2Ð¢7F—fU&÷f–FW"ÓÓÒ&w&÷ ¢òC ¢¢7F—fU&÷f–FW"ÓÓÒ&GV6¶’ ¢ò## ¢¢3° ¢6öç7B&VfW&Væ6T&F6†W2Ð¢7Æ—E&VfW&Væ6TÖFW&–Ç4–çFô&F6†W2€¢&ö6W76VE&VfW&Væ6W2À¢#À¢Ö„&F6„6†'0¢“° ¢6ö×ÆWFVE&VfW&Væ6T&F6†W2Ò°¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2Ò°¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š­˜-‹=˜­˜R˜]˜Š}ŠòŠ}˜M˜]‹Š}ŠÍ‹’Š]˜M˜’Šý˜‹Š}Š¢"À¢FWF–Ã¢-Š­˜RŠ­˜-‹=˜­˜R"²&ö6W76VE&VfW&Væ6W2æÆVæwF‚°¢"˜]Š}ŠýŠ’Š]˜M˜’"²&VfW&Væ6T&F6†W2æÆVæwF‚°¢"Šý˜‹Š’ŠŠÝ‹=Š‚ŠÝŠý˜Šò˜]‹-˜ŠòŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢â"À¢W&6VçC¢bÀ¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢ ¢Ò“° ¢6öç7B6öÖ&–æVE&VfW&Væ6W2ÒµÓ°¢6öç7Bf–ÆVD&F6†W2ÒµÓ°¢6öç7B6öÖ&–æVE7FG2Ò°¢F÷FÄÖFW&–Ç3¢À¢&VfW&Væ6T6÷VçC¢À¢×VÇF—ÆU&VfW&Væ6T6÷VçC¢À¢–&–D6÷VçC¢À¢–çFW&æÅ&VfW&Væ6T6÷VçC¢À¢†F—F„6÷VçC¢À¢W‡ÆæF÷'”6÷VçC¢À¢Ö—†VD6÷VçC¢À¢&Wf–Wt6÷VçC¢ ¢Ó° ¢òòW6RF†R6†&VB&÷f–FW"Öv&R&F6‚&V6÷fW'’&÷WF–æRà ¢f÷"€¢ÆWB&F6„–æFW‚Ò°¢&F6„–æFW‚Â&VfW&Væ6T&F6†W2æÆVæwFƒ°¢&F6„–æFW‚²°¢’°¢6öç7B&F6‚Ò&VfW&Væ6T&F6†W5¶&F6„–æFW…Ó°¢6öç7B&F6…7F'D–æFW‚Ð¢&ö6W76VE&VfW&Væ6W2æ–æFW„öb†&F6…³Ò“°¢6öç7B&F6„VæD–æFW‚Ð¢&F6…7F'D–æFW‚ãÒ ¢ò&F6…7F'D–æFW‚²&F6‚æÆVæwF€¢¢&ö6W76VE&VfW&Væ6W2æÆVæwFƒ° ¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š­ŠÝ˜M˜­˜BŠ}˜MŠý˜‹Š’"²†&F6„–æFW‚²’²"˜]˜b"²&VfW&Væ6T&F6†W2æÆVæwF‚À¢FWF–Ã¢-˜­ŠÍ‹˜¢Š]‹‹=Š}˜B"²&F6‚æÆVæwF‚°¢"˜]Š}ŠýŠ’Š]˜M˜’˜m˜]˜‹ŠÂŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢˜MŠ}‹=Š­Ší‹Š}ŠÂŠ˜­Š}˜mŠ}Š¢Š}˜M˜]‹Š}ŠÍ‹’â˜m˜mŠ­‹‹˜mŠ­˜­ŠÍŠ’˜}‹˜rŠ}˜MŠý˜‹Š’â"À¢W&6VçC¢b²ÖF‚ç&÷VæB‚†6ö×ÆWFVE&VfW&Væ6T&F6†W2òÖF‚æÖ‚‡&VfW&Væ6T&F6†W2æÆVæwF‚Â’’¢c’À¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢f–ÆVD&F6†W3¢f–ÆVD&F6†W2æÆVæwF€¢Ò“°¢v—BæWr&öÖ—6R†gVæ7F–öâ‡&W6öÇfR’°¢6WEF–ÖV÷WB‡&W6öÇfRÂ“°¢Ò“° ¢òò˜m‹˜˜"‹=˜­Š}˜-˜½Šr‹=Š}Š˜-˜½Šr˜˜MŠ}ŠÝ˜-˜½Šr˜]ŠÝŠý˜ŠòŠ}˜MŠÝŠÍ˜R˜M˜˜}˜P¢òò*½Š}˜M˜]‹]Šý‹˜m˜‹=˜|+²Šý˜˜bŠ­‹mŠí˜­˜RŠ}˜M‹}˜MŠ‚à¢6öç7B6öçFW‡DÖFW&–Ç2ÒµÓ°¢ÆWB6öçFW‡D6†'2Ò°¢6öç7B6öçFW‡D6æF–FFW2Ò°¢âââ†&F6…7F'D–æFW‚â ¢ò&ö6W76VE&VfW&Væ6W2ç6Æ–6R€¢ÖF‚æÖ‚ƒÂ&F6…7F'D–æFW‚ÒB’À¢&F6…7F'D–æFW€¢¢¢µÒ’À¢âââ†&F6„VæD–æFW‚Â&ö6W76VE&VfW&Væ6W2æÆVæwF€¢ò&ö6W76VE&VfW&Væ6W2ç6Æ–6R€¢&F6„VæD–æFW‚À¢ÖF‚æÖ–â€¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢&F6„VæD–æFW‚²@¢¢¢¢µÒ¢Ó° ¢f÷"†6öç7B6öçFW‡DÖFW&–Âöb6öçFW‡D6æF–FFW2’°¢6öç7B—FVÔ6†'2Ð¢¥4ôâç7G&–æv–g’†6öçFW‡DÖFW&–ÂÇÂ·Ò’æÆVæwFƒ° ¢–b€¢6öçFW‡D6†'2²—FVÔ6†'2âÖ„6öçFW‡D6†'0¢’°¢6öçF–çVS°¢Ð ¢6öçFW‡DÖFW&–Ç2çW6‚†6öçFW‡DÖFW&–Â“°¢6öçFW‡D6†'2³Ò—FVÔ6†'3°¢Ð ¢æÇ—¦U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜ÒŠ­˜ŠÝ˜­ŠòŠ}˜M˜]‹Š}ŠÍ‹’(	BŠ}˜MŠý˜‹Š’"°¢†&F6„–æFW‚²’²"˜]˜b"°¢&VfW&Væ6T&F6†W2æÆVæwF‚²"âââ#° ¢6öç6öÆRæÆör‚%&VfW&Væ6R&F6‚6—¦–æs¢"Â°¢&÷f–FW#¢7F—fU&÷f–FW"À¢&F6ƒ¢&F6„–æFW‚²À¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢ÖFW&–Ç3¢&F6‚æÆVæwF‚À¢F&vWD6†'3¢&F6‚ç&VGV6R€¢‡F÷FÂÂÖFW&–Â’Óà¢F÷FÂ²¥4ôâç7G&–æv–g’†ÖFW&–ÂÇÂ·Ò’æÆVæwF‚À¢ ¢’À¢6öçFW‡DÖFW&–Ç3¢6öçFW‡DÖFW&–Ç2æÆVæwF‚À¢6öçFW‡D6†'0¢Ò“° ¢6öç7B&V6÷fW'’Òv—BæÇ—¦U&VfW&Væ6T&F6…v—F…&V6÷fW'’€¢&F6‚À¢6öçFW‡DÖFW&–Ç2À¢7G&–ær†&F6„–æFW‚²’À¢FDÖ—76–ætWF†÷'0¢“°¢6öç7B&F6…&W7VÇBÒ&V6÷fW'’ç&W7VÇC° ¢6ö×ÆWFVE&VfW&Væ6T&F6†W2³Ò°¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2ÒÖF‚æÖ‚€¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢&F6„VæD–æFW€¢“°¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢&F6…&W7VÇ@¢ò-Š}˜=Š­˜]˜MŠ¢Š}˜MŠý˜‹Š’"²6ö×ÆWFVE&VfW&Væ6T&F6†W2²"˜]˜b"²&VfW&Væ6T&F6†W2æÆVæwF€¢¢-Š­‹‹‹Š]˜=˜]Š}˜BŠ}˜MŠý˜‹Š’"²6ö×ÆWFVE&VfW&Væ6T&F6†W2²"˜]˜b"²&VfW&Væ6T&F6†W2æÆVæwF‚À¢FWF–Ã¢&F6…&W7VÇ@¢ò-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠý˜‹Š’˜Š}‹=Š­Ší‹Š}ŠÂ"²&F6…&W7VÇBç&VfW&Væ6W2æÆVæwF‚°¢"˜]‹ŠÍ‹˜½Šrâ˜­˜mŠ­˜-˜BŠ}˜M‹˜]˜BŠ]˜M˜’Š}˜MŠý˜‹Š’Š}˜MŠ­Š}˜M˜­Š’â ¢¢-Š­‹‹‹Š}˜MŠÝ‹]˜˜B‹˜M˜’˜mŠ­˜­ŠÍŠ’˜]˜=Š­˜]˜MŠ’˜M˜}‹˜rŠ}˜MŠý˜‹Š‰²˜­ŠÍ‹˜¢Š­‹=ŠÍ˜­˜M˜}Šr˜˜]Š­Š}Š‹Š’Š˜-˜­Š’Š}˜MŠý˜‹Š}Š¢â"À¢W&6VçC¢b²ÖF‚ç&÷VæB‚†6ö×ÆWFVE&VfW&Væ6T&F6†W2òÖF‚æÖ‚‡&VfW&Væ6T&F6†W2æÆVæwF‚Â’’¢c’À¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢f–ÆVD&F6†W3¢f–ÆVD&F6†W2æÆVæwF‚²&V6÷fW'’æf–ÆVBæÆVæwF€¢Ò“° ¢–b‡&V6÷fW'’æf–ÆVBæÆVæwF‚â’°¢f–ÆVD&F6†W2çW6‚‚ââç&V6÷fW'’æf–ÆVB“°¢6öç6öÆRæW'&÷"€¢%&VfW&Væ6R&F6‚†BVç&V6÷fW&VBÖFW&–Ç3¢"À¢&V6÷fW'’æf–ÆV@¢“°¢Ð ¢–b‚&F6…&W7VÇB’°¢òò6öçF–çVR&ö6W76–ær÷F†W"&F6†W3²F†Rf–ÆV@¢òòÖFW&–Â”G2&R&WF–æVB–âF†RF–væ÷7F–2&W÷'Bà¢6öçF–çVS°¢Ð ¢6öÖ&–æVE&VfW&Væ6W2çW6‚€¢ââæ&F6…&W7VÇBç&VfW&Væ6W0¢“° ¢6öç7B&F6…7FG2Ð¢&F6…&W7VÇBç7FG2b`¢G—Vöb&F6…&W7VÇBç7FG2ÓÓÒ&ö&¦V7B ¢ò&F6…&W7VÇBç7FG0¢¢·Ó° ¢ö&¦V7Bæ¶W—2†6öÖ&–æVE7FG2’æf÷$V6‚†gVæ7F–öâ†¶W’’°¢6öÖ&–æVE7FG5¶¶W•Ò³ÒçVÖ&W"†&F6…7FG5¶¶W•ÒÇÂ“°¢Ò“°¢Ð ¢–b€¢f–ÆVD&F6†W2æÆVæwF‚âb`¢6öÖ&–æVE&VfW&Væ6W2æÆVæwF‚ÓÓÒ ¢’°¢F‡&÷ræWrW'&÷"€¢-Š­‹‹‹Š­ŠÝ˜M˜­˜BŠ=˜¢Šý˜‹Š’Š˜mŠÍŠ}ŠÒâŠ}˜MŠý˜‹Š}Š¢Š}˜MŠ­˜¢˜‹M˜MŠ£¢"°¢f–ÆVD&F6†W2æÖ†gVæ7F–öâ†—FVÒ’°¢&WGW&â—FVÒæ–æFWƒ°¢Ò’æ¦ö–â‚-ˆÂ"’°¢"âŠ-Ší‹Ší‹}Š3¢"°¢f–ÆVD&F6†W5¶f–ÆVD&F6†W2æÆVæwF‚ÒÒæÖW76vP¢“°¢Ð ¢6öç7B”æÇ—6—5&W7VÇBÒ°¢&VfW&Væ6W3¢6öÖ&–æVE&VfW&Væ6W2À¢7FG3¢6öÖ&–æVE7FG0¢Ó° ¢–b€¢”æÇ—6—5&W7VÇBÇÀ¢G—Vöb”æÇ—6—5&W7VÇBÓÐ¢&ö&¦V7B ¢’° ¢F‡&÷ræWrW'&÷"€¢-˜M˜RŠ­‹]˜B˜mŠ­˜­ŠÍŠ’˜]˜m‹˜]Š’˜]˜bŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢â ¢“° ¢Ð ¢6öç6öÆRæÆör€¢-Š}˜M˜mŠ­˜­ŠÍŠ’Š}˜M˜=Š}˜]˜MŠ’˜]˜bŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜£¢"À¢”æÇ—6—5&W7VÇ@¢“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòBâŠ}‹=Š­Ší‹Š}ŠÂŠ}˜MŠ]ŠÝ‹]Š}ŠŠ}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠý˜‹Š}Š¢"À¢FWF–Ã¢-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜B˜]˜Š}ŠòŠ}˜MŠý˜‹Š}Š­‰²˜­ŠÍ‹˜¢Š­Šý˜-˜­˜"‹]˜­‹¢Š}˜M˜]‹Š}ŠÍ‹’˜Š­˜ŠÝ˜­ŠòŠ=‹=˜]Š}ŠŠ}˜M˜=Š­Š‚˜Š}˜M˜]ŠM˜M˜˜­˜bâ"À¢W&6VçC¢s‚À¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢f–ÆVD&F6†W3¢f–ÆVD&F6†W2æÆVæwF€¢Ò“° ¢6öç7B•7FG2Ð¢”æÇ—6—5&W7VÇBç7FG2b`¢G—Vöb”æÇ—6—5&W7VÇBç7FG2ÓÓÐ¢&ö&¦V7B  ¢ò”æÇ—6—5&W7VÇBç7FG0 ¢¢·Ó° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòRâŠ}‹=Š­Ší‹Š}ŠÂŠ}˜M˜]‹Š}ŠÍ‹’Š}˜M˜m˜}Š}Šm˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢òòŠ­˜ŠÝ˜­ŠòŠ=‹=˜]Š}ŠŠ}˜M˜=Š­Š‚˜Š}˜M˜]ŠM˜M˜˜­˜bŠ‹ŠòŠ}˜=Š­˜]Š}˜BŠÍ˜]˜­‹’Š}˜MŠý˜‹Š}Š­ˆÀ¢òòŠÝŠ­˜’˜­‹=Š­˜mŠòŠ}˜MŠ}ŠíŠ­˜­Š}‹Š]˜M˜’Š­˜=‹Š}‹Š}˜M‹]˜­‹¢˜˜¢Š}˜M˜]‹=Š­˜mŠò˜=˜M˜rà¢ÆWBFö7VÖVçEv–FU&VfW&Væ6W2Ò”æÇ—6—5&W7VÇBç&VfW&Væ6W3°¢ÆWBæ÷&ÖÆ—¦F–öäf–ÇW&W2ÒµÓ°¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š­˜ŠÝ˜­ŠòŠ=‹=˜]Š}ŠŠ}˜M˜=Š­Š‚˜Š}˜M˜]ŠM˜M˜˜­˜b"À¢FWF–Ã¢-Š­ŠÍ‹˜¢˜]‹Š}ŠÍ‹Š’Š}˜M‹]˜­‹¢Š}˜M˜Š}‹ŠýŠ’˜˜¢Š}˜M˜]‹=Š­˜mŠò˜=˜M˜r˜MŠ­Š½Š˜­Š¢Š}˜MŠ}‹=˜RŠ}˜MŠ=‹ŠÍŠÒ˜-Š˜BŠý˜]ŠÂŠ}˜M‹=ŠÍ˜MŠ}Š¢â"À¢W&6VçC¢ƒ"À¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢f–ÆVD&F6†W3¢f–ÆVD&F6†W2æÆVæwF€¢Ò“°¢v—BæWr&öÖ—6R†gVæ7F–öâ‡&W6öÇfR’°¢6WEF–ÖV÷WB‡&W6öÇfRÂ“°¢Ò“°¢–b„'&’æ—4'&’†Fö7VÖVçEv–FU&VfW&Væ6W2’bbFö7VÖVçEv–FU&VfW&Væ6W2æÆVæwF‚’°¢G'’°¢Fö7VÖVçEv–FU&VfW&Væ6W2Òv—B6æöæ–6Æ—¦U&VfW&Væ6TæÖW5v—F„’€¢Fö7VÖVçEv–FU&VfW&Væ6W2À¢FDÖ—76–ætWF†÷'0¢“°¢æ÷&ÖÆ—¦F–öäf–ÇW&W2Ò'&’æ—4'&’†Fö7VÖVçEv–FU&VfW&Væ6W3òææ÷&ÖÆ—¦F–öäf–ÇW&W2¢òFö7VÖVçEv–FU&VfW&Væ6W2ææ÷&ÖÆ—¦F–öäf–ÇW&W0¢¢µÓ°¢Ò6F6‚†æ÷&ÖÆ—¦F–öäW'&÷"’°¢æ÷&ÖÆ—¦F–öäf–ÇW&W2Ò·°¢&F6ƒ¢&ÆÂ"À¢ÖW76vS¢7G&–ær†æ÷&ÖÆ—¦F–öäW'&÷#òæÖW76vRÇÂæ÷&ÖÆ—¦F–öäW'&÷"¢ÕÓ°¢6öç6öÆRçv&â€¢-Š­‹‹‹Š}˜MŠ­˜ŠÝ˜­ŠòŠ}˜M˜m˜}Š}Šm˜¢˜MŠ=‹=˜]Š}ŠŠ}˜M˜=Š­Š‚˜Š}˜M˜]ŠM˜M˜˜­˜m‰²‹=Š­˜ýŠÝ˜‹‚˜mŠ­Š}ŠmŠÂŠ}˜MŠ­ŠÝ˜M˜­˜BŠ}˜MŠ=‹]˜M˜­Š“¢"À¢æ÷&ÖÆ—¦F–öäW'&÷ ¢“°¢Ð¢Ð ¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Šý˜]ŠÂŠ}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]Š­‹MŠ}Š˜}Š’"À¢FWF–Ã¢-Š}˜=Š­˜]˜BŠ­Šý˜-˜­˜"‹]˜­‹¢Š}˜MŠ=‹=˜]Š}Š‰²˜­ŠÍ‹˜¢Šý˜]ŠÂŠ}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]Š­˜=‹‹Š’˜Š]‹ŠýŠ}ŠòŠ}˜M˜-Š}Šm˜]Š’Š}˜M˜]˜ŠÝŠýŠ’â"À¢W&6VçC¢“À¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢f–ÆVD&F6†W3¢f–ÆVD&F6†W2æÆVæwF€¢Ò“° ¢6öç7Bf–æÅ&VfW&Væ6U&W7VÇG2Ð¢'&’æ—4'&’†Fö7VÖVçEv–FU&VfW&Væ6W2¢òÖW&vTWV—fÆVçE&VfW&Væ6W2€¢Fö7VÖVçEv–FU&VfW&Væ6W0¢¢¢µÓ° ¢ÆFW7EVæ–f–VE&VfW&Væ6W2Ð¢f–æÅ&VfW&Væ6U&W7VÇG3° ¢  ¢  ¢–b€¢'&’æ—4'&’€¢f–æÅ&VfW&Væ6U&W7VÇG0¢¢’° ¢F‡&÷ræWrW'&÷"€¢-˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜m˜}Š}Šm˜­Š’‹­˜­‹‹]Š}˜MŠÝŠ’â ¢“° ¢Ð ¢6öç6öÆRæÆör€¢-Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜m˜}Š}Šm˜­Š’Š}˜M˜]˜ŠÝŠýŠ“¢"À¢f–æÅ&VfW&Væ6U&W7VÇG0¢“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòbâŠ}˜MŠ]ŠÝ‹]Š}ŠŠ}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&VfW&Væ6T6÷VçBÐ¢çVÖ&W"€¢•7FG2ç&VfW&Væ6T6÷VçBÇÀ¢ ¢“° ¢6öç7B×VÇF—ÆU&VfW&Væ6T6÷VçBÐ¢çVÖ&W"€¢•7FG2æ×VÇF—ÆU&VfW&Væ6T6÷VçBÇÀ¢ ¢“° ¢6öç7B–&–D6÷VçBÐ¢çVÖ&W"€¢•7FG2æ–&–D6÷VçBÇÀ¢ ¢“° ¢6öç7B–çFW&æÅ&VfW&Væ6T6÷VçBÐ¢çVÖ&W"€¢•7FG2æ–çFW&æÅ&VfW&Væ6T6÷VçBÇÀ¢ ¢“° ¢6öç7B†F—F„6÷VçBÐ¢çVÖ&W"€¢•7FG2æ†F—F„6÷VçBÇÀ¢ ¢“° ¢6öç7BW‡ÆæF÷'”6÷VçBÐ¢çVÖ&W"€¢•7FG2æW‡ÆæF÷'”6÷VçBÇÀ¢ ¢“° ¢6öç7BÖ—†VD6÷VçBÐ¢çVÖ&W"€¢•7FG2æÖ—†VD6÷VçBÇÀ¢ ¢“° ¢6öç7B&Wf–Wt6÷VçBÐ¢çVÖ&W"€¢•7FG2ç&Wf–Wt6÷VçBÇÀ¢ ¢“° ¢  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòrâŠ]ŠÍ˜]Š}˜M˜¢˜]‹Š}Š¢Š}˜M‹˜}˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BF÷FÄö67W'&Væ6W2Ð¢f–æÅ&VfW&Væ6U&W7VÇG2ç&VGV6R€¢gVæ7F–öâ€¢F÷FÂÀ¢&VfW&Væ6P¢’° ¢6öç7Bö67W'&Væ6W2Ð¢'&’æ—4'&’€¢&VfW&Væ6Sòæö67W'&Væ6W0¢¢ò&VfW&Væ6Ræö67W'&Væ6W2æÆVæwF€¢¢° ¢&WGW&â€¢F÷FÂ°¢ö67W'&Væ6W0¢“° ¢ÒÀ¢ ¢“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‚âŠ]‹-Š}˜MŠ’Š}˜M˜mŠ­˜­ŠÍŠ’Š}˜M‹=Š}Š˜-Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&VfW&Væ6W56÷W&6Uv÷&·76P¢çVW'•6VÆV7F÷$ÆÂ€¢"ç&VfW&Væ6W2ÖæÇ—6—2×&W7VÇB ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢VÆVÖVç@¢’° ¢VÆVÖVçBç&VÖ÷fR‚“° ¢Ð¢“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò’âŠ˜mŠ}Š…DÔÂ˜M˜M˜]‹Š}ŠÍ‹’Š}˜M˜m˜}Š}Šm˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š]‹ŠýŠ}Šò˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’"À¢FWF–Ã¢-˜­ŠÍ‹˜¢Š­ŠÍ˜}˜­‹"‹‹‹bŠ}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]˜ŠÝŠýŠ’˜Š˜­Š}˜mŠ}Š¢Š}˜M‹]˜ŠÝŠ}Š¢˜˜]‹Š}Š¢Š}˜MŠ}‹=Š­‹M˜}Š}Šò˜‹]˜­‹¢Š}˜M‹˜}˜‹â"À¢W&6VçC¢“bÀ¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢f–ÆVD&F6†W3¢f–ÆVD&F6†W2æÆVæwF€¢Ò“° ¢6öç7Bf–æÅ&VfW&Væ6T…DÔÂÐ¢f–æÅ&VfW&Væ6U&W7VÇG0¢æÖ€¢gVæ7F–öâ€¢&VfW&Væ6RÀ¢–æFW€¢’° ¢6öç7BG—RÐ¢7G&–ær€¢&VfW&Væ6SòçG—RÇÀ¢&&öö² ¢¢çG&–Ò‚¢çFôÆ÷vW$66R‚“° ¢6öç7BG—TÆ&VÂÐ¢G—RÓÓÒ&†F—F‚ ¢ò-Š­Ší‹˜­ŠÂŠÝŠý˜­Š² ¢¢G—RÓÓÒ&¦÷W&æÂ ¢ò-˜]ŠÍ˜MŠ’ ¢¢G—RÓÓÒ&'F–6ÆR ¢ò-ŠŠÝŠ²ò˜]˜-Š}˜B ¢¢G—RÓÓÒ'F†W6—2 ¢ò-‹‹=Š}˜MŠ’‹˜M˜]˜­Š’ ¢¢G—RÓÓÒ'vV'6—FR ¢ò-˜]˜˜-‹’Š]˜M˜=Š­‹˜˜m˜¢ ¢¢-˜=Š­Š}Š‚#° ¢6öç7BWF†÷"Ð¢W66U&VfW&Væ6T…DÔÂ€¢&VfW&Væ6SòæWF†÷"ÇÀ¢-˜]ŠM˜M˜‹­˜­‹˜]ŠÝŠýŠò ¢“° ¢6öç7BF—FÆRÐ¢W66U&VfW&Væ6T…DÔÂ€¢&VfW&Væ6SòçF—FÆRÇÀ¢-‹˜m˜Š}˜b‹­˜­‹˜]ŠÝŠýŠò ¢“° ¢6öç7BÆö6F–öç2Ð¢'&’æ—4'&’€¢&VfW&Væ6SòæÆö6F–öç0¢¢ò&VfW&Væ6RæÆö6F–öç0¢¢µÓ° ¢6öç7Bf&–çG2Ð¢'&’æ—4'&’€¢&VfW&Væ6Sòçf&–çG0¢¢ò&VfW&Væ6Rçf&–çG0¢¢µÓ° ¢6öç7Bö67W'&Væ6W2Ð¢'&’æ—4'&’€¢&VfW&Væ6Sòæö67W'&Væ6W0¢¢ò&VfW&Væ6Ræö67W'&Væ6W0¢¢µÓ° ¢6öç7B6öæf–FVæ6UfÇVRÐ¢çVÖ&W"€¢&VfW&Væ6Sòæ6öæf–FVæ6Róò ¢“° ¢6öç7B6öæf–FVæ6RÐ¢ÖF‚æÖ‚€¢À¢ÖF‚æÖ–â€¢À¢ÖF‚ç&÷VæB€¢6öæf–FVæ6UfÇVRÃÒ¢ò6öæf–FVæ6UfÇVR¢ ¢¢6öæf–FVæ6UfÇVP¢¢¢“° ¢6öç7BÆö6F–öå'G2Ð¢Æö6F–öç0¢æÖ€¢gVæ7F–öâ€¢Æö6F–öà¢’° ¢6öç7BföÇVÖRÐ¢W66U&VfW&Væ6T…DÔÂ€¢Æö6F–öãòçföÇVÖRÇÂ" ¢“° ¢6öç7BvRÐ¢W66U&VfW&Væ6T…DÔÂ€¢Æö6F–öãòçvRÇÂ" ¢“° ¢6öç7BvU&ævRÐ¢W66U&VfW&Væ6T…DÔÂ€¢Æö6F–öãòçvU&ævRÇÂ" ¢“° ¢–b€¢föÇVÖRb`¢vP¢’° ¢&WGW&âŠÂG·föÇVÖWÒò‹RG·vWÖ° ¢Ð ¢–b€¢vU&ævP¢’° ¢&WGW&â‹RG·vU&ævWÖ° ¢Ð ¢–b€¢vP¢’° ¢&WGW&â‹RG·vWÖ° ¢Ð ¢&WGW&â"#° ¢Ð¢¢æf–ÇFW"€¢&ööÆVà¢“° ¢6öç7BÆö6F–öä…DÔÂÐ¢Æö6F–öå'G2æÆVæwF€¢ò ¢ÆF—b6Æ73Ò&’×&VfW&Væ6RÖÆö6F–öç2ÖÆ–æR#à¢G¶Æö6F–öå'G0¢æÖ€¢gVæ7F–öâ€¢Æö6F–öà¢’° ¢&WGW&â ¢Ç7â6Æ73Ò&’×&VfW&Væ6RÖÆö6F–öâÖ6†—#à¢G¶Æö6F–öçÐ¢Â÷7ãà¢° ¢Ð¢¢æ¦ö–â‚""—Ð¢ÂöF—cà¢ ¢¢"#° ¢6öç7Bf&–çD…DÔÂÐ¢f&–çG2æÆVæwF€¢ò ¢ÆFWF–Ç26Æ73Ò&’×&VfW&Væ6R×f&–çG2#à¢Ç7VÖÖ'“à¢‹]˜­‹¢Š}˜M‹˜}˜‹¢Ç7ãà¢G·f&–çG2æÆVæwF‡Ð¢Â÷7ãà¢Â÷7VÖÖ'“à ¢ÆF—b6Æ73Ò&’×&VfW&Væ6R×f&–çG2ÖÆ—7B#à ¢G·f&–çG0¢æÖ€¢gVæ7F–öâ€¢f&–ç@¢’° ¢&WGW&â ¢ÆF—b6Æ73Ò&’×&VfW&Væ6R×f&–çB#à¢G¶W66U&VfW&Væ6T…DÔÂ€¢f&–ç@¢—Ð¢ÂöF—cà¢° ¢Ð¢¢æ¦ö–â‚""—Ð ¢ÂöF—cà¢ÂöFWF–Ç3à¢ ¢¢"#° ¢6öç7B&Wf–Wt…DÔÂÐ¢&VfW&Væ6SòææVVG5&Wf–Wp¢ò ¢Ç7â6Æ73Ò&’×&VfW&Væ6R×&Wf–Wr#à¢˜­ŠÝŠ­Š}ŠÂ˜]‹Š}ŠÍ‹Š¢Â÷7ãà¢ ¢¢"#° ¢6öç7B&VfW&Væ6T–BÐ¢W66U&VfW&Væ6T…DÔÂ€¢&VfW&Væ6Sòæ–BÇÀ¢&VfW&Væ6RÒG¶–æFW‚²Ö ¢“° ¢&WGW&â ¢ÆF—`¢6Æ73Ò&’×&VfW&Væ6R×&÷r ¢FF×&VfW&Væ6RÖ–CÒ"G·&VfW&Væ6T–GÒ#à ¢ÆF—b6Æ73Ò&’×&VfW&Væ6RÖ–æFW‚#à¢Gµ7G&–ær†–æFW‚²’çE7F'Bƒ"Â#"—Ð¢ÂöF—cà ¢ÆF—b6Æ73Ò&’×&VfW&Væ6RÖÖ–â#à ¢ÆF—b6Æ73Ò&’×&VfW&Væ6RÖ†VF–ær#à ¢Ç7â6Æ73Ò&’×&VfW&Væ6R×G—R#à¢G·G—TÆ&VÇÐ¢Â÷7ãà ¢Ç7â6Æ73Ò&’×&VfW&Væ6RÖWF†÷"#à¢G¶WF†÷'Ð¢Â÷7ãà ¢ÂöF—cà ¢ÆF—b6Æ73Ò&’×&VfW&Væ6R×F—FÆR#à¢G·F—FÆWÐ¢ÂöF—cà ¢G¶Æö6F–öä…DÔÇÐ ¢ÆF—b6Æ73Ò&’×&VfW&Væ6RÖÖWF#à ¢Ç7ãà¢‹˜}˜‹¢Ç7G&öæsà¢G¶ö67W'&Væ6W2æÆVæwF‡Ð¢Â÷7G&öæsà¢Â÷7ãà ¢Ç7â6Æ73Ò&’×&VfW&Væ6R×6W&F÷"#à¢À¢Â÷7ãà ¢Ç7ãà¢Š½˜-Š¢Ç7G&öæsà¢G¶6öæf–FVæ6WÒP¢Â÷7G&öæsà¢Â÷7ãà ¢G·&Wf–Wt…DÔÇÐ ¢ÂöF—cà ¢G·f&–çD…DÔÇÐ ¢ÂöF—cà ¢ÂöF—cà¢° ¢Ð¢¢æ¦ö–â‚""“° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòâ‹‹‹bŠ}˜M˜mŠ­˜­ŠÍŠ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B†5'F–Å&VfW&Væ6U&W7VÇBÐ¢f–ÆVD&F6†W2æÆVæwF‚âÇÂæ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF‚â°¢6öç7B6ö×ÆWFVE&öw&W74…DÔÂÒWFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢†5'F–Å&VfW&Væ6U&W7VÇ@¢ò-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜M˜]‹Š}ŠÍ‹’ŠÍ‹-Šm˜­˜½Šr ¢¢-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜M˜]‹Š}ŠÍ‹’"À¢FWF–Ã¢f–ÆVD&F6†W2æÆVæwF‚âbbæ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF‚â ¢ò-Š‹‹bŠý˜‹Š}Š¢Š}˜MŠ­ŠÝ˜M˜­˜B˜Š­‹‹‹Š‹‹bŠý˜‹Š}Š¢Š­˜ŠÝ˜­ŠòŠ}˜MŠ=‹=˜]Š}Š‰²ŠÝ˜ý˜‹Š¢Š}˜M˜mŠ­Š}ŠmŠÂŠ}˜M˜]Š­Š}ŠÝŠ’˜]‹’Š˜­Š}˜b˜]˜Š}‹m‹’Š}˜MŠ­‹Š½‹â ¢¢f–ÆVD&F6†W2æÆVæwF‚â ¢ò-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜MŠý˜‹Š}Š¢Š}˜M˜]˜]˜=˜mŠ‰²‹˜ý‹‹mŠ¢Š}˜M˜mŠ­Š}ŠmŠÂŠ}˜M˜]Š­Š}ŠÝŠ’˜]‹’Š­˜‹m˜­ŠÒŠ}˜MŠý˜‹Š}Š¢Š}˜M˜]Š­‹Š½‹Š’â ¢¢æ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF‚â ¢ò-Š}˜=Š­˜]˜BŠ}‹=Š­Ší‹Š}ŠÂŠ}˜M˜]‹Š}ŠÍ‹ˆÂ˜M˜=˜bŠ­‹‹‹Š­˜ŠÝ˜­ŠòŠ‹‹b˜]ŠÍ˜]˜‹Š}Š¢Š}˜MŠ=‹=˜]Š}Š‰²Š˜-˜­Š¢‹]˜­‹­˜}ŠrŠ}˜MŠ=‹]˜M˜­Š’Šý˜˜bŠ­‹­˜­˜­‹â ¢¢-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠÍ˜]˜­‹’Š}˜M˜]˜Š}Šò˜Š­˜ŠÝ˜­ŠòŠ}˜M˜]‹Š}ŠÍ‹’˜Š]‹ŠýŠ}ŠòŠ}˜M˜-Š}Šm˜]Š’Š}˜M˜m˜}Š}Šm˜­Š’â"À¢W&6VçC¢À¢7FFS¢†5'F–Å&VfW&Væ6U&W7VÇBò&W'&÷""¢'7V66W72"À¢F÷FÄ&F6†W3¢&VfW&Væ6T&F6†W2æÆVæwF‚À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç2À¢f–ÆVD&F6†W3¢f–ÆVD&F6†W2æÆVæwF‚²æ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF€¢Ò“° ¢6öç7B'F–Ä&F6…v&æ–æt…DÔÂÐ¢†5'F–Å&VfW&Væ6U&W7VÇ@¢òsÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×7FGW2W'&÷"#âr°¢†f–ÆVD&F6†W2æÆVæwF‚â ¢ò~)ªŠ­‹‹‹Š}‹=Š­˜=˜]Š}˜BŠý˜‹Š}Š¢Š}˜MŠ­ŠÝ˜M˜­˜C¢r°¢f–ÆVD&F6†W2æÖ†gVæ7F–öâ†—FVÒ’°¢&WGW&â—FVÒæ–æFWƒ°¢Ò’æ¦ö–â‚-ˆÂ"’°¢râp¢¢rr’°¢†æ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF‚â ¢ò}Š­‹‹‹Š­˜ŠÝ˜­ŠòŠ=‹=˜]Š}ŠŠ‹‹bŠ}˜M˜]ŠÍ˜]˜‹Š}Š¢‚r°¢æ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF‚°¢r‰²ŠÝ˜ý˜‹Š¢Š}˜M‹]˜­‹¢Š}˜MŠ=‹]˜M˜­Š’˜M˜}‹˜rŠ}˜M‹=ŠÍ˜MŠ}Š¢˜˜M˜R˜­˜ý‹˜M˜bŠ}˜=Š­˜]Š}˜BŠ}˜MŠ­˜ŠÝ˜­Šòâp¢¢rr’°¢}‹˜ý‹‹mŠ¢Š}˜M˜mŠ­Š}ŠmŠÂŠ}˜MŠ­˜¢Š=˜]˜=˜bŠ}‹=Š­‹Š}ŠýŠ­˜}ŠrãÂöF—câp¢¢rs° ¢–b‡&VfW&Væ6W4æÇ—6—46öçF–æW"’° ¢&VfW&Væ6W4æÇ—6—46öçF–æW"æ–ææW$…DÔÂÐ¢6ö×ÆWFVE&öw&W74…DÔÂ² ¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×&W7VÇB#à¢G·'F–Ä&F6…v&æ–æt…DÔÇÐ ¢ÆF—`¢6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×7FGW2G¶†5'F–Å&VfW&Væ6U&W7VÇBò&W'&÷""¢'7V66W72'Ò&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ†VFW" ¢FF×&VfW&Væ6RÖ6öÆÆ6R×FövvÆP¢FF×&VfW&Væ6RÖ6öÆÆ6R×F&vWCÒ'&VfW&Væ6W2ÖæÇ—6—2Ö6öçFVçB#à ¢Ç7ãà¢G¶†5'F–Å&VfW&Væ6U&W7VÇBò.)ªŠ}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜BŠ}˜M˜]‹Š}ŠÍ‹’ŠÍ‹-Šm˜­˜½Šr"¢.)É2Š­˜RŠ­ŠÝ˜M˜­˜B˜Š­˜ŠÝ˜­ŠòŠ}˜M˜]‹Š}ŠÍ‹’ŠŠ}˜M‹˜=Š}ŠŠ}˜MŠ}‹]‹}˜mŠ}‹˜¢'Ð¢Â÷7ãà ¢Ç7â6Æ73Ò'&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ'&÷r#à¢)kà¢Â÷7ãà ¢ÂöF—cà ¢ÆF—`¢–CÒ'&VfW&Væ6W2ÖæÇ—6—2Ö6öçFVçB ¢6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2Ö–æfò&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ6öçFVçB#à ¢ÆF—cà¢Š}˜M˜]Š­˜c ¢Ç7G&öæsà¢G¶Ö–åFW‡BæÆVæwF‡Ð¢Â÷7G&öæsà¢ŠÝ‹˜¢ÂöF—cà ¢ÆF—cà¢Š}˜MŠÝ˜Š}‹M˜¢Š}˜M‹=˜˜M˜­Š“ ¢Ç7G&öæsà¢G¶fö÷Fæ÷FW2æÆVæwF‡Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š}˜MŠÝ˜Š}‹M˜¢Š}˜MŠíŠ­Š}˜]˜­Š“ ¢Ç7G&öæsà¢G¶VæFæ÷FW2æÆVæwF‡Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š}˜M˜]˜Š}ŠòŠ}˜M˜]‹‹=˜MŠ’˜M˜MŠ­ŠÝ˜M˜­˜C ¢Ç7G&öæsà¢G·&ö6W76VE&VfW&Væ6W2æÆVæwF‡Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š}˜M˜]‹Š}ŠÍ‹“ ¢Ç7G&öæsà¢G·&VfW&Væ6T6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢˜]˜Š}ŠòŠ­ŠÝŠ­˜˜¢‹ŠýŠ’˜]‹Š}ŠÍ‹“ ¢Ç7G&öæsà¢G¶×VÇF—ÆU&VfW&Væ6T6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š}˜M˜]‹]Šý‹˜m˜‹=˜s ¢Ç7G&öæsà¢G¶–&–D6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š]ŠÝŠ}˜MŠ}Š¢ŠýŠ}Ší˜M˜­Š“ ¢Ç7G&öæsà¢G¶–çFW&æÅ&VfW&Væ6T6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š­Ší‹˜­ŠÂŠ=ŠÝŠ}Šý˜­Š³ ¢Ç7G&öæsà¢G¶†F—F„6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢‹M‹ŠÒ˜˜-‹s ¢Ç7G&öæsà¢G¶W‡ÆæF÷'”6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢‹M‹ŠÒ²˜]‹ŠÍ‹“ ¢Ç7G&öæsà¢G¶Ö—†VD6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š­ŠÝŠ­Š}ŠÂ˜]‹Š}ŠÍ‹Š“ ¢Ç7G&öæsà¢G·&Wf–Wt6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]˜ŠÝŠýŠ“ ¢Ç7G&öæsà¢G¶f–æÅ&VfW&Væ6U&W7VÇG2æÆVæwF‡Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢˜]‹Š}Š¢Š}˜MŠ}‹=Š­‹M˜}Š}Šó ¢Ç7G&öæsà¢G·F÷FÄö67W'&Væ6W7Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Öf–æÂ×&W7VÇG2#à ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Öf–æÂ×&W7VÇG2×F—FÆR#à ¢Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]˜ŠÝŠýŠ¢Ç7G&öæsà¢G¶f–æÅ&VfW&Væ6U&W7VÇG2æÆVæwF‡Ð¢Â÷7G&öæsà ¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Öf–æÂÖÆ—7B#à ¢G¶f–æÅ&VfW&Væ6T…DÔÇÐ ¢ÂöF—cà ¢ÂöF—cà ¢ÂöF—cà ¢ÂöF—cà¢° ¢Ð ¢òòâŠ]˜m˜}Š}ŠŠ}˜MŠ­ŠÝ˜M˜­˜@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢æÇ—¦U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢f–ÆVD&F6†W2æÆVæwF‚âÇÂæ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF‚â ¢ò.)ªŠ}˜=Š­˜]˜BŠÍ‹-Šm˜­˜½Šr(	B‹Š}ŠÍ‹’Š}˜MŠý˜‹Š}Š¢Š=˜‚Š­˜ŠÝ˜­ŠòŠ}˜MŠ=‹=˜]Š}Š ¢¢.)É2Š­˜RŠ}˜MŠ­ŠÝ˜M˜­˜B˜Š}˜MŠ­˜ŠÝ˜­Šò#° ¢æÇ—¦U&VfW&Væ6W4'FâæF—6&ÆVBÐ¢fÇ6S° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò"âŠ}˜M‹=ŠÍ˜BŠ}˜MŠ­‹MŠí˜­‹]˜ ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç6öÆRæÆör€¢-Š}˜=Š­˜]˜BŠ­ŠÝ˜M˜­˜B˜Š­˜ŠÝ˜­ŠòŠ}˜M˜]‹Š}ŠÍ‹“¢"À¢°¢Ö–åFW‡DÆVæwFƒ ¢Ö–åFW‡BæÆVæwF‚À ¢fö÷Fæ÷FW3 ¢fö÷Fæ÷FW2æÆVæwF‚À ¢VæFæ÷FW3 ¢VæFæ÷FW2æÆVæwF‚À ¢&ö6W76VDÖFW&–Ç3 ¢&ö6W76VE&VfW&Væ6W2æÆVæwF‚À ¢f–æÅ&VfW&Væ6W3 ¢f–æÅ&VfW&Væ6U&W7VÇG2æÆVæwF‚À ¢f–ÆVD&F6†W3 ¢f–ÆVD&F6†W2æÖ†gVæ7F–öâ†—FVÒ’°¢&WGW&â—FVÒæ–æFWƒ°¢Ò’À ¢æ÷&ÖÆ—¦F–öå7FGW3 ¢æ÷&ÖÆ—¦F–öäf–ÇW&W2æÆVæwF‚âò''F–Â"¢&6ö×ÆWFR"À ¢æ÷&ÖÆ—¦F–öäf–ÇW&W3 ¢æ÷&ÖÆ—¦F–öäf–ÇW&W2À ¢&VfW&Væ6T6÷VçC ¢&VfW&Væ6T6÷VçBÀ ¢×VÇF—ÆU&VfW&Væ6T6÷VçC ¢×VÇF—ÆU&VfW&Væ6T6÷VçBÀ ¢–&–D6÷VçC ¢–&–D6÷VçBÀ ¢–çFW&æÅ&VfW&Væ6T6÷VçC ¢–çFW&æÅ&VfW&Væ6T6÷VçBÀ ¢†F—F„6÷VçC ¢†F—F„6÷VçBÀ ¢W‡ÆæF÷'”6÷VçC ¢W‡ÆæF÷'”6÷VçBÀ ¢Ö—†VD6÷VçC ¢Ö—†VD6÷VçBÀ ¢&Wf–Wt6÷VçC ¢&Wf–Wt6÷VçBÀ ¢F÷FÄö67W'&Væ6W3 ¢F÷FÄö67W'&Væ6W2À ¢&VfW&Væ6W3 ¢f–æÅ&VfW&Væ6U&W7VÇG0¢Ð¢“° ¢Ð¢6F6‚€¢W'&÷ ¢’° ¢æÇ—¦U&VfW&Væ6W4'FâæF—6&ÆVBÐ¢fÇ6S° ¢æÇ—¦U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢-Š­ŠÝ˜M˜­˜BŠ}˜M˜]‹Š}ŠÍ‹’#° ¢&VfW&Væ6W56÷W&6Uv÷&·76P¢çVW'•6VÆV7F÷$ÆÂ€¢"ç&VfW&Væ6W2ÖæÇ—6—2×&W7VÇB ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢VÆVÖVç@¢’° ¢VÆVÖVçBç&VÖ÷fR‚“° ¢Ð¢“° ¢6öç7BW'&÷$ÖW76vRÐ¢7G&–ær€¢W'&÷#òæÖW76vRÇÀ¢-ŠÝŠýŠ²Ší‹}Š2‹­˜­‹˜]‹‹˜˜â ¢“° ¢6öç7B6fTW'&÷$ÖW76vRÐ¢W66U&VfW&Væ6T…DÔÂ€¢W'&÷$ÖW76vP¢“° ¢WFFU&VfW&Væ6U&öw&W72‡°¢F—FÆS¢-Š­‹‹‹Š]˜=˜]Š}˜BŠ­ŠÝ˜M˜­˜BŠ}˜M˜]‹Š}ŠÍ‹’"À¢FWF–Ã¢W'&÷$ÖW76vRÀ¢W&6VçC¢&VfW&Væ6U&öw&W75W&6VçBÀ¢7FFS¢&W'&÷""À¢6ö×ÆWFVD&F6†W3¢6ö×ÆWFVE&VfW&Væ6T&F6†W2À¢F÷FÄÖFW&–Ç3¢G—Vöb&ö6W76VE&VfW&Væ6W2ÓÒ'VæFVf–æVB"ò&ö6W76VE&VfW&Væ6W2æÆVæwF‚¢À¢6ö×ÆWFVDÖFW&–Ç3¢6ö×ÆWFVE&VfW&Væ6TÖFW&–Ç0¢Ò“° ¢&VfW&Væ6W56÷W&6Uv÷&·76P¢çVW'•6VÆV7F÷"‚"7&VfW&Væ6W2ÖæÇ—6—2Ö6öçF–æW""¢æ–ç6W'DF¦6VçD…DÔÂ€¢&&Vf÷&VVæB"À¢ ¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×&W7VÇB#à ¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2×7FGW2W'&÷"#à ¢)ªŠ­‹‹‹Š­ŠÝ˜M˜­˜BŠ}˜M˜]‹=Š­˜mŠð ¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2Ö–æfò#à ¢G·6fTW'&÷$ÖW76vWÐ ¢ÂöF—cà ¢ÂöF—cà¢ ¢“° ¢6öç6öÆRæW'&÷"€¢-˜‹M˜BŠ­ŠÝ˜M˜­˜B˜Š­˜ŠÝ˜­ŠòŠ}˜M˜]‹Š}ŠÍ‹“¢"À¢W'&÷ ¢“° ¢Ð ¢6öç7B6ö×&U&VfW&Væ6W4'FâÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢&6ö×&R×&VfW&Væ6W2Ö'Fâ ¢“° ¢–b†÷W&F–öå6†VÆÂ’°¢÷W&F–öå6†VÆÂæFF6WBç&VfW&Væ6W4æÇ—¦VBÐ¢ÆFW7EVæ–f–VE&VfW&Væ6W2æÆVæwF‚âò'G'VR"¢&fÇ6R#°¢÷W&F–öå6†VÆÂæFF6WBæ&–&Æ–öw&‡”6ö×&VBÒ&fÇ6R#° ¢–b‡G—Vöb÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²ÓÓÒ&gVæ7F–öâ"’°¢÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²‚“°¢Ð¢Ð ¢–b†6ö×&U&VfW&Væ6W4'Fâ’° ¢6ö×&U&VfW&Væ6W4'Fâæöæ6Æ–6²Ð¢7–æ2gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6ö×&U&VfW&Væ6W4'FâæF—6&ÆVBÒG'VS°¢6ö×&U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜Ò˜]˜-Š}‹˜mŠ’˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’âââ#° ¢G'’° ¢6öç7B&–&Æ–öw&‡’Ð¢v—B&VD&–&Æ–öw&‡”g&öÔ7W'&VçDFö7VÖVçB‚“° ¢6öç7B6ö×&—6öâÐ¢6ö×&UVæ–f–VE&VfW&Væ6W5v—F„&–&Æ–öw&‡’€¢ÆFW7EVæ–f–VE&VfW&Væ6W2À¢&–&Æ–öw&‡¢“° ¢ÆFW7D&–&Æ–öw&‡”6ö×&—6öâÐ¢6ö×&—6öã° ¢6öç7B'V–ÆD&–&Æ–öw&‡”'FâÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢&'V–ÆBÖ&–&Æ–öw&‡’Ö'Fâ ¢“° ¢–b†'V–ÆD&–&Æ–öw&‡”'Fâ’° ¢'V–ÆD&–&Æ–öw&‡”'Fâæöæ6Æ–6²Ð¢7–æ2gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢–b€¢ÆFW7D&–&Æ–öw&‡”6ö×&—6öà¢’° ¢6öç6öÆRçv&â€¢-˜­ŠÍŠ‚Š]ŠÍ‹Š}ŠŠ}˜M˜]˜-Š}‹˜mŠ’Š=˜˜M˜½Šrâ ¢“° ¢&WGW&ã° ¢Ð ¢6öç7Bf–æÄ&–&Æ–öw&‡’Ð¢'V–ÆDf–æÄ&–&Æ–öw&‡’€¢ÆFW7EVæ–f–VE&VfW&Væ6W2À¢ÆFW7D&–&Æ–öw&‡”6ö×&—6öà¢“° ¢6öç6öÆRæÆör€¢-˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜m˜}Š}Šm˜­Š’Š}˜M˜]˜-Š­‹ŠÝŠ“¢"À¢f–æÄ&–&Æ–öw&‡¢“° ¢6öç7B&W7VÇBÐ¢v—Bw&—FTf–æÄ&–&Æ–öw&‡•FôFö7VÖVçB€¢f–æÄ&–&Æ–öw&‡’À¢ÆFW7D&–&Æ–öw&‡”6ö×&—6öà¢“° ¢–b‡&W7VÇBæ7&VFVB’° ¢'V–ÆD&–&Æ–öw&‡”'FâçFW‡D6öçFVçBÐ¢)É2Š­˜RŠ]˜m‹MŠ}Š˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’‚G·&W7VÇBæFFVGÒ–° ¢Ð¢VÇ6R–b‡&W7VÇBæFFVBâ’° ¢'V–ÆD&–&Æ–öw&‡”'FâçFW‡D6öçFVçBÐ¢)É2Š­˜RŠ­ŠÝŠý˜­Š²˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’‚²G·&W7VÇBæFFVGÒ–° ¢Ð¢VÇ6R° ¢'V–ÆD&–&Æ–öw&‡”'FâçFW‡D6öçFVçBÐ¢.)É2˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’˜]˜=Š­˜]˜MŠ’#° ¢Ð ¢6öç7B&–&Æ–öw&‡”'V–ÆD6öçF–æW"Ð¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢&&–&Æ–öw&‡’Ö'V–ÆBÖ6öçF–æW" ¢“° ¢–b†&–&Æ–öw&‡”'V–ÆD6öçF–æW"’° ¢ÆWB&–&Æ–öw&‡•7FGW2Ò"#° ¢–b‡&W7VÇBæ7&VFVB’° ¢&–&Æ–öw&‡•7FGW2Ð¢)É2Š­˜RŠ]˜m‹MŠ}Š˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’‚G·&W7VÇBæFFVGÒ–° ¢Ð¢VÇ6R–b‡&W7VÇBæFFVBâ’° ¢&–&Æ–öw&‡•7FGW2Ð¢)É2Š­˜RŠ­ŠÝŠý˜­Š²˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’‚²G·&W7VÇBæFFVGÒ–° ¢Ð¢VÇ6R° ¢&–&Æ–öw&‡•7FGW2Ð¢.)É2˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’˜]˜=Š­˜]˜MŠ’#° ¢Ð ¢&–&Æ–öw&‡”'V–ÆD6öçF–æW"æ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò&&–&Æ–öw&‡’Ö'V–ÆB×&W7VÇB#à ¢ÆF—`¢6Æ73Ò&&–&Æ–öw&‡’Ö'V–ÆB×F—FÆR&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ†VFW" ¢FF×&VfW&Væ6RÖ6öÆÆ6R×FövvÆP¢FF×&VfW&Væ6RÖ6öÆÆ6R×F&vWCÒ&&–&Æ–öw&‡’Ö'V–ÆBÖ6öçFVçB#à ¢Ç7ãà¢G¶&–&Æ–öw&‡•7FGW7Ð¢Â÷7ãà ¢Ç7â6Æ73Ò'&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ'&÷r#à¢)kà¢Â÷7ãà ¢ÂöF—cà ¢ÆF—`¢–CÒ&&–&Æ–öw&‡’Ö'V–ÆBÖ6öçFVçB ¢6Æ73Ò'&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ6öçFVçB#à ¢ÆF—b6Æ73Ò'&VfW&Væ6W2ÖæÇ—6—2Ö–æfò#à ¢Š­˜RŠ­˜m˜˜­‹Š}˜M‹˜]˜M˜­Š’Š˜mŠÍŠ}ŠÒà ¢ÂöF—cà ¢ÂöF—cà ¢ÂöF—cà¢° ¢Ð ¢Ó° ¢Ð ¢6öç6öÆRæÆör€¢-˜mŠ­˜­ŠÍŠ’˜]˜-Š}‹˜mŠ’˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹“¢"À¢6ö×&—6öà¢“° ¢6öç7B6ö×&—6öä6öçF–æW"Ð¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢'&VfW&Væ6W2Ö6ö×&—6öâÖ6öçF–æW" ¢“° ¢–b†6ö×&—6öä6öçF–æW"’° ¢6ö×&—6öä6öçF–æW"æ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×&W7VÇB#à ¢ÆF—`¢6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×F—FÆR&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ†VFW" ¢FF×&VfW&Væ6RÖ6öÆÆ6R×FövvÆP¢FF×&VfW&Væ6RÖ6öÆÆ6R×F&vWCÒ'&VfW&Væ6W2Ö6ö×&—6öâÖ6öçFVçB#à ¢Ç7ãà¢)É2Š­˜]Š¢Š}˜M˜]˜-Š}‹˜mŠ¢Â÷7ãà ¢Ç7â6Æ73Ò'&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ'&÷r#à¢)k€¢Â÷7ãà ¢ÂöF—cà ¢ÆF—`¢–CÒ'&VfW&Væ6W2Ö6ö×&—6öâÖ6öçFVçB ¢6Æ73Ò'&VfW&Væ6RÖ6öÆÆ6–&ÆRÖ6öçFVçB—2Ö6öÆÆ6VB#à ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×7VÖÖ'’#à ¢ÆF—cà¢Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]˜ŠÝŠýŠ“ ¢Ç7G&öæsà¢G¶6ö×&—6öâçF÷FÅVæ–f–VE&VfW&Væ6W7Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢‹˜mŠ}‹]‹Š}˜M˜-Š}Šm˜]Š“ ¢Ç7G&öæsà¢G¶6ö×&—6öâçF÷FÄ&–&Æ–öw&‡”VçG&–W7Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢Š}˜M˜]‹}Š}Š˜# ¢Ç7G&öæsà¢G¶6ö×&—6öâæÖF6†VD6÷VçGÐ¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢‹­˜­‹˜]˜ŠÍ˜Šò˜˜¢Š}˜M˜-Š}Šm˜]Š“ ¢Ç7G&öæsà¢G¶6ö×&—6öâæÖ—76–ætg&öÔ&–&Æ–öw&‡’æÆVæwF‡Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÆF—cà¢˜]˜ŠÍ˜ŠòŠý˜˜bŠ}‹=Š­‹M˜}Š}Šó ¢Ç7G&öæsà¢G¶6ö×&—6öâçVçW6VD&–&Æ–öw&‡’æÆVæwF‡Ð¢Â÷7G&öæsà¢ÂöF—cà ¢ÂöF—cà ¢G°¢6ö×&—6öâæÖ—76–ætg&öÔ&–&Æ–öw&‡’æÆVæwF€¢ò ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×6V7F–öâ#à ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×6V7F–öâ×F—FÆR#à ¢Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]‹=Š­‹M˜}ŠòŠ˜}Šr˜‹­˜­‹Š}˜M˜]˜ŠÍ˜ŠýŠ’˜˜¢Š}˜M˜-Š}Šm˜]Š ¢Ç7G&öæsà¢G¶6ö×&—6öâæÖ—76–ætg&öÔ&–&Æ–öw&‡’æÆVæwF‡Ð¢Â÷7G&öæsà ¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâÖÆ—7B#à ¢G¶6ö×&—6öâæÖ—76–ætg&öÔ&–&Æ–öw&‡¢æÖ€¢gVæ7F–öâ€¢&VfW&Væ6RÀ¢–æFW€¢’° ¢&WGW&â ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâÖ—FVÒ#à ¢Ç7â6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâÖçVÖ&W"#à¢G¶–æFW‚²Ð¢Â÷7ãà ¢Ç7â6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×FW‡B#à ¢Ç7G&öæsà¢G¶W66U&VfW&Væ6T…DÔÂ€¢&VfW&Væ6SòæWF†÷"ÇÀ¢-˜]ŠM˜M˜‹­˜­‹˜]ŠÝŠýŠò ¢—Ð¢Â÷7G&öæsà ¢G°¢&VfW&Væ6SòçF—FÆP¢ò ¢(	@¢G¶W66U&VfW&Væ6T…DÔÂ€¢&VfW&Væ6RçF—FÆP¢—Ð¢ ¢¢" ¢Ð ¢Â÷7ãà ¢ÂöF—cà¢° ¢Ð¢¢æ¦ö–â‚""—Ð ¢ÂöF—cà ¢ÂöF—cà¢ ¢¢" ¢Ð ¢G°¢6ö×&—6öâçVçW6VD&–&Æ–öw&‡’æÆVæwF€¢ò ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×6V7F–öâ#à ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×6V7F–öâ×F—FÆR#à ¢˜]‹Š}ŠÍ‹’˜]˜ŠÍ˜ŠýŠ’˜˜¢Š}˜M˜-Š}Šm˜]Š’˜˜M˜R˜­˜ý‹Š½‹˜M˜}Šr‹˜M˜’Š}‹=Š­‹M˜}Š}Šð ¢Ç7G&öæsà¢G¶6ö×&—6öâçVçW6VD&–&Æ–öw&‡’æÆVæwF‡Ð¢Â÷7G&öæsà ¢ÂöF—cà ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâÖÆ—7B#à ¢G¶6ö×&—6öâçVçW6VD&–&Æ–öw&‡¢æÖ€¢gVæ7F–öâ€¢—FVÒÀ¢–æFW€¢’° ¢&WGW&â ¢ÆF—b6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâÖ—FVÒ#à ¢Ç7â6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâÖçVÖ&W"#à¢G¶–æFW‚²Ð¢Â÷7ãà ¢Ç7â6Æ73Ò'&VfW&Væ6W2Ö6ö×&—6öâ×FW‡B#à ¢G¶W66U&VfW&Væ6T…DÔÂ€¢—FVÒçFW‡@¢—Ð ¢Â÷7ãà ¢ÂöF—cà¢° ¢Ð¢¢æ¦ö–â‚""—Ð ¢ÂöF—cà ¢ÂöF—cà¢ ¢¢" ¢Ð ¢ÂöF—cà ¢ÂöF—cà¢° ¢Ð ¢6öç7B÷W&F–öå6†VÆÂÐ¢&VfW&Væ6W56÷W&6Uv÷&·76RçVW'•6VÆV7F÷"‚"ç&VfW&Væ6RÖ÷W&F–öâ×6†VÆÂ"“° ¢–b†÷W&F–öå6†VÆÂ’°¢÷W&F–öå6†VÆÂæFF6WBæ&–&Æ–öw&‡”6ö×&VBÒ'G'VR#° ¢–b‡G—Vöb÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²ÓÓÒ&gVæ7F–öâ"’°¢÷W&F–öå6†VÆÂçWFFU&VfW&Væ6T7F–öäFö6²‚“°¢Ð¢Ð ¢6ö×&U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢.)É2Š­˜]Š¢Š}˜M˜]˜-Š}‹˜mŠ’#° ¢Ð¢6F6‚†W'&÷"’° ¢6ö×&U&VfW&Væ6W4'FâçFW‡D6öçFVçBÐ¢-˜]˜-Š}‹˜mŠ’˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’#° ¢6öç6öÆRæW'&÷"€¢-˜‹M˜B˜]˜-Š}‹˜mŠ’˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹“¢"À¢W'&÷ ¢“° ¢Ð¢f–æÆÇ’° ¢6ö×&U&VfW&Væ6W4'FâæF—6&ÆVBÒfÇ6S° ¢Ð ¢Ó° ¢Ð ¢Ó°     ¢Ó° ¢Ð¢“° §Ð ¦gVæ7F–öâ6÷'EVæ–f–VE&VfW&Væ6W2€¢&VfW&Væ6W2À¢÷&FW ¢’° ¢–b€¢'&’æ—4'&’‡&VfW&Væ6W2¢’° ¢&WGW&âµÓ° ¢Ð  ¢6öç7B&W7VÇBÐ¢²ââç&VfW&Væ6W5Ó°  ¢–b€¢÷&FW"ÓÓÒ&WF†÷" ¢’° ¢&W7VÇBç6÷'B€¢gVæ7F–öâ€¢À¢ ¢’° ¢&WGW&â7G&–ær€¢òæWF†÷"ÇÀ¢" ¢’æÆö6ÆT6ö×&R€¢7G&–ær€¢#òæWF†÷"ÇÀ¢" ¢’À¢&" ¢“° ¢Ð¢“° ¢Ð  ¢VÇ6R–b€¢÷&FW"ÓÓÒ'F—FÆR ¢’° ¢&W7VÇBç6÷'B€¢gVæ7F–öâ€¢À¢ ¢’° ¢&WGW&â7G&–ær€¢òçF—FÆRÇÀ¢" ¢’æÆö6ÆT6ö×&R€¢7G&–ær€¢#òçF—FÆRÇÀ¢" ¢’À¢&" ¢“° ¢Ð¢“° ¢Ð  ¢&WGW&â&W7VÇC° §Ð ¦gVæ7F–öâf÷&ÖDfö÷Fæ÷FU&VfW&Væ6R€¢&VfW&Væ6RÀ¢ö67W'&Væ6RÀ¢–æ6ÇVFTWF†÷"ÒG'VP¢’° ¢–b‚&VfW&Væ6R’°¢&WGW&â"#°¢Ð ¢ÆWBF—FÆRÒ7G&–ær‡&VfW&Væ6SòçF—FÆRÇÂ""’çG&–Ò‚“° ¢6öç7BWF†÷"Ð¢7G&–ær€¢&VfW&Væ6SòæWF†÷"ÇÂ" ¢’çG&–Ò‚“° ¢ÆWBföÇVÖRÒ"#°¢ÆWBvRÒ"#°¢ÆWBvU&ævRÒ"#° ¢–b†ö67W'&Væ6R’° ¢föÇVÖRÐ¢7G&–ær€¢ö67W'&Væ6SòçföÇVÖRÇÂ" ¢’çG&–Ò‚“° ¢vRÐ¢7G&–ær€¢ö67W'&Væ6SòçvRÇÂ" ¢’çG&–Ò‚“° ¢vU&ævRÐ¢7G&–ær€¢ö67W'&Væ6SòçvU&ævRÇÂ" ¢’çG&–Ò‚“° ¢Ð ¢ò ¢¢Š]‹Šr˜M˜R˜­ŠÝ˜]˜Bö67W'&Væ6RŠ}˜M˜]˜‹m‹ˆÀ¢¢˜m‹=Š­ŠíŠý˜RŠ=˜˜BÆö6F–öâ˜M˜M˜]‹ŠÍ‹’à¢¢ð¢–b€¢föÇVÖRb`¢vRb`¢vU&ævRb`¢'&’æ—4'&’‡&VfW&Væ6SòæÆö6F–öç2’b`¢&VfW&Væ6RæÆö6F–öç2æÆVæwF€¢’° ¢6öç7BÆö6F–öâÐ¢&VfW&Væ6RæÆö6F–öç5³Ó° ¢föÇVÖRÐ¢7G&–ær€¢Æö6F–öãòçföÇVÖRÇÂ" ¢’çG&–Ò‚“° ¢vRÐ¢7G&–ær€¢Æö6F–öãòçvRÇÂ" ¢’çG&–Ò‚“° ¢vU&ævRÐ¢7G&–ær€¢Æö6F–öãòçvU&ævRÇÂ" ¢’çG&–Ò‚“°¢Ð ¢ÆWBÆö6F–öåFW‡BÒ"#° ¢–b‡föÇVÖRbbvR’° ¢Æö6F–öåFW‡BÐ¢G·föÇVÖWÒòG·vWÖ° ¢Ð¢VÇ6R–b‡föÇVÖRbbvU&ævR’° ¢Æö6F–öåFW‡BÐ¢G·föÇVÖWÒòG·vU&ævWÖ° ¢Ð¢VÇ6R–b‡vU&ævR’° ¢Æö6F–öåFW‡BÐ¢‹RG·vU&ævWÖ° ¢Ð¢VÇ6R–b‡vR’° ¢Æö6F–öåFW‡BÐ¢‹RG·vWÖ°¢Ð ¢òò&VÖ÷fRÆö6F–öâ7Vff—‚g&öÒF—FÆRöæÇ’v†Vâ—G2fÇVR—0¢òòÇ&VG’f–Æ&ÆR6W&FVÇ’æBv–ÆÂ&RVæFVBFòF†Rf÷&ÖGFVB6—FF–öâà¢F—FÆRÒv–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æRææ÷&ÖÆ—¦T&–&Æ–öw&†–5F—FÆR€¢F—FÆRÀ¢WF†÷"À¢Æö6F–öåFW‡@¢“° ¢òòÆö6F–öâ6ÆVçW—2†æFÆVB&÷fRW6–ærW†7BÂ6W&FVÇ’&V6÷fW&VBfÇVW2à¢òòVæÆ&VÆVBG&–Æ–ærçVÖ&W'2&R–çFVçF–öæÆÇ’&W6W'fVBFòfö–BFVÆWF–ærF—FÆRFW‡Bà ¢ÆWB&6RÒ"#° ¢7v—F6‚†6—FF–öå7G–ÆRæf÷&ÖB’° ¢66R'&VfW&Væ6RÖöæÇ’#  ¢&6RÐ¢F—FÆS° ¢'&V³° ¢66R'F—FÆRÖWF†÷"#  ¢&6RÐ¢°¢F—FÆRÀ¢WF†÷ ¢Ð¢æf–ÇFW"„&ööÆVâ¢æ¦ö–â‚-ˆÂ"“° ¢'&V³° ¢66R'F—FÆRÖWF†÷"Öf—'7B#  ¢&6RÐ¢°¢F—FÆRÀ¢–æ6ÇVFTWF†÷ ¢òWF†÷ ¢¢" ¢Ð¢æf–ÇFW"„&ööÆVâ¢æ¦ö–â‚-ˆÂ"“° ¢'&V³° ¢66R&WF†÷"×F—FÆR#  ¢FVfVÇC  ¢&6RÐ¢°¢WF†÷"À¢F—FÆP¢Ð¢æf–ÇFW"„&ööÆVâ¢æ¦ö–â‚-ˆÂ"“° ¢'&V³°¢Ð ¢&WGW&âÆö6F–öåFW‡@¢òG¶&6WÝˆÂG¶Æö6F–öåFW‡GÖ ¢¢&6S°§Ð ¦gVæ7F–öâ'V–ÆEVæ–f–VDfö÷Fæ÷FTÖ‡Væ–f–VE&VfW&Væ6W2’° ¢6öç7BÖÒæWrÖ‚“° ¢–b‚'&’æ—4'&’‡Væ–f–VE&VfW&Væ6W2’’°¢&WGW&âÖ°¢Ð ¢Væ–f–VE&VfW&Væ6W2æf÷$V6‚†gVæ7F–öâ‡&VfW&Væ6R’° ¢6öç7B6—FF–öäVæv–æRÒv–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æS°¢–b€¢6—FF–öäVæv–æRb`¢G—Vöb6—FF–öäVæv–æRæ—4†F—F…F¶‡&–¥&VfW&Væ6RÓÓÒ&gVæ7F–öâ"b`¢6—FF–öäVæv–æRæ—4†F—F…F¶‡&–¥&VfW&Væ6R‡&VfW&Væ6R¢’°¢òò†F—F‚F¶‡&–¢—2æ÷B&–&Æ–öw&†–2&öö²6—FF–öã²ÆVfR—BVçF÷V6†VBà¢&WGW&ã°¢Ð ¢6öç7Bö67W'&Væ6W2Ð¢'&’æ—4'&’‡&VfW&Væ6Sòæö67W'&Væ6W2¢ò&VfW&Væ6Ræö67W'&Væ6W0¢¢µÓ° ¢ö67W'&Væ6W2æf÷$V6‚†gVæ7F–öâ†ö67W'&Væ6R’° ¢ò ¢¢Š}˜M˜]‹‹™˜Š}˜MŠýŠ}Ší˜M˜¢˜M˜MŠÝŠ}‹M˜­Š’˜}˜‚˜]˜Š­Š}ŠÒŠ}˜M‹Š‹rŠ}˜MŠÝ˜-˜­˜-˜¢à¢ ¢¢˜]Š½Š}˜C ¢¢fö÷Fæ÷FRÓ¢¢fö÷Fæ÷FRÓ ¢¢VæFæ÷FRÓ¢¢VæFæ÷FRÓ ¢ ¢¢˜˜MŠr˜m‹Š­˜]Šò‹˜M˜’‹˜-˜RŠ}˜MŠÝŠ}‹M˜­Š’Š}˜M‹Š}˜}‹˜˜¢v÷&Bà¢¢ð ¢6öç7BÖFW&–Ä–BÐ¢7G&–ær€¢ö67W'&Væ6SòæÖFW&–Ä–BÇÀ¢" ¢’çG&–Ò‚“° ¢–b‚ÖFW&–Ä–B’°¢&WGW&ã°¢Ð ¢–b‚Öæ†2†ÖFW&–Ä–B’’°¢Öç6WB€¢ÖFW&–Ä–BÀ¢µÐ¢“°¢Ð ¢6öç7B'V6¶WBÒÖævWB†ÖFW&–Ä–B“°¢òòFòæ÷B6öÆÆ6R'’WF†÷"÷F—FÆS¢öæRæ÷FRÖ’6—FRF†R6ÖRv÷&°¢òòÖ÷&RF†âöæ6RâF†RÆ–6F–öâVæv–æR&W6öÇfW2V6‚6÷W&6Rö67W'&Væ6Rà¢'V6¶WBçW6‚‡° ¢&VfW&Væ6S ¢&VfW&Væ6RÀ ¢ö67W'&Væ6S ¢ö67W'&Væ6RÀ ¢Æö6F–öã¢° ¢föÇVÖS ¢7G&–ær€¢ö67W'&Væ6SòçföÇVÖRÇÀ¢" ¢’çG&–Ò‚’À ¢vS ¢7G&–ær€¢ö67W'&Væ6SòçvRÇÀ¢" ¢’çG&–Ò‚’À ¢vU&ævS ¢7G&–ær€¢ö67W'&Væ6SòçvU&ævRÇÀ¢" ¢’çG&–Ò‚ ¢Ð ¢Ò“° ¢Ò“° ¢Ò“° ¢6öç6öÆRæÆör€¢-˜]˜Š}Š­˜­ŠÒŠí‹˜­‹}Š’Š}˜MŠÝ˜Š}‹M˜¢Š}˜MŠýŠ}Ší˜M˜­Š“¢"À¢'&’æg&öÒ€¢Öæ¶W—2‚¢¢“° ¢&WGW&âÖ° §Ð ¦7–æ2gVæ7F–öâ'V–ÆDfö÷Fæ÷FU7VvvW7F–öç2€¢Væ–f–VDfö÷Fæ÷FTÖÀ¢FDÖ—76–ætWF†÷'2ÒfÇ6RÀ¢öå&öw&W70¢’° ¢&WGW&âv—Bv÷&Bç'Vâ€¢7–æ2gVæ7F–öâ†6öçFW‡B’° ¢6öç7B&öG’Ð¢6öçFW‡BæFö7VÖVçBæ&öG“° ¢6öç7Bfö÷Fæ÷FW2Ð¢&öG’æfö÷Fæ÷FW3° ¢6öç7BVæFæ÷FW2Ð¢&öG’æVæFæ÷FW3° ¢fö÷Fæ÷FW2æÆöB‚&—FV×2"“°¢VæFæ÷FW2æÆöB‚&—FV×2"“° ¢v—B6öçFW‡Bç7–æ2‚“° ¢fö÷Fæ÷FW2æ—FV×2æf÷$V6‚€¢gVæ7F–öâ†æ÷FR’° ¢æ÷FRç&VfW&Væ6RæÆöB‚'FW‡B"“°¢æ÷FRæ&öG’æÆöB‚'FW‡B"“° ¢Ð¢“° ¢VæFæ÷FW2æ—FV×2æf÷$V6‚€¢gVæ7F–öâ†æ÷FR’° ¢æ÷FRç&VfW&Væ6RæÆöB‚'FW‡B"“°¢æ÷FRæ&öG’æÆöB‚'FW‡B"“° ¢Ð¢“° ¢v—B6öçFW‡Bç7–æ2‚“° ¢6öç7B7VvvW7F–öç2Ð¢µÓ°¢6öç7BF÷FÄæ÷FW2Òfö÷Fæ÷FW2æ—FV×2æÆVæwF‚²VæFæ÷FW2æ—FV×2æÆVæwFƒ°¢ÆWB&ö6W76VDæ÷FW2Ò° ¢gVæ7F–öâ&W÷'E7VvvW7F–öå&öw&W72‡6÷W&6RÂæ÷FTçVÖ&W"’°¢&ö6W76VDæ÷FW2²³°¢–b‡G—Vöböå&öw&W72ÓÒ&gVæ7F–öâ"’&WGW&ã°¢G'’°¢öå&öw&W72‡°¢7FvS¢'7VvvW7F–öç2"À¢6÷W&6S¢6÷W&6RÀ¢æ÷FTçVÖ&W#¢æ÷FTçVÖ&W"À¢6ö×ÆWFVDæ÷FW3¢&ö6W76VDæ÷FW2À¢F÷FÄæ÷FW3¢F÷FÄæ÷FW2À¢W&6VçC¢ƒB²ÖF‚ç&÷VæB‚‡&ö6W76VDæ÷FW2òÖF‚æÖ‚‡F÷FÄæ÷FW2Â’’¢"¢Ò“°¢Ò6F6‚†W'&÷"’°¢6öç6öÆRçv&â‚-Š­‹‹‹Š­ŠÝŠý˜­Š²Š­˜-Šý˜RŠ]‹ŠýŠ}Šò˜]˜-Š­‹ŠÝŠ}Š¢Š}˜MŠ­˜Š½˜­˜#¢"ÂW'&÷"“°¢Ð¢Ð ¢ò ¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢Š}˜M˜]‹Š}ŠÍ‹’Š}˜MŠ­˜¢‹=Š˜"‹˜}˜‹˜}Šr˜˜¢Š}˜MŠ­˜Š½˜­˜"à¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢ð ¢6öç7B6VVå&VfW&Væ6W2Ð¢æWr6WB‚“° ¢gVæ7F–öâvWE&VfW&Væ6T¶W’€¢&VfW&Væ6P¢’° ¢–b€¢&VfW&Væ6P¢’° ¢&WGW&â"#° ¢Ð ¢òò˜}˜˜­Š’Š}˜M˜]‹ŠÍ‹’˜m‹]˜­Š“¢Š}˜M˜]ŠM˜M˜˜‹˜m˜Š}˜bŠ}˜M˜=Š­Š}ŠˆÂ˜MŠrŠ}˜M˜]‹‹™˜Š}˜MŠýŠ}Ší˜M˜¢à¢òò˜-ŠòŠ­Š­‹ŠýŠò‹=ŠÍ˜MŠ}Š¢Š}˜M˜=Š­Š}Š‚˜m˜‹=˜rŠ=˜‚Š­ŠíŠ­˜M˜Š=‹˜-Š}˜]˜}Šr˜]‹’Š˜-Š}ŠŠ}˜M˜}˜˜­Š’˜Š}ŠÝŠýŠ’à¢6öç7BWF†÷"Ð¢7G&–ær€¢&VfW&Væ6SòæWF†÷"ÇÀ¢" ¢¢çG&–Ò‚¢çFôÆ÷vW$66R‚“° ¢6öç7BF—FÆRÐ¢7G&–ær€¢&VfW&Væ6SòçF—FÆRÇÀ¢" ¢¢çG&–Ò‚¢çFôÆ÷vW$66R‚“° ¢&WGW&â€¢&Vc¢G¶WF†÷'×ÂG·F—FÆWÖ ¢“° ¢Ð ¢ò ¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢Š­‹}Š˜­‹’Š}˜M˜m‹R˜M˜M˜]˜-Š}‹˜mŠ’˜˜-‹rà¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢ð ¢gVæ7F–öâæ÷&ÖÆ—¦U6V&6…FW‡B€¢fÇVP¢’° ¢&WGW&â7G&–ær€¢fÇVRÇÂ" ¢¢ç&WÆ6R€¢õµÇScD"ÕÇScTeÇScsÒörÀ¢" ¢¢ç&WÆ6R€¢õµÇS#2ÕÇS#eÇS#$ÕÇS#$UÒörÀ¢" ¢¢ç&WÆ6R€¢õµÇ5ÇSÒ²örÀ¢" ¢¢çG&–Ò‚¢çFôÆ÷vW$66R‚“° ¢Ð ¢ò ¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢Š}˜MŠŠÝŠ²‹˜bŠ}˜M‹]˜­‹­Š’Š}˜MŠ=‹]˜M˜­Š’Š}˜M˜=Š}˜]˜MŠ’˜M˜M˜]‹ŠÍ‹’à¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢ð ¢gVæ7F–öâf–æE6÷W&6UFW‡B†÷&–v–æÅFW‡BÂ&VfW&Væ6RÂö67W'&Væ6R’°¢6öç7BFW‡BÒ7G&–ær†÷&–v–æÅFW‡BÇÂ""“°¢–b‚FW‡BçG&–Ò‚’’&WGW&â"#°¢6öç7BVæv–æRÒv–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æS°¢–b‚Væv–æRÇÂG—VöbVæv–æRæf–æEfÆ–FFVE6÷W&6U7âÓÒ&gVæ7F–öâ"’&WGW&â"#°¢6öç7BfÆ–FFRÒ6æF–FFRÓâVæv–æRæf–æEfÆ–FFVE6÷W&6U7â‡FW‡BÂ6æF–FFR“° ¢òò&VfW"F†RW†7B6÷W&6R7â&WGW&æVBf÷"F†—2’ö67W'&Væ6Rà¢6öç7Bö67W'&Væ6Tæ6†÷"ÒfÆ–FFR†ö67W'&Væ6Sòç6÷W&6UFW‡B“°¢–b†ö67W'&Væ6Tæ6†÷"’&WGW&âö67W'&Væ6Tæ6†÷#° ¢6öç7Bf&–çG2Ò'&’æ—4'&’‡&VfW&Væ6Sòçf&–çG2’ò&VfW&Væ6Rçf&–çG2¢µÓ°¢gVæ7F–öâvWEf&–çEFW‡B†—FVÒ’°¢–b‡G—Vöb—FVÒÓÓÒ'7G&–ær"’&WGW&â—FVÒçG&–Ò‚“°¢–b‚—FVÒÇÂG—Vöb—FVÒÓÒ&ö&¦V7B"’&WGW&â"#°¢&WGW&â7G&–ær†—FVÒçFW‡BÇÂ—FVÒæ÷&–v–æÅFW‡BÇÂ—FVÒæ6ÆVæVEFW‡BÇÂ—FVÒæ6—FF–öâÇÂ—FVÒçfÇVRÇÂ""’çG&–Ò‚“°¢Ð ¢6öç7BÖFW&–Ä–BÒ7G&–ær†ö67W'&Væ6SòæÖFW&–Ä–BÇÂ""“°¢6öç7B&æ¶VBÒf&–çG2æÖ†gVæ7F–öâ†—FVÒÂ–æFW‚’°¢6öç7B66÷VDÖFW&–ÂÒ7G&–ær†—FVÓòæÖFW&–Ä–BÇÂ""“°¢òò7VÆÆ–ærg&öÒæ÷F†W"æ÷FR×W7BæWfW"æ6†÷"F†—2ö67W'&Væ6Rà¢–b†ÖFW&–Ä–Bbb66÷VDÖFW&–ÂÓÒÖFW&–Ä–B’&WGW&âçVÆÃ°¢ÆWB66÷&RÒ°¢–b†ÖFW&–Ä–Bbb66÷VDÖFW&–ÂÓÓÒÖFW&–Ä–B’66÷&R³Ò°¢–b†ö67W'&Væ6Sòç6÷W&6Rbb7G&–ær†—FVÓòç6÷W&6RÇÂ""’ÓÓÒ7G&–ær†ö67W'&Væ6Rç6÷W&6R’’66÷&R³Ò°¢–b†ö67W'&Væ6Sòææ÷FTçVÖ&W"ÒçVÆÂbb7G&–ær†—FVÓòææ÷FTçVÖ&W"óò""’ÓÓÒ7G&–ær†ö67W'&Væ6Rææ÷FTçVÖ&W"’’66÷&R³ÒS°¢6öç7B6æF–FFRÒvWEf&–çEFW‡B†—FVÒ“°¢&WGW&â²FW‡C¢6æF–FFRÂ66÷&RÂÆVæwFƒ¢Væv–æRææ÷&ÖÆ—¦T–FVçF—G•FW‡B†6æF–FFR’æÆVæwF‚Â–æFW‚Ó°¢Ò’æf–ÇFW"†—FVÒÓâ—FVÒbb—FVÒçFW‡Bbb—FVÒçFW‡BÓÒ%¶ö&¦V7Bö&¦V7EÒ"bb—FVÒæÆVæwF‚ãÒB¢ç6÷'B‚†Â"’Óâ"ç66÷&RÒç66÷&RÇÂ"æÆVæwF‚ÒæÆVæwF‚ÇÂæ–æFW‚Ò"æ–æFW‚“° ¢f÷"†6öç7B—FVÒöb&æ¶VB’°¢6öç7BfÆ–FFVBÒfÆ–FFR†—FVÒçFW‡B“°¢–b‡fÆ–FFVB’&WGW&âfÆ–FFVC°¢Ð ¢&WGW&âVæv–æRæf–æEVæ—VT&–&Æ–öw&†–4æ6†÷"†÷&–v–æÅFW‡BÂ&VfW&Væ6R’ÇÂ"#°¢Ð ¢ò ¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢˜}˜BŠ}˜M˜]ŠM˜M˜˜]˜ŠÍ˜ŠòŠ=‹]˜M˜½Šr˜˜¢Š}˜MŠÝŠ}‹M˜­Š‰ð¢ ¢¢˜}‹Šr˜}˜‚Š}˜M‹mŠ}Š‹rŠ}˜MŠÍŠý˜­ŠòŠ}˜M˜ŠÝ˜­Šòà¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢ð ¢gVæ7F–öâWF†÷$W†—7G4–å6÷W&6R†÷&–v–æÅFW‡BÂ&VfW&Væ6R’°¢6öç7B6÷W&6RÒæ÷&ÖÆ—¦U6V&6…FW‡B†÷&–v–æÅFW‡B“°¢–b‚6÷W&6R’&WGW&âfÇ6S° ¢6öç7B6æF–FFW2Ò°¢&VfW&Væ6SòæWF†÷$gVÆÂÀ¢&VfW&Væ6SòæWF†÷ ¢ÒæÖ†æ÷&ÖÆ—¦U6V&6…FW‡B’æf–ÇFW"„&ööÆVâ“° ¢&WGW&â6æF–FFW2ç6öÖR†6æF–FFRÓâ6÷W&6Ræ–æ6ÇVFW2†6æF–FFR’“°¢Ð ¢ò ¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢˜]‹Š}˜MŠÍŠ’Š}˜MŠÝ˜Š}‹M˜ ¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢ð ¢7–æ2gVæ7F–öâFDæ÷FW2€¢æ÷FW2À¢6÷W&6P¢’°¢f÷"†ÆWB–æFW‚Ò²–æFW‚Âæ÷FW2æÆVæwFƒ²–æFW‚²²’°¢6öç7Bæ÷FRÒæ÷FW5¶–æFW…Ó°¢6öç7Bæ÷FTçVÖ&W"Ð¢–æFW‚²° ¢6öç7BÖFW&–Ä–BÐ¢G·6÷W&6WÒÒG¶–æFW‚²Ö° ¢6öç7B÷&–v–æÅFW‡BÐ¢7G&–ær€¢æ÷FRæ&öG“òçFW‡BÇÀ¢" ¢¢çG&–Ò‚“° ¢6öç7BÖF6†W2Ð¢Væ–f–VDfö÷Fæ÷FTÖævWB€¢ÖFW&–Ä–@¢’ÇÂµÓ° ¢–b€¢ÖF6†W2æÆVæwF‚ÓÓÒ ¢’°¢&W÷'E7VvvW7F–öå&öw&W72‡6÷W&6RÂæ÷FTçVÖ&W"“°¢–b‚†–æFW‚²’RRÓÓÒ’°¢v—BæWr&öÖ—6R†gVæ7F–öâ‡&W6öÇfR’²6WEF–ÖV÷WB‡&W6öÇfRÂ“²Ò“°¢Ð¢6öçF–çVS°¢Ð ¢6öç7B&VfW&Væ6W2Ð¢ÖF6†W2æÖ€¢gVæ7F–öâ€¢—FVÐ¢’° ¢&WGW&â—FVÒç&VfW&Væ6S° ¢Ð¢“° ¢6öç7B6÷W&6UFW‡G2Ð¢ÖF6†W2æÖ€¢gVæ7F–öâ€¢—FVÐ¢’° ¢6öç7B¶æ÷våf&–çBÒf–æE6÷W&6UFW‡B€¢÷&–v–æÅFW‡BÀ¢—FVÒç&VfW&Væ6RÀ¢—FVÒæö67W'&Væ6P¢“° ¢&WGW&â¶æ÷våf&–çBÇÀ¢v–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æRæf–æEVæ—VT&–&Æ–öw&†–4æ6†÷"€¢÷&–v–æÅFW‡BÀ¢—FVÒç&VfW&Væ6P¢“° ¢Ð¢“° ¢6öç7B7VvvW7FVEFW‡G2Ð¢ÖF6†W2æÖ€¢gVæ7F–öâ€¢—FVÒÀ¢–æFW€¢’° ¢6öç7B&VfW&Væ6RÐ¢—FVÒç&VfW&Væ6S° ¢6öç7B&VfW&Væ6T¶W’Ð¢vWE&VfW&Væ6T¶W’€¢&VfW&Væ6P¢“° ¢ò ¢¢˜}˜BŠ}˜M˜]ŠM˜M˜˜]˜ŠÍ˜ŠòŠ=‹]˜M˜½Šr˜˜¢Š}˜MŠÝŠ}‹M˜­Š‰ð¢¢ð¢6öç7BWF†÷$W†—7G2Ð¢WF†÷$W†—7G4–å6÷W&6R€¢6÷W&6UFW‡G5¶–æFW…ÒÀ¢&VfW&Væ6P¢“° ¢ÆWB–æ6ÇVFTWF†÷"ÒG'VS°¢ÆWB—4f—'7DÖVçF–öâÒfÇ6S° ¢ò ¢¢˜m˜]‹s ¢¢Š}˜M˜=Š­Š}Š‚˜Š}˜M˜]ŠM˜M˜‹˜mŠòŠ=˜˜B‹˜=‹˜˜-‹p¢¢ð¢–b€¢6—FF–öå7G–ÆRæf÷&ÖBÓÓÒ'F—FÆRÖWF†÷"Öf—'7B ¢’° ¢—4f—'7DÖVçF–öâÒ6VVå&VfW&Væ6W2æ†2‡&VfW&Væ6T¶W’“°¢–æ6ÇVFTWF†÷"Ò—4f—'7DÖVçF–öã° ¢–b€¢&VfW&Væ6T¶W¢’° ¢6VVå&VfW&Væ6W2æFB€¢&VfW&Væ6T¶W¢“° ¢Ð ¢Ð ¢ò ¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢Š}˜M‹mŠ}Š‹rŠ}˜MŠÍŠý˜­Šó ¢ ¢¢Š]‹Šr˜=Š}˜bŠ}˜M˜]ŠM˜M˜‹­˜­‹˜]˜ŠÍ˜Šò˜˜¢Š}˜MŠÝŠ}‹M˜­ŠˆÀ¢¢˜˜MŠr˜m‹m˜­˜˜rŠ]˜MŠrŠ]‹ŠrŠ}ŠíŠ­Š}‹Š}˜M˜]‹=Š­ŠíŠý˜R‹˜M˜2à¢¢ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢¢ð ¢–b€¢WF†÷$W†—7G2b`¢FDÖ—76–ætWF†÷'0¢’° ¢–æ6ÇVFTWF†÷"Ð¢fÇ6S° ¢Ð ¢ò ¢¢Š]‹Šr˜M˜R˜­˜ŠÍŠò˜]ŠM˜M˜Š=‹]˜M˜½Šr˜˜¢Š˜­Š}˜mŠ}Š¢Š}˜M˜]‹ŠÍ‹ˆÀ¢¢˜˜MŠr˜­˜ŠÍŠò˜]Šr˜­˜]˜=˜bŠ]‹mŠ}˜Š­˜rà¢¢ð¢–b€¢&VfW&Væ6SòæWF†÷"b`¢&VfW&Væ6SòæWF†÷$gVÆÀ¢’° ¢–æ6ÇVFTWF†÷"Ð¢fÇ6S° ¢Ð ¢–b€¢6—FF–öå7G–ÆRæf÷&ÖBÓÓÒ'F—FÆRÖWF†÷"Öf—'7B"b`¢—4f—'7DÖVçF–öâb`¢6÷W&6UFW‡G5¶–æFW…Ð¢’°¢6öç7Bf—'7DÖVçF–öä'V–ÆFW"Òv–æF÷räf—'7DÖVçF–öä6—FF–öã°¢–b†f—'7DÖVçF–öä'V–ÆFW"bbG—Vöbf—'7DÖVçF–öä'V–ÆFW"æ'V–ÆBÓÓÒ&gVæ7F–öâ"’°¢&WGW&âf—'7DÖVçF–öä'V–ÆFW"æ'V–ÆB€¢6÷W&6UFW‡G5¶–æFW…ÒÀ¢&VfW&Væ6RÀ¢–æ6ÇVFTWF†÷ ¢ò‡&VfW&Væ6RæWF†÷$gVÆÂÇÂ&VfW&Væ6RæWF†÷"ÇÂ""¢¢""À¢&ööÆVâ†–æ6ÇVFTWF†÷"bbFDÖ—76–ætWF†÷'2¢“°¢Ð ¢òòf–Â6Æ÷6VC¢&W6W'fRF†R÷&–v–æÂgVÆÂ6—FF–öâ–`¢òòF†Rfö7W6VBf—'7BÖÖVçF–öâ†VÇW"—2Væf–Æ&ÆRà¢&WGW&â6÷W&6UFW‡G5¶–æFW…Ó°¢Ð ¢&WGW&âf÷&ÖDfö÷Fæ÷FU&VfW&Væ6R€¢&VfW&Væ6RÀ¢—FVÒæö67W'&Væ6RÀ¢–æ6ÇVFTWF†÷ ¢“° ¢Ð¢“° ¢7VvvW7F–öç2çW6‚‡° ¢6÷W&6S ¢6÷W&6RÀ ¢æ÷FTçVÖ&W# ¢æ÷FTçVÖ&W"À ¢ÖFW&–Ä–C ¢ÖFW&–Ä–BÀ ¢÷&–v–æÅFW‡C ¢÷&–v–æÅFW‡BÀ ¢&VfW&Væ6S ¢&VfW&Væ6W5³ÒÇÀ¢çVÆÂÀ ¢7VvvW7FVEFW‡C ¢7VvvW7FVEFW‡G5³ÒÇÀ¢""À ¢&VfW&Væ6W3 ¢&VfW&Væ6W2À ¢7VvvW7FVEFW‡G3 ¢7VvvW7FVEFW‡G2À ¢6÷W&6UFW‡G3 ¢6÷W&6UFW‡G0 ¢Ò“° ¢&W÷'E7VvvW7F–öå&öw&W72‡6÷W&6RÂæ÷FTçVÖ&W"“° ¢òò––VÆBW&–öF–6ÆÇ’6òv÷&Bw2F6²æR6â–çBF†RWFFVB&öw&W72à¢–b‚†–æFW‚²’RRÓÓÒ’°¢v—BæWr&öÖ—6R†gVæ7F–öâ‡&W6öÇfR’²6WEF–ÖV÷WB‡&W6öÇfRÂ“²Ò“°¢Ð¢Ð¢Ð ¢v—BFDæ÷FW2€¢fö÷Fæ÷FW2æ—FV×2À¢&fö÷Fæ÷FR ¢“° ¢v—BFDæ÷FW2€¢VæFæ÷FW2æ—FV×2À¢&VæFæ÷FR ¢“° ¢&WGW&â7VvvW7F–öç3° ¢Ð¢“° §Ð  ¦7–æ2gVæ7F–öâÇ”fö÷Fæ÷FU7VvvW7F–öç2†fö÷Fæ÷FU7VvvW7F–öç2’°¢6öç7BVæv–æRÒv–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æS°¢–b‚Væv–æRÇÂG—VöbVæv–æRæÇ’ÓÒ&gVæ7F–öâ"’°¢F‡&÷ræWrW'&÷"‚-˜]ŠÝ‹˜2Š}‹=Š­ŠŠýŠ}˜BŠ}˜MŠ­˜Š½˜­˜-Š}Š¢‹­˜­‹˜]Š­Š}ŠÒâŠ=‹ŠòŠ­ŠÝ˜]˜­˜BŠ}˜MŠ]‹mŠ}˜Š’â"“°¢Ð¢&WGW&âv—BVæv–æRæÇ’†fö÷Fæ÷FU7VvvW7F–öç2“°§Ð  ¦gVæ7F–öâÖW&vTWV—fÆVçE&VfW&Væ6W2‡&VfW&Væ6W2’° ¢6öç7BÖW&vVBÒµÓ° ¢gVæ7F–öâ6ÆVâ‡fÇVR’° ¢&WGW&â7G&–ær€¢fÇVRóò" ¢¢çG&–Ò‚¢ç&WÆ6R€¢õÇ2²örÀ¢" ¢¢ç&WÆ6R€¢õ²âÍˆÃ­‰µÒ²BörÀ¢" ¢“° ¢Ð ¢gVæ7F–öâF—FÆT¶W’‡F—FÆR’° ¢&WGW&âv–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æRævWD–FVçF—G•FW‡B€¢6ÆVâ‡F—FÆR¢¢ç&WÆ6R€¢õíŠ}˜M˜òÀ¢-Š}˜B ¢¢çFôÆ÷vW$66R‚“° ¢Ð ¢ò ¢¢Š=˜‹]Š}˜Š­Šý˜B‹˜M˜’Š=˜bŠ}˜M‹˜m˜Š}˜b˜-Šò˜­˜=˜˜`¢¢‹M‹ŠÝ˜½ŠrŠ=˜‚ŠÝŠ}‹M˜­Š’Š=˜‚Š­‹˜M˜­˜-˜½Šr˜M˜=Š­Š}Š‚Š-Ší‹à¢ ¢¢˜MŠr˜m‹=Š­‹˜]˜M˜}Šr˜MŠí˜M˜"˜]‹Š}ŠÍ‹’ŠÍŠý˜­ŠýŠˆÀ¢¢˜Š]˜m˜]Šr˜M˜]˜m‹’Šý˜]ŠÂ˜}˜˜­Š­˜­˜b˜]ŠíŠ­˜M˜Š­˜­˜bà¢¢ð¢gVæ7F–öâ—4FW&—fVEv÷&µF—FÆR€¢F—FÆP¢’° ¢6öç7BfÇVRÐ¢F—FÆT¶W’€¢F—FÆP¢“° ¢&WGW&â€¢õí‹M‹ŠÕÇ2²òçFW7B‡fÇVR’ÇÀ¢õíŠÝŠ}‹M˜­Š•Ç2²òçFW7B‡fÇVR’ÇÀ¢õíŠ­‹˜M˜­˜%Ç2²òçFW7B‡fÇVR’ÇÀ¢õíŠ}˜MŠ­‹˜M˜­˜%Ç2²òçFW7B‡fÇVR’ÇÀ¢õí˜]ŠíŠ­‹]‹Ç2²òçFW7B‡fÇVR’ÇÀ¢õíŠ­˜MŠí˜­‹UÇ2²òçFW7B‡fÇVR¢“° ¢Ð ¢&VfW&Væ6W2æf÷$V6‚€¢gVæ7F–öâ€¢&VfW&Væ6P¢’° ¢6öç7BWF†÷"Ð¢6ÆVâ€¢&VfW&Væ6RæWF†÷ ¢“° ¢6öç7BF—FÆRÐ¢v–æF÷räfö÷Fæ÷FT6—FF–öäVæv–æRævWD–FVçF—G•FW‡B€¢6ÆVâ‡&VfW&Væ6RçF—FÆR¢“° ¢6öç7B7W'&VçEF—FÆT¶W’Ð¢F—FÆT¶W’€¢F—FÆP¢“° ¢ÆWBW†—7F–ærÐ¢ÖW&vVBæf–æB€¢gVæ7F–öâ€¢—FVÐ¢’° ¢–b€¢WF†÷"b`¢—FVÒæWF†÷"b`¢WF†÷"ÓÐ¢6ÆVâ€¢—FVÒæWF†÷ ¢¢’° ¢&WGW&âfÇ6S° ¢Ð ¢6öç7BW†—7F–æuF—FÆT¶W’Ð¢F—FÆT¶W’€¢—FVÒçF—FÆP¢“° ¢ò ¢¢ÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢¢Š]‹Šr˜=Š}˜bŠ=ŠÝŠòŠ}˜M‹˜m˜Š}˜m˜­˜b‹˜]˜M˜½Šr˜]‹MŠ­˜-˜½Šp¢¢˜]Š½˜B‹M‹ŠÒýŠÝŠ}‹M˜­Š’ýŠ­‹˜M˜­˜-ˆÂ˜˜MŠr˜mŠý˜]ŠÍ˜r˜]‹¢¢Š}˜M‹˜m˜Š}˜bŠ}˜MŠ=‹]˜M˜¢Š˜]ŠÍ‹ŠòŠ}˜MŠ­‹MŠ}Š˜rà¢¢ÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢¢ð¢–b€¢7W'&VçEF—FÆT¶W’ÓÐ¢W†—7F–æuF—FÆT¶W’b`¢€¢—4FW&—fVEv÷&µF—FÆR€¢F—FÆP¢’ÇÀ¢—4FW&—fVEv÷&µF—FÆR€¢—FVÒçF—FÆP¢¢¢’° ¢&WGW&âfÇ6S° ¢Ð ¢ò ¢¢Š}˜MŠ­˜ŠÝ˜­Šò˜­˜=˜˜b‹˜mŠòŠ}˜MŠ­‹}Š}Š˜"Š}˜MŠÝ˜-˜­˜-˜ ¢¢Š‹ŠòŠ}˜MŠ­˜m‹˜­˜ˆÂ˜MŠrŠ˜]ŠÍ‹ŠòŠ}ŠÝŠ­˜Š}Š‹˜m˜Š}˜`¢¢‹˜m˜Š}˜m˜½ŠrŠ-Ší‹à¢¢ð¢&WGW&â€¢7W'&VçEF—FÆT¶W’ÓÓÐ¢W†—7F–æuF—FÆT¶W¢“° ¢Ð¢“° ¢–b€¢W†—7F–æp¢’° ¢ÖW&vVBçW6‚‡° ¢ââç&VfW&Væ6RÀ ¢òòvR÷föÇVÖR7Vff—†W2&VÆöærFòö67W'&Væ6RÖWFFFÂæWfW"FòF†Rv÷&²F—FÆRà¢F—FÆS¢F—FÆRÀ ¢Æö6F–öç3 ¢'&’æ—4'&’€¢&VfW&Væ6RæÆö6F–öç0¢¢ò°¢ââç&VfW&Væ6RæÆö6F–öç0¢Ð¢¢µÒÀ ¢f&–çG3 ¢'&’æ—4'&’€¢&VfW&Væ6Rçf&–çG0¢¢ò°¢ââç&VfW&Væ6Rçf&–çG0¢Ð¢¢µÒÀ ¢ö67W'&Væ6W3 ¢'&’æ—4'&’€¢&VfW&Væ6Ræö67W'&Væ6W0¢¢ò°¢ââç&VfW&Væ6Ræö67W'&Væ6W0¢Ð¢¢µÐ ¢Ò“° ¢&WGW&ã° ¢Ð ¢6öç7B–æ6öÖ–ætgVÆÄWF†÷"Ò6ÆVâ‡&VfW&Væ6RæWF†÷$gVÆÂ“°¢6öç7BW†—7F–ætgVÆÄWF†÷"Ò6ÆVâ†W†—7F–æræWF†÷$gVÆÂ“°¢–b€¢–æ6öÖ–ætgVÆÄWF†÷"b`¢‚W†—7F–ætgVÆÄWF†÷"ÇÂW†—7F–ætgVÆÄWF†÷"ÓÓÒ6ÆVâ†W†—7F–æræWF†÷"’¢’°¢W†—7F–æræWF†÷$gVÆÂÒ–æ6öÖ–ætgVÆÄWF†÷#°¢Ð ¢ò ¢¢˜MŠr˜m‹­˜­™‹‹˜m˜Š}˜bŠ}˜M˜]‹ŠÍ‹’Š}˜M˜]˜ŠÍ˜Šð¢¢Š]˜M˜’‹˜m˜Š}˜bŠ=‹}˜˜B˜M˜]ŠÍ‹ŠòŠ=˜m˜rŠ=‹}˜˜Bà¢¢ð¢–b€¢6ÆVâ€¢W†—7F–ærçF—FÆP¢¢’° ¢W†—7F–ærçF—FÆRÐ¢F—FÆS° ¢Ð ¢ò ¢¢Æö6F–öç0¢¢ð¢€¢&VfW&Væ6RæÆö6F–öç2ÇÀ¢µÐ¢’æf÷$V6‚€¢gVæ7F–öâ€¢Æö6F–öà¢’° ¢6öç7BW†—7G2Ð¢W†—7F–æræÆö6F–öç2ç6öÖR€¢gVæ7F–öâ€¢öÆ@¢’° ¢&WGW&â€¢7G&–ær€¢öÆBçföÇVÖRóð¢" ¢’ÓÓÐ¢7G&–ær€¢Æö6F–öâçföÇVÖRóð¢" ¢’b`¢7G&–ær€¢öÆBçvRóð¢" ¢’ÓÓÐ¢7G&–ær€¢Æö6F–öâçvRóð¢" ¢’b`¢7G&–ær€¢öÆBçvU&ævRóð¢" ¢’ÓÓÐ¢7G&–ær€¢Æö6F–öâçvU&ævRóð¢" ¢¢“° ¢Ð¢“° ¢–b€¢W†—7G0¢’° ¢W†—7F–æræÆö6F–öç2çW6‚€¢Æö6F–öà¢“° ¢Ð ¢Ð¢“° ¢ò ¢¢f&–çG0¢¢ð¢€¢&VfW&Væ6Rçf&–çG2ÇÀ¢µÐ¢’æf÷$V6‚€¢gVæ7F–öâ€¢f&–ç@¢’° ¢òòf&–çG2Ö’&R7G&–æw2÷"7G'V7GW&VBö&¦V7G27V6‚0¢òò²FW‡BÂ6÷W&6RÂæ÷FTçVÖ&W"ÂÖFW&–Ä–BÒâæWfW"7G&–æv–g¢òòâö&¦V7BFò%¶ö&¦V7Bö&¦V7EÒ"æB7F÷&RF†B26—FF–öâà¢6öç7BvWEf&–çEFW‡BÒgVæ7F–öâ†—FVÒ’°¢–b‡G—Vöb—FVÒÓÓÒ'7G&–ær"’&WGW&â6ÆVâ†—FVÒ“°¢–b‚—FVÒÇÂG—Vöb—FVÒÓÒ&ö&¦V7B"’&WGW&â"#°¢&WGW&â6ÆVâ€¢—FVÒçFW‡BÇÀ¢—FVÒæ÷&–v–æÅFW‡BÇÀ¢—FVÒæ6ÆVæVEFW‡BÇÀ¢—FVÒæ6—FF–öâÇÀ¢—FVÒçfÇVRÇÀ¢" ¢“°¢Ó° ¢6öç7BfÇVRÒvWEf&–çEFW‡B‡f&–çB“°¢–b‚fÇVR’&WGW&ã° ¢6öç7B¶W’ÒfÇVP¢ææ÷&ÖÆ—¦R‚$äd2"¢ç&WÆ6R‚õÇ2²örÂ""¢çFôÆ÷vW$66R‚“° ¢6öç7B66÷T¶W’ÒgVæ7F–öâ†—FVÒ’°¢–b‚—FVÒÇÂG—Vöb—FVÒÓÒ&ö&¦V7B"’&WGW&â&ÆVv7’#°¢&WGW&â°¢7G&–ær†—FVÒæÖFW&–Ä–BÇÂ""’À¢7G&–ær†—FVÒç6÷W&6RÇÂ""’À¢7G&–ær†—FVÒææ÷FTçVÖ&W"óò""¢Òæ¦ö–â‚'Â"“°¢Ó° ¢6öç7BW†—7G2ÒW†—7F–ærçf&–çG2ç6öÖR†gVæ7F–öâ†—FVÒ’°¢6öç7BöÆEfÇVRÒvWEf&–çEFW‡B†—FVÒ“°¢&WGW&âöÆEfÇVRb`¢öÆEfÇVRææ÷&ÖÆ—¦R‚$äd2"¢ç&WÆ6R‚õÇ2²örÂ""¢çFôÆ÷vW$66R‚’ÓÓÒ¶W’b`¢66÷T¶W’†—FVÒ’ÓÓÒ66÷T¶W’‡f&–çB“°¢Ò“° ¢–b‚W†—7G2’°¢W†—7F–ærçf&–çG2çW6‚€¢f&–çBbbG—Vöbf&–çBÓÓÒ&ö&¦V7B ¢ò²ââçf&–çBÂFW‡C¢fÇVRÐ¢¢fÇVP¢“°¢Ð ¢Ð¢“° ¢ ¢ò ¢¢ö67W'&Væ6W0¢¢ð¢€¢&VfW&Væ6Ræö67W'&Væ6W2ÇÀ¢µÐ¢’æf÷$V6‚€¢gVæ7F–öâ€¢ö67W'&Væ6P¢’° ¢òò&W6W'fRö67W'&Væ6R×VÇF—Æ–6—G’âWVÂ&–&Æ–öw&†–0¢òò–FVçF—G’æBWVÂvRÖWFFFFòæ÷B&÷fRF†BGvð¢òò6—FF–öç2–âF†R6ÖRæ÷FR&RF†R6ÖRFW‡GVÂV&æ6Rà¢W†—7F–æræö67W'&Væ6W2çW6‚†ö67W'&Væ6R“° ¢Ð¢“° ¢W†—7F–æræ6öæf–FVæ6RÐ¢ÖF‚æÖ‚€¢çVÖ&W"€¢W†—7F–æræ6öæf–FVæ6Róð¢ ¢’À¢çVÖ&W"€¢&VfW&Væ6Ræ6öæf–FVæ6Róð¢ ¢¢“° ¢W†—7F–ærææVVG5&Wf–WrÐ¢&ööÆVâ€¢W†—7F–ærææVVG5&Wf–WrÇÀ¢&VfW&Væ6RææVVG5&Wf–Wp¢“° ¢Ð¢“° ¢&WGW&âÖW&vVC°§Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò66÷RVÆVÖVçG0¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦6öç7B66÷T'FâÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'66÷RÖ'Fâ"“° ¦6öç7B66÷UæVÂÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'66÷R×æVÂ"“° ¦6öç7B66÷TÆ&VÂÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'66÷RÖÆ&VÂ"“° ¦6öç7B66÷U7FGW2Ð¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'66÷R×7FGW2"“° ¦6öç7B66÷T6ÆV"Ð¢Fö7VÖVçBævWDVÆVÖVçD'”–B‚'66÷RÖ6ÆV""“°  ¦gVæ7F–öâWFFU66÷U7FGW2‚’° ¢–b€¢66÷U7FGW2ÇÀ¢66÷TÆ&VÀ¢’° ¢&WGW&ã° ¢Ð  ¢–b€¢&W6V&6…66÷Rb`¢&W6V&6…66÷RææÖP¢’° ¢66÷TÆ&VÂçFW‡D6öçFVçBÐ¢&W6V&6…66÷RææÖS°  ¢66÷U7FGW2æ6Æ74Æ—7BæFB€¢&7F—fR ¢“° ¢Ð ¢VÇ6R° ¢66÷TÆ&VÂçFW‡D6öçFVçBÐ¢"#° ¢66÷U7FGW2æ6Æ74Æ—7Bç&VÖ÷fR€¢&7F—fR ¢“° ¢Ð §Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6ÆV"66÷P¢òòŠ]˜M‹­Š}Š˜m‹}Š}˜"Š}˜MŠŠÝŠ°¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b‡66÷T6ÆV"’° ¢66÷T6ÆV"æöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢&W6V&6…66÷RÒçVÆÃ° ¢WFFU66÷U7FGW2‚“° ¢Ó° §Ð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò66÷R'WGFöà¢òò˜Š­ŠÒ˜Š]‹­˜MŠ}˜"˜M˜ŠÝŠ’˜m‹}Š}˜"Š}˜MŠŠÝŠ°¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b‡66÷T'Fâbb66÷UæVÂ’° ¢6öç6öÆRæÆör€¢%44õS¢"À¢66÷T'FâÀ¢66÷UæVÀ¢“° ¢66÷T'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢6öç6öÆRæÆör€¢%44õR4Ä”4² ¢“° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢6öç7B—4÷VâÐ¢66÷UæVÂæ6Æ74Æ—7Bæ6öçF–ç2€¢&÷Vâ ¢“°  ¢–b†—4÷Vâ’° ¢66÷UæVÂæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢'G'VR ¢“° ¢&WGW&ã° ¢Ð  ¢66÷UæVÂæ6Æ74Æ—7BæFB€¢&÷Vâ ¢“° ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢&fÇ6R ¢“° ¢Ó°  ¢òòŠ]‹­˜MŠ}˜"Š}˜M˜M˜ŠÝŠ’‹˜mŠòŠ}˜M˜m˜-‹ŠíŠ}‹ŠÍ˜}Šp¢Fö7VÖVçBæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ†R’° ¢–b€¢66÷UæVÂæ6öçF–ç2†RçF&vWB’b`¢66÷T'Fâæ6öçF–ç2†RçF&vWB¢’° ¢66÷UæVÂæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢'G'VR ¢“° ¢Ð ¢Ð¢“° §Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò66÷R÷F–öç0¢òòŠ}˜MŠ­˜m˜-˜BŠýŠ}Ší˜B˜M˜ŠÝŠ’˜m‹}Š}˜"Š}˜MŠŠÝŠ°¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b€¢66÷UæVÀ¢’° ¢6öç7B66÷UæVÄ6öçFVçBÐ¢66÷UæVÂçVW'•6VÆV7F÷"€¢"ç66÷R×æVÂÖ6öçFVçB ¢“° ¢6öç7B66÷UæVÅF—FÆRÐ¢66÷UæVÂçVW'•6VÆV7F÷"€¢"ç66÷R×æVÂ×F—FÆR ¢“°   ¢gVæ7F–öâ6†÷u66÷T†öÖR‚’° ¢66÷UæVÅF—FÆRçFW‡D6öçFVçBÐ¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²#°  ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ÷F–öâ ¢FF×66÷R×G—SÒ'&ö¦V7B#à ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢ÇF‚CÒ$Ó#"–""Ó"$ƒF""Ó"Ó%cV"""Ó&ƒVÃ"6ƒ–"""'¢"óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâ×FW‡B#à¢Š}˜M˜]‹MŠ}‹˜­‹¢Â÷7ãà ¢Âö'WGFöãà  ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ÷F–öâ ¢FF×66÷R×G—SÒ&Fö7VÖVçB#à ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢ÇF‚CÒ$ÓB$ƒf""Ó"'cf"""&ƒ&"""Ó%c‡¢"óà¢ÇöÇ–Æ–æRö–çG3Ò#B"B‚#‚"óà¢ÆÆ–æRƒÒ#‚"“Ò#2"ƒ#Ò#b"“#Ò#2"óà¢ÆÆ–æRƒÒ#‚"“Ò#r"ƒ#Ò#b"“#Ò#r"óà¢ÆÆ–æRƒÒ#‚"“Ò#’"ƒ#Ò#"“#Ò#’"óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâ×FW‡B#à¢Š}˜M˜]‹=Š­˜mŠýŠ}Š ¢Â÷7ãà ¢Âö'WGFöãà  ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ÷F–öâ ¢FF×66÷R×G—SÒ'&VfW&Væ6R#à ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢ÇF‚CÒ$ÓB’ãT"ãR"ãRbãRtƒ#"óà ¢ÇF‚CÒ$ÓbãR$ƒ#c#ƒbãT"ãR"ãRB’ãWbÓT"ãR"ãRbãR'¢"óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâ×FW‡B#à¢Š}˜M˜]‹Š}ŠÍ‹¢Â÷7ãà ¢Âö'WGFöãà  ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ÷F–öâ ¢FF×66÷R×G—SÒ&Æ–'&'’#à ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢Ç&V7@¢ƒÒ#B ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#’ãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#RãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢G&ç6f÷&ÓÒ'&÷FFR‚ÓRÂrãsRÂ"’ ¢óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷RÖ÷F–öâ×FW‡B#à¢Š}˜M˜]˜=Š­ŠŠ¢Â÷7ãà ¢Âö'WGFöãà¢°  ¢&–æE66÷T÷F–öç2‚“° ¢Ð¢    ¢gVæ7F–öâ6†÷u66÷UG—R‡G—R’° ¢6öç7B66÷T÷F–öç2Ò° ¢&ö¦V7C¢°¢F—FÆS¢-Š}˜M˜]‹MŠ}‹˜­‹’"À¢ÆÃ¢-ŠÍ˜]˜­‹’Š}˜M˜]‹MŠ}‹˜­‹’"À¢7V6–f–3¢-˜]‹M‹˜‹’˜]ŠÝŠýŠò ¢ÒÀ ¢Fö7VÖVçC¢°¢F—FÆS¢-Š}˜M˜]‹=Š­˜mŠýŠ}Š¢"À¢ÆÃ¢-ŠÍ˜]˜­‹’Š}˜M˜]‹=Š­˜mŠýŠ}Š¢"À¢7V6–f–3¢-˜]‹=Š­˜mŠò˜]ŠÝŠýŠò ¢ÒÀ ¢&VfW&Væ6S¢°¢F—FÆS¢-Š}˜M˜]‹Š}ŠÍ‹’"À¢ÆÃ¢-ŠÍ˜]˜­‹’Š}˜M˜]‹Š}ŠÍ‹’"À¢7V6–f–3¢-˜]‹ŠÍ‹’˜]ŠÝŠýŠò ¢ÒÀ ¢Æ–'&'“¢°¢F—FÆS¢-Š}˜M˜]˜=Š­ŠŠ’"À¢ÆÃ¢-ŠÍ˜]˜­‹’Š}˜M˜]˜=Š­ŠŠ}Š¢"À¢7V6–f–3¢-˜]˜=Š­ŠŠ’˜]ŠÝŠýŠýŠ’ ¢Ð ¢Ó°  ¢6öç7B÷F–öç2Ð¢66÷T÷F–öç5·G—UÒÇÀ¢°¢F—FÆS¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²"À¢ÆÃ¢-Š}˜M˜=˜B"À¢7V6–f–3¢-˜]ŠÝŠýŠò ¢Ó°  ¢66÷UæVÅF—FÆRæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ&6²Ö'Fâ ¢&–ÖÆ&VÃÒ-‹ŠÍ˜‹’#à¢(i ¢Âö'WGFöãà ¢Ç7ãà¢G¶÷F–öç2çF—FÆWÐ¢Â÷7ãà¢°  ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖÖöFRÖ÷F–öâ ¢FF×66÷RÖÖöFSÒ&ÆÂ#à ¢Ç7â6Æ73Ò'66÷RÖÖöFRÖÖ&²#à¢)x¢Â÷7ãà ¢Ç7ãà¢G¶÷F–öç2æÆÇÐ¢Â÷7ãà ¢Âö'WGFöãà  ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖÖöFRÖ÷F–öâ ¢FF×66÷RÖÖöFSÒ'7V6–f–2 ¢FF×66÷R×G—SÒ"G·G—WÒ#à ¢Ç7â6Æ73Ò'66÷RÖÖöFRÖÖ&²#à¢(©¢Â÷7ãà ¢Ç7ãà¢G¶÷F–öç2ç7V6–f–7Ð¢Â÷7ãà ¢Âö'WGFöãà¢°  ¢6öç7B&6´'WGFöâÐ¢66÷UæVÂçVW'•6VÆV7F÷"€¢"ç66÷RÖ&6²Ö'Fâ ¢“°  ¢–b€¢&6´'WGFöà¢’° ¢&6´'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6†÷u66÷T†öÖR‚“° ¢Ó° ¢Ð  ¢66÷UæVÄ6öçFVç@¢çVW'•6VÆV7F÷$ÆÂ€¢"ç66÷RÖÖöFRÖ÷F–öâ ¢¢æf÷$V6‚€¢gVæ7F–öâ†'WGFöâ’° ¢'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢6öç7BÖöFRÐ¢'WGFöâævWDGG&–'WFR€¢&FF×66÷RÖÖöFR ¢“°  ¢–b€¢ÖöFRÓÓÐ¢&ÆÂ ¢’° ¢6öç7B66÷TæÖW2Ò° ¢&ö¦V7C ¢-ŠÍ˜]˜­‹’Š}˜M˜]‹MŠ}‹˜­‹’"À ¢Fö7VÖVçC ¢-ŠÍ˜]˜­‹’Š}˜M˜]‹=Š­˜mŠýŠ}Š¢"À ¢&VfW&Væ6S ¢-ŠÍ˜]˜­‹’Š}˜M˜]‹Š}ŠÍ‹’"À ¢Æ–'&'“ ¢-ŠÍ˜]˜­‹’Š}˜M˜]˜=Š­ŠŠ}Š¢  ¢Ó°  ¢&W6V&6…66÷RÒ° ¢G—S ¢G—RÀ ¢66÷S ¢&ÆÂ"À ¢–C ¢çVÆÂÀ ¢æÖS ¢66÷TæÖW5·G—UÒÇÀ¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²  ¢Ó°  ¢WFFU66÷U7FGW2‚“°  ¢66÷UæVÂæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢'G'VR ¢“°  ¢6öç6öÆRæÆör€¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²Š}˜MŠÝŠ}˜M˜£¢"À¢&W6V&6…66÷P¢“°  ¢&WGW&ã° ¢Ð  ¢–b€¢ÖöFRÓÓÐ¢'7V6–f–2 ¢’° ¢–b€¢G—RÓÓÐ¢'&ö¦V7B ¢’° ¢6†÷u&ö¦V7E66÷U–6¶W"‚“° ¢Ð ¢VÇ6R–b€¢G—RÓÓÐ¢&Fö7VÖVçB ¢’° ¢6†÷tFö7VÖVçE66÷U–6¶W"‚“° ¢Ð ¢VÇ6R–b€¢G—RÓÓÐ¢'&VfW&Væ6R ¢’° ¢6†÷u&VfW&Væ6U66÷U–6¶W"‚“° ¢Ð ¢VÇ6R–b€¢G—RÓÓÐ¢&Æ–'&'’ ¢’° ¢6†÷tÆ–'&'•66÷U–6¶W"‚“° ¢Ð ¢Ð ¢Ó° ¢Ð¢“° ¢Ð ¢gVæ7F–öâ6†÷u&ö¦V7E66÷U–6¶W"‚’° ¢66÷UæVÅF—FÆRæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ&6²Ö'Fâ ¢&–ÖÆ&VÃÒ-‹ŠÍ˜‹’#à¢(i ¢Âö'WGFöãà ¢Ç7ãà¢Š}ŠíŠ­˜­Š}‹Š}˜M˜]‹M‹˜‹¢Â÷7ãà¢°  ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢"#°  ¢6öç7B&6´'WGFöâÐ¢66÷UæVÂçVW'•6VÆV7F÷"€¢"ç66÷RÖ&6²Ö'Fâ ¢“°  ¢–b€¢&6´'WGFöà¢’° ¢&6´'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6†÷u66÷UG—R€¢'&ö¦V7B ¢“° ¢Ó° ¢Ð  ¢–b€¢'&’æ—4'&’€¢&ö¦V7G0¢’ÇÀ¢&ö¦V7G2æÆVæwF‚ÓÓÐ¢ ¢’° ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'66÷RÖV×G’#à¢˜MŠrŠ­˜ŠÍŠò˜]‹MŠ}‹˜­‹¢ÂöF—cà¢° ¢&WGW&ã° ¢Ð  ¢&ö¦V7G2æf÷$V6‚€¢gVæ7F–öâ€¢&ö¦V7@¢’° ¢–b€¢&ö¦V7@¢’° ¢&WGW&ã° ¢Ð  ¢6öç7B'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢'WGFöâçG—RÐ¢&'WGFöâ#°  ¢'WGFöâæ6Æ74æÖRÐ¢'66÷R×&ö¦V7BÖ—FVÒ#°  ¢'WGFöâæ–ææW$…DÔÂÐ¢ ¢Ç7à¢6Æ73Ò'66÷R×&ö¦V7BÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢ÇF‚CÒ$Ó#"–""Ó"$ƒF""Ó"Ó%cV"""Ó&ƒVÃ"6ƒ–"""'¢"óà ¢Â÷7fsà ¢Â÷7ãà¢Ç7à¢6Æ73Ò'66÷R×&ö¦V7BÖæÖR#à¢G·&ö¦V7BææÖWÐ¢Â÷7ãà¢°  ¢'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢&W6V&6…66÷RÒ° ¢G—S ¢'&ö¦V7B"À ¢66÷S ¢'7V6–f–2"À ¢–C ¢&ö¦V7Bæ–BÀ ¢æÖS ¢&ö¦V7BææÖP ¢Ó° ¢WFFU66÷U7FGW2‚“°  ¢66÷UæVÂæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢'G'VR ¢“°  ¢6öç6öÆRæÆör€¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²Š}˜MŠÝŠ}˜M˜£¢"À¢&W6V&6…66÷P¢“° ¢Ó°  ¢66÷UæVÄ6öçFVçBæVæD6†–ÆB€¢'WGFöà¢“° ¢Ð¢“° ¢Ð ¢gVæ7F–öâ6†÷tFö7VÖVçE66÷U–6¶W"‚’° ¢66÷UæVÅF—FÆRæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ&6²Ö'Fâ ¢&–ÖÆ&VÃÒ-‹ŠÍ˜‹’#à¢(i ¢Âö'WGFöãà ¢Ç7ãà¢Š}ŠíŠ­˜­Š}‹Š}˜M˜]‹=Š­˜mŠð¢Â÷7ãà¢°  ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢"#°  ¢6öç7B&6´'WGFöâÐ¢66÷UæVÂçVW'•6VÆV7F÷"€¢"ç66÷RÖ&6²Ö'Fâ ¢“°  ¢–b€¢&6´'WGFöà¢’° ¢&6´'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6†÷u66÷UG—R€¢&Fö7VÖVçB ¢“° ¢Ó° ¢Ð  ¢–b€¢'&’æ—4'&’€¢Fö7VÖVçG0¢’ÇÀ¢Fö7VÖVçG2æÆVæwF‚ÓÓÐ¢ ¢’° ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'66÷RÖV×G’#à¢˜MŠrŠ­˜ŠÍŠò˜]‹=Š­˜mŠýŠ}Š ¢ÂöF—cà¢° ¢&WGW&ã° ¢Ð  ¢Fö7VÖVçG2æf÷$V6‚€¢gVæ7F–öâ€¢Fö7VÖVçD—FVÐ¢’° ¢–b€¢Fö7VÖVçD—FVÐ¢’° ¢&WGW&ã° ¢Ð  ¢6öç7B'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢'WGFöâçG—RÐ¢&'WGFöâ#°  ¢'WGFöâæ6Æ74æÖRÐ¢'66÷R×&ö¦V7BÖ—FVÒ#°  ¢'WGFöâæ–ææW$…DÔÂÐ¢ ¢Ç7à¢6Æ73Ò'66÷R×&ö¦V7BÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢ÇF‚CÒ$ÓB$ƒf""Ó"'cf"""&ƒ&"""Ó%c‡¢"óà¢ÇöÇ–Æ–æRö–çG3Ò#B"B‚#‚"óà¢ÆÆ–æRƒÒ#‚"“Ò#2"ƒ#Ò#b"“#Ò#2"óà¢ÆÆ–æRƒÒ#‚"“Ò#r"ƒ#Ò#b"“#Ò#r"óà¢ÆÆ–æRƒÒ#‚"“Ò#’"ƒ#Ò#"“#Ò#’"óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7à¢6Æ73Ò'66÷R×&ö¦V7BÖæÖR#à¢G¶Fö7VÖVçD—FVÒææÖWÐ¢Â÷7ãà¢°  ¢'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢&W6V&6…66÷RÒ° ¢G—S ¢&Fö7VÖVçB"À ¢66÷S ¢'7V6–f–2"À ¢–C ¢Fö7VÖVçD—FVÒæ–BÀ ¢æÖS ¢Fö7VÖVçD—FVÒææÖP ¢Ó° ¢WFFU66÷U7FGW2‚“°  ¢6WD7W'&VçDFö7VÖVçB€¢Fö7VÖVçD—FVÐ¢“°  ¢66÷UæVÂæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢'G'VR ¢“°  ¢6öç6öÆRæÆör€¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²Š}˜MŠÝŠ}˜M˜£¢"À¢&W6V&6…66÷P¢“° ¢Ó°  ¢66÷UæVÄ6öçFVçBæVæD6†–ÆB€¢'WGFöà¢“° ¢Ð¢“° ¢Ð ¢gVæ7F–öâ6†÷u&VfW&Væ6U66÷U–6¶W"‚’° ¢66÷UæVÅF—FÆRæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ&6²Ö'Fâ ¢&–ÖÆ&VÃÒ-‹ŠÍ˜‹’#à¢(i ¢Âö'WGFöãà ¢Ç7ãà¢Š}ŠíŠ­˜­Š}‹Š}˜M˜]‹M‹˜‹¢Â÷7ãà¢°  ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢"#°  ¢6öç7B&6´'WGFöâÐ¢66÷UæVÂçVW'•6VÆV7F÷"€¢"ç66÷RÖ&6²Ö'Fâ ¢“°  ¢–b€¢&6´'WGFöà¢’° ¢&6´'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6†÷u66÷UG—R€¢'&VfW&Væ6R ¢“° ¢Ó° ¢Ð  ¢6öç7B&ö¦V7G5v—F…&VfW&Væ6W2Ð¢'&’æ—4'&’€¢&ö¦V7G0¢¢ò&ö¦V7G2æf–ÇFW"€¢gVæ7F–öâ€¢&ö¦V7@¢’° ¢&WGW&â€¢&ö¦V7Bb`¢'&’æ—4'&’€¢&ö¦V7Bç&VfW&Væ6W0¢’b`¢&ö¦V7Bç&VfW&Væ6W2æÆVæwF‚à¢ ¢“° ¢Ð¢¢¢µÓ°  ¢–b€¢&ö¦V7G5v—F…&VfW&Væ6W2æÆVæwF‚ÓÓÐ¢ ¢’° ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'66÷RÖV×G’#à¢˜MŠrŠ­˜ŠÍŠò˜]‹MŠ}‹˜­‹’Š­ŠÝŠ­˜˜¢‹˜M˜’˜]‹Š}ŠÍ‹’˜]ŠÝ˜˜‹Š¢ÂöF—cà¢° ¢&WGW&ã° ¢Ð  ¢&ö¦V7G5v—F…&VfW&Væ6W2æf÷$V6‚€¢gVæ7F–öâ€¢&ö¦V7@¢’° ¢6öç7B'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢'WGFöâçG—RÐ¢&'WGFöâ#°  ¢'WGFöâæ6Æ74æÖRÐ¢'66÷R×&ö¦V7BÖ—FVÒ#°  ¢6öç7B&VfW&Væ6T6÷VçBÐ¢&ö¦V7Bç&VfW&Væ6W2æÆVæwFƒ°  ¢'WGFöâæ–ææW$…DÔÂÐ¢ ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖ–6öâ#à¢	ù9 ¢Â÷7ãà ¢Ç7à¢6Æ73Ò'66÷R×&ö¦V7BÖæÖR ¢7G–ÆSÒ'FW‡BÖÆ–vã§&–v‡C²#à ¢Ç7G&öæsà¢G¶W66U&VfW&Væ6T…DÔÂ€¢&ö¦V7BææÖRÇÀ¢-˜]‹M‹˜‹’‹­˜­‹˜]‹=˜]˜’ ¢—Ð¢Â÷7G&öæsà ¢Ç6ÖÆÀ¢7G–ÆSÒ ¢F—7Æ“¦&Æö6³°¢÷6—G“¢ãcS°¢Ö&v–â×F÷£7ƒ°¢#à¢G·&VfW&Væ6T6÷VçGÐ¢G°¢&VfW&Væ6T6÷VçBÓÓÒ¢ò-˜]‹ŠÍ‹’ ¢¢-˜]‹Š}ŠÍ‹’ ¢Ð¢Â÷6ÖÆÃà ¢Â÷7ãà¢°  ¢'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢&W6V&6…66÷RÐ¢° ¢G—S ¢'&VfW&Væ6R"À ¢66÷S ¢'7V6–f–2"À ¢–C ¢&ö¦V7Bæ–BÀ ¢&ö¦V7D–C ¢&ö¦V7Bæ–BÀ ¢æÖS ¢&ö¦V7BææÖRÇÀ¢-Š}˜M˜]‹M‹˜‹’Š}˜M˜]ŠÝŠýŠò"À ¢&ö¦V7DæÖS ¢&ö¦V7BææÖRÇÀ¢-˜]‹M‹˜‹’‹­˜­‹˜]‹=˜]˜’  ¢Ó°  ¢WFFU66÷U7FGW2‚“°  ¢66÷UæVÂæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢'G'VR ¢“°  ¢6öç6öÆRæÆör€¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²˜˜¢˜]‹Š}ŠÍ‹’Š}˜M˜]‹M‹˜‹“¢"À¢&W6V&6…66÷P¢“° ¢Ó°  ¢66÷UæVÄ6öçFVçBæVæD6†–ÆB€¢'WGFöà¢“° ¢Ð¢“° ¢Ð ¢gVæ7F–öâ6†÷tÆ–'&'•66÷U–6¶W"‚’° ¢66÷UæVÅF—FÆRæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷RÖ&6²Ö'Fâ ¢&–ÖÆ&VÃÒ-‹ŠÍ˜‹’#à¢(i ¢Âö'WGFöãà ¢Ç7ãà¢Š}ŠíŠ­˜­Š}‹Š}˜M˜]˜=Š­ŠŠ¢Â÷7ãà¢°  ¢66÷UæVÄ6öçFVçBæ–ææW$…DÔÂÐ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷R×&ö¦V7BÖ—FVÒ ¢FFÖÆ–'&'’×6÷W&6SÒ&¶WF&öæÆ–æR#à ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢Ç&V7@¢ƒÒ#B ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#’ãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#RãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢G&ç6f÷&ÓÒ'&÷FFR‚ÓRÂrãsRÂ"’ ¢óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖæÖR#à¢ŠÍŠ}˜]‹’Š}˜M˜=Š­Š€¢Â÷7ãà ¢Âö'WGFöãà  ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷R×&ö¦V7BÖ—FVÒ ¢FFÖÆ–'&'’×6÷W&6SÒ'6†ÖVÆ#à ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢Ç&V7@¢ƒÒ#B ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#’ãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#RãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢G&ç6f÷&ÓÒ'&÷FFR‚ÓRÂrãsRÂ"’ ¢óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖæÖR#à¢Š}˜M˜]˜=Š­ŠŠ’Š}˜M‹MŠ}˜]˜MŠ¢Â÷7ãà ¢Âö'WGFöãà ¢ ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷R×&ö¦V7BÖ—FVÒ ¢FFÖÆ–'&'’×6÷W&6SÒ&&†WF‚#à ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖ–6öâ#à¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢ÇF‚CÒ$Ó"22ãRrãR"&Ã‚ãRÓBãTÃ"5¢"óà¢ÇF‚CÒ$ÓRcV3BãR2ãR’ãR2ãRBbÓR"óà¢ÇF‚CÒ$Ó#ãR‡cr"óà¢Â÷7fsà¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖæÖR#à¢ŠŠ}ŠÝŠ²(	BŠ}˜M‹MŠ}˜]˜MŠ’Š}˜M‹˜=˜­Š¢Â÷7ãà ¢Âö'WGFöãà   ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò'66÷R×&ö¦V7BÖ—FVÒ ¢FFÖÆ–'&'’×6÷W&6SÒ&Æ¦Ó2#à ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖ–6öâ#à ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢Ç&V7@¢ƒÒ#B ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#’ãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢óà ¢Ç&V7@¢ƒÒ#RãR ¢“Ò#R ¢v–GFƒÒ#BãR ¢†V–v‡CÒ#B ¢'ƒÒ#ãR ¢G&ç6f÷&ÓÒ'&÷FFR‚ÓRÂrãsRÂ"’ ¢óà ¢Â÷7fsà ¢Â÷7ãà ¢Ç7â6Æ73Ò'66÷R×&ö¦V7BÖæÖR#à¢Š}˜MŠÍŠ}˜]‹¢Â÷7ãà ¢Âö'WGFöãà¢°  ¢6öç7B&6´'WGFöâÐ¢66÷UæVÂçVW'•6VÆV7F÷"€¢"ç66÷RÖ&6²Ö'Fâ ¢“°  ¢–b€¢&6´'WGFöà¢’° ¢&6´'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“° ¢6†÷u66÷UG—R€¢&Æ–'&'’ ¢“° ¢Ó° ¢Ð  ¢66÷UæVÄ6öçFVç@¢çVW'•6VÆV7F÷$ÆÂ€¢%¶FFÖÆ–'&'’×6÷W&6UÒ ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢'WGFöà¢’° ¢'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢6öç7B6÷W&6RÐ¢'WGFöâævWDGG&–'WFR€¢&FFÖÆ–'&'’×6÷W&6R ¢“°  ¢6öç7BæÖW2Ò° ¢¶WF&öæÆ–æS ¢-ŠÍŠ}˜]‹’Š}˜M˜=Š­Š‚"À ¢6†ÖVÆ ¢-Š}˜M˜]˜=Š­ŠŠ’Š}˜M‹MŠ}˜]˜MŠ’"À ¢Æ¦Ó3 ¢-Š}˜MŠÍŠ}˜]‹’"À¢ ¢&†WFƒ ¢-ŠŠ}ŠÝŠ²(	BŠ}˜M‹MŠ}˜]˜MŠ’Š}˜M‹˜=˜­Š’  ¢Ó°  ¢&W6V&6…66÷RÒ° ¢G—S ¢&Æ–'&'’"À ¢66÷S ¢'7V6–f–2"À ¢–C ¢6÷W&6RÀ ¢Æ–'&'•6÷W&6S ¢6÷W&6RÀ ¢æÖS ¢æÖW5·6÷W&6UÒÇÀ¢-Š}˜M˜]˜=Š­ŠŠ’  ¢Ó°  ¢WFFU66÷U7FGW2‚“°  ¢66÷UæVÂæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢66÷UæVÂç6WDGG&–'WFR€¢&&–Ö†–FFVâ"À¢'G'VR ¢“°  ¢6öç6öÆRæÆör€¢-˜m‹}Š}˜"Š}˜MŠŠÝŠ²Š}˜MŠÝŠ}˜M˜£¢"À¢&W6V&6…66÷P¢“° ¢Ó° ¢Ð¢“° ¢Ð  ¢gVæ7F–öâ&–æE66÷T÷F–öç2‚’° ¢66÷UæVÄ6öçFVç@¢çVW'•6VÆV7F÷$ÆÂ€¢"ç66÷RÖ÷F–öâ ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢'WGFöà¢’° ¢'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢6öç7BG—RÐ¢'WGFöâævWDGG&–'WFR€¢&FF×66÷R×G—R ¢“°  ¢6†÷u66÷UG—R€¢G—P¢“° ¢Ó° ¢Ð¢“° ¢Ð  ¢&–æE66÷T÷F–öç2‚“° §Ð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò¶W–&ö&@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b†–çWB’° ¢–çWBæöæ¶W–F÷vâÐ¢gVæ7F–öâ†R’° ¢–b€¢Ræ¶W’ÓÓÐ¢$VçFW""b`¢Rç6†–gD¶W¢’° ¢Rç&WfVçDFVfVÇB‚“°  ¢6VæDÖW76vR‚“° ¢Ð ¢Ó° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò–çWBWFò†V–v‡@¢òòŠ­˜]ŠýŠò‹]˜mŠý˜˜"Š}˜MŠ]ŠýŠíŠ}˜B˜]‹’Š}˜M˜=Š­Š}ŠŠ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b†–çWB’° ¢–çWBæöæ–çWBÐ¢gVæ7F–öâ‚’° ¢–çWBç7G–ÆRæ†V–v‡BÐ¢&WFò#°  ¢6öç7BÖ„†V–v‡BÐ¢#°  ¢–çWBç7G–ÆRæ†V–v‡BÐ¢ÖF‚æÖ–â€¢–çWBç67&öÆÄ†V–v‡BÀ¢Ö„†V–v‡@¢’°¢'‚#°  ¢–çWBç7G–ÆRæ÷fW&fÆ÷u’Ð¢–çWBç67&öÆÄ†V–v‡Bà¢Ö„†V–v‡@¢ò&WFò ¢¢&†–FFVâ#° ¢Ó° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6VæBÖW76vRFW7@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ §v–æF÷rçFW7E6VæDÖW76vRÐ¢7–æ2gVæ7F–öâ€¢FW‡@¢’° ¢–b†–çWB’° ¢–çWBçfÇVRÐ¢7G&–ær€¢FW‡BÇÀ¢" ¢“° ¢Ð  ¢v—B6VæDÖW76vR‚“° ¢Ó°¢ ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò&W6V&6‚FööÇ0¢òò%B¢òò&ö¦V7G2²Fö7VÖVçG2²6†G2²6–FV& ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò&ö¦V7B–6öà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦6öç7B&ö¦V7D–6öâÒ ¢Ç7fp¢v–GFƒÒ#b ¢†V–v‡CÒ#b ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB ¢&–Ö†–FFVãÒ'G'VR#à ¢ÇF€¢CÒ$Ó#"–""Ó"$ƒF""Ó"Ó%cV"""Ó&ƒVÃ"6ƒ–"""'¢#à¢Â÷Fƒà ¢Â÷7fsà¦°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6†B–6öà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦6öç7B6†D–6öâÒ ¢Ç7fp¢v–GFƒÒ#b ¢†V–v‡CÒ#b ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB ¢&–Ö†–FFVãÒ'G'VR#à ¢ÇF€¢CÒ$Ó#V""Ó"$ƒvÂÓBEcV"""Ó&ƒF"""'¢#à¢Â÷Fƒà ¢Â÷7fsà¦°   ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò$TäDU"$ô¤T5E0¢òð¢òòŠ}˜M˜]‹M‹˜‹’˜}˜‚Š}˜MŠÝŠ}˜˜­Š’Š}˜MŠ=‹=Š}‹=˜­Š“ ¢òòŠ}˜M˜]‹M‹˜‹¢òò)IÎ)HŠ}˜M˜]‹=Š­˜mŠýŠ}Š ¢òò)IÎ)HŠ}˜M˜]ŠÝŠ}ŠýŠ½Š}Š ¢òò)IN)HŠ}˜M˜]‹Š}ŠÍ‹¢òð¢òò˜MŠr˜mŠÝ‹˜Š}˜M˜-Š}Šm˜]Š’Š}˜M˜-Šý˜­˜]Š’Š}˜MŠ-˜bà¢òò˜}‹ŠrŠ}˜M˜m˜-˜BŠ­Šý‹˜­ŠÍ˜­ˆÂ˜˜M‹˜M˜2Š­Š˜-˜’Š}˜M˜‹Š}Šm˜Š}˜M˜-Šý˜­˜]Š’Š­‹˜]˜Bà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦gVæ7F–öâ&VæFW%&ö¦V7G2‚’° ¢–b€¢&ö¦V7G4Æ—7@¢’° ¢&WGW&ã° ¢Ð  ¢&ö¦V7G4Æ—7Bæ–ææW$…DÔÂÐ¢"#°  ¢–b€¢'&’æ—4'&’€¢&ö¦V7G0¢’ÇÀ¢&ö¦V7G2æÆVæwF‚ÓÓÐ¢ ¢’° ¢&ö¦V7G4Æ—7Bæ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò&V×G’×&ö¦V7B#à¢˜MŠrŠ­˜ŠÍŠò˜]‹MŠ}‹˜­‹¢ÂöF—cà¢° ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]‹=Š­˜mŠýŠ}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢gVæ7F–öâ&VæFW%&ö¦V7DFö7VÖVçG2€¢6öçF–æW"À¢&ö¦V7@¢’° ¢–b€¢6öçF–æW"ÇÀ¢&ö¦V7@¢’° ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ­˜m‹˜­˜Š}˜M˜]ŠÝŠ­˜˜¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öçF–æW"æ–ææW$…DÔÂÐ¢"#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹]˜mŠý˜˜"Š]‹mŠ}˜Š’˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BFDFö7VÖVçD&÷‚Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢FDFö7VÖVçD&÷‚æ6Æ74æÖRÐ¢'&ö¦V7BÖFBÖFö7VÖVçBÖ&÷‚#°  ¢6öç7BFDFö7VÖVçD'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢FDFö7VÖVçD'WGFöâçG—RÐ¢&'WGFöâ#°  ¢FDFö7VÖVçD'WGFöâæ6Æ74æÖRÐ¢'&ö¦V7BÖFBÖFö7VÖVçB#°  ¢FDFö7VÖVçD'WGFöâçF—FÆRÐ¢-Š]‹mŠ}˜Š’˜]‹=Š­˜mŠòv÷&B#°  ¢FDFö7VÖVçD'WGFöâæ–ææW$…DÔÂÐ¢ ¢Ç7â6Æ73Ò'&ö¦V7BÖFBÖFö7VÖVçBÖ–6öâ#à¢°¢Â÷7ãà ¢Ç7â6Æ73Ò'&ö¦V7BÖFBÖFö7VÖVçB×FW‡B#à¢Š]‹mŠ}˜Š’˜]‹=Š­˜mŠð¢Â÷7ãà¢°  ¢FDFö7VÖVçD&÷‚æVæD6†–ÆB€¢FDFö7VÖVçD'WGFöà¢“°  ¢6öçF–æW"æVæD6†–ÆB€¢FDFö7VÖVçD&÷€¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹mŠ}˜Š’˜]‹=Š­˜mŠòŠ]˜M˜’˜}‹ŠrŠ}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢FDFö7VÖVçD'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢òòŠ­Š½Š˜­Š¢Š}˜M˜]‹M‹˜‹’Š}˜M˜]‹=Š­˜}Šý˜˜˜-‹p¢7W'&VçE&ö¦V7BÐ¢&ö¦V7C°  ¢òòŠ=ŠýŠ}Š’Š}ŠíŠ­˜­Š}‹˜]˜M˜v÷&BŠ}˜MŠ=‹]˜M˜­Š¢–b€¢v÷&DFö7VÖVçE–6¶W ¢’° ¢6öç6öÆRçv&â€¢-˜M˜R˜­Š­˜RŠ}˜M‹Š½˜‹‹˜M˜’Š=ŠýŠ}Š’Š}ŠíŠ­˜­Š}‹˜]˜M˜v÷&Bâ ¢“° ¢&WGW&ã° ¢Ð  ¢òòŠ}˜M‹=˜]Š}ŠÒŠŠ}ŠíŠ­˜­Š}‹˜m˜‹2Š}˜M˜]˜M˜˜]‹Š’Š=Ší‹˜¢v÷&DFö7VÖVçE–6¶W"çfÇVRÐ¢"#°  ¢òò˜Š­ŠÒ˜mŠ}˜‹Š’Š}ŠíŠ­˜­Š}‹Š}˜M˜]˜M˜¢v÷&DFö7VÖVçE–6¶W"æ6Æ–6²‚“° ¢Ó°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]‹=Š­˜mŠýŠ}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&ö¦V7DFö7VÖVçG2Ð¢vWE&ö¦V7DFö7VÖVçG2€¢&ö¦V7Bæ–@¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜MŠrŠ­˜ŠÍŠò˜]‹=Š­˜mŠýŠ}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢'&’æ—4'&’€¢&ö¦V7DFö7VÖVçG0¢’ÇÀ¢&ö¦V7DFö7VÖVçG2æÆVæwF‚ÓÓÐ¢ ¢’° ¢6öç7BV×G’Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢V×G’æ6Æ74æÖRÐ¢&V×G’ÖFö7VÖVçB#°  ¢V×G’çFW‡D6öçFVçBÐ¢-˜MŠrŠ­˜ŠÍŠò˜]‹=Š­˜mŠýŠ}Š¢#°  ¢6öçF–æW"æVæD6†–ÆB€¢V×G¢“°  ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹‹=˜R˜]‹=Š­˜mŠýŠ}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&ö¦V7DFö7VÖVçG2æf÷$V6‚€¢gVæ7F–öâ€¢Fö7VÖVçD—FVÒÀ¢–æFW€¢’° ¢–b€¢Fö7VÖVçD—FVÐ¢’° ¢&WGW&ã° ¢Ð  ¢6öç7B—FVÒÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢—FVÒæ6Æ74æÖRÐ¢'&ö¦V7BÖFö7VÖVçBÖ—FVÒ#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜M‹˜m˜Š}˜`¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BF—FÆRÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢'7â ¢“°  ¢F—FÆRæ6Æ74æÖRÐ¢'&ö¦V7BÖFö7VÖVçB×F—FÆR#°  ¢6öç7BF—FÆUFW‡BÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢'7â ¢“°  ¢F—FÆUFW‡Bæ6Æ74æÖRÐ¢&Fö7VÖVçBÖæÖR#°  ¢F—FÆUFW‡BçFW‡D6öçFVçBÐ¢Fö7VÖVçD—FVÒææÖS°  ¢F—FÆRæVæD6†–ÆB€¢F—FÆUFW‡@¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝŠ}˜MŠ’Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B7FGW2Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢'7â ¢“°  ¢7FGW2æ6Æ74æÖRÐ¢'&ö¦V7BÖFö7VÖVçB×7FGW2#°  ¢–b€¢Fö7VÖVçD—FVÒæ–æFW…7FGW2ÓÓÐ¢&–æFW†VB ¢’° ¢7FGW2çFW‡D6öçFVçBÐ¢.)É2˜]˜˜}‹‹2#°  ¢–b€¢Fö7VÖVçD—FVÒæ–æFW…Fö¶Vä6÷Vç@¢’° ¢7FGW2çFW‡D6öçFVçB³Ð¢"+r"°¢Fö7VÖVçD—FVÒæ–æFW…Fö¶Vä6÷VçB°¢"˜=˜M˜]Š’#° ¢Ð  ¢–b€¢Fö7VÖVçD—FVÒæ–æFW…Væ—VUFW&×0¢’° ¢7FGW2çFW‡D6öçFVçB³Ð¢"+r"°¢Fö7VÖVçD—FVÒæ–æFW…Væ—VUFW&×2°¢"˜‹˜­ŠýŠ’#° ¢Ð  ¢–b€¢Fö7VÖVçD—FVÒæ–æFW…Væ—VTfÖ–Æ–W0¢’° ¢7FGW2çFW‡D6öçFVçB³Ð¢"+r"°¢Fö7VÖVçD—FVÒæ–æFW…Væ—VTfÖ–Æ–W2°¢"‹Š}Šm˜MŠ’#° ¢Ð ¢Ð¢VÇ6R–b€¢Fö7VÖVçD—FVÒæ–æFW…7FGW2ÓÓÐ¢&–æFW†–ær ¢’° ¢7FGW2çFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜ÒŠ}˜M˜˜}‹‹=Š’âââ#° ¢Ð¢VÇ6R–b€¢Fö7VÖVçD—FVÒæ–æFW…7FGW2ÓÓÐ¢&W'&÷" ¢’° ¢7FGW2çFW‡D6öçFVçBÐ¢.)ª˜‹M˜BŠ}˜M˜˜}‹‹=Š’#° ¢Ð¢VÇ6R–b€¢Fö7VÖVçD—FVÒç&VE7FGW2ÓÓÐ¢'&VF–ær ¢’° ¢7FGW2çFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜ÒŠ}˜M˜-‹Š}ŠŠ’âââ#° ¢Ð¢VÇ6R–b€¢Fö7VÖVçD—FVÒç&VE7FGW2ÓÓÐ¢'&VB ¢’° ¢7FGW2çFW‡D6öçFVçBÐ¢.)É2Š­˜]Š¢Š}˜M˜-‹Š}ŠŠ’#° ¢Ð¢VÇ6R° ¢7FGW2çFW‡D6öçFVçBÐ¢-ŠÍŠý˜­Šò#° ¢Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜-Š}Šm˜]Š’Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÖVçT'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢ÖVçT'WGFöâçG—RÐ¢&'WGFöâ#°  ¢ÖVçT'WGFöâæ6Æ74æÖRÐ¢'&ö¦V7BÖFö7VÖVçBÖÖVçR#°  ¢ÖVçT'WGFöâçFW‡D6öçFVçBÐ¢.(ºâ#°  ¢ÖVçT'WGFöâçF—FÆRÐ¢-Ší˜­Š}‹Š}Š¢Š}˜M˜]‹=Š­˜mŠò#°  ¢6öç7B÷F–öç2Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢÷F–öç2æ6Æ74æÖRÐ¢'&ö¦V7BÖFö7VÖVçBÖ÷F–öç2#°  ¢÷F–öç2æ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'&VæÖR×&ö¦V7BÖFö7VÖVçB#à¢)ÈòŠ]‹Š}ŠýŠ’Š­‹=˜]˜­Š¢ÂöF—cà ¢ÆF—b6Æ73Ò&Ö÷fR×&ö¦V7BÖFö7VÖVçB×W#à¢(i˜m˜-˜BŠ]˜M˜’Š=‹˜M˜¢ÂöF—cà ¢ÆF—b6Æ73Ò&Ö÷fR×&ö¦V7BÖFö7VÖVçBÖF÷vâ#à¢(i2˜m˜-˜BŠ]˜M˜’Š=‹=˜˜@¢ÂöF—cà ¢ÆF—b6Æ73Ò&FVÆWFR×&ö¦V7BÖFö7VÖVçB#à¢	ùyŠÝ‹˜¢ÂöF—cà¢°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]Ší˜Š}ŠŠ}˜M˜m˜-˜B˜MŠ=‹˜M˜¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢–æFW‚ÓÓÐ¢ ¢’° ¢6öç7BÖ÷fUWÐ¢÷F–öç2çVW'•6VÆV7F÷"€¢"æÖ÷fR×&ö¦V7BÖFö7VÖVçB×W ¢“°  ¢–b€¢Ö÷fUW ¢’° ¢Ö÷fUWç7G–ÆRæF—7Æ’Ð¢&æöæR#° ¢Ð ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]Ší˜Š}ŠŠ}˜M˜m˜-˜B˜MŠ=‹=˜˜@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢–æFW‚ÓÓÐ¢&ö¦V7DFö7VÖVçG2æÆVæwF‚Ð¢¢’° ¢6öç7BÖ÷fTF÷vâÐ¢÷F–öç2çVW'•6VÆV7F÷"€¢"æÖ÷fR×&ö¦V7BÖFö7VÖVçBÖF÷vâ ¢“°  ¢–b€¢Ö÷fTF÷và¢’° ¢Ö÷fTF÷vâç7G–ÆRæF—7Æ’Ð¢&æöæR#° ¢Ð ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜Š­ŠÒŠí˜­Š}‹Š}Š¢Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢ÖVçT'WGFöâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢Fö7VÖVç@¢çVW'•6VÆV7F÷$ÆÂ€¢"ç&ö¦V7BÖFö7VÖVçBÖ÷F–öç2æ÷Vâ ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢ÖVçP¢’° ¢–b€¢ÖVçRÓÐ¢÷F–öç0¢’° ¢ÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð ¢Ð¢“°  ¢÷F–öç2æ6Æ74Æ—7BçFövvÆR€¢&÷Vâ ¢“° ¢Ó°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹Š}ŠýŠ’Š}˜MŠ­‹=˜]˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&VæÖTFö7VÖVçBÐ¢÷F–öç2çVW'•6VÆV7F÷"€¢"ç&VæÖR×&ö¦V7BÖFö7VÖVçB ¢“°  ¢–b€¢&VæÖTFö7VÖVç@¢’° ¢&VæÖTFö7VÖVçBæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢÷F–öç2æ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢6öç7BöÆDæÖRÐ¢Fö7VÖVçD—FVÒææÖS°  ¢6öç7BVF—BÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&–çWB ¢“°  ¢VF—Bæ6Æ74æÖRÐ¢&VF—B×&ö¦V7BÖFö7VÖVçB×F—FÆR#°  ¢VF—BçfÇVRÐ¢öÆDæÖS°  ¢F—FÆRç&WÆ6Uv—F‚€¢VF—@¢“°  ¢VF—Bæfö7W2‚“°  ¢VF—Bç6WE6VÆV7F–öå&ævR€¢VF—BçfÇVRæÆVæwF‚À¢VF—BçfÇVRæÆVæwF€¢“°  ¢VF—BæFDWfVçDÆ—7FVæW"€¢&¶W–F÷vâ"À¢gVæ7F–öâ€¢WfVç@¢’° ¢–b€¢WfVçBæ¶W’ÓÓÐ¢$VçFW" ¢’° ¢WfVçBç&WfVçDFVfVÇB‚“°  ¢6öç7BfÇVRÐ¢VF—BçfÇVRçG&–Ò‚“°  ¢Fö7VÖVçD—FVÒææÖRÐ¢fÇVRÇÀ¢öÆDæÖS°  ¢Fö7VÖVçD—FVÒçWFFVDBÐ¢æWrFFR‚¢çFô•4õ7G&–ær‚“°  ¢6fTFö7VÖVçG2‚“°   ¢&VæFW%&ö¦V7DFö7VÖVçG2€¢6öçF–æW"À¢&ö¦V7@¢“° ¢Ð¢VÇ6R–b€¢WfVçBæ¶W’ÓÓÐ¢$W66R ¢’° ¢WfVçBç&WfVçDFVfVÇB‚“°  ¢&VæFW%&ö¦V7DFö7VÖVçG2€¢6öçF–æW"À¢&ö¦V7@¢“° ¢Ð ¢Ð¢“° ¢Ó° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜m˜-˜B˜MŠ=‹˜M˜¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÖ÷fUWÐ¢÷F–öç2çVW'•6VÆV7F÷"€¢"æÖ÷fR×&ö¦V7BÖFö7VÖVçB×W ¢“°  ¢–b€¢Ö÷fUW ¢’° ¢Ö÷fUWæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b€¢–æFW‚ÃÐ¢ ¢’° ¢&WGW&ã° ¢Ð  ¢6öç7B&Wf–÷W2Ð¢&ö¦V7DFö7VÖVçG5°¢–æFW‚Ò¢Ó°  ¢°¢Fö7VÖVçD—FVÒæ÷&FW"À¢&Wf–÷W2æ÷&FW ¢ÒÐ¢°¢&Wf–÷W2æ÷&FW"À¢Fö7VÖVçD—FVÒæ÷&FW ¢Ó°  ¢6fTFö7VÖVçG2‚“°  ¢&VæFW%&ö¦V7DFö7VÖVçG2€¢6öçF–æW"À¢&ö¦V7@¢“° ¢Ó° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜m˜-˜B˜MŠ=‹=˜˜@¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÖ÷fTF÷vâÐ¢÷F–öç2çVW'•6VÆV7F÷"€¢"æÖ÷fR×&ö¦V7BÖFö7VÖVçBÖF÷vâ ¢“°  ¢–b€¢Ö÷fTF÷và¢’° ¢Ö÷fTF÷vâæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b€¢–æFW‚ãÐ¢&ö¦V7DFö7VÖVçG2æÆVæwF‚Ð¢¢’° ¢&WGW&ã° ¢Ð  ¢6öç7BæW‡BÐ¢&ö¦V7DFö7VÖVçG5°¢–æFW‚²¢Ó°  ¢°¢Fö7VÖVçD—FVÒæ÷&FW"À¢æW‡Bæ÷&FW ¢ÒÐ¢°¢æW‡Bæ÷&FW"À¢Fö7VÖVçD—FVÒæ÷&FW ¢Ó°  ¢6fTFö7VÖVçG2‚“°  ¢&VæFW%&ö¦V7DFö7VÖVçG2€¢6öçF–æW"À¢&ö¦V7@¢“° ¢Ó° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ‹˜Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BFVÆWFTFö7VÖVçBÐ¢÷F–öç2çVW'•6VÆV7F÷"€¢"æFVÆWFR×&ö¦V7BÖFö7VÖVçB ¢“°  ¢–b€¢FVÆWFTFö7VÖVç@¢’° ¢FVÆWFTFö7VÖVçBæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢÷F–öç2æ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢6öç7BöÆD6öæf—&ÒÐ¢Fö7VÖVçBçVW'•6VÆV7F÷"€¢"æFö7VÖVçBÖFVÆWFRÖ6öæf—&Ò ¢“°  ¢–b€¢öÆD6öæf—&Ð¢’° ¢öÆD6öæf—&Òç&VÖ÷fR‚“° ¢Ð  ¢6öç7B6öæf—&Ô&÷‚Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢6öæf—&Ô&÷‚æ6Æ74æÖRÐ¢&Fö7VÖVçBÖFVÆWFRÖ6öæf—&Ò#°  ¢6öæf—&Ô&÷‚æ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò&Fö7VÖVçBÖFVÆWFRÖF–Æör#à ¢ÆF—b6Æ73Ò&Fö7VÖVçBÖFVÆWFRÖÖW76vR#à¢˜}˜BŠ­‹˜­ŠòŠÝ‹˜Š}˜M˜]‹=Š­˜mŠý‰ð¢ÂöF—cà ¢ÆF—b6Æ73Ò&Fö7VÖVçBÖFVÆWFRÖæÖR#à¢G¶Fö7VÖVçD—FVÒææÖWÐ¢ÂöF—cà ¢ÆF—b6Æ73Ò&Fö7VÖVçBÖFVÆWFRÖ'WGFöç2#à ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò&6öæf—&Ò×&ö¦V7BÖFö7VÖVçBÖFVÆWFR#à¢ŠÝ‹˜¢Âö'WGFöãà ¢Æ'WGFöà¢G—SÒ&'WGFöâ ¢6Æ73Ò&6æ6VÂ×&ö¦V7BÖFö7VÖVçBÖFVÆWFR#à¢Š]˜M‹­Š}Š¢Âö'WGFöãà ¢ÂöF—cà ¢ÂöF—cà¢°  ¢Fö7VÖVçBæ&öG’æVæD6†–ÆB€¢6öæf—&Ô&÷€¢“°  ¢6öç7B6öæf—&ÔFVÆWFRÐ¢6öæf—&Ô&÷‚çVW'•6VÆV7F÷"€¢"æ6öæf—&Ò×&ö¦V7BÖFö7VÖVçBÖFVÆWFR ¢“°  ¢–b€¢6öæf—&ÔFVÆWFP¢’° ¢6öæf—&ÔFVÆWFRæöæ6Æ–6²Ð¢7–æ2gVæ7F–öâ‚’° ¢Fö7VÖVçG2Ð¢Fö7VÖVçG2æf–ÇFW"€¢gVæ7F–öâ€¢Fö0¢’° ¢&WGW&â€¢7G&–ær€¢Fö2æ–@¢’ÓÐ¢7G&–ær€¢Fö7VÖVçD—FVÒæ–@¢¢“° ¢Ð¢“°  ¢–b€¢'&’æ—4'&’€¢&ö¦V7BæFö7VÖVçG0¢¢’° ¢&ö¦V7BæFö7VÖVçG2Ð¢&ö¦V7BæFö7VÖVçG2æf–ÇFW"€¢gVæ7F–öâ€¢–@¢’° ¢&WGW&â€¢7G&–ær€¢–@¢’ÓÐ¢7G&–ær€¢Fö7VÖVçD—FVÒæ–@¢¢“° ¢Ð¢“° ¢Ð  ¢&ö¦V7BçWFFVDBÐ¢æWrFFR‚¢çFô•4õ7G&–ær‚“°  ¢G'’° ¢v—BFVÆWFUv÷&¶–æuv÷&Df–ÆR€¢Fö7VÖVçD—FVÒç7F÷&vT–@¢“° ¢Ð¢6F6‚€¢W'&÷ ¢’° ¢6öç6öÆRçv&â€¢-Š­‹‹‹ŠÝ‹˜˜m‹=ŠíŠ’Š}˜M‹˜]˜C¢"À¢W'&÷ ¢“° ¢Ð  ¢–b€¢7W'&VçDFö7VÖVçBb`¢7G&–ær€¢7W'&VçDFö7VÖVçBæ–@¢’ÓÓÐ¢7G&–ær€¢Fö7VÖVçD—FVÒæ–@¢¢’° ¢7W'&VçDFö7VÖVçBÐ¢çVÆÃ°  ¢7W'&VçD6—FF–öå6÷W&6W2Ð¢µÓ°  ¢–b€¢Fö7VÖVçEF—FÆP¢’° ¢Fö7VÖVçEF—FÆRçFW‡D6öçFVçBÐ¢-˜MŠr˜­˜ŠÍŠò˜]‹=Š­˜mŠò˜]˜Š­˜ŠÒ#° ¢Ð ¢Ð  ¢÷&Ö&WG&–WfÄF"Ð¢çVÆÃ°  ¢÷&Ö&WG&–WfÄ66†T¶W’Ð¢"#°  ¢÷&Ö&WG&–WfÄFö7VÖVçD–BÐ¢çVÆÃ°  ¢6öç7B&VÖ–æ–ærÐ¢vWE&ö¦V7DFö7VÖVçG2€¢&ö¦V7Bæ–@¢“°  ¢&VÖ–æ–æræf÷$V6‚€¢gVæ7F–öâ€¢Fö2À¢æWt–æFW€¢’° ¢Fö2æ÷&FW"Ð¢æWt–æFW‚°¢° ¢Ð¢“°  ¢6fTFö7VÖVçG2‚“° ¢6fU&ö¦V7G2‚“°  ¢6öæf—&Ô&÷‚ç&VÖ÷fR‚“°  ¢&VæFW%&ö¦V7DFö7VÖVçG2€¢6öçF–æW"À¢&ö¦V7@¢“° ¢Ó° ¢Ð  ¢6öç7B6æ6VÄFVÆWFRÐ¢6öæf—&Ô&÷‚çVW'•6VÆV7F÷"€¢"æ6æ6VÂ×&ö¦V7BÖFö7VÖVçBÖFVÆWFR ¢“°  ¢–b€¢6æ6VÄFVÆWFP¢’° ¢6æ6VÄFVÆWFRæöæ6Æ–6²Ð¢gVæ7F–öâ‚’° ¢6öæf—&Ô&÷‚ç&VÖ÷fR‚“° ¢Ó° ¢Ð  ¢6öæf—&Ô&÷‚æöæ6Æ–6²Ð¢gVæ7F–öâ€¢WfVç@¢’° ¢–b€¢WfVçBçF&vWBÓÓÐ¢6öæf—&Ô&÷€¢’° ¢6öæf—&Ô&÷‚ç&VÖ÷fR‚“° ¢Ð ¢Ó° ¢Ó° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ˜mŠ}ŠŠ}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢—FVÒæVæD6†–ÆB€¢F—FÆP¢“°  ¢—FVÒæVæD6†–ÆB€¢7FGW0¢“°  ¢—FVÒæVæD6†–ÆB€¢ÖVçT'WGFöà¢“°  ¢—FVÒæVæD6†–ÆB€¢÷F–öç0¢“°  ¢6öçF–æW"æVæD6†–ÆB€¢—FVÐ¢“° ¢Ð¢“° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]ŠÝŠ}ŠýŠ½Š}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢gVæ7F–öâ&VæFW%&ö¦V7D6†G2€¢6öçF–æW"À¢&ö¦V7@¢’° ¢–b€¢6öçF–æW"ÇÀ¢&ö¦V7@¢’° ¢&WGW&ã° ¢Ð  ¢6öçF–æW"æ–ææW$…DÔÂÐ¢"#°  ¢6öç7B&ö¦V7D6†D–G2Ð¢'&’æ—4'&’€¢&ö¦V7Bæ6†D–G0¢¢ò&ö¦V7Bæ6†D–G0¢¢µÓ°  ¢6öç7B&ö¦V7D6†G2Ð¢6†G2æf–ÇFW"€¢gVæ7F–öâ€¢6†@¢’° ¢–b€¢6†@¢’° ¢&WGW&âfÇ6S° ¢Ð  ¢–b€¢6†Bç&ö¦V7D–BÓÐ¢VæFVf–æVBb`¢6†Bç&ö¦V7D–BÓÐ¢çVÆÀ¢’° ¢&WGW&â€¢7G&–ær€¢6†Bç&ö¦V7D–@¢’ÓÓÐ¢7G&–ær€¢&ö¦V7Bæ–@¢¢“° ¢Ð  ¢&WGW&â&ö¦V7D6†D–G2ç6öÖR€¢gVæ7F–öâ€¢–@¢’° ¢&WGW&â€¢7G&–ær€¢–@¢’ÓÓÐ¢7G&–ær€¢6†Bæ–@¢¢“° ¢Ð¢“° ¢Ð¢“°  ¢–b€¢&ö¦V7D6†G2æÆVæwF‚ÓÓÐ¢ ¢’° ¢6öçF–æW"æ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò&V×G’Ö6†B#à¢˜MŠrŠ­˜ŠÍŠò˜]ŠÝŠ}ŠýŠ½Š}Š¢˜M˜}‹ŠrŠ}˜M˜]‹M‹˜‹¢ÂöF—cà¢° ¢&WGW&ã° ¢Ð  ¢&ö¦V7D6†G2æf÷$V6‚€¢gVæ7F–öâ€¢6†@¢’° ¢6öç7B—FVÒÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢—FVÒæ6Æ74æÖRÐ¢'&ö¦V7BÖ6†BÖ—FVÒ#°  ¢—FVÒæ–ææW$…DÔÂÐ¢ ¢Ç7â6Æ73Ò'&ö¦V7BÖ6†B×F—FÆR#à¢G¶6†D–6öçÐ¢G¶6†BçF—FÆRÇÂ-˜]ŠÝŠ}ŠýŠ½Š’ŠÍŠý˜­ŠýŠ’'Ð¢Â÷7ãà¢°  ¢—FVÒæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢7W'&VçE&ö¦V7BÐ¢&ö¦V7C°  ¢7W'&VçD6†BÐ¢6†C°  ¢&VæFW$6†B‚“°  ¢–b€¢&ö¦V7G5÷W ¢’° ¢&ö¦V7G5÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð ¢Ó°  ¢6öçF–æW"æVæD6†–ÆB€¢—FVÐ¢“° ¢Ð¢“° ¢Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]‹Š}ŠÍ‹’Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢gVæ7F–öâ&VæFW%&ö¦V7E&VfW&Væ6W2€¢6öçF–æW"À¢&ö¦V7@¢’° ¢–b€¢6öçF–æW"ÇÀ¢&ö¦V7@¢’° ¢&WGW&ã° ¢Ð  ¢6öçF–æW"æ–ææW$…DÔÂÐ¢"#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]ŠÝ˜˜‹Š’ŠýŠ}Ší˜BŠ}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&ö¦V7E&VfW&Væ6W2Ð¢'&’æ—4'&’€¢&ö¦V7Bç&VfW&Væ6W0¢¢ò&ö¦V7Bç&VfW&Væ6W0¢¢µÓ°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜MŠrŠ­˜ŠÍŠò˜]‹Š}ŠÍ‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢&ö¦V7E&VfW&Væ6W2æÆVæwF‚ÓÓÒ ¢’° ¢6öç7BV×G’Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢V×G’æ6Æ74æÖRÐ¢&V×G’×&VfW&Væ6R#°  ¢V×G’çFW‡D6öçFVçBÐ¢-˜MŠrŠ­˜ŠÍŠò˜]‹Š}ŠÍ‹’˜M˜}‹ŠrŠ}˜M˜]‹M‹˜‹’ŠÝŠ}˜M˜­˜½Šr#°  ¢6öçF–æW"æVæD6†–ÆB€¢V×G¢“°  ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹Š=‹2˜-‹=˜RŠ}˜M˜]‹Š}ŠÍ‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B†VFW"Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢†VFW"æ6Æ74æÖRÐ¢'&ö¦V7B×&VfW&Væ6W2×FööÆ&"#°  ¢6öç7B6÷VçBÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢6÷VçBæ6Æ74æÖRÐ¢'&ö¦V7B×&VfW&Væ6W2Ö6÷VçB#°  ¢6÷VçBæ–ææW$…DÔÂÐ¢ ¢Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]˜ŠÝŠýŠ¢Ç7G&öæsà¢G·&ö¦V7E&VfW&Væ6W2æÆVæwF‡Ð¢Â÷7G&öæsà¢°  ¢†VFW"æVæD6†–ÆB€¢6÷Vç@¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹-‹˜m˜-˜BŠ}˜M˜]‹Š}ŠÍ‹’Š]˜M˜’Š}˜M˜]‹=Š­˜mŠòŠ}˜M˜]˜Š­˜ŠÐ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BG&ç6fW$'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢G&ç6fW$'WGFöâçG—RÐ¢&'WGFöâ#°  ¢G&ç6fW$'WGFöâæ6Æ74æÖRÐ¢'&ö¦V7B×&VfW&Væ6W2×G&ç6fW"Ö'Fâ#°  ¢G&ç6fW$'WGFöâçFW‡D6öçFVçBÐ¢-˜m˜-˜BŠ}˜M˜]‹Š}ŠÍ‹’Š]˜M˜’Š}˜M˜]‹=Š­˜mŠòŠ}˜M˜]˜Š­˜ŠÒ#°  ¢G&ç6fW$'WGFöâæöæ6Æ–6²Ð¢7–æ2gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b€¢'&’æ—4'&’€¢&ö¦V7E&VfW&Væ6W0¢’ÇÀ¢&ö¦V7E&VfW&Væ6W2æÆVæwF‚ÓÓÐ¢ ¢’° ¢&WGW&ã° ¢Ð  ¢G&ç6fW$'WGFöâæF—6&ÆVBÐ¢G'VS°  ¢G&ç6fW$'WGFöâçFW‡D6öçFVçBÐ¢-ŠÍŠ}‹˜Ò˜m˜-˜BŠ}˜M˜]‹Š}ŠÍ‹’âââ#°  ¢G'’° ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜-‹Š}ŠŠ’˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’Š}˜M˜]˜ŠÍ˜ŠýŠ’˜˜¢Š}˜M˜]‹=Š­˜mŠòŠ}˜M˜]˜Š­˜ŠÐ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&–&Æ–öw&‡’Ð¢v—B&VD&–&Æ–öw&‡”g&öÔ7W'&VçDFö7VÖVçB‚“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]˜-Š}‹˜mŠ’˜]‹Š}ŠÍ‹’Š}˜M˜]‹M‹˜‹’Š˜-Š}Šm˜]Š’Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B6ö×&—6öâÐ¢6ö×&UVæ–f–VE&VfW&Væ6W5v—F„&–&Æ–öw&‡’€¢&ö¦V7E&VfW&Væ6W2À¢&–&Æ–öw&‡¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ˜mŠ}ŠŠ}˜M˜-Š}Šm˜]Š’Š}˜M˜m˜}Š}Šm˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7Bf–æÄ&–&Æ–öw&‡’Ð¢'V–ÆDf–æÄ&–&Æ–öw&‡’€¢&ö¦V7E&VfW&Væ6W2À¢6ö×&—6öà¢“°  ¢6öç6öÆRæÆör€¢-˜-Š}Šm˜]Š’˜]‹Š}ŠÍ‹’Š}˜M˜]‹M‹˜‹’Š}˜M˜]˜m˜-˜˜MŠ’Š]˜M˜’Š}˜M˜]‹=Š­˜mŠó¢"À¢f–æÄ&–&Æ–öw&‡¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜=Š­Š}ŠŠ’Š}˜M˜-Š}Šm˜]Š’Š]˜M˜’Š}˜M˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&W7VÇBÐ¢v—Bw&—FTf–æÄ&–&Æ–öw&‡•FôFö7VÖVçB€¢f–æÄ&–&Æ–öw&‡’À¢6ö×&—6öà¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜M˜mŠ­˜­ŠÍŠ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢&W7VÇBæ7&VFV@¢’° ¢G&ç6fW$'WGFöâçFW‡D6öçFVçBÐ¢)É2Š­˜RŠ]˜m‹MŠ}Š˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’‚G·&W7VÇBæFFVGÒ–° ¢Ð¢VÇ6R–b€¢&W7VÇBæFFVBà¢ ¢’° ¢G&ç6fW$'WGFöâçFW‡D6öçFVçBÐ¢)É2Š­˜RŠ­ŠÝŠý˜­Š²˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’‚²G·&W7VÇBæFFVGÒ–° ¢Ð¢VÇ6R° ¢G&ç6fW$'WGFöâçFW‡D6öçFVçBÐ¢.)É2˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹’˜]˜=Š­˜]˜MŠ’#° ¢Ð  ¢6öç6öÆRæÆör€¢-˜mŠ­˜­ŠÍŠ’˜m˜-˜B˜]‹Š}ŠÍ‹’Š}˜M˜]‹M‹˜‹“¢"À¢&W7VÇ@¢“° ¢Ð¢6F6‚€¢W'&÷ ¢’° ¢6öç6öÆRæW'&÷"€¢-˜‹M˜B˜m˜-˜B˜]‹Š}ŠÍ‹’Š}˜M˜]‹M‹˜‹’Š]˜M˜’Š}˜M˜]‹=Š­˜mŠó¢"À¢W'&÷ ¢“°  ¢G&ç6fW$'WGFöâçFW‡D6öçFVçBÐ¢.)ªŠ­‹‹‹˜m˜-˜BŠ}˜M˜]‹Š}ŠÍ‹’#°  ¢6WEF–ÖV÷WB€¢gVæ7F–öâ‚’° ¢G&ç6fW$'WGFöâçFW‡D6öçFVçBÐ¢-˜m˜-˜BŠ}˜M˜]‹Š}ŠÍ‹’Š]˜M˜’Š}˜M˜]‹=Š­˜mŠòŠ}˜M˜]˜Š­˜ŠÒ#° ¢ÒÀ¢#S ¢“° ¢Ð¢f–æÆÇ’° ¢G&ç6fW$'WGFöâæF—6&ÆVBÐ¢fÇ6S° ¢Ð ¢Ó°  ¢†VFW"æVæD6†–ÆB€¢G&ç6fW$'WGFöà¢“°  ¢6öçF–æW"æVæD6†–ÆB€¢†VFW ¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜-Š}Šm˜]Š’Š}˜M˜]‹Š}ŠÍ‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÆ—7BÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢Æ—7Bæ6Æ74æÖRÐ¢'&ö¦V7B×&VfW&Væ6RÖÆ—7B#°  ¢&ö¦V7E&VfW&Væ6W2æf÷$V6‚€¢gVæ7F–öâ€¢&VfW&Væ6RÀ¢–æFW€¢’° ¢–b€¢&VfW&Væ6P¢’° ¢&WGW&ã° ¢Ð  ¢6öç7B—FVÒÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢—FVÒæ6Æ74æÖRÐ¢'&ö¦V7B×&VfW&Væ6RÖ—FVÒ#°  ¢6öç7BWF†÷"Ð¢7G&–ær€¢&VfW&Væ6RæWF†÷"ÇÀ¢-˜]ŠM˜M˜‹­˜­‹˜]ŠÝŠýŠò ¢¢çG&–Ò‚“°  ¢6öç7BF—FÆRÐ¢7G&–ær€¢&VfW&Væ6RçF—FÆRÇÀ¢-‹˜m˜Š}˜b‹­˜­‹˜]ŠÝŠýŠò ¢¢çG&–Ò‚“°  ¢6öç7Bö67W'&Væ6W2Ð¢'&’æ—4'&’€¢&VfW&Væ6Ræö67W'&Væ6W0¢¢ò&VfW&Væ6Ræö67W'&Væ6W2æÆVæwF€¢¢°  ¢—FVÒæ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'&ö¦V7B×&VfW&Væ6RÖ–æFW‚#à¢Gµ7G&–ær€¢–æFW‚²¢’çE7F'B€¢"À¢# ¢—Ð¢ÂöF—cà ¢ÆF—b6Æ73Ò'&ö¦V7B×&VfW&Væ6RÖ6öçFVçB#à ¢Ç7â6Æ73Ò'&ö¦V7B×&VfW&Væ6RÖWF†÷"#à¢G¶W66U&VfW&Væ6T…DÔÂ€¢WF†÷ ¢—Ð¢Â÷7ãà ¢Ç7â6Æ73Ò'&ö¦V7B×&VfW&Væ6R×F—FÆR#à¢G¶W66U&VfW&Væ6T…DÔÂ€¢F—FÆP¢—Ð¢Â÷7ãà ¢Ç7â6Æ73Ò'&ö¦V7B×&VfW&Væ6RÖÖWF#à¢‹˜}˜‹¢Ç7G&öæsà¢G¶ö67W'&Væ6W7Ð¢Â÷7G&öæsà¢Â÷7ãà ¢ÂöF—cà¢°  ¢Æ—7BæVæD6†–ÆB€¢—FVÐ¢“° ¢Ð¢“°  ¢6öçF–æW"æVæD6†–ÆB€¢Æ—7@¢“° ¢Ð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ˜mŠ}ŠŠ}˜M˜]‹MŠ}‹˜­‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&ö¦V7G2æf÷$V6‚€¢gVæ7F–öâ€¢&ö¦V7@¢’° ¢6öç7B—FVÒÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢—FVÒæ6Æ74æÖRÐ¢'&ö¦V7BÖ—FVÒ#°  ¢—FVÒæ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò'&ö¦V7BÖ†VFW"#à ¢Æ'WGFöà¢6Æ73Ò'&ö¦V7BÖW‡æB×FövvÆR ¢G—SÒ&'WGFöâ ¢&–ÖÆ&VÃÒ-˜Š­ŠÒŠ}˜M˜]‹M‹˜‹’ ¢&–ÖW‡æFVCÒ&fÇ6R#à¢)x ¢Âö'WGFöãà  ¢Ç7â6Æ73Ò'&ö¦V7B×F—FÆR#à¢G·&ö¦V7D–6öçÐ¢G·&ö¦V7BææÖWÐ¢Â÷7ãà  ¢Æ'WGFöà¢6Æ73Ò'&ö¦V7BÖÖVçR ¢G—SÒ&'WGFöâ#à¢(ºà¢Âö'WGFöãà ¢ÂöF—cà  ¢ÆF—`¢6Æ73Ò'&ö¦V7B×&W6÷W&6W2 ¢7G–ÆSÒ&F—7Æ“¦æöæS²#à ¢ÆF—b6Æ73Ò'&ö¦V7B×&W6÷W&6R×6V7F–öâ#à ¢ÆF—`¢6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ†VFW"#à ¢Ç7ãà ¢Ç7fp¢†ÖÆç3Ò&‡GG¢ò÷wwrçs2æ÷&ró#÷7fr ¢f–Wt&÷ƒÒ##B#B ¢f–ÆÃÒ&æöæR ¢7G&ö¶SÒ"3 ¢7G&ö¶R×v–GFƒÒ# ¢7G&ö¶RÖÆ–æV6Ò'&÷VæB ¢7G&ö¶RÖÆ–æV¦ö–ãÒ'&÷VæB#à ¢ÇF‚CÒ$ÓB$ƒf""Ó"'cf"""&ƒ&"""Ó%c‡¢"óà ¢ÇöÇ–Æ–æRö–çG3Ò#B"B‚#‚"óà ¢ÆÆ–æP¢ƒÒ#‚ ¢“Ò#2 ¢ƒ#Ò#b ¢“#Ò#2 ¢óà ¢ÆÆ–æP¢ƒÒ#‚ ¢“Ò#r ¢ƒ#Ò#b ¢“#Ò#r ¢óà ¢ÆÆ–æP¢ƒÒ#‚ ¢“Ò#’ ¢ƒ#Ò# ¢“#Ò#’ ¢óà ¢Â÷7fsà ¢Š}˜M˜]‹=Š­˜mŠýŠ}Š  ¢Â÷7ãà ¢Ç7â6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ'&÷r#à¢( ¢Â÷7ãà ¢ÂöF—cà  ¢ÆF—`¢6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ6öçFVçB#à¢ÂöF—cà ¢ÂöF—cà  ¢ÆF—b6Æ73Ò'&ö¦V7B×&W6÷W&6R×6V7F–öâ#à ¢ÆF—`¢6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ†VFW"#à ¢Ç7ãà¢)zòŠ}˜M˜]ŠÝŠ}ŠýŠ½Š}Š ¢Â÷7ãà ¢Ç7â6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ'&÷r#à¢( ¢Â÷7ãà ¢ÂöF—cà  ¢ÆF—`¢6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ6öçFVçB#à¢ÂöF—cà ¢ÂöF—cà  ¢ÆF—b6Æ73Ò'&ö¦V7B×&W6÷W&6R×6V7F–öâ#à ¢ÆF—`¢6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ†VFW"#à ¢Ç7ãà¢(šŠ}˜M˜]‹Š}ŠÍ‹¢Â÷7ãà ¢Ç7â6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ'&÷r#à¢( ¢Â÷7ãà ¢ÂöF—cà  ¢ÆF—`¢6Æ73Ò'&ö¦V7B×&W6÷W&6RÖ6öçFVçB#à ¢ÆF—b6Æ73Ò&V×G’×&VfW&Væ6R#à¢˜MŠrŠ­˜ŠÍŠò˜]‹Š}ŠÍ‹’˜M˜}‹ŠrŠ}˜M˜]‹M‹˜‹’ŠÝŠ}˜M˜­˜½Šp¢ÂöF—cà ¢ÂöF—cà ¢ÂöF—cà ¢ÂöF—cà  ¢ÆF—b6Æ73Ò'&ö¦V7BÖ÷F–öç2ÖÖVçR#à ¢ÆF—b6Æ73Ò'&VæÖR×&ö¦V7B#à¢)ÈòŠ]‹Š}ŠýŠ’Š­‹=˜]˜­Š¢ÂöF—cà ¢ÆF—b6Æ73Ò&FVÆWFR×&ö¦V7B#à¢	ùyŠÝ‹˜¢ÂöF—cà ¢ÂöF—cà¢°  ¢6öç7B&ö¦V7DW‡æEFövvÆRÐ¢—FVÒçVW'•6VÆV7F÷"€¢"ç&ö¦V7BÖW‡æB×FövvÆR ¢“°  ¢6öç7B&ö¦V7E&W6÷W&6W2Ð¢—FVÒçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×&W6÷W&6W2 ¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜Š­ŠÒòŠ]‹­˜MŠ}˜"Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢&ö¦V7DW‡æEFövvÆRb`¢&ö¦V7E&W6÷W&6W0¢’° ¢&ö¦V7DW‡æEFövvÆRæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢6öç7B÷VâÐ¢&ö¦V7E&W6÷W&6W2ç7G–ÆRæF—7Æ’ÓÐ¢&æöæR#°  ¢–b€¢÷Và¢’° ¢&ö¦V7E&W6÷W&6W2ç7G–ÆRæF—7Æ’Ð¢&æöæR#°  ¢&ö¦V7DW‡æEFövvÆRçFW‡D6öçFVçBÐ¢.)x"#°  ¢&ö¦V7DW‡æEFövvÆRç6WDGG&–'WFR€¢&&–ÖW‡æFVB"À¢&fÇ6R ¢“° ¢Ð¢VÇ6R° ¢&ö¦V7E&W6÷W&6W2ç7G–ÆRæF—7Æ’Ð¢&&Æö6²#°  ¢&ö¦V7DW‡æEFövvÆRçFW‡D6öçFVçBÐ¢.)kâ#°  ¢&ö¦V7DW‡æEFövvÆRç6WDGG&–'WFR€¢&&–ÖW‡æFVB"À¢'G'VR ¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}ŠíŠ­˜­Š}‹Š}˜M˜]‹M‹˜‹’Šý˜˜bŠ]‹Š}ŠýŠ’Š˜mŠ}ŠŠ}˜M˜-Š}Šm˜]Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢7W'&VçE&ö¦V7BÐ¢&ö¦V7C° ¢Ð ¢Ó° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ=˜-‹=Š}˜RŠ}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B6V7F–öç2Ð¢—FVÒçVW'•6VÆV7F÷$ÆÂ€¢"ç&ö¦V7B×&W6÷W&6R×6V7F–öâ ¢“°  ¢6V7F–öç2æf÷$V6‚€¢gVæ7F–öâ€¢6V7F–öâÀ¢6V7F–öä–æFW€¢’° ¢6öç7B†VFW"Ð¢6V7F–öâçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×&W6÷W&6RÖ†VFW" ¢“°  ¢6öç7B6öçFVçBÐ¢6V7F–öâçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×&W6÷W&6RÖ6öçFVçB ¢“°  ¢6öç7B'&÷rÐ¢6V7F–öâçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×&W6÷W&6RÖ'&÷r ¢“°  ¢–b€¢†VFW"ÇÀ¢6öçFVç@¢’° ¢&WGW&ã° ¢Ð  ¢†VFW"æöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢6öç7B÷VâÐ¢†VFW"æ6Æ74Æ—7Bæ6öçF–ç2€¢&÷Vâ ¢“°  ¢–b€¢÷Và¢’° ¢†VFW"æ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢6öçFVçBç7G–ÆRæF—7Æ’Ð¢&æöæR#°  ¢–b€¢'&÷p¢’° ¢'&÷rçFW‡D6öçFVçBÐ¢.(¢#° ¢Ð  ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹­˜MŠ}˜"Š˜-˜­Š’Š=˜-‹=Š}˜RŠ}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6V7F–öç2æf÷$V6‚€¢gVæ7F–öâ€¢÷F†W%6V7F–öà¢’° ¢6öç7B÷F†W$†VFW"Ð¢÷F†W%6V7F–öâçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×&W6÷W&6RÖ†VFW" ¢“°  ¢6öç7B÷F†W$6öçFVçBÐ¢÷F†W%6V7F–öâçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×&W6÷W&6RÖ6öçFVçB ¢“°  ¢6öç7B÷F†W$'&÷rÐ¢÷F†W%6V7F–öâçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×&W6÷W&6RÖ'&÷r ¢“°  ¢–b€¢÷F†W$†VFW ¢’° ¢÷F†W$†VFW"æ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b€¢÷F†W$6öçFVç@¢’° ¢÷F†W$6öçFVçBç7G–ÆRæF—7Æ’Ð¢&æöæR#° ¢Ð  ¢–b€¢÷F†W$'&÷p¢’° ¢÷F†W$'&÷rçFW‡D6öçFVçBÐ¢.(¢#° ¢Ð ¢Ð¢“°  ¢†VFW"æ6Æ74Æ—7BæFB€¢&÷Vâ ¢“°  ¢6öçFVçBç7G–ÆRæF—7Æ’Ð¢&&Æö6²#°  ¢–b€¢'&÷p¢’° ¢'&÷rçFW‡D6öçFVçBÐ¢.(ÈB#° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]‹=Š­˜mŠýŠ}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢6V7F–öä–æFW‚ÓÓÐ¢ ¢’° ¢&VæFW%&ö¦V7DFö7VÖVçG2€¢6öçFVçBÀ¢&ö¦V7@¢“° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]ŠÝŠ}ŠýŠ½Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢VÇ6R–b€¢6V7F–öä–æFW‚ÓÓÐ¢¢’° ¢&VæFW%&ö¦V7D6†G2€¢6öçFVçBÀ¢&ö¦V7@¢“° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜]‹Š}ŠÍ‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢VÇ6R–b€¢6V7F–öä–æFW‚ÓÓÐ¢ ¢’° ¢&VæFW%&ö¦V7E&VfW&Væ6W2€¢6öçFVçBÀ¢&ö¦V7@¢“° ¢Ð ¢Ó° ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜M˜m˜-‹‹˜M˜’Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢—FVÒæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢–b€¢RçF&vWBæ6Æ÷6W7B€¢"ç&ö¦V7BÖW‡æB×FövvÆR ¢’ÇÀ¢RçF&vWBæ6Æ÷6W7B€¢"ç&ö¦V7BÖÖVçR ¢’ÇÀ¢RçF&vWBæ6Æ÷6W7B€¢"ç&ö¦V7BÖ÷F–öç2ÖÖVçR ¢’ÇÀ¢RçF&vWBæ6Æ÷6W7B€¢"ç&ö¦V7B×&W6÷W&6RÖ†VFW" ¢’ÇÀ¢RçF&vWBæ6Æ÷6W7B€¢"ç&ö¦V7B×&W6÷W&6RÖ6öçFVçB ¢¢’° ¢&WGW&ã° ¢Ð  ¢Rç7F÷&÷vF–öâ‚“°  ¢7W'&VçE&ö¦V7BÐ¢&ö¦V7C°  ¢–b€¢&ö¦V7G5÷W ¢’° ¢&ö¦V7G5÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð ¢Ó°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜-Š}Šm˜]Š’Ší˜­Š}‹Š}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÖVçRÐ¢—FVÒçVW'•6VÆV7F÷"€¢"ç&ö¦V7BÖÖVçR ¢“°  ¢6öç7B÷F–öç2Ð¢—FVÒçVW'•6VÆV7F÷"€¢"ç&ö¦V7BÖ÷F–öç2ÖÖVçR ¢“°  ¢–b€¢ÖVçRb`¢÷F–öç0¢’° ¢ÖVçRæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢Fö7VÖVç@¢çVW'•6VÆV7F÷$ÆÂ€¢"ç&ö¦V7BÖ÷F–öç2ÖÖVçRæ÷Vâ ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢÷VäÖVçP¢’° ¢–b€¢÷VäÖVçRÓÐ¢÷F–öç0¢’° ¢÷VäÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð ¢Ð¢“°  ¢÷F–öç2æ6Æ74Æ—7BæFB€¢&÷Vâ ¢“°  ¢6öç7B&V7BÐ¢ÖVçRævWD&÷VæF–æt6Æ–VçE&V7B‚“°  ¢6öç7BÖVçUv–GF‚Ð¢C°  ¢6öç7BÖVçT†V–v‡BÐ¢÷F–öç2æöfg6WD†V–v‡BÇÀ¢ƒ°  ¢6öç7BÖ&v–âÐ¢ƒ°  ¢ÆWBÆVgBÐ¢&V7BæÆVgBÐ¢ÖVçUv–GF‚Ð¢Ö&v–ã°  ¢ÆWBF÷Ð¢&V7Bæ&÷GFöÒ°¢Ö&v–ã°  ¢–b€¢ÆVgBÀ¢Ö&v–à¢’° ¢ÆVgBÐ¢&V7Bç&–v‡B°¢Ö&v–ã° ¢Ð  ¢–b€¢ÆVgB°¢ÖVçUv–GF‚à¢v–æF÷ræ–ææW%v–GF‚Ð¢Ö&v–à¢’° ¢ÆVgBÐ¢v–æF÷ræ–ææW%v–GF‚Ð¢ÖVçUv–GF‚Ð¢Ö&v–ã° ¢Ð  ¢–b€¢F÷°¢ÖVçT†V–v‡Bà¢v–æF÷ræ–ææW$†V–v‡BÐ¢Ö&v–à¢’° ¢F÷Ð¢&V7BçF÷Ð¢ÖVçT†V–v‡BÐ¢Ö&v–ã° ¢Ð  ¢–b€¢F÷À¢Ö&v–à¢’° ¢F÷Ð¢Ö&v–ã° ¢Ð  ¢÷F–öç2ç7G–ÆRç÷6—F–öâÐ¢&f—†VB#°  ¢÷F–öç2ç7G–ÆRæÆVgBÐ¢ÆVgB°¢'‚#°  ¢÷F–öç2ç7G–ÆRçF÷Ð¢F÷°¢'‚#°  ¢÷F–öç2ç7G–ÆRç&–v‡BÐ¢&WFò#°  ¢÷F–öç2ç7G–ÆRæ&÷GFöÒÐ¢&WFò#°  ¢÷F–öç2ç7G–ÆRç¤–æFW‚Ð¢#“““““’#° ¢Ó° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹Š}ŠýŠ’Š}˜MŠ­‹=˜]˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B&VæÖU&ö¦V7BÐ¢÷F–öç0¢ò÷F–öç2çVW'•6VÆV7F÷"€¢"ç&VæÖR×&ö¦V7B ¢¢¢çVÆÃ°  ¢–b€¢&VæÖU&ö¦V7@¢’° ¢&VæÖU&ö¦V7Bæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢÷F–öç2æ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢6öç7BF—FÆRÐ¢—FVÒçVW'•6VÆV7F÷"€¢"ç&ö¦V7B×F—FÆR ¢“°  ¢–b€¢F—FÆP¢’° ¢&WGW&ã° ¢Ð  ¢6öç7BöÆDæÖRÐ¢&ö¦V7BææÖS°  ¢F—FÆRæ–ææW$…DÔÂÐ¢ ¢Æ–çW@¢6Æ73Ò&VF—B×&ö¦V7B×F—FÆR ¢fÇVSÒ"G¶öÆDæÖWÒ#à¢°  ¢6öç7BVF—BÐ¢F—FÆRçVW'•6VÆV7F÷"€¢"æVF—B×&ö¦V7B×F—FÆR ¢“°  ¢–b€¢VF—@¢’° ¢&WGW&ã° ¢Ð  ¢VF—Bæfö7W2‚“°  ¢VF—Bç6WE6VÆV7F–öå&ævR€¢VF—BçfÇVRæÆVæwF‚À¢VF—BçfÇVRæÆVæwF€¢“°  ¢VF—Bæöæ¶W–F÷vâÐ¢gVæ7F–öâ€¢WfVç@¢’° ¢–b€¢WfVçBæ¶W’ÓÓÐ¢$VçFW" ¢’° ¢WfVçBç&WfVçDFVfVÇB‚“°  ¢&ö¦V7BææÖRÐ¢VF—BçfÇVRçG&–Ò‚’ÇÀ¢öÆDæÖS°  ¢&ö¦V7BçWFFVDBÐ¢æWrFFR‚¢çFô•4õ7G&–ær‚“°  ¢6fU&ö¦V7G2‚“°  ¢&VæFW%&ö¦V7G2‚“°  ¢Ð¢VÇ6R–b€¢WfVçBæ¶W’ÓÓÐ¢$W66R ¢’° ¢WfVçBç&WfVçDFVfVÇB‚“°  ¢&VæFW%&ö¦V7G2‚“° ¢Ð ¢Ó° ¢Ó° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ‹˜Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BFVÆWFU&ö¦V7BÐ¢÷F–öç0¢ò÷F–öç2çVW'•6VÆV7F÷"€¢"æFVÆWFR×&ö¦V7B ¢¢¢çVÆÃ°  ¢–b€¢FVÆWFU&ö¦V7@¢’° ¢FVÆWFU&ö¦V7Bæöæ6Æ–6²Ð¢gVæ7F–öâ€¢P¢’° ¢Rç&WfVçDFVfVÇB‚“° ¢Rç7F÷&÷vF–öâ‚“°  ¢÷F–öç2æ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢6öç7B6öæf—&Ô&÷‚Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢6öæf—&Ô&÷‚æ6Æ74æÖRÐ¢'&ö¦V7BÖFVÆWFRÖ6öæf—&Ò#°  ¢6öæf—&Ô&÷‚æ–ææW$…DÔÂÐ¢ ¢ÆF—b6Æ73Ò&6öæf—&ÒÖF–Æör#à ¢Çà¢˜}˜BŠ­‹˜­ŠòŠÝ‹˜Š}˜M˜]‹M‹˜‹“ ¢Æ'#à ¢Ç7G&öæsà¢G·&ö¦V7BææÖWÐ¢Â÷7G&öæsà ¢‰ð¢Â÷à ¢Æ'WGFöà¢6Æ73Ò&6öæf—&Ò×&ö¦V7BÖFVÆWFR ¢G—SÒ&'WGFöâ#à¢ŠÝ‹˜¢Âö'WGFöãà ¢Æ'WGFöà¢6Æ73Ò&6æ6VÂ×&ö¦V7BÖFVÆWFR ¢G—SÒ&'WGFöâ#à¢Š]˜M‹­Š}Š¢Âö'WGFöãà ¢ÂöF—cà¢°  ¢Fö7VÖVçBæ&öG’æVæD6†–ÆB€¢6öæf—&Ô&÷€¢“°  ¢6öç7B6öæf—&ÔFVÆWFRÐ¢6öæf—&Ô&÷‚çVW'•6VÆV7F÷"€¢"æ6öæf—&Ò×&ö¦V7BÖFVÆWFR ¢“°  ¢–b€¢6öæf—&ÔFVÆWFP¢’° ¢6öæf—&ÔFVÆWFRæöæ6Æ–6²Ð¢7–æ2gVæ7F–öâ‚’° ¢6öç7B&ö¦V7DFö7VÖVçD–G2Ð¢'&’æ—4'&’€¢&ö¦V7BæFö7VÖVçG0¢¢ò&ö¦V7BæFö7VÖVçG0¢¢µÓ°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ‹˜˜]˜M˜Š}Š¢Š}˜M˜]‹=Š­˜mŠýŠ}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢f÷"€¢ÆWB’Ð¢° ¢’À¢&ö¦V7DFö7VÖVçD–G2æÆVæwFƒ° ¢’²°¢’° ¢6öç7BFö2Ð¢Fö7VÖVçG2æf–æB€¢gVæ7F–öâ€¢@¢’° ¢&WGW&â€¢Bb`¢7G&–ær€¢Bæ–@¢’ÓÓÐ¢7G&–ær€¢&ö¦V7DFö7VÖVçD–G5°¢¢Ð¢¢“° ¢Ð¢“°  ¢–b€¢Fö0¢’° ¢G'’° ¢v—BFVÆWFUv÷&¶–æuv÷&Df–ÆR€¢Fö2ç7F÷&vT–@¢“° ¢Ð¢6F6‚€¢W'&÷ ¢’° ¢6öç6öÆRçv&â€¢-Š­‹‹‹ŠÝ‹˜˜m‹=ŠíŠ’Š}˜M‹˜]˜C¢"À¢W'&÷ ¢“° ¢Ð ¢Ð ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ‹˜˜]‹=Š­˜mŠýŠ}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢Fö7VÖVçG2Ð¢Fö7VÖVçG2æf–ÇFW"€¢gVæ7F–öâ€¢Fö0¢’° ¢&WGW&â&ö¦V7DFö7VÖVçD–G2ç6öÖR€¢gVæ7F–öâ€¢–@¢’° ¢&WGW&â€¢7G&–ær€¢–@¢’ÓÓÐ¢7G&–ær€¢Fö2æ–@¢¢“° ¢Ð¢“° ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ‹˜˜]ŠÝŠ}ŠýŠ½Š}Š¢Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6†G2Ð¢6†G2æf–ÇFW"€¢gVæ7F–öâ€¢6†@¢’° ¢&WGW&â€¢6†Bb`¢7G&–ær€¢6†Bç&ö¦V7D–@¢’ÓÓÐ¢7G&–ær€¢&ö¦V7Bæ–@¢¢“° ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ‹˜Š}˜M˜]‹M‹˜‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&ö¦V7G2Ð¢&ö¦V7G2æf–ÇFW"€¢gVæ7F–öâ€¢ ¢’° ¢&WGW&â€¢7G&–ær€¢æ–@¢’ÓÐ¢7G&–ær€¢&ö¦V7Bæ–@¢¢“° ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ­‹]˜˜­‹Š}˜MŠÝŠ}˜MŠ’Š}˜MŠÝŠ}˜M˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢7W'&VçE&ö¦V7Bb`¢7G&–ær€¢7W'&VçE&ö¦V7Bæ–@¢’ÓÓÐ¢7G&–ær€¢&ö¦V7Bæ–@¢¢’° ¢7W'&VçE&ö¦V7BÐ¢çVÆÃ°  ¢7W'&VçDFö7VÖVçBÐ¢çVÆÃ°  ¢7W'&VçD6†BÐ¢çVÆÃ°  ¢7W'&VçD6—FF–öå6÷W&6W2Ð¢µÓ°  ¢–b€¢Fö7VÖVçEF—FÆP¢’° ¢Fö7VÖVçEF—FÆRçFW‡D6öçFVçBÐ¢-˜MŠr˜­˜ŠÍŠò˜]‹=Š­˜mŠò˜]˜Š­˜ŠÒ#° ¢Ð ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹Š}ŠýŠ’‹mŠ‹r÷&Ö¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢÷&Ö&WG&–WfÄF"Ð¢çVÆÃ°  ¢÷&Ö&WG&–WfÄ66†T¶W’Ð¢"#°  ¢÷&Ö&WG&–WfÄFö7VÖVçD–BÐ¢çVÆÃ°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ˜‹€¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6fTFö7VÖVçG2‚“° ¢6fT6†G2‚“° ¢6fU&ö¦V7G2‚“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹Š}ŠýŠ’Š}˜M‹‹=˜P¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&VæFW%&ö¦V7G2‚“° ¢  ¢  ¢&VæFW%6–FV&$6†G2‚“° ¢&VæFW%&V6VçD6†G2‚“°  ¢6öæf—&Ô&÷‚ç&VÖ÷fR‚“° ¢Ó° ¢Ð  ¢6öç7B6æ6VÄFVÆWFRÐ¢6öæf—&Ô&÷‚çVW'•6VÆV7F÷"€¢"æ6æ6VÂ×&ö¦V7BÖFVÆWFR ¢“°  ¢–b€¢6æ6VÄFVÆWFP¢’° ¢6æ6VÄFVÆWFRæöæ6Æ–6²Ð¢gVæ7F–öâ‚’° ¢6öæf—&Ô&÷‚ç&VÖ÷fR‚“° ¢Ó° ¢Ð ¢Ó° ¢Ð  ¢&ö¦V7G4Æ—7BæVæD6†–ÆB€¢—FVÐ¢“° ¢Ð¢“° §Ð ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò&ö¦V7G2'WGFöà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b‡&ö¦V7G4'Fâ’° ¢&ö¦V7G4'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b‚&ö¦V7G5÷W¢&WGW&ã°  ¢–b†6†E÷W’° ¢6†E÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b‡6V&6…÷W’° ¢6V&6…÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b‡6WGF–æw5v–æF÷r’° ¢6WGF–æw5v–æF÷ræ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢&ö¦V7G5÷Wæ6Æ74Æ—7BçFövvÆR€¢&÷Vâ ¢“°  ¢&VæFW%&ö¦V7G2‚“° ¢Ó° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòæWr&ö¦V7B'WGFöà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b†æWu&ö¦V7D'Fâ’° ¢æWu&ö¦V7D'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b‚&ö¦V7G5÷W¢&WGW&ã°  ¢6öç7BöÆD&÷‚Ð¢Fö7VÖVçBçVW'•6VÆV7F÷"€¢"ç&ö¦V7BÖ7&VFRÖ&÷‚ ¢“°  ¢–b†öÆD&÷‚’° ¢öÆD&÷‚ç&VÖ÷fR‚“° ¢Ð  ¢6öç7B&÷‚Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢&÷‚æ6Æ74æÖRÐ¢'&ö¦V7BÖ7&VFRÖ&÷‚#°  ¢&÷‚æ–ææW$…DÔÂÒ  ¢ÆF—b6Æ73Ò'&VæÖRÖF–Æör#à ¢Æ–çW@¢6Æ73Ò&æWr×&ö¦V7BÖæÖR ¢Æ6V†öÆFW#Ò-Š}‹=˜RŠ}˜M˜]‹M‹˜‹’#à ¢Æ'WGFöà¢6Æ73Ò'6fR×&ö¦V7B ¢G—SÒ&'WGFöâ#à¢ŠÝ˜‹€¢Âö'WGFöãà ¢Æ'WGFöà¢6Æ73Ò&6æ6VÂ×&ö¦V7B ¢G—SÒ&'WGFöâ#à¢Š]˜M‹­Š}Š¢Âö'WGFöãà ¢ÂöF—cà ¢°  ¢Fö7VÖVçBæ&öG’æVæD6†–ÆB€¢&÷€¢“°  ¢6öç7B'WGFöå&V7BÐ¢æWu&ö¦V7D'FâævWD&÷VæF–æt6Æ–VçE&V7B‚“°  ¢6öç7B&÷„†V–v‡BÐ¢#°  ¢6öç7B67&VVäÖ&v–âÐ¢#°  ¢ÆWBÆVgBÐ¢'WGFöå&V7BæÆVgC°  ¢ÆWBF÷Ð¢'WGFöå&V7Bæ&÷GFöÒ°¢ƒ°  ¢6öç7B7GVÄ&÷…v–GF‚Ð¢&÷‚æöfg6WEv–GF‚ÇÀ¢#C°  ¢–b€¢ÆVgB°¢7GVÄ&÷…v–GF‚à¢v–æF÷ræ–ææW%v–GF‚Ð¢67&VVäÖ&v–à¢’° ¢ÆVgBÐ¢v–æF÷ræ–ææW%v–GF‚Ð¢7GVÄ&÷…v–GF‚Ð¢67&VVäÖ&v–ã° ¢Ð  ¢–b€¢ÆVgBÀ¢67&VVäÖ&v–à¢’° ¢ÆVgBÐ¢67&VVäÖ&v–ã° ¢Ð  ¢–b€¢F÷°¢&÷„†V–v‡Bà¢v–æF÷ræ–ææW$†V–v‡BÐ¢67&VVäÖ&v–à¢’° ¢F÷Ð¢'WGFöå&V7BçF÷Ð¢&÷„†V–v‡BÐ¢ƒ° ¢Ð  ¢&÷‚ç7G–ÆRç÷6—F–öâÐ¢&f—†VB#°  ¢&÷‚ç7G–ÆRæÆVgBÐ¢ÆVgB°¢'‚#°  ¢&÷‚ç7G–ÆRçF÷Ð¢F÷°¢'‚#°  ¢&÷‚ç7G–ÆRç¤–æFW‚Ð¢#“““““’#°  ¢6öç7B–çWE&ö¦V7BÐ¢&÷‚çVW'•6VÆV7F÷"€¢"ææWr×&ö¦V7BÖæÖR ¢“°  ¢–b†–çWE&ö¦V7B’° ¢–çWE&ö¦V7Bæfö7W2‚“° ¢Ð  ¢6öç7B6fU&ö¦V7BÐ¢&÷‚çVW'•6VÆV7F÷"€¢"ç6fR×&ö¦V7B ¢“°  ¢–b‡6fU&ö¦V7B’° ¢6fU&ö¦V7Bæöæ6Æ–6²Ð¢gVæ7F–öâ‚’° ¢6öç7BæÖRÐ¢–çWE&ö¦V7@¢ò–çWE&ö¦V7BçfÇVRçG&–Ò‚¢¢"#°  ¢–b€¢æÖRÓÐ¢" ¢’° ¢7&VFU&ö¦V7B€¢æÖP¢“° ¢Ð  ¢&÷‚ç&VÖ÷fR‚“° ¢Ó° ¢Ð  ¢6öç7B6æ6VÅ&ö¦V7BÐ¢&÷‚çVW'•6VÆV7F÷"€¢"æ6æ6VÂ×&ö¦V7B ¢“°  ¢–b†6æ6VÅ&ö¦V7B’° ¢6æ6VÅ&ö¦V7Bæöæ6Æ–6²Ð¢gVæ7F–öâ‚’° ¢&÷‚ç&VÖ÷fR‚“° ¢Ó° ¢Ð  ¢&÷‚æöæ6Æ–6²Ð¢gVæ7F–öâ†WfVçB’° ¢WfVçBç7F÷&÷vF–öâ‚“° ¢Ó° ¢Ó° §Ð     ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò&VæFW"6–FV&"6†G0¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦gVæ7F–öâ&VæFW%6–FV&$6†G2‚’° ¢6öç7BÆ—7BÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢&æWrÖ6†BÖÆ—7B ¢“°  ¢–b‚Æ—7B¢&WGW&ã°  ¢Æ—7Bæ–ææW$…DÔÂÐ¢"#°  ¢–b€¢6†G2æÆVæwF‚ÓÓÐ¢ ¢’° ¢Æ—7Bæ–ææW$…DÔÂÒ ¢ÆF—b6Æ73Ò&V×G’Ö6†B#à¢˜MŠrŠ­˜ŠÍŠò˜]ŠÝŠ}ŠýŠ½Š}Š ¢ÂöF—cà¢° ¢&WGW&ã° ¢Ð  ¢6†G0¢ç6Æ–6R€¢À¢€¢¢æf÷$V6‚€¢gVæ7F–öâ€¢6†@¢’° ¢6öç7B—FVÒÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢—FVÒæ6Æ74æÖRÐ¢'&V6VçBÖ6†BÖ—FVÒ#°  ¢—FVÒæ–ææW$…DÔÂÒ ¢Ç7â6Æ73Ò&6†B×F—FÆR#à¢G¶6†D–6öçÐ¢G¶6†BçF—FÆWÐ¢Â÷7ãà¢°  ¢—FVÒæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç7F÷&÷vF–öâ‚“°  ¢7W'&VçD6†BÐ¢6†C°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜M˜]ŠÝŠ}ŠýŠ½Š’Š}˜M‹Š}˜]Š’˜MŠrŠ­ŠÝ˜]˜B‹=˜­Š}˜"˜]‹=Š­˜mŠð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢6†Bç&ö¦V7D–@¢’° ¢6WD7W'&VçDFö7VÖVçB€¢çVÆÀ¢“° ¢&W6V&6…66÷RÐ¢çVÆÃ° ¢Ð  ¢7W'&VçD6—FF–öå6÷W&6W2Ð¢µÓ°  ¢&VæFW$6†B‚“°  ¢–b‡&ö¦V7G5÷W’° ¢&ö¦V7G5÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð ¢Ó°  ¢Æ—7BæVæD6†–ÆB€¢—FVÐ¢“° ¢Ð¢“° §Ð    ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò&V6VçB6†G2÷W ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦gVæ7F–öâ&VæFW%&V6VçD6†G2‚’° ¢–b€¢&V6VçD6†DÆ—7@¢’° ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ­˜m‹˜­˜Š}˜M˜-Š}Šm˜]Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&V6VçD6†DÆ—7Bæ–ææW$…DÔÂÒ"#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹ŠýŠ}ŠòŠ}˜MŠ­˜]‹˜­‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢&V6VçD6†DÆ—7Bç7G–ÆRæÖ„†V–v‡BÐ¢#C#‚#° ¢&V6VçD6†DÆ—7Bç7G–ÆRæ÷fW&fÆ÷u’Ð¢&WFò#° ¢&V6VçD6†DÆ—7Bç7G–ÆRæ÷fW&fÆ÷u‚Ð¢&†–FFVâ#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜MŠ­ŠÝ˜-˜"˜]˜b˜ŠÍ˜Šò˜]ŠÝŠ}ŠýŠ½Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢'&’æ—4'&’†6†G2’ÇÀ¢6†G2æÆVæwF‚ÓÓÒ ¢’° ¢&V6VçD6†DÆ—7Bæ–ææW$…DÔÂÐ¢#ÆF—b6Æ73ÒvV×G’Ö6†Bsí˜MŠrŠ­˜ŠÍŠò˜]ŠÝŠ}ŠýŠ½Š}Š£ÂöF—câ#° ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}˜MŠ­Š=˜=Šò˜]˜b˜ŠÍ˜Šò˜]‹‹˜˜M˜=˜B˜]ŠÝŠ}ŠýŠ½Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6†G2æf÷$V6‚€¢gVæ7F–öâ€¢6†BÀ¢–æFW€¢’° ¢–b€¢6†Bb`¢6†Bæ–@¢’° ¢6†Bæ–BÐ¢&6†Eò"°¢FFRææ÷r‚’°¢%ò"°¢–æFW‚°¢%ò"°¢ÖF‚ç&æFöÒ‚¢çFõ7G&–ærƒ3b¢ç7V'7G&–ærƒ"Â’“° ¢Ð ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝ˜‹‚Š}˜M˜]ŠÝŠ}ŠýŠ½Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢gVæ7F–öâW'6—7D6†G2‚’° ¢G'’° ¢–b€¢G—Vöb6fT6†G2ÓÓÐ¢&gVæ7F–öâ ¢’° ¢6fT6†G2‚“° ¢Ð ¢Ð¢6F6‚€¢W'&÷ ¢’° ¢6öç6öÆRçv&â€¢-Š­‹‹‹ŠÝ˜‹‚Š}˜M˜]ŠÝŠ}ŠýŠ½Š}Š¢Š˜Š}‹=‹}Š’6fT6†G3¢"À¢W'&÷ ¢“° ¢Ð ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]˜m‹MŠ}Š˜mŠ}˜‹Š’ŠÝ˜Š}‹‹Š}˜]Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢gVæ7F–öâ7&VFT6†DF–Æör€¢G—RÀ¢6†BÀ¢öäFöæP¢’° ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ]‹-Š}˜MŠ’Š=˜¢˜mŠ}˜‹Š’˜-Šý˜­˜]Š¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢6öç7BöÆDF–ÆörÐ¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢&6†BÖÖævVÖVçBÖF–Æör ¢“° ¢–b€¢öÆDF–Æöp¢’° ¢öÆDF–Æörç&VÖ÷fR‚“° ¢Ð  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ}˜MŠí˜M˜˜­Š¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢6öç7B÷fW&Æ’Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢÷fW&Æ’æ–BÐ¢&6†BÖÖævVÖVçBÖF–Æör#°  ¢÷fW&Æ’ç7G–ÆRç÷6—F–öâÐ¢&f—†VB#° ¢÷fW&Æ’ç7G–ÆRæ–ç6WBÐ¢##° ¢÷fW&Æ’ç7G–ÆRæ&6¶w&÷VæBÐ¢'&v&ƒÃÃÃã#‚’#° ¢÷fW&Æ’ç7G–ÆRæF—7Æ’Ð¢&fÆW‚#° ¢÷fW&Æ’ç7G–ÆRæÆ–vä—FV×2Ð¢&6VçFW"#° ¢÷fW&Æ’ç7G–ÆRæ§W7F–g”6öçFVçBÐ¢&6VçFW"#° ¢÷fW&Æ’ç7G–ÆRç¤–æFW‚Ð¢#“““““““’#° ¢÷fW&Æ’ç7G–ÆRæF—&V7F–öâÐ¢''FÂ#°  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òò‹]˜mŠý˜˜"Š}˜MŠÝ˜Š}‹¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢6öç7BF–ÆörÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢F–Æörç7G–ÆRçv–GF‚Ð¢#3‚#° ¢F–Æörç7G–ÆRæÖ…v–GF‚Ð¢&6Æ2ƒgrÒ3‚’#° ¢F–Æörç7G–ÆRæ&6¶w&÷VæBÐ¢"6fffffb#° ¢F–Æörç7G–ÆRæ&÷&FW"Ð¢#‚6öÆ–B6FFFFFB#° ¢F–Æörç7G–ÆRæ&÷&FW%&F—W2Ð¢#'‚#° ¢F–Æörç7G–ÆRçFF–ærÐ¢#‡‚#° ¢F–Æörç7G–ÆRæ&÷…6—¦–ærÐ¢&&÷&FW"Ö&÷‚#° ¢F–Æörç7G–ÆRæ&÷…6†F÷rÐ¢#‚3W‚&v&ƒÃÃÃã#’#° ¢F–Æörç7G–ÆRçFW‡DÆ–vâÐ¢'&–v‡B#°  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ}˜M‹˜m˜Š}˜`¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢6öç7BF—FÆRÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢F—FÆRç7G–ÆRæföçE6—¦RÐ¢#G‚#° ¢F—FÆRç7G–ÆRæföçEvV–v‡BÐ¢#c#° ¢F—FÆRç7G–ÆRæ6öÆ÷"Ð¢"3##"#° ¢F—FÆRç7G–ÆRæÖ&v–ä&÷GFöÒÐ¢#'‚#°  ¢F—FÆRçFW‡D6öçFVçBÐ¢G—RÓÓÒ'&VæÖR ¢ò-Š]‹Š}ŠýŠ’Š­‹=˜]˜­Š’Š}˜M˜]ŠÝŠ}ŠýŠ½Š’ ¢¢G—RÓÓÒ&FVÆWFR ¢ò-ŠÝ‹˜Š}˜M˜]ŠÝŠ}ŠýŠ½Š’ ¢¢-ŠÝ‹˜ŠÍ˜]˜­‹’Š}˜M˜]ŠÝŠ}ŠýŠ½Š}Š¢#°  ¢F–ÆöræVæD6†–ÆB€¢F—FÆP¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹Š}ŠýŠ’Š}˜MŠ­‹=˜]˜­Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢G—RÓÓÐ¢'&VæÖR ¢’° ¢6öç7B–çWBÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&–çWB ¢“°  ¢–çWBçG—RÐ¢'FW‡B#°  ¢–çWBçfÇVRÐ¢7G&–ær€¢6†CòçF—FÆRÇÀ¢-˜]ŠÝŠ}ŠýŠ½Š’ŠÍŠý˜­ŠýŠ’ ¢“°  ¢–çWBç7G–ÆRçv–GF‚Ð¢#R#° ¢–çWBç7G–ÆRæ†V–v‡BÐ¢#3‡‚#° ¢–çWBç7G–ÆRçFF–ærÐ¢#w‚—‚#° ¢–çWBç7G–ÆRæ&÷…6—¦–ærÐ¢&&÷&FW"Ö&÷‚#° ¢–çWBç7G–ÆRæ&÷&FW"Ð¢#‚6öÆ–B6CVCVCR#° ¢–çWBç7G–ÆRæ&÷&FW%&F—W2Ð¢#w‚#° ¢–çWBç7G–ÆRæ÷WFÆ–æRÐ¢&æöæR#° ¢–çWBç7G–ÆRæföçE6—¦RÐ¢#7‚#° ¢–çWBç7G–ÆRæF—&V7F–öâÐ¢''FÂ#° ¢–çWBç7G–ÆRçFW‡DÆ–vâÐ¢'&–v‡B#°  ¢–çWBæFDWfVçDÆ—7FVæW"€¢&fö7W2"À¢gVæ7F–öâ‚’° ¢–çWBç7G–ÆRæ&÷&FW$6öÆ÷"Ð¢"3““’#° ¢Ð¢“°  ¢6öç7B'WGFöç2Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢'WGFöç2ç7G–ÆRæF—7Æ’Ð¢&fÆW‚#° ¢'WGFöç2ç7G–ÆRævÐ¢#‡‚#° ¢'WGFöç2ç7G–ÆRæÖ&v–åF÷Ð¢#G‚#°  ¢6öç7B6fT'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢6fT'WGFöâçG—RÐ¢&'WGFöâ#° ¢6fT'WGFöâçFW‡D6öçFVçBÐ¢-ŠÝ˜‹‚#°  ¢6fT'WGFöâç7G–ÆRæfÆW‚Ð¢##° ¢6fT'WGFöâç7G–ÆRæ†V–v‡BÐ¢#3g‚#° ¢6fT'WGFöâç7G–ÆRæ&÷&FW"Ð¢&æöæR#° ¢6fT'WGFöâç7G–ÆRæ&÷&FW%&F—W2Ð¢#w‚#° ¢6fT'WGFöâç7G–ÆRæ&6¶w&÷VæBÐ¢"3##"#° ¢6fT'WGFöâç7G–ÆRæ6öÆ÷"Ð¢"6ffb#° ¢6fT'WGFöâç7G–ÆRæ7W'6÷"Ð¢'ö–çFW"#° ¢6fT'WGFöâç7G–ÆRæföçE6—¦RÐ¢#'‚#°  ¢6öç7B6æ6VÄ'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢6æ6VÄ'WGFöâçG—RÐ¢&'WGFöâ#° ¢6æ6VÄ'WGFöâçFW‡D6öçFVçBÐ¢-Š]˜M‹­Š}Š#°  ¢6æ6VÄ'WGFöâç7G–ÆRæfÆW‚Ð¢##° ¢6æ6VÄ'WGFöâç7G–ÆRæ†V–v‡BÐ¢#3g‚#° ¢6æ6VÄ'WGFöâç7G–ÆRæ&÷&FW"Ð¢&æöæR#° ¢6æ6VÄ'WGFöâç7G–ÆRæ&÷&FW%&F—W2Ð¢#w‚#° ¢6æ6VÄ'WGFöâç7G–ÆRæ&6¶w&÷VæBÐ¢"6VVVVVR#° ¢6æ6VÄ'WGFöâç7G–ÆRæ6öÆ÷"Ð¢"3332#° ¢6æ6VÄ'WGFöâç7G–ÆRæ7W'6÷"Ð¢'ö–çFW"#° ¢6æ6VÄ'WGFöâç7G–ÆRæföçE6—¦RÐ¢#'‚#°  ¢gVæ7F–öâ6Æ÷6TF–Æör‚’° ¢÷fW&Æ’ç&VÖ÷fR‚“° ¢Ð  ¢6æ6VÄ'WGFöâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ‚’° ¢6Æ÷6TF–Æör‚“° ¢Ð¢“°  ¢6fT'WGFöâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ‚’° ¢6öç7BæWuF—FÆRÐ¢7G&–ær€¢–çWBçfÇVRÇÀ¢" ¢’çG&–Ò‚“°  ¢–b€¢æWuF—FÆP¢’° ¢–çWBæfö7W2‚“° ¢&WGW&ã° ¢Ð  ¢6†BçF—FÆRÐ¢æWuF—FÆS°  ¢–b€¢7W'&VçD6†Bb`¢7G&–ær€¢7W'&VçD6†Bæ–@¢’ÓÓÐ¢7G&–ær€¢6†Bæ–@¢¢’° ¢7W'&VçD6†BçF—FÆRÐ¢æWuF—FÆS° ¢Ð  ¢W'6—7D6†G2‚“°  ¢6Æ÷6TF–Æör‚“°  ¢&VæFW%&V6VçD6†G2‚“°  ¢–b€¢G—VöböäFöæRÓÓÐ¢&gVæ7F–öâ ¢’° ¢öäFöæR‚“° ¢Ð ¢Ð¢“°  ¢'WGFöç2æVæD6†–ÆB€¢6fT'WGFöà¢“° ¢'WGFöç2æVæD6†–ÆB€¢6æ6VÄ'WGFöà¢“°  ¢F–ÆöræVæD6†–ÆB€¢–çW@¢“° ¢F–ÆöræVæD6†–ÆB€¢'WGFöç0¢“°  ¢÷fW&Æ’æVæD6†–ÆB€¢F–Æöp¢“°  ¢Fö7VÖVçBæ&öG’æVæD6†–ÆB€¢÷fW&Æ¢“°  ¢–çWBæfö7W2‚“° ¢–çWBç6VÆV7B‚“°  ¢–çWBæFDWfVçDÆ—7FVæW"€¢&¶W–F÷vâ"À¢gVæ7F–öâ€¢WfVç@¢’° ¢–b€¢WfVçBæ¶W’ÓÓÐ¢$VçFW" ¢’° ¢WfVçBç&WfVçDFVfVÇB‚“° ¢6fT'WGFöâæ6Æ–6²‚“° ¢Ð  ¢–b€¢WfVçBæ¶W’ÓÓÐ¢$W66R ¢’° ¢WfVçBç&WfVçDFVfVÇB‚“° ¢6æ6VÄ'WGFöâæ6Æ–6²‚“° ¢Ð ¢Ð¢“°  ¢&WGW&ã° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹‹=Š}˜MŠ’Š}˜MŠ­Š=˜=˜­Šð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÖW76vRÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢ÖW76vRç7G–ÆRæföçE6—¦RÐ¢#7‚#° ¢ÖW76vRç7G–ÆRæÆ–æT†V–v‡BÐ¢#ãr#° ¢ÖW76vRç7G–ÆRæ6öÆ÷"Ð¢"3SSR#° ¢ÖW76vRç7G–ÆRæÖ&v–ä&÷GFöÒÐ¢#g‚#°  ¢–b€¢G—RÓÓÐ¢&FVÆWFR ¢’° ¢ÖW76vRçFW‡D6öçFVçBÐ¢˜}˜BŠ­‹˜­ŠòŠÝ‹˜Š}˜M˜]ŠÝŠ}ŠýŠ½Š’*²G°¢7G&–ær€¢6†CòçF—FÆRÇÀ¢-˜]ŠÝŠ}ŠýŠ½Š’ŠÍŠý˜­ŠýŠ’ ¢¢Ü+½‰ö° ¢Ð¢VÇ6R° ¢ÖW76vRçFW‡D6öçFVçBÐ¢˜}˜BŠ­‹˜­ŠòŠÝ‹˜ŠÍ˜]˜­‹’Š}˜M˜]ŠÝŠ}ŠýŠ½Š}Š¢‚G¶6†G2æÆVæwF‡Ò‰ò˜MŠr˜­˜]˜=˜bŠ}˜MŠ­‹Š}ŠÍ‹’‹˜b˜}‹ŠrŠ}˜MŠ]ŠÍ‹Š}Šæ° ¢Ð  ¢F–ÆöræVæD6†–ÆB€¢ÖW76vP¢“°  ¢6öç7B'WGFöç2Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢'WGFöç2ç7G–ÆRæF—7Æ’Ð¢&fÆW‚#° ¢'WGFöç2ç7G–ÆRævÐ¢#‡‚#°  ¢6öç7B6öæf—&Ô'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢6öæf—&Ô'WGFöâçG—RÐ¢&'WGFöâ#° ¢6öæf—&Ô'WGFöâçFW‡D6öçFVçBÐ¢G—RÓÓÒ&FVÆWFR ¢ò-ŠÝ‹˜ ¢¢-ŠÝ‹˜Š}˜M˜=˜B#°  ¢6öæf—&Ô'WGFöâç7G–ÆRæfÆW‚Ð¢##° ¢6öæf—&Ô'WGFöâç7G–ÆRæ†V–v‡BÐ¢#3g‚#° ¢6öæf—&Ô'WGFöâç7G–ÆRæ&÷&FW"Ð¢&æöæR#° ¢6öæf—&Ô'WGFöâç7G–ÆRæ&÷&FW%&F—W2Ð¢#w‚#° ¢6öæf—&Ô'WGFöâç7G–ÆRæ&6¶w&÷VæBÐ¢"6C“3#R#° ¢6öæf—&Ô'WGFöâç7G–ÆRæ6öÆ÷"Ð¢"6ffb#° ¢6öæf—&Ô'WGFöâç7G–ÆRæ7W'6÷"Ð¢'ö–çFW"#° ¢6öæf—&Ô'WGFöâç7G–ÆRæföçE6—¦RÐ¢#'‚#°  ¢6öç7B6æ6VÄ'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢6æ6VÄ'WGFöâçG—RÐ¢&'WGFöâ#° ¢6æ6VÄ'WGFöâçFW‡D6öçFVçBÐ¢-Š]˜M‹­Š}Š#°  ¢6æ6VÄ'WGFöâç7G–ÆRæfÆW‚Ð¢##° ¢6æ6VÄ'WGFöâç7G–ÆRæ†V–v‡BÐ¢#3g‚#° ¢6æ6VÄ'WGFöâç7G–ÆRæ&÷&FW"Ð¢&æöæR#° ¢6æ6VÄ'WGFöâç7G–ÆRæ&÷&FW%&F—W2Ð¢#w‚#° ¢6æ6VÄ'WGFöâç7G–ÆRæ&6¶w&÷VæBÐ¢"6VVVVVR#° ¢6æ6VÄ'WGFöâç7G–ÆRæ6öÆ÷"Ð¢"3332#° ¢6æ6VÄ'WGFöâç7G–ÆRæ7W'6÷"Ð¢'ö–çFW"#° ¢6æ6VÄ'WGFöâç7G–ÆRæföçE6—¦RÐ¢#'‚#°  ¢gVæ7F–öâ6Æ÷6TF–Æör‚’° ¢÷fW&Æ’ç&VÖ÷fR‚“° ¢Ð  ¢6æ6VÄ'WGFöâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ‚’° ¢6Æ÷6TF–Æör‚“° ¢Ð¢“°  ¢6öæf—&Ô'WGFöâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ‚’° ¢–b€¢G—RÓÓÐ¢&FVÆWFR ¢’° ¢6öç7B6†D–BÐ¢7G&–ær€¢6†Bæ–@¢“°  ¢6†G2Ð¢6†G2æf–ÇFW"€¢gVæ7F–öâ€¢—FVÐ¢’° ¢–b€¢—FVÐ¢’° ¢&WGW&âfÇ6S° ¢Ð  ¢&WGW&â7G&–ær€¢—FVÒæ–@¢’ÓÐ¢6†D–C° ¢Ð¢“°  ¢–b€¢7W'&VçD6†Bb`¢7G&–ær€¢7W'&VçD6†Bæ–@¢’ÓÓÐ¢6†D–@¢’° ¢7W'&VçD6†BÐ¢çVÆÃ°  ¢&VæFW$6†B‚“° ¢Ð ¢Ð¢VÇ6R° ¢6†G2Ð¢µÓ°  ¢7W'&VçD6†BÐ¢çVÆÃ°  ¢&VæFW$6†B‚“° ¢Ð  ¢W'6—7D6†G2‚“°  ¢6Æ÷6TF–Æör‚“°  ¢&VæFW%&V6VçD6†G2‚“°  ¢–b€¢G—VöböäFöæRÓÓÐ¢&gVæ7F–öâ ¢’° ¢öäFöæR‚“° ¢Ð ¢Ð¢“°  ¢'WGFöç2æVæD6†–ÆB€¢6öæf—&Ô'WGFöà¢“° ¢'WGFöç2æVæD6†–ÆB€¢6æ6VÄ'WGFöà¢“°  ¢F–ÆöræVæD6†–ÆB€¢'WGFöç0¢“°  ¢÷fW&Æ’æVæD6†–ÆB€¢F–Æöp¢“°  ¢Fö7VÖVçBæ&öG’æVæD6†–ÆB€¢÷fW&Æ¢“° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹M‹˜­‹rŠ=Šý˜Š}Š¢Š}˜M˜-Š}Šm˜]Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BFööÆ&"Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢FööÆ&"æ6Æ74æÖRÐ¢'&V6VçBÖ6†B×FööÆ&"#°  ¢6öç7BFööÆ&%F—FÆRÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢'7â ¢“°  ¢FööÆ&%F—FÆRçFW‡D6öçFVçBÐ¢Š}˜M˜]ŠÝŠ}ŠýŠ½Š}Š¢‚G¶6†G2æÆVæwF‡Ò–°  ¢6öç7BFVÆWFTÆÄ'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢FVÆWFTÆÄ'WGFöâçG—RÐ¢&'WGFöâ#°  ¢FVÆWFTÆÄ'WGFöâæ6Æ74æÖRÐ¢'&V6VçBÖ6†BÖFVÆWFR×6VÆV7FVB#°  ¢FVÆWFTÆÄ'WGFöâçFW‡D6öçFVçBÐ¢-ŠÝ‹˜Š}˜M˜=˜B#°  ¢FVÆWFTÆÄ'WGFöâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ€¢WfVç@¢’° ¢WfVçBç&WfVçDFVfVÇB‚“° ¢WfVçBç7F÷&÷vF–öâ‚“°  ¢–b€¢'&’æ—4'&’†6†G2’ÇÀ¢6†G2æÆVæwF‚ÓÓÒ ¢’° ¢&WGW&ã° ¢Ð  ¢7&VFT6†DF–Æör€¢&FVÆWFTÆÂ"À¢çVÆÀ¢“° ¢Ð¢“°  ¢FööÆ&"æVæD6†–ÆB€¢FööÆ&%F—FÆP¢“°  ¢FööÆ&"æVæD6†–ÆB€¢FVÆWFTÆÄ'WGFöà¢“°  ¢&V6VçD6†DÆ—7BæVæD6†–ÆB€¢FööÆ& ¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠÝŠ}˜˜­Š’Š}˜M˜]ŠÝŠ}ŠýŠ½Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7B6†G46öçF–æW"Ð¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢6†G46öçF–æW"æ6Æ74æÖRÐ¢'&V6VçBÖ6†G2Ö6öçF–æW"#°  ¢&V6VçD6†DÆ—7BæVæD6†–ÆB€¢6†G46öçF–æW ¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹‹‹bŠÍ˜]˜­‹’Š}˜M˜]ŠÝŠ}ŠýŠ½Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6†G2æf÷$V6‚€¢gVæ7F–öâ€¢6†@¢’° ¢–b€¢6†@¢’° ¢&WGW&ã° ¢Ð  ¢6öç7B—FVÒÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢—FVÒæ6Æ74æÖRÐ¢'&V6VçBÖ6†BÖ—FVÒ#°  ¢—FVÒæFF6WBæ6†D–BÐ¢7G&–ær€¢6†Bæ–@¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹-‹Š}‹=˜RŠ}˜M˜]ŠÝŠ}ŠýŠ½Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BF—FÆT'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢F—FÆT'WGFöâçG—RÐ¢&'WGFöâ#°  ¢F—FÆT'WGFöâæ6Æ74æÖRÐ¢'&V6VçBÖ6†B×F—FÆRÖ'Fâ#°  ¢6öç7B–6öâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢'7â ¢“°  ¢–6öâæ–ææW$…DÔÂÐ¢6†D–6öã°  ¢6öç7BF—FÆUFW‡BÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢'7â ¢“°  ¢F—FÆUFW‡Bæ6Æ74æÖRÐ¢'&V6VçBÖ6†B×F—FÆR×FW‡B#°  ¢F—FÆUFW‡BçFW‡D6öçFVçBÐ¢7G&–ær€¢6†BçF—FÆRÇÀ¢-˜]ŠÝŠ}ŠýŠ½Š’ŠÍŠý˜­ŠýŠ’ ¢“°  ¢F—FÆT'WGFöâæVæD6†–ÆB€¢–6öà¢“°  ¢F—FÆT'WGFöâæVæD6†–ÆB€¢F—FÆUFW‡@¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜Š­ŠÒŠ}˜M˜]ŠÝŠ}ŠýŠ½Š¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢F—FÆT'WGFöâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ€¢WfVç@¢’° ¢WfVçBç&WfVçDFVfVÇB‚“° ¢WfVçBç7F÷&÷vF–öâ‚“°  ¢7W'&VçD6†BÐ¢6†C°  ¢&VæFW$6†B‚“°  ¢–b€¢6†E÷W ¢’° ¢6†E÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹-‹Š}˜MŠ½˜MŠ}Š²˜m˜-Š}‹p¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÖVçT'WGFöâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢ÖVçT'WGFöâçG—RÐ¢&'WGFöâ#°  ¢ÖVçT'WGFöâæ6Æ74æÖRÐ¢'&V6VçBÖ6†BÖÖVçRÖ'Fâ#°  ¢ÖVçT'WGFöâçFW‡D6öçFVçBÐ¢.(ºâ#°  ¢ÖVçT'WGFöâçF—FÆRÐ¢-Ší˜­Š}‹Š}Š¢Š}˜M˜]ŠÝŠ}ŠýŠ½Š’#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜-Š}Šm˜]Š’Š}˜MŠí˜­Š}‹Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢6öç7BÖVçRÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢ÖVçRæ6Æ74æÖRÐ¢'&V6VçBÖ6†BÖÖVçR#°  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ]‹Š}ŠýŠ’Š}˜MŠ­‹=˜]˜­Š¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢6öç7B&VæÖT÷F–öâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢&VæÖT÷F–öâçG—RÐ¢&'WGFöâ#°  ¢&VæÖT÷F–öâçFW‡D6öçFVçBÐ¢-Š]‹Š}ŠýŠ’Š}˜MŠ­‹=˜]˜­Š’#°  ¢&VæÖT÷F–öâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ€¢WfVç@¢’° ¢WfVçBç&WfVçDFVfVÇB‚“° ¢WfVçBç7F÷&÷vF–öâ‚“°  ¢ÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢7&VFT6†DF–Æör€¢'&VæÖR"À¢6†@¢“° ¢Ð¢“°  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠÝ‹˜¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢6öç7BFVÆWFT÷F–öâÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&'WGFöâ ¢“°  ¢FVÆWFT÷F–öâçG—RÐ¢&'WGFöâ#°  ¢FVÆWFT÷F–öâçFW‡D6öçFVçBÐ¢-ŠÝ‹˜#°  ¢FVÆWFT÷F–öâæ6Æ74æÖRÐ¢'&V6VçBÖ6†BÖFVÆWFRÖ÷F–öâ#°  ¢FVÆWFT÷F–öâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ€¢WfVç@¢’° ¢WfVçBç&WfVçDFVfVÇB‚“° ¢WfVçBç7F÷&÷vF–öâ‚“°  ¢ÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢7&VFT6†DF–Æör€¢&FVÆWFR"À¢6†@¢“° ¢Ð¢“°  ¢ÖVçRæVæD6†–ÆB€¢&VæÖT÷F–öà¢“°  ¢ÖVçRæVæD6†–ÆB€¢FVÆWFT÷F–öà¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò˜Š­ŠÒ˜-Š}Šm˜]Š’Š}˜MŠí˜­Š}‹Š}Š¢˜]‹’Š}ŠíŠ­˜­Š}‹Š}˜MŠ}Š­ŠÍŠ}˜rŠ­˜M˜-Š}Šm˜­˜½Šp¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢ÖVçT'WGFöâæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ€¢WfVç@¢’° ¢WfVçBç&WfVçDFVfVÇB‚“°¢WfVçBç7F÷&÷vF–öâ‚“°  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ]‹­˜MŠ}˜"Š}˜M˜-˜Š}Šm˜RŠ}˜MŠ=Ší‹˜¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢Fö7VÖVç@¢çVW'•6VÆV7F÷$ÆÂ€¢"ç&V6VçBÖ6†BÖÖVçRæ÷Vâ ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢÷VäÖVçP¢’° ¢÷VäÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢÷VäÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ×W ¢“° ¢Ð¢“°  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ]‹Šr˜=Š}˜mŠ¢˜]˜Š­˜ŠÝŠ“¢Š=‹­˜M˜-˜}Šp¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢–b€¢ÖVçRæ6Æ74Æ—7Bæ6öçF–ç2€¢&÷Vâ ¢¢’° ¢ÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢ÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ×W ¢“° ¢&WGW&ã° ¢Ð  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òò˜m˜Š­ŠÝ˜}Šr˜]ŠM˜-Š­˜½Šr˜M˜-˜­Š}‹2ŠÝŠÍ˜]˜}Šp¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢ÖVçRç7G–ÆRçf—6–&–Æ—G’Ð¢&†–FFVâ#° ¢ÖVçRç7G–ÆRæF—7Æ’Ð¢&&Æö6²#° ¢ÖVçRæ6Æ74Æ—7BæFB€¢&÷Vâ ¢“°  ¢6öç7B—FVÕ&V7BÐ¢—FVÒævWD&÷VæF–æt6Æ–VçE&V7B‚“°  ¢6öç7BÖVçU&V7BÐ¢ÖVçRævWD&÷VæF–æt6Æ–VçE&V7B‚“°  ¢6öç7BÆ—7E&V7BÐ¢&V6VçD6†DÆ—7BævWD&÷VæF–æt6Æ–VçE&V7B‚“°  ¢òòŠ}˜M˜]‹=Š}ŠÝŠ’Š=‹=˜˜BŠ}˜M‹˜m‹]‹¢6öç7B76T&VÆ÷rÐ¢Æ—7E&V7Bæ&÷GFöÒÐ¢—FVÕ&V7Bæ&÷GFöÓ°  ¢òòŠ}˜M˜]‹=Š}ŠÝŠ’Š=‹˜M˜’Š}˜M‹˜m‹]‹¢6öç7B76T&÷fRÐ¢—FVÕ&V7BçF÷Ð¢Æ—7E&V7BçF÷°  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ­ŠÝŠý˜­ŠòŠ}˜MŠ}Š­ŠÍŠ}˜p¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢–b€¢76T&VÆ÷rÀ¢ÖVçU&V7Bæ†V–v‡B²‚b`¢76T&÷fRà¢ÖVçU&V7Bæ†V–v‡B²€¢’° ¢ÖVçRæ6Æ74Æ—7BæFB€¢&÷Vâ×W ¢“° ¢Ð¢VÇ6R° ¢ÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ×W ¢“° ¢Ð  ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ¢òòŠ]‹Š}ŠýŠ’Š}˜M˜‹m‹’Š}˜M‹}Š˜­‹˜ ¢òòÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÐ ¢ÖVçRç7G–ÆRæF—7Æ’Ð¢"#° ¢ÖVçRç7G–ÆRçf—6–&–Æ—G’Ð¢"#° ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ˜mŠ}ŠŠ}˜M‹˜m‹]‹¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢—FVÒæVæD6†–ÆB€¢F—FÆT'WGFöà¢“°  ¢—FVÒæVæD6†–ÆB€¢ÖVçT'WGFöà¢“°  ¢—FVÒæVæD6†–ÆB€¢ÖVçP¢“°  ¢6†G46öçF–æW"æVæD6†–ÆB€¢—FVÐ¢“° ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ]‹­˜MŠ}˜"˜-˜Š}Šm˜RŠ}˜MŠ½˜MŠ}Š²˜m˜-Š}‹r‹˜mŠòŠ}˜M‹m‹­‹rŠíŠ}‹ŠÍ˜}Šp¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b€¢&VæFW%&V6VçD6†G2åö÷WG6–FT†æFÆW$–ç7FÆÆV@¢’° ¢Fö7VÖVçBæFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ‚’° ¢Fö7VÖVç@¢çVW'•6VÆV7F÷$ÆÂ€¢"ç&V6VçBÖ6†BÖÖVçRæ÷Vâ ¢¢æf÷$V6‚€¢gVæ7F–öâ€¢ÖVçP¢’° ¢ÖVçRæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð¢“° ¢Ð¢“°  ¢&VæFW%&V6VçD6†G2åö÷WG6–FT†æFÆW$–ç7FÆÆVBÐ¢G'VS° ¢Ð §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6†B'WGFöà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b†6†D'Fâ’° ¢6†D'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b‚6†E÷W¢&WGW&ã°  ¢–b‡&ö¦V7G5÷W’° ¢&ö¦V7G5÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b‡6V&6…÷W’° ¢6V&6…÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b‡6WGF–æw5v–æF÷r’° ¢6WGF–æw5v–æF÷ræ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b€¢6†E÷Wæ6Æ74Æ—7Bæ6öçF–ç2€¢&÷Vâ ¢¢’° ¢6†E÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“°  ¢&WGW&ã° ¢Ð  ¢   ¢6†E÷Wæ6Æ74Æ—7BæFB€¢&÷Vâ ¢“° ¢Ó° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòæWr6†B'WGFöà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b†æWt6†D'Fâ’° ¢æWt6†D'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b‡&ö¦V7G5÷W’° ¢&ö¦V7G5÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b†6†E÷W’° ¢6†E÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b‡6V&6…÷W’° ¢6V&6…÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b‡6WGF–æw5v–æF÷r’° ¢6WGF–æw5v–æF÷ræ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢7&VFTæWt6†B‚“° ¢Ó° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6V&6‚'WGFöà¢òòŠ}˜MŠŠÝŠ²Š}˜MŠÝŠ}˜M˜¢˜˜¢Š=‹=˜]Š}ŠŠ}˜M˜]ŠÝŠ}ŠýŠ½Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b‡6V&6„'Fâ’° ¢6V&6„'Fâæöæ6Æ–6²Ð¢gVæ7F–öâ†R’° ¢Rç7F÷&÷vF–öâ‚“°  ¢–b‚6V&6…÷W¢&WGW&ã°  ¢–b‡&ö¦V7G5÷W’° ¢&ö¦V7G5÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b†6†E÷W’° ¢6†E÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢–b‡6WGF–æw5v–æF÷r’° ¢6WGF–æw5v–æF÷ræ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢6V&6…÷Wæ6Æ74Æ—7BçFövvÆR€¢&÷Vâ ¢“°  ¢–b€¢6V&6…÷Wæ6Æ74Æ—7Bæ6öçF–ç2€¢&÷Vâ ¢’b`¢6V&6„–çW@¢’° ¢6V&6„–çWBæfö7W2‚“° ¢Ð ¢Ó° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6V&6‚–çW@¢òòŠ}˜MŠŠÝŠ²˜˜¢‹˜mŠ}˜˜­˜bŠ}˜M˜]ŠÝŠ}ŠýŠ½Š}Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b‡6V&6„–çWB’° ¢6V&6„–çWBæöæ–çWBÐ¢gVæ7F–öâ‚’° ¢6öç7B¶W—v÷&BÐ¢6V&6„–çWBçfÇVP¢çG&–Ò‚¢çFôÆ÷vW$66R‚“°  ¢–b‚6V&6…&W7VÇG2¢&WGW&ã°  ¢6V&6…&W7VÇG2æ–ææW$…DÔÂÐ¢"#°  ¢–b€¢¶W—v÷&BÓÓÐ¢" ¢’° ¢&WGW&ã° ¢Ð  ¢6†G2æf÷$V6‚€¢gVæ7F–öâ€¢6†@¢’° ¢6öç7BF—FÆRÐ¢7G&–ær€¢6†BçF—FÆRÇÀ¢" ¢“°  ¢–b€¢F—FÆP¢çFôÆ÷vW$66R‚¢æ–æ6ÇVFW2€¢¶W—v÷&@¢¢’° ¢6öç7B—FVÒÐ¢Fö7VÖVçBæ7&VFTVÆVÖVçB€¢&F—b ¢“°  ¢—FVÒæ6Æ74æÖRÐ¢'6V&6‚×&W7VÇBÖ—FVÒ#°  ¢—FVÒæ–ææW$…DÔÂÒ ¢Ç7â6Æ73Ò&6†B×F—FÆR#à¢G¶6†D–6öçÐ¢G·F—FÆWÐ¢Â÷7ãà¢°  ¢—FVÒæöæ6Æ–6²Ð¢gVæ7F–öâ‚’° ¢7W'&VçD6†BÐ¢6†C°  ¢&VæFW$6†B‚“°  ¢–b€¢6V&6…÷W ¢’° ¢6V&6…÷Wæ6Æ74Æ—7Bç&VÖ÷fR€¢&÷Vâ ¢“° ¢Ð  ¢6V&6„–çWBçfÇVRÐ¢"#°  ¢6V&6…&W7VÇG2æ–ææW$…DÔÂÐ¢"#° ¢Ó°  ¢6V&6…&W7VÇG2æVæD6†–ÆB€¢—FVÐ¢“° ¢Ð ¢Ð¢“° ¢Ó° §Ð¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòv÷&B’76—7Fç@¢òò%Bò ¢òò–æ—F–Æ—¦F–öâ²F–væ÷7F–72²6–FV&"–à¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòFW7B7W'&VçBFö7VÖVçB–æFW€¢òòŠ}ŠíŠ­ŠŠ}‹ŠÍŠ}˜}‹-˜­Š’˜]‹=Š­˜mŠò÷&ÖŠ}˜MŠÝŠ}˜M˜ ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ §v–æF÷rçFW7D7W'&VçDFö7VÖVçD–æFW‚Ð¢7–æ2gVæ7F–öâ‚’° ¢–b‚7W'&VçDFö7VÖVçB’° ¢6öç6öÆRçv&â€¢-˜MŠr˜­˜ŠÍŠò˜]‹=Š­˜mŠò˜m‹M‹râ ¢“° ¢&WGW&âçVÆÃ° ¢Ð  ¢G'’° ¢6öç7B7G'V7GW&TFFÐ¢v—BVç7W&TFö7VÖVçE7G'V7GW&R€¢7W'&VçDFö7VÖVç@¢“°  ¢–b‚7G'V7GW&TFF’° ¢6öç6öÆRçv&â€¢-˜MŠrŠ­˜ŠÍŠòŠ˜m˜­Š’˜]ŠÝ˜˜‹Š’˜M˜M˜]‹=Š­˜mŠòâ ¢“° ¢&WGW&âçVÆÃ° ¢Ð  ¢6öç7BF"Ð¢v—BVç7W&T÷&ÖFö7VÖVçE&VG’€¢7W'&VçDFö7VÖVç@¢“°  ¢–b‚F"’° ¢6öç6öÆRçv&â€¢-Š­‹‹‹Š­ŠÍ˜}˜­‹"˜˜}‹‹2÷&Öâ ¢“° ¢&WGW&âçVÆÃ° ¢Ð  ¢6öç7B&W7VÇBÐ¢v—B6V&6„–æFW†VDFö7VÖVçB€¢7W'&VçDFö7VÖVçBæ–BÀ¢-Š}‹=Š­‹]˜MŠ}ŠÒ"À¢°¢Ö…&W7VÇG3 ¢ ¢Ð¢“°  ¢6öç6öÆRæÆör€¢#ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÒ ¢“° ¢6öç6öÆRæÆör€¢-Š}ŠíŠ­ŠŠ}‹÷&Ö˜M˜M˜]‹=Š­˜mŠòŠ}˜MŠÝŠ}˜M˜¢ ¢“° ¢6öç6öÆRæÆör€¢-Š}˜M˜]‹=Š­˜mŠó¢"À¢7W'&VçDFö7VÖVçBææÖP¢“° ¢6öç6öÆRæÆör€¢-‹ŠýŠòŠ}˜M˜˜-‹Š}Š£¢"À¢7G'V7GW&TFFç&w&‡0¢ò7G'V7GW&TFFç&w&‡2æÆVæwF€¢¢ ¢“° ¢6öç6öÆRæÆör€¢-‹ŠýŠòŠ}˜M‹˜mŠ}˜˜­˜c¢"À¢7G'V7GW&TFFæ†VF–æw0¢ò7G'V7GW&TFFæ†VF–æw2æÆVæwF€¢¢ ¢“° ¢6öç6öÆRæÆör€¢-‹ŠýŠò˜mŠ­Š}ŠmŠÂŠ}‹=Š­‹]˜MŠ}ŠÓ¢"À¢&W7VÇBæ6÷Vç@¢“° ¢6öç6öÆRæÆör€¢-Š}˜M‹Š}Šm˜MŠ}Š¢Š}˜M˜]‹}Š}Š˜-Š“¢"À¢&W7VÇBæÖF6†VDfÖ–Æ–W0¢“° ¢6öç6öÆRæÆör€¢-Š}˜M˜=˜M˜]Š}Š¢Š}˜M˜]‹}Š}Š˜-Š“¢"À¢&W7VÇBæÖF6†VEFW&×0¢“° ¢6öç6öÆRæÆör€¢-Š=˜˜BŠ}˜M˜mŠ­Š}ŠmŠÃ¢"À¢€¢&W7VÇBç&W7VÇG2ÇÀ¢µÐ¢’ç6Æ–6R€¢À¢ ¢¢“° ¢6öç6öÆRæÆör€¢#ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÒ ¢“°  ¢&WGW&â&W7VÇC° ¢Ð¢6F6‚†W'&÷"’° ¢6öç6öÆRæW'&÷"€¢-˜‹M˜BŠ}ŠíŠ­ŠŠ}‹Š}˜M˜]‹=Š­˜mŠó¢"À¢W'&÷ ¢“°  ¢&WGW&âçVÆÃ° ¢Ð §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òògVÆÂ÷&ÖF–væ÷7F–0¢òòŠ}ŠíŠ­ŠŠ}‹Š}˜MŠŠÝŠ²˜˜¢‹]˜­‹¢‹Š}Šm˜MŠ’Š}‹=Š­‹]˜MŠ}ŠÐ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ §v–æF÷rçFW7D—7F—6Æ„–æFW‚Ð¢7–æ2gVæ7F–öâ‚’° ¢–b‚7W'&VçDFö7VÖVçB’° ¢6öç6öÆRçv&â€¢-˜MŠr˜­˜ŠÍŠò˜]‹=Š­˜mŠò˜m‹M‹râ ¢“° ¢&WGW&âçVÆÃ° ¢Ð  ¢6öç7BFW7EVW&–W2Ò° ¢-Š}‹=Š­‹]˜MŠ}ŠÒ"À ¢-Š}˜MŠ}‹=Š­‹]˜MŠ}ŠÒ"À ¢-ŠŠ}˜MŠ}‹=Š­‹]˜MŠ}ŠÒ"À ¢-Š}‹=Š­‹]˜MŠ}ŠÝ˜­Šr  ¢Ó°  ¢6öç7B&W7VÇG2Ð¢µÓ°  ¢6öç6öÆRæÆör€¢#ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÒ ¢“° ¢6öç6öÆRæÆör€¢-Š}ŠíŠ­ŠŠ}‹‹Š}Šm˜MŠ’Š}‹=Š­‹]˜MŠ}ŠÒ˜]‹’÷&Ö ¢“° ¢6öç6öÆRæÆör€¢-Š}˜M˜]‹=Š­˜mŠó¢"À¢7W'&VçDFö7VÖVçBææÖP¢“° ¢6öç6öÆRæÆör€¢#ÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÒ ¢“°  ¢f÷"€¢ÆWB’Ò°¢’ÂFW7EVW&–W2æÆVæwFƒ°¢’²°¢’° ¢6öç7BVW'’Ð¢FW7EVW&–W5¶•Ó°  ¢G'’° ¢6öç7B&W7VÇBÐ¢v—B6V&6„–æFW†VDFö7VÖVçB€¢7W'&VçDFö7VÖVçBæ–BÀ¢VW'’À¢°¢Ö…&W7VÇG3 ¢ ¢Ð¢“°  ¢6öç7B—FVÒÒ° ¢VW'“ ¢VW'’À ¢6÷VçC ¢&W7VÇBæ6÷VçBÀ ¢ÖF6†VEFW&×3 ¢&W7VÇBæÖF6†VEFW&×2À ¢ÖF6†VDfÖ–Æ–W3 ¢&W7VÇBæÖF6†VDfÖ–Æ–W2À ¢&W7VÇG3 ¢€¢&W7VÇBç&W7VÇG2ÇÀ¢µÐ¢’ç6Æ–6R€¢À¢0¢ ¢Ó°  ¢&W7VÇG2çW6‚€¢—FVÐ¢“°  ¢6öç6öÆRæÆör€¢-Š}˜MŠ}‹=Š­‹˜MŠ}˜S¢"À¢VW'¢“° ¢6öç6öÆRæÆör€¢-‹ŠýŠòŠ}˜M˜mŠ­Š}ŠmŠÃ¢"À¢&W7VÇBæ6÷Vç@¢“° ¢6öç6öÆRæÆör€¢-Š}˜M‹Š}Šm˜MŠ}Š£¢"À¢&W7VÇBæÖF6†VDfÖ–Æ–W0¢“° ¢6öç6öÆRæÆör€¢-Š=˜˜BŠ}˜M˜mŠ­Š}ŠmŠÃ¢"À¢&W7VÇBç&W7VÇG2ç6Æ–6R€¢À¢0¢¢“° ¢6öç6öÆRæÆör€¢"ÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒÒ ¢“° ¢Ð¢6F6‚†W'&÷"’° ¢6öç6öÆRæW'&÷"€¢-˜‹M˜BŠ}˜MŠ}‹=Š­‹˜MŠ}˜S¢"À¢VW'’À¢W'&÷ ¢“° ¢Ð ¢Ð  ¢&WGW&â&W7VÇG3° ¢Ó°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò–æ—F–Æ—¦F–öà¢òòŠ}˜MŠ­˜}˜­ŠmŠ’Š}˜M˜m˜}Š}Šm˜­Š’˜M˜MŠ­‹}Š˜­˜ ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ  §&VæFW%&ö¦V7G2‚“° §&VæFW%6–FV&$6†G2‚“° §&VæFW%&V6VçD6†G2‚“° §&VæFW$6†B‚“° ¦ÆöE6WGF–æw2‚“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò–æ—F–Â7FFP¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦–b†7W'&VçE&ö¦V7B’° ¢&VæFW%&ö¦V7G2‚“° §Ð  ¦–b†7W'&VçD6†B’° ¢&VæFW$6†B‚“° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòVæ–f–VBÔ56†B'&–FvP¢òò˜­‹Š‹rŠŠÝŠ²Š}˜M˜]‹]Š}Šý‹Š‹=ŠÍ˜BŠ}˜M˜]ŠÝŠ}ŠýŠ½Š’Š}˜M‹Š}Šý˜­Š’˜m˜‹=˜rà¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦gVæ7F–öâf–æDÖ76†B†6†D–B’°¢6öç7BvçFVD–BÒ7G&–ær†6†D–BÇÂ""“°¢–b‚vçFVD–B’&WGW&âçVÆÃ° ¢–b†7W'&VçD6†Bbb7G&–ær†7W'&VçD6†Bæ–B’ÓÓÒvçFVD–B’°¢&WGW&â7W'&VçD6†C°¢Ð ¢&WGW&â6†G2æf–æB†gVæ7F–öâ†6†B’°¢&WGW&â6†Bbb7G&–ær†6†Bæ–B’ÓÓÒvçFVD–C°¢Ò’ÇÂçVÆÃ°§Ð ¦gVæ7F–öâVæDÖ7W6W$ÖW76vR‡FW‡B’°¢6öç7B&ö×BÒ7G&–ær‡FW‡BÇÂ""’çG&–Ò‚“°¢–b‚&ö×B’&WGW&â"#° ¢–b‚7W'&VçD6†B’°¢7&VFTæWt6†B‚“°¢Ð ¢–b‚7W'&VçD6†B’&WGW&â"#° ¢–b†7W'&VçD6†Bæ—5FV×÷&'’’°¢f–æÆ—¦T7W'&VçD6†B‡&ö×B“°¢Ð ¢FEW6W$ÖW76vR†7W'&VçD6†BÂ&ö×B“°¢&VæFW$6†B‚“°¢&VæFW%6–FV&$6†G2‚“°¢&VæFW%&V6VçD6†G2‚“° ¢&WGW&â7G&–ær†7W'&VçD6†Bæ–B“°§Ð ¦gVæ7F–öâvWDÖ76†DÖW76vW2†6†D–B’°¢6öç7B6†BÒf–æDÖ76†B†6†D–B“°¢–b‚6†BÇÂ'&’æ—4'&’†6†BæÖW76vW2’’&WGW&âµÓ° ¢&WGW&â6†BæÖW76vW0¢æf–ÇFW"†gVæ7F–öâ†ÖW76vR’°¢&WGW&âÖW76vRbbG—VöbÖW76vRçFW‡BÓÓÒ'7G&–ær#°¢Ò¢æÖ†gVæ7F–öâ†ÖW76vR’°¢&WGW&â°¢&öÆS¢ÖW76vRç&öÆRÓÓÒ&’"ò&76—7FçB"¢'W6W""À¢FW‡C¢7G&–ær†ÖW76vRçFW‡BÇÂ""¢Ó°¢Ò“°§Ð ¦gVæ7F–öâVæDÖ776—7FçDÖW76vR†6†D–BÂFW‡BÂÖWFFF’°¢6öç7B6†BÒf–æDÖ76†B†6†D–B“°¢–b‚6†BÇÂ'&’æ—4'&’†6†G2’ÇÀ¢6†G2ç6öÖR†gVæ7F–öâ†—FVÒ’°¢&WGW&â—FVÒbb7G&–ær†—FVÒæ–B’ÓÓÒ7G&–ær†6†Bæ–B“°¢Ò’’°¢&WGW&âfÇ6S°¢Ð ¢6öç7BFWF–Ç2ÒÖWFFFbbG—VöbÖWFFFÓÓÒ&ö&¦V7B"òÖWFFF¢·Ó°¢6öç7B6÷W&6W2Ò'&’æ—4'&’†FWF–Ç2ç6÷W&6W2¢òFWF–Ç2ç6÷W&6W2æf–ÇFW"†gVæ7F–öâ‡6÷W&6R’°¢&WGW&â6÷W&6RbbG—Vöb6÷W&6RÓÓÒ&ö&¦V7B#°¢Ò’æÖ†gVæ7F–öâ‡6÷W&6R’°¢&WGW&â°¢6W'fW#¢7G&–ær‡6÷W&6Rç6W'fW"ÇÂ""’À¢Æ&VÃ¢7G&–ær‡6÷W&6RæÆ&VÂÇÂ""’À¢FööÃ¢7G&–ær‡6÷W&6RçFööÂÇÂ""¢Ó°¢Ò¢¢µÓ° ¢6†BæÖW76vW2çW6‚‡°¢&öÆS¢&’"À¢FW‡C¢7G&–ær‡FW‡BÇÂ""’À¢6—FF–öå6÷W&6W3¢µÒÀ¢Ö76÷W&6W3¢6÷W&6W2À¢Ö7&÷f–FW#¢7G&–ær†FWF–Ç2ç&÷f–FW"ÇÂ""’À¢Ö7ÖöFVÃ¢7G&–ær†FWF–Ç2æÖöFVÂÇÂ""’À¢Ö7W'&÷#¢FWF–Ç2æ—4W'&÷"ÓÓÒG'VRÀ¢Fö7VÖVçE&Wf—6–öã¢FWF–Ç2æFö7VÖVçE&Wf—6–öâbbG—VöbFWF–Ç2æFö7VÖVçE&Wf—6–öâÓÓÒ&ö&¦V7B ¢ò²ââæFWF–Ç2æFö7VÖVçE&Wf—6–öâÐ¢¢çVÆÂÀ¢7&VFVDC¢æWrFFR‚’çFô•4õ7G&–ær‚¢Ò“° ¢6†BçWFFVDBÒæWrFFR‚’çFô•4õ7G&–ær‚“°¢6fT6†B†6†B“° ¢–b†7W'&VçD6†Bbb7G&–ær†7W'&VçD6†Bæ–B’ÓÓÒ7G&–ær†6†Bæ–B’’°¢&VæFW$6†B‚“°¢Ð ¢&VæFW%6–FV&$6†G2‚“°¢&VæFW%&V6VçD6†G2‚“°¢&WGW&âG'VS°§Ð ¦gVæ7F–öâFDÖ7VæF–ætÖW76vR†6†D–BÂFW‡B’°¢–b‚7W'&VçD6†BÇÂ7G&–ær†7W'&VçD6†Bæ–B’ÓÒ7G&–ær†6†D–B’ÇÂ6†D&V’°¢&WGW&âçVÆÃ°¢Ð ¢6öç7BVæF–ærÒFö7VÖVçBæ7&VFTVÆVÖVçB‚&F—b"“°¢VæF–æræ6Æ74æÖRÒ&ÖW76vR’ÖÖW76vRÖ7×&W6V&6‚×VæF–ær#°¢VæF–ærçFW‡D6öçFVçBÒ7G&–ær‡FW‡BÇÂ-ŠÍŠ}‹˜ÒŠ}˜MŠŠÝŠ²˜˜¢Š}˜M˜]‹]Š}Šý‹(
b"“°¢VæF–ærç7G–ÆRçv†—FU76RÒ'&R×w&#°¢6†D&VæVæD6†–ÆB‡VæF–ær“°¢6†D&Vç67&öÆÅF÷Ò6†D&Vç67&öÆÄ†V–v‡C°¢&WGW&âVæF–æs°§Ð ¦gVæ7F–öâWFFTÖ7VæF–ætÖW76vR‡VæF–ærÂFW‡B’°¢–b‚VæF–ærÇÂVæF–ærç&VçDæöFR’&WGW&âfÇ6S°¢VæF–ærçFW‡D6öçFVçBÒ7G&–ær‡FW‡BÇÂ-ŠÍŠ}‹˜ÒŠ}˜MŠŠÝŠ²˜˜¢Š}˜M˜]‹]Š}Šý‹(
b"“°¢VæF–ærç7G–ÆRçv†—FU76RÒ'&R×w&#°¢–b†6†D&V’6†D&Vç67&öÆÅF÷Ò6†D&Vç67&öÆÄ†V–v‡C°¢&WGW&âG'VS°§Ð ¦gVæ7F–öâ&VÖ÷fTÖ7VæF–ætÖW76vR‡VæF–ær’°¢–b‡VæF–ærbbVæF–ærç&VçDæöFR’°¢VæF–ærç&VçDæöFRç&VÖ÷fT6†–ÆB‡VæF–ær“°¢Ð§Ð ¦7–æ2gVæ7F–öâ–×÷'DÆVv7”Ö7F‡&VB‡&V6÷&B’°¢6öç7BÆVv7”¶W’Ò$%ôÔ5õ$U4T$4…õD…$TB#°¢6öç7BÖ–w&F–öä¶W’Ò$%ôÔ5õ$U4T$4…õD…$TEôÔ”u$DTB#° ¢G'’°¢–b†Æö6Å7F÷&vRævWD—FVÒ†Ö–w&F–öä¶W’’ÓÓÒ'G'VR"’°¢Æö6Å7F÷&vRç&VÖ÷fT—FVÒ†ÆVv7”¶W’“°¢&WGW&âG'VS°¢Ð ¢6öç7BÖW76vW2Ò&V6÷&Bbb'&’æ—4'&’‡&V6÷&BæÖW76vW2¢ò&V6÷&BæÖW76vW2æf–ÇFW"†gVæ7F–öâ†ÖW76vR’°¢&WGW&âÖW76vRb`¢†ÖW76vRç&öÆRÓÓÒ'W6W""ÇÂÖW76vRç&öÆRÓÓÒ&76—7FçB"’b`¢G—VöbÖW76vRçFW‡BÓÓÒ'7G&–ær#°¢Ò’ç6Æ–6R‚Óc¢¢µÓ° ¢–b‚ÖW76vW2æÆVæwF‚’°¢Æö6Å7F÷&vRç6WD—FVÒ†Ö–w&F–öä¶W’Â'G'VR"“°¢Æö6Å7F÷&vRç&VÖ÷fT—FVÒ†ÆVv7”¶W’“°¢&WGW&âG'VS°¢Ð ¢6öç7Bf—'7EW6W$ÖW76vRÒÖW76vW2æf–æB†gVæ7F–öâ†ÖW76vR’°¢&WGW&âÖW76vRç&öÆRÓÓÒ'W6W"#°¢Ò“°¢6öç7Bæ÷rÒæWrFFR‚’çFô•4õ7G&–ær‚“°¢6öç7BÆVv7”6†BÒ°¢–C¢&Ö7ÖÆVv7’×6÷W&6R×F‡&VB"À¢F—FÆS¢7G&–ær†f—'7EW6W$ÖW76vRbbf—'7EW6W$ÖW76vRçFW‡BÇÂ-ŠŠÝŠ²‹=Š}Š˜"˜˜¢Š}˜M˜]‹]Š}Šý‹"’çG&–Ò‚’ç6Æ–6RƒÂ3’À¢ÖW76vW3¢ÖW76vW2æÖ†gVæ7F–öâ†ÖW76vR’°¢6öç7B6÷W&6W2Ò'&’æ—4'&’†ÖW76vRç6÷W&6W2¢òÖW76vRç6÷W&6W2æf–ÇFW"†gVæ7F–öâ‡6÷W&6R’°¢&WGW&â6÷W&6RbbG—Vöb6÷W&6RÓÓÒ&ö&¦V7B#°¢Ò’æÖ†gVæ7F–öâ‡6÷W&6R’°¢&WGW&â°¢6W'fW#¢7G&–ær‡6÷W&6Rç6W'fW"ÇÂ""’À¢Æ&VÃ¢7G&–ær‡6÷W&6RæÆ&VÂÇÂ""’À¢FööÃ¢7G&–ær‡6÷W&6RçFööÂÇÂ""¢Ó°¢Ò¢¢µÓ° ¢&WGW&â°¢&öÆS¢ÖW76vRç&öÆRÓÓÒ&76—7FçB"ò&’"¢'W6W""À¢FW‡C¢7G&–ær†ÖW76vRçFW‡BÇÂ""’À¢6—FF–öå6÷W&6W3¢µÒÀ¢Ö76÷W&6W3¢6÷W&6W2À¢Ö7&÷f–FW#¢7G&–ær†ÖW76vRç&÷f–FW"ÇÂ""’À¢Ö7ÖöFVÃ¢7G&–ær†ÖW76vRæÖöFVÂÇÂ""’À¢7&VFVDC¢†gVæ7F–öâ‚’°¢6öç7BF–ÖW7F×ÒçVÖ&W"†ÖW76vRæ7&VFVDB’ÇÂFFRç'6R†ÖW76vRæ7&VFVDB“°¢&WGW&âçVÖ&W"æ—4f–æ—FR‡F–ÖW7F×’bbF–ÖW7F×â ¢òæWrFFR‡F–ÖW7F×’çFô•4õ7G&–ær‚¢¢æ÷s°¢Ò’‚¢Ó°¢Ò’À¢—5FV×÷&'“¢fÇ6RÀ¢&ö¦V7D–C¢çVÆÂÀ¢7&VFVDC¢æ÷rÀ¢WFFVDC¢æ÷p¢Ó° ¢6öç7BW†—7F–æt–æFW‚Ò6†G2æf–æD–æFW‚†gVæ7F–öâ†6†B’°¢&WGW&â6†Bbb7G&–ær†6†Bæ–B’ÓÓÒÆVv7”6†Bæ–C°¢Ò“° ¢–b†W†—7F–æt–æFW‚ãÒ’°¢6†G5¶W†—7F–æt–æFW…ÒÒÆVv7”6†C°¢ÒVÇ6R°¢6†G2çVç6†–gB†ÆVv7”6†B“°¢Ð ¢v—B6fT6†G5Fô–æFW†VDD"†6†G2“°¢Æö6Å7F÷&vRç6WD—FVÒ†Ö–w&F–öä¶W’Â'G'VR"“°¢Æö6Å7F÷&vRç&VÖ÷fT—FVÒ†ÆVv7”¶W’“°¢&VæFW%6–FV&$6†G2‚“°¢&VæFW%&V6VçD6†G2‚“°¢&WGW&âG'VS°¢Ò6F6‚†W'&÷"’°¢6öç6öÆRçv&â‚-Š­‹‹‹Š­‹ŠÝ˜­˜B˜]ŠÝŠ}ŠýŠ½Š’Š}˜M˜]‹]Š}Šý‹Š}˜M˜-Šý˜­˜]Š’Š]˜M˜’‹=ŠÍ˜BŠ}˜M˜]ŠÝŠ}ŠýŠ½Š}Š£¢"ÂW'&÷"“°¢&WGW&âfÇ6S°¢Ð§Ð §v–æF÷råv÷&D”6†D'&–FvRÒö&¦V7Bæg&VW¦R‡°¢&VG“¢G'VRÀ¢vWD7W'&VçD6†D–C¢gVæ7F–öâ‚’°¢&WGW&â7W'&VçD6†Bò7G&–ær†7W'&VçD6†Bæ–BÇÂ""’¢"#°¢ÒÀ¢VæEW6W$ÖW76vS¢VæDÖ7W6W$ÖW76vRÀ¢vWDÖW76vW3¢vWDÖ76†DÖW76vW2À¢VæD76—7FçDÖW76vS¢VæDÖ776—7FçDÖW76vRÀ¢FEVæF–ætÖW76vS¢FDÖ7VæF–ætÖW76vRÀ¢WFFUVæF–ætÖW76vS¢WFFTÖ7VæF–ætÖW76vRÀ¢&VÖ÷fUVæF–ætÖW76vS¢&VÖ÷fTÖ7VæF–ætÖW76vRÀ¢–×÷'DÆVv7•F‡&VC¢–×÷'DÆVv7”Ö7F‡&V@§Ò“° §v–æF÷ræF—7F6„WfVçB†æWrWfVçB‚'v÷&BÖ’Ö6†B×&VG’"’“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòVæBöff–6Ræöå&VG¢òòŠ}˜MŠ]‹­˜MŠ}˜"Š}˜M‹]ŠÝ˜­ŠÒ˜}˜mŠp¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ §Ò“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò6–FV&"–à¢òòŠíŠ}‹ŠÂöff–6Ræöå&VG¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦6öç7B6–FV&"Ð¢Fö7VÖVçBçVW'•6VÆV7F÷"€¢"ç6–FV&" ¢“°  ¦6öç7B–å6–FV&"Ð¢Fö7VÖVçBævWDVÆVÖVçD'”–B€¢'–â×6–FV&" ¢“°  ¦–b€¢–å6–FV&"b`¢6–FV& ¢’° ¢ÆWB6–FV&%–ææVBÐ¢Æö6Å7F÷&vRævWD—FVÒ€¢'6–FV&%–ææVB ¢’ÓÓÐ¢'G'VR#°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòŠ}‹=Š­‹Š}ŠýŠ’ŠÝŠ}˜MŠ’Š}˜MŠ­Š½Š˜­Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–b‡6–FV&%–ææVB’° ¢6–FV&"æ6Æ74Æ—7BæFB€¢'–ææVB ¢“°  ¢–å6–FV&"æ6Æ74Æ—7BæFB€¢'–ææVB ¢“°  ¢Fö7VÖVçBæ&öG’æ6Æ74Æ—7BæFB€¢'6–FV&"Ö—2×–ææVB ¢“° ¢Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òò‹-‹Š}˜MŠ­Š½Š˜­Š ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¢–å6–FV&"æFDWfVçDÆ—7FVæW"€¢&6Æ–6²"À¢gVæ7F–öâ†R’° ¢Rç&WfVçDFVfVÇB‚“°¢Rç7F÷&÷vF–öâ‚“°  ¢6–FV&%–ææVBÐ¢6–FV&%–ææVC°  ¢6–FV&"æ6Æ74Æ—7BçFövvÆR€¢'–ææVB"À¢6–FV&%–ææV@¢“°  ¢–å6–FV&"æ6Æ74Æ—7BçFövvÆR€¢'–ææVB"À¢6–FV&%–ææV@¢“°  ¢Fö7VÖVçBæ&öG’æ6Æ74Æ—7BçFövvÆR€¢'6–FV&"Ö—2×–ææVB"À¢6–FV&%–ææV@¢“°  ¢Æö6Å7F÷&vRç6WD—FVÒ€¢'6–FV&%–ææVB"À¢6–FV&%–ææV@¢ò'G'VR ¢¢&fÇ6R ¢“° ¢Ð¢“° §Ð  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòvÆö&ÂW'&÷"F–væ÷7F–70¢òòŠ­‹MŠí˜­‹RŠ}˜MŠ=Ší‹}Š}Š‹­˜­‹Š}˜M˜]‹Š}˜MŠÍŠ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ §v–æF÷ræFDWfVçDÆ—7FVæW"€¢'Væ†æFÆVG&V¦V7F–öâ"À¢gVæ7F–öâ€¢WfVç@¢’° ¢6öç6öÆRæW'&÷"€¢%Væ†æFÆVB&öÖ—6R&V¦V7F–öã¢"À¢WfVçBç&V6öà¢“° ¢Ð¢“°  §v–æF÷ræFDWfVçDÆ—7FVæW"€¢&W'&÷""À¢gVæ7F–öâ€¢WfVç@¢’° ¢6öç6öÆRæW'&÷"€¢$vÆö&Â¦f67&—BW'&÷#¢"À¢WfVçBæW'&÷"ÇÀ¢WfVçBæÖW76vP¢“° ¢Ð¢“°  ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ¢òòf–æÂÖ&¶W ¢òòÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÓÐ ¦6öç6öÆRæÆör€¢.)É2Š­˜RŠ­ŠÝ˜]˜­˜BF6·æRæ§2ŠŠ}˜M˜=Š}˜]˜Bâ ¢“