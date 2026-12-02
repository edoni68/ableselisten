// ======================
// Daten laden
// ======================

const people =
    JSON.parse(
        localStorage.getItem("people")
    ) || [];

let assignments =
    JSON.parse(
        localStorage.getItem("assignments")
    ) || {};

let streets =
    JSON.parse(
        localStorage.getItem("streets")
    ) || [];

let excelData =
    JSON.parse(
        localStorage.getItem("excelData")
    ) || [];

// ======================
// Hilfsfunktion
// ======================

function saveLocal() {

    localStorage.setItem(
        "people",
        JSON.stringify(people)
    );

    localStorage.setItem(
        "assignments",
        JSON.stringify(assignments)
    );

    localStorage.setItem(
        "streets",
        JSON.stringify(streets)
    );

    localStorage.setItem(
        "excelData",
        JSON.stringify(excelData)
    );
    
    console.log("Gespeichert");
}

// ======================
// Excel laden
// ======================

document
    .getElementById("excelFile")
    .addEventListener("change", loadExcel);

function loadExcel(e) {

    const file = e.target.files[0];

    if (!file) return;

    const reader = new FileReader();

    reader.onload = function (evt) {

        const data =
            new Uint8Array(evt.target.result);

        const workbook =
            XLSX.read(data, {
                type: "array"
            });

        const worksheet =
            workbook.Sheets[
                workbook.SheetNames[0]
            ];

        excelData =
            XLSX.utils.sheet_to_json(
                worksheet
            );
  
        streets = [
            ...new Set(
                excelData.map(
                    row => row["Straße"]
                )
            )
        ];

        saveLocal();

        renderStreets();
    };

    reader.readAsArrayBuffer(file);
}

// ======================
// Mitarbeiter anlegen
// ======================

document
    .getElementById("addPersonBtn")
    .addEventListener("click", addPerson);

function addPerson() {

    const input =
        document.getElementById("newPerson");

    const name =
        input.value.trim();

    if (!name) return;

    if (people.includes(name)) {
        alert("Mitarbeiter existiert bereits");
        return;
    }

    people.push(name);

    if (!assignments[name]) {
        assignments[name] = [];
    }

    saveLocal();

    input.value = "";

    updatePersons();
}

// ======================
// Mitarbeiter anzeigen
// ======================

function updatePersons() {

    const list =
        document.getElementById("personList");

    const select =
        document.getElementById("personSelect");

    if (!list || !select) return;

    list.innerHTML = "";
    select.innerHTML = "";

    people.forEach(person => {

        const div =
            document.createElement("div");

        div.className =
            "person-item";

        div.innerHTML = `
            <div class="d-flex justify-content-between align-items-center">
                <span>${person}</span>
                <button
                    class="btn btn-sm btn-danger delete-person"
                    data-name="${person}">
                    🗑️
                </button>
            </div>
        `;

        list.appendChild(div);

        const option =
            document.createElement("option");

        option.value =
            person;

        option.textContent =
            person;

        select.appendChild(option);
    });

    renderStreets();
}

document.addEventListener("click", e => {

    if (
        e.target.classList.contains(
            "delete-person"
        )
    ) {

        const name =
            e.target.dataset.name;

        if (
            confirm(
                `"${name}" wirklich löschen?`
            )
        ) {

            const index =
                people.indexOf(name);

            if (index > -1) {

                people.splice(
                    index,
                    1
                );

            }

            delete assignments[name];

            saveLocal();

            updatePersons();
        }
    }
});

// ======================
// Person gewechselt
// ======================

document
    .getElementById("personSelect")
    .addEventListener(
        "change",
        renderStreets
    );

// ======================
// Straßen anzeigen
// ======================

function renderStreets() {

    const container =
        document.getElementById(
            "streetContainer"
        );

    if (!container) return;

    container.innerHTML = "";

    const person =
        document.getElementById(
            "personSelect"
        ).value;

    streets.forEach(street => {

        const isUnassigned =
            getUnassignedStreets()
            .includes(street);
                
                const checked =
                    assignments[person]?.includes(
                        street
                    );

        const div =
            document.createElement("div");

       div.classList.add(
            "mb-1",
            "p-1",
            "rounded"
        );
        
        if (isUnassigned) {
        
            div.classList.add(
                "bg-warning-subtle"
            );
        
        }


        div.innerHTML = `
            <label class="w-100">
                <input
                    type="checkbox"
                    value="${street}"
                    ${checked ? "checked" : ""}
                >
            
                ${street}
            
                ${
                    isUnassigned
                    ? '<span class="badge bg-warning text-dark ms-2">nicht zugeordnet</span>'
                    : ''
                }
            </label>
            `;
}

// ======================
// unzugeordnete Straßen anzeigen
// ======================

function getUnassignedStreets() {

    const assigned =
        new Set();

    Object.values(assignments)
        .forEach(list => {

            list.forEach(street =>
                assigned.add(street)
            );

        });

    return streets.filter(
        street =>
            !assigned.has(street)
    );
}

// ======================
// Zuordnung speichern
// ======================

document
    .getElementById("saveAssignments")
    .addEventListener(
        "click",
        saveAssignment
    );

function saveAssignment() {

    const person =
        document.getElementById(
            "personSelect"
        ).value;

    if (!person) {
        alert(
            "Bitte Mitarbeiter auswählen"
        );
        return;
    }

    const selected =
        Array.from(
            document.querySelectorAll(
                "#streetContainer input:checked"
            )
        ).map(
            cb => cb.value
        );

    assignments[person] = selected;

    saveLocal();

    alert(
        "Gespeichert"
    );
}

// ======================
// JSON Export
// ======================

document
    .getElementById("exportJson")
    .addEventListener(
        "click",
        exportJson
    );

function exportJson() {

    const exportData = {
        people,
        assignments,
        streets
    };

    const blob =
        new Blob(
            [
                JSON.stringify(
                    exportData,
                    null,
                    2
                )
            ],
            {
                type:
                    "application/json"
            }
        );

    saveAs(
        blob,
        "zuordnungen.json"
    );
}

// ======================
// JSON Import
// ======================

document
    .getElementById("importJson")
    .addEventListener(
        "change",
        importJson
    );

function importJson(e) {

    const file =
        e.target.files[0];

    if (!file) return;

    const reader =
        new FileReader();

    reader.onload = function (evt) {

        const data =
            JSON.parse(
                evt.target.result
            );

        people.length = 0;

        data.people?.forEach(
            p => people.push(p)
        );

        assignments =
            data.assignments || {};

        streets =
            data.streets || [];

        saveLocal();

        updatePersons();

        alert(
            "Import erfolgreich"
        );
    };

    reader.readAsText(file);
}

// ======================
// Word Dokumente
// ======================

document
    .getElementById("createDocs")
    .addEventListener(
        "click",
        createDocuments
    );

async function createDocuments() {

    if (excelData.length === 0) {

        alert(
            "Bitte Excel-Datei laden"
        );

        return;
    }

    const {
        Document,
        Paragraph,
        HeadingLevel,
        Packer
    } = docx;

    for (const person of people) {

        const assignedStreets =
            assignments[person] || [];

        const rows =
            excelData.filter(
                row =>
                    assignedStreets.includes(
                        row["Straße"]
                    )
            );

        const paragraphs = [];

        paragraphs.push(
            new Paragraph({
                text: person,
                heading:
                    HeadingLevel.TITLE
            })
        );

        paragraphs.push(
            new Paragraph("")
        );

        rows.forEach(row => {

            paragraphs.push(
                new Paragraph(
                    `${row["Straße"]} | ${row["Haus-Nr."]} | ${row["Energieart"]}| ${row["Zähler"]}`
                )
            );

        });

        const doc =
            new Document({
                sections: [
                    {
                        children:
                            paragraphs
                    }
                ]
            });

        const blob =
            await Packer.toBlob(doc);

        saveAs(
            blob,
            `${person}.docx`
        );
    }

    alert(
        "Word-Dateien erstellt"
    );
}

// ======================
// Start
// ======================

updatePersons();

console.log(
    "Mitarbeiter",
    people
);

console.log(
    "Zuordnungen",
    assignments
);

console.log(
    "Straßen",
    streets
);
