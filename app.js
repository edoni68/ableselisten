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

let excelData = [];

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

        div.textContent =
            person;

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

        const checked =
            assignments[person]?.includes(
                street
            );

        const div =
            document.createElement("div");

        div.classList.add("mb-1");

        div.innerHTML = `
            <label>
                <input
                    type="checkbox"
                    value="${street}"
                    ${checked ? "checked" : ""}
                >
                ${street}
            </label>
        `;

        container.appendChild(div);
    });
}

// ======================
// Zuordnung speichern
// ======================

document
    .getElementById("saveAssignments")
    .addEventListener(
        "click",
        saveAssignment
