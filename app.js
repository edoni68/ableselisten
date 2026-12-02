const people =
    JSON.parse(
        localStorage.getItem("people")
    ) || [];
let excelData = [];
let streets = [];

let assignments =
    JSON.parse(localStorage.getItem("assignments"))
    || {};

const excelInput =
    document.getElementById("excelFile");

excelInput.addEventListener(
    "change",
    loadExcel
);

function loadExcel(e){

    const file =
        e.target.files[0];

    const reader =
        new FileReader();

    reader.onload = function(evt){

        const data =
            new Uint8Array(evt.target.result);

        const workbook =
            XLSX.read(
                data,
                {type:"array"}
            );

        const worksheet =
            workbook.Sheets[
                workbook.SheetNames[0]
            ];

        excelData =
            XLSX.utils.sheet_to_json(
                worksheet
            );

        streets =
            [...new Set(
                excelData.map(
                    row => row["Straße"]
                )
            )];

        renderStreets();
    };

    reader.readAsArrayBuffer(file);
}

document
.getElementById("addPersonBtn")
.addEventListener("click",addPerson);

function addPerson(){

    const input =
        document.getElementById(
            "newPerson"
        );

    const name =
        input.value.trim();

    if(!name) return;

    if(!people.includes(name))
        people.push(name);

    if(!assignments[name])
        assignments[name] = [];

    input.value="";

    updatePersons();

    saveLocal();
}

function updatePersons(){

    const list =
        document.getElementById(
            "personList"
        );

    const select =
        document.getElementById(
            "personSelect"
        );

    list.innerHTML="";
    select.innerHTML="";

    people.forEach(person=>{

        const div =
            document.createElement("div");

        div.className =
            "person-item";

        div.innerText =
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

    if(people.length > 0){

        document.getElementById(
            "personSelect"
        ).value = people[0];

    }
    
    renderStreets();
}

document
.getElementById("personSelect")
.addEventListener(
    "change",
    renderStreets
);

function renderStreets(){

    const box =
        document.getElementById(
            "streetContainer"
        );

    box.innerHTML="";

    const person =
        document.getElementById(
            "personSelect"
        ).value;

    streets.forEach(street=>{

        const checked =
            assignments[person]?.includes(
                street
            );

        const div =
            document.createElement("div");

        div.innerHTML=`
            <input
                type="checkbox"
                value="${street}"
                ${checked ? "checked":""}
            >
            ${street}
        `;

        box.appendChild(div);
    });
}

document
.getElementById("saveAssignments")
.addEventListener(
    "click",
    ()=>{

        const person =
            document.getElementById(
                "personSelect"
            ).value;

        const selected =
            [...document.querySelectorAll(
                "#streetContainer input:checked"
            )]
            .map(cb=>cb.value);

        assignments[person] =
            selected;

        saveLocal();

        alert("Gespeichert");
    }
);

function saveLocal(){

    localStorage.setItem(
        "assignments",
        JSON.stringify(assignments)
    );

    localStorage.setItem(
        "people",
        JSON.stringify(people)
    );

}

document
.getElementById("exportJson")
.addEventListener(
    "click",
    ()=>{

        const blob =
            new Blob(
                [
                    JSON.stringify(
                        assignments,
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
);

document
.getElementById("importJson")
.addEventListener(
    "change",
    e=>{

        const file =
            e.target.files[0];

        const reader =
            new FileReader();

        reader.onload = evt =>{

            assignments =
                JSON.parse(
                    evt.target.result
                );

            const names =
                Object.keys(
                    assignments
                );

            names.forEach(name=>{

                if(
                    !people.includes(name)
                ){
                    people.push(name);
                }

            });

            updatePersons();
            saveLocal();
        };

        reader.readAsText(file);

    }
);

document
.getElementById("createDocs")
.addEventListener(
    "click",
    createDocuments
);

async function createDocuments(){

    const {
        Document,
        Packer,
        Paragraph,
        HeadingLevel
    } = docx;

    for(const person of people){

        const personStreets =
            assignments[person] || [];

        const rows =
            excelData.filter(
                row =>
                personStreets.includes(
                    row["Straße"]
                )
            );

        const paragraphs = [

            new Paragraph({
                text:person,
                heading:
                HeadingLevel.TITLE
            }),

            new Paragraph("")
        ];

        rows.forEach(row=>{

            paragraphs.push(

                new Paragraph(
                    `${row["Straße"]} | ${row["Haus-Nr."]}| ${row["Energieart"]} | ${row["Zähler"]}`
                )

            );

        });

        const doc =
            new Document({

                sections:[
                    {
                        children:
                        paragraphs
                    }
                ]

            });

        const blob =
            await Packer
            .toBlob(doc);

        saveAs(
            blob,
            `${person}.docx`
        );
    }
}

document
.getElementById("createDocs")
.addEventListener(
    "click",
    createDocuments
);

updatePersons();
