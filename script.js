// ==================================================
// 1. ETHNICITY COLOURS & SHORT LABELS
// ==================================================

const colours = {
    "New Zealand European / Pākehā": "#e8894d",
    "Other European (e.g. British, Dutch, South African, Australian)": "#f3b45c",
    "Māori": "#80a879",
    "Samoan": "#70aaa1",
    "Cook Islands Māori": "#b9a35d",
    "Tongan": "#9b83b8",
    "Niuean": "#c89d54",
    "Other Pacific (e.g. Fijian, Tokelauan)": "#65a7b5",
    "Chinese": "#7da6d2",
    "Indian": "#bd8bca",
    "Filipino": "#d58b9d",
    "Other Asian (e.g. Korean, Japanese, Vietnamese)": "#8b9bc1",
    "Middle Eastern (e.g. Iranian, Iraqi, Afghan)": "#c49a70",
    "Latin American (e.g. Brazilian, Chilean, Colombian)": "#6f9bca",
    "African (e.g. Nigerian, Somali, Zimbabwean African)": "#a88b79",
    "Other ethnicity": "#a3a3a3",
    "Prefer not to answer": "#d0d0d0"
};

const shortNames = {
    "New Zealand European / Pākehā": "NZ Europeans",
    "Other European (e.g. British, Dutch, South African, Australian)": "Other Europeans",
    "Māori": "Māori",
    "Samoan": "Samoans",
    "Cook Islands Māori": "CI Māori",
    "Tongan": "Tongans",
    "Niuean": "Niueans",
    "Other Pacific (e.g. Fijian, Tokelauan)": "Other Pacific",
    "Chinese": "Chinese",
    "Indian": "Indians",
    "Filipino": "Filipinos",
    "Other Asian (e.g. Korean, Japanese, Vietnamese)": "Other Asians",
    "Middle Eastern (e.g. Iranian, Iraqi, Afghan)": "Middle Eastern",
    "Latin American (e.g. Brazilian, Chilean, Colombian)": "Latin Americans",
    "African (e.g. Nigerian, Somali, Zimbabwean African)": "Africans",
    "Other ethnicity": "Other",
    "Prefer not to answer": "Unstated"
};


// ==================================================
// 2. GENDER DISTRIBUTION & INTERACTIVE STATE
// ==================================================

const TOTAL_VILLAGE_SIZE = 100;
const MALE_SHARE = 0.49;
const FEMALE_SHARE = 0.51;

const state = {
    selectedEthnicity: null,
    selectedGender: "All",
    selectedPersonId: null
};


// ==================================================
// 3. LOAD EXCEL FILE
// ==================================================

fetch("Ethnicity_final.xlsx")
    .then(response => {
        if (!response.ok) {
            throw new Error("Could not find Ethnicity_final.xlsx");
        }
        return response.arrayBuffer();
    })
    .then(buffer => {
        const workbook = XLSX.read(buffer, {
            type: "array"
        });

        const worksheet = workbook.Sheets[workbook.SheetNames[0]];

        if (!worksheet) {
            throw new Error("Worksheet not found.");
        }

        const rows = XLSX.utils.sheet_to_json(worksheet, {
            defval: ""
        });

        const rawEthnicityData = prepareData(rows);
        const allocatedData = normalizeToVillage(rawEthnicityData, TOTAL_VILLAGE_SIZE);
        const people = createPeople(allocatedData);

        displayGroupLabels(allocatedData);
        displayPeople(people);
        displayLegend(allocatedData);
        bindFilterControls();

        document.getElementById("status").textContent =
            "";
    })
    .catch(error => {
        console.error(error);

        document.getElementById("status").textContent =
            "Error loading data: " + error.message;
    });


// ==================================================
// 4. PREPARE EXCEL DATA (EXACT TABLE ORDER)
// ==================================================

function prepareData(rows) {
    const data = [];

    rows.forEach(row => {
        const ethnicity = String(row.Ethnicity || "").trim();
        const gender = String(row.Gender || "")
            .trim()
            .toLowerCase();

        if (!ethnicity) return;

        let percentage = row.Percentage;

        if (typeof percentage === "string") {
            percentage = percentage.trim();

            if (percentage === "" || percentage === "-") {
                percentage = null;
            } else if (percentage.includes("%")) {
                percentage = parseFloat(percentage);
            } else {
                percentage = Number(percentage);
            }
        }

        if (typeof percentage === "number") {
            if (!Number.isFinite(percentage)) {
                percentage = null;
            } else if (percentage > 0 && percentage <= 1) {
                percentage *= 100;
            }
        }

        let existing = data.find(
            d => d.ethnicity === ethnicity
        );

        if (!existing) {
            existing = {
                ethnicity: ethnicity,
                male: null,
                female: null
            };

            data.push(existing);
        }

        if (gender === "male") {
            existing.male = percentage;
        }

        if (gender === "female") {
            existing.female = percentage;
        }
    });

    return data;
}


// ==================================================
// 5. NORMALIZE COMBINED COUNTS TO EXACT 100 PEOPLE
// ==================================================

function normalizeToVillage(ethnicityData, totalSize = TOTAL_VILLAGE_SIZE) {
    const weights = ethnicityData.map(d => {
        const m = typeof d.male === "number" && d.male > 0 ? d.male * MALE_SHARE : 0;
        const f = typeof d.female === "number" && d.female > 0 ? d.female * FEMALE_SHARE : 0;
        return m + f;
    });

    const weightSum = weights.reduce((sum, w) => sum + w, 0);

    if (weightSum <= 0) {
        return ethnicityData.map(d => ({ ...d, totalCount: 0 }));
    }

    const exactCounts = weights.map(w => (w / weightSum) * totalSize);
    const counts = exactCounts.map(v => Math.floor(v));
    let remainderSlots = totalSize - counts.reduce((sum, n) => sum + n, 0);

    const rankedByRemainder = exactCounts
        .map((val, index) => ({
            index: index,
            fraction: val - counts[index]
        }))
        .sort((a, b) => {
            if (b.fraction !== a.fraction) {
                return b.fraction - a.fraction;
            }
            return a.index - b.index;
        });

    for (let i = 0; i < remainderSlots; i++) {
        const targetIndex = rankedByRemainder[i % rankedByRemainder.length].index;
        counts[targetIndex] += 1;
    }

    return ethnicityData.map((d, idx) => ({
        ...d,
        totalCount: counts[idx]
    }));
}


// ==================================================
// 6. CREATE 100 PEOPLE IN EXACT TABLE ORDER
// ==================================================

function createPeople(allocatedData) {
    const people = [];

    for (let i = 0; i < TOTAL_VILLAGE_SIZE; i++) {
        people.push({
            id: i + 1,
            gender: i % 2 === 0 ? "Female" : "Male",
            ethnicities: []
        });
    }

    let personCursor = 0;

    allocatedData.forEach(item => {
        for (let c = 0; c < item.totalCount && personCursor < people.length; c++) {
            people[personCursor].ethnicities.push(item.ethnicity);
            personCursor++;
        }
    });

    return people;
}


// ==================================================
// 7. DISPLAY TOP & BOTTOM CALLOUT LABELS (TABLE ORDER)
// ==================================================

function displayGroupLabels(allocatedData) {
    const topBar = d3.select("#top-labels");
    const bottomBar = d3.select("#bottom-labels");

    topBar.selectAll("*").remove();
    bottomBar.selectAll("*").remove();

    const activeGroups = allocatedData
        .map(d => ({
            ethnicity: d.ethnicity,
            short: shortNames[d.ethnicity] || d.ethnicity,
            count: d.totalCount,
            colour: colours[d.ethnicity] || "#cccccc"
        }))
        .filter(d => d.count > 0);

    const topGroups = activeGroups.slice(0, 4);
    const bottomGroups = activeGroups.slice(4);

    function renderLabels(selection, groups) {
        selection.selectAll(".group-label")
            .data(groups)
            .join("span")
            .attr("class", "group-label")
            .style("color", d => d.colour)
            .text(d => `${d.count} ${d.short}`)
            .on("click", function(event, d) {
                toggleEthnicityFilter(d.ethnicity);
            });
    }

    renderLabels(topBar, topGroups);
    renderLabels(bottomBar, bottomGroups);
}


// ==================================================
// 8. DISPLAY 100 THICKER SINGLE-GENDER PEOPLE
// ==================================================

function displayPeople(people) {
    const container = d3.select("#people");
    const tooltip = d3.select("#tooltip");

    container.selectAll("*").remove();

    const person = container
        .selectAll(".person")
        .data(people)
        .join("svg")
        .attr("class", "person")
        .attr("viewBox", "0 0 26 46")
        .attr("role", "button")
        .attr("tabindex", 0);

    person.each(function(d) {
        const svg = d3.select(this);

        // Single solid colour only (no gradient or colour mixture).
        const primaryEthnicity = d.ethnicities[0];
        const solidColour = primaryEthnicity
            ? (colours[primaryEthnicity] || "#999999")
            : "#999999";

        // Thicker head matching the heavier body weight
        svg.append("circle")
            .attr("cx", 13)
            .attr("cy", 5.8)
            .attr("r", 4.1)
            .attr("fill", solidColour);

        if (d.gender === "Male") {
            // THICKER MALE SILHOUETTE
            svg.append("path")
                .attr(
                    "d",
                    "M6.5,11.5 L19.5,11.5 L21.5,14.5 L21.5,26 L18.8,26 L18.8,15.5 L17.6,15.5 L17.6,44 L14.1,44 L14.1,26.5 L11.9,26.5 L11.9,44 L8.4,44 L8.4,15.5 L7.2,15.5 L7.2,26 L4.5,26 L4.5,14.5 Z"
                )
                .attr("fill", solidColour);
        } else {
            // THICKER FEMALE SILHOUETTE
            svg.append("path")
                .attr(
                    "d",
                    "M8.5,11.5 L17.5,11.5 L19.5,14.2 L22.5,24.5 L19.9,25.2 L17.2,16 L16.2,16 L19.8,31.5 L16.1,31.5 L16.1,44 L13.7,44 L13.7,31.5 L12.3,31.5 L12.3,44 L9.9,44 L9.9,31.5 L6.2,31.5 L9.8,16 L8.8,16 L6.1,25.2 L3.5,24.5 L6.5,14.2 Z"
                )
                .attr("fill", solidColour);
        }
    });

    person
        .on("mouseenter", function(event, d) {
            const ethnicityText = d.ethnicities.length > 0
                ? d.ethnicities.join(" • ")
                : "No ethnicity assigned";

            tooltip
                .classed("is-visible", true)
                .html(
                    `<span class="tooltip-title">Person #${d.id} · ${d.gender}</span>` +
                    `<span class="tooltip-sub">${ethnicityText}</span>`
                );

            positionTooltip(event, tooltip);
        })
        .on("mousemove", function(event) {
            positionTooltip(event, tooltip);
        })
        .on("mouseleave", function() {
            tooltip.classed("is-visible", false);
        })
        .on("click", function(event, d) {
            state.selectedPersonId = state.selectedPersonId === d.id ? null : d.id;
            showPersonDetails(state.selectedPersonId ? d : null);
            updateVisualState();
        })
        .on("keydown", function(event, d) {
            if (event.key === "Enter" || event.key === " ") {
                event.preventDefault();
                state.selectedPersonId = state.selectedPersonId === d.id ? null : d.id;
                showPersonDetails(state.selectedPersonId ? d : null);
                updateVisualState();
            }
        });
}

function positionTooltip(event, tooltip) {
    const offset = 14;
    const node = tooltip.node();
    const rect = node.getBoundingClientRect();
    const width = rect.width || 220;
    const height = rect.height || 54;

    let left = event.clientX + offset;
    let top = event.clientY + offset;

    if (left + width > window.innerWidth - 12) {
        left = event.clientX - width - offset;
    }
    if (top + height > window.innerHeight - 12) {
        top = event.clientY - height - offset;
    }

    tooltip
        .style("left", `${Math.max(12, left)}px`)
        .style("top", `${Math.max(12, top)}px`);
}


// ==================================================
// 9. SHOW PERSON DETAILS
// ==================================================

function showPersonDetails(person) {
    const details = d3.select("#person-details");
    details.html("");

    if (!person) {
        details.append("strong")
            .text("Village Inspector");
        details.append("p")
            .text("Hover any person to preview, or click to lock their details here.");
        return;
    }

    details.append("strong")
        .text(`Person #${person.id} — Gender: ${person.gender}`);

    details.append("p")
        .text(
            person.ethnicities.length > 0
                ? "Ethnicity: " + person.ethnicities.join(" • ")
                : "No ethnicity assigned"
        );
}


// ==================================================
// 10. DISPLAY CLICKABLE ETHNICITY LEGEND & CONTROLS
// ==================================================

function displayLegend(allocatedData) {
    const legend = d3.select("#legend");
    legend.selectAll("*").remove();

    const items = allocatedData.filter(d => d.male !== null || d.female !== null);

    const buttons = legend
        .selectAll(".legend-item")
        .data(items)
        .join("button")
        .attr("class", "legend-item")
        .attr("type", "button");

    buttons.append("span")
        .attr("class", "legend-colour")
        .style("background", d => colours[d.ethnicity] || "#999999");

    buttons.append("span")
        .text(d => `${d.ethnicity} (${d.totalCount})`);

    buttons.on("click", function(event, d) {
        toggleEthnicityFilter(d.ethnicity);
    });
}

function toggleEthnicityFilter(ethnicity) {
    state.selectedEthnicity = state.selectedEthnicity === ethnicity ? null : ethnicity;
    updateVisualState();
}

function bindFilterControls() {
    d3.selectAll(".gender-btn").on("click", function() {
        const chosen = d3.select(this).attr("data-gender");
        state.selectedGender = chosen;
        updateVisualState();
    });

    d3.select("#reset-filters").on("click", function() {
        state.selectedEthnicity = null;
        state.selectedGender = "All";
        state.selectedPersonId = null;
        showPersonDetails(null);
        updateVisualState();
    });
}

function updateVisualState() {
    const hasEthnicityFilter = state.selectedEthnicity !== null;
    const hasGenderFilter = state.selectedGender !== "All";

    d3.selectAll(".gender-btn")
        .classed("active", function() {
            return d3.select(this).attr("data-gender") === state.selectedGender;
        });

    d3.selectAll(".legend-item")
        .classed("active", d => d.ethnicity === state.selectedEthnicity);

    d3.selectAll(".group-label")
        .classed("is-active", d => d.ethnicity === state.selectedEthnicity)
        .classed("is-dimmed", d => hasEthnicityFilter && d.ethnicity !== state.selectedEthnicity);

    d3.select("#people")
        .selectAll(".person")
        .classed("is-selected", d => d.id === state.selectedPersonId)
        .classed("is-dimmed", d => {
            const matchesEthnicity = !hasEthnicityFilter || d.ethnicities.includes(state.selectedEthnicity);
            const matchesGender = !hasGenderFilter || d.gender === state.selectedGender;
            return !(matchesEthnicity && matchesGender);
        });
}