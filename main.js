"use strict";

const filterGroup = document.querySelector(".filters");
const cards = [...document.querySelectorAll(".project-card")];
const filterButtons = [...document.querySelectorAll("[data-filter]")];
const status = document.getElementById("project-status");

function filterProjects(category) {
  let count = 0;
  cards.forEach((card) => {
    const visible =
      category === "all" || card.dataset.category.split(" ").includes(category);
    card.hidden = !visible;
    if (visible) count++;
  });
  filterButtons.forEach((button) =>
    button.setAttribute(
      "aria-pressed",
      String(button.dataset.filter === category),
    ),
  );
  status.textContent =
    count + (count === 1 ? " project shown" : " projects shown");
}
filterGroup.hidden = false;
filterButtons.forEach((button) =>
  button.addEventListener("click", () => filterProjects(button.dataset.filter)),
);
document
  .querySelectorAll("[data-select-profile]")
  .forEach((link) =>
    link.addEventListener("click", () =>
      filterProjects(link.dataset.selectProfile),
    ),
  );

function exportResume() {
  const resume = document.createElement("div");
  resume.innerHTML =
    "<h1>Lucas Chavez</h1><p>Perth, Western Australia | +61 467 520 280 | LUCK9217@gmail.com</p><p>LinkedIn: https://www.linkedin.com/in/lucas-chavez/</p><p>Portfolio: https://luck9217.github.io/lucas-chavez-resume/</p><h2>Professional summary</h2>";
  const summary = document.createElement("p");
  summary.textContent = document.querySelector(".about-grid p").textContent;
  resume.append(summary);
  ["profiles", "experience", "education", "projects"].forEach((id) => {
    const source = document.getElementById(id);
    const section = source.cloneNode(true);
    section
      .querySelectorAll(
        ".eyebrow,.section-heading > p,.filters,.sr-only,.profile-icon,.mini-diagram,.metrics,.text-link",
      )
      .forEach((el) => el.remove());
    section
      .querySelectorAll("[hidden]")
      .forEach((el) => el.removeAttribute("hidden"));
    section.querySelectorAll("[id]").forEach((el) => el.removeAttribute("id"));
    section.querySelectorAll("details").forEach((details) => {
      const heading = document.createElement("h3");
      heading.textContent = details.querySelector("summary").textContent;
      details.replaceWith(heading, ...details.querySelectorAll("article"));
    });
    section
      .querySelectorAll(".project-meta span")
      .forEach((span) => span.append(" "));
    resume.append(section);
  });
  const documentHTML =
    '<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Lucas Chavez — Resume</title><style>body{font:11pt Arial,sans-serif;color:#172c36;margin:24px}h1{font-size:24pt;margin-bottom:4pt}h2{font-size:16pt;color:#145c57;border-bottom:1px solid #b8ceca;padding-bottom:5pt;margin-top:18pt}h3{font-size:12pt;margin:10pt 0 3pt}p{margin:4pt 0}li{margin:3pt 0}.job-date{font-weight:bold;color:#45625f}.company{font-weight:bold}.skill-tags{padding-left:0;list-style:none}.skill-tags li{display:inline;margin-right:7pt}.skill-tags li:after{content:" · "}article{page-break-inside:avoid}a{color:#145c57}</style></head><body>' +
    resume.innerHTML +
    "</body></html>";
  const url = URL.createObjectURL(
    new Blob(["\ufeff", documentHTML], { type: "application/msword" }),
  );
  const link = document.createElement("a");
  link.href = url;
  link.download = "Lucas_Chavez_Resume.doc";
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
document
  .querySelectorAll("[data-download]")
  .forEach((button) => button.addEventListener("click", exportResume));

const additional = document.querySelector(".other-roles");
let wasOpen;
window.addEventListener("beforeprint", () => {
  wasOpen = additional.open;
  additional.open = true;
});
window.addEventListener("afterprint", () => {
  additional.open = wasOpen;
});
