[![Lucas Chavez — IT and Telecommunications, Perth, Western Australia](banner.svg)](https://luck9217.github.io/lucas-chavez-resume/)

[**Open portfolio ↗**](https://luck9217.github.io/lucas-chavez-resume/) · [Try the microwave lab](https://luck9217.github.io/lucas-chavez-resume/#lab) · [Work history](https://luck9217.github.io/lucas-chavez-resume/#experience) · [LinkedIn](https://www.linkedin.com/in/lucas-chavez/) · [Email](mailto:LUCK9217@gmail.com)

# From phone repairs to network design

My first job at Telecom S.A. in Argentina was finding out why mobile phones stopped working. Four years later, I was writing SQL reports and automating document downloads for the same company. In Australia, I worked on web and mobile apps during two internships and studied telecommunications network engineering in Perth.

The question I keep coming back to is simple. **When something stops working, how do I isolate the cause?**

## Explore my work by role

| If you're looking for… | Start here |
| --- | --- |
| [Networking & telecommunications](https://luck9217.github.io/lucas-chavez-resume/#networking) | At NIT, I designed multi-site networks, configured routing and tested IPsec connectivity in labs. [Try a link calculation ↓](#microwave-link-design) |
| [IT support](https://luck9217.github.io/lucas-chavez-resume/#support) | At SoftLabs, I fixed interface issues and tested websites across browsers. In networking labs, I used tunnel status and traffic counters to investigate connectivity. |
| [Electronics repair](https://luck9217.github.io/lucas-chavez-resume/#electronic-experience) | At Telecom S.A., I diagnosed hardware faults, repaired mobile phones and tested the devices after repair. |
| [Software & data](https://luck9217.github.io/lucas-chavez-resume/#software) | I developed reporting tools with SQL and Visual Basic, automated downloads with Node.js and built user interfaces with React and Flutter. [Explore my applications ↓](#applications) |

## Microwave link design

**Academic project · National Institute of Technology · Perth · 2026**

I designed a simulated 19.56 km microwave link at 11 GHz and a separate 106.8 km optical fibre link. The two designs called for different ways of estimating how much power would reach the receiver.

| Medium | What I calculated | What to check next |
| --- | --- | --- |
| Microwave | Free-space path loss of **139.10 dB** at the design distance | Antenna gains, receiver sensitivity, clearance and weather margin |
| Optical fibre | Attenuation along the fibre and available power margin | Connector and splice losses against the optical budget |

[**Try the interactive lab ↗**](https://luck9217.github.io/lucas-chavez-resume/#lab) · Move the receiver from 19.56 km to 39.12 km. The extra 6.02 dB of free-space loss leaves about a quarter of the received power, with everything else held constant.

## Applications

<img align="right" src="quotes.jpg" width="38%" alt="Crypto Tracker currency selection screen">

### [Crypto Tracker ↗](https://lucas-chavez-crypto.netlify.app/)

A React interface for requesting a cryptocurrency quote in a selected currency. I built the selection flow and integrated a REST API.

**Personal project** · React · JavaScript · REST

<br clear="right">

| Project | What I built | Access |
| --- | --- | --- |
| Weather App | A mobile app with city search, live weather and offline storage using React Native and Expo | [Code](https://github.com/luck9217/weatherapp) |
| Library Management Backend | A Node.js service for users, books and borrowing workflows during my bootcamp | [Code](https://github.com/luck9217/Library_Management_Backend) |
| Rick and Morty Explorer | A character and episode browser with pagination, filters and GraphQL queries | [Demo](https://lucas-chavez-rickandmorty-app.vercel.app/) |
| E-commerce Cart | A product catalogue with shared cart state in Redux | [Demo](https://lucas-chavez-api-ecommerce.netlify.app/) |
| Expense Tracker | A Spanish-language budgeting app with local storage | [Demo](https://lucas-chavez-expenses.netlify.app/) |

## Based in Perth, Western Australia

I'm open to opportunities in networking, IT support, electronics and software. [Get in touch](mailto:LUCK9217@gmail.com) or select **Download CV** on [my portfolio](https://luck9217.github.io/lucas-chavez-resume/) for my full employment history.

[Education and certifications](https://luck9217.github.io/lucas-chavez-resume/#education) · Spanish (native) · English (professional working proficiency)

---

<details>
<summary>About the site and local setup</summary>

The portfolio runs on GitHub Pages with plain HTML, CSS, JavaScript and SVG. No build step or third-party runtime dependencies are required.

```bash
python -m http.server 8000
```

Open [localhost:8000](http://localhost:8000). Edit the content in `index.html`, presentation in `styles.css` and behaviour in `main.js`. Update the stylesheet and script version parameters when deploying incompatible changes.

The CV export uses Word-compatible HTML with a `.doc` extension. It includes all projects even when a filter is active. Use the browser's print menu to save a PDF.

The lab computes free-space path loss as `20 log10(4πdf/c)` with distance in metres, frequency in hertz and the speed of light in metres per second. It illustrates one part of a link budget.

The globe uses public-domain [Natural Earth](https://www.naturalearthdata.com/) land data via [World Atlas](https://github.com/topojson/world-atlas). Its arcs illustrate connectivity and do not represent actual infrastructure.

</details>
