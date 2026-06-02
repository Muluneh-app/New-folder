const fs = require("fs");

const css = fs.readFileSync("./Styles.css", "utf8");

const html = `
<style>
${css}
</style>
`;

fs.writeFileSync("./Styles.html", html);

console.log("✅ Styles.html generated");