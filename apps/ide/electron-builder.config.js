import { createRequire } from "node:module";
import { dirname, join } from "node:path";

const electronPackage = createRequire(import.meta.url).resolve("electron/package.json");
const { version } = createRequire(import.meta.url)(electronPackage);

/** Instalador do Windows: `npm run instalador`. O resultado fica em `release`. */
export default {
  appId: "xlsx-copilot",
  productName: "xlsx-copilot",
  directories: { output: "release", buildResources: "resources" },
  // `dist` já contém tudo que o aplicativo usa, inclusive as bibliotecas. Por
  // isso o package.json só tem dependências de desenvolvimento: as comuns
  // seriam copiadas de novo para dentro do instalador.
  files: ["dist/**/*", "package.json"],
  // O npm guarda o Electron na raiz do projeto, onde ele não seria encontrado.
  electronVersion: version,
  electronDist: join(dirname(electronPackage), "dist"),
  electronLanguages: ["pt-BR", "en-US"],
  // Desliga portas de entrada que só servem ao desenvolvimento e permitiriam a
  // outro programa executar código se passando pelo aplicativo.
  electronFuses: {
    runAsNode: false,
    enableNodeOptionsEnvironmentVariable: false,
    enableNodeCliInspectArguments: false,
    onlyLoadAppFromAsar: true,
  },
  win: { target: [{ target: "nsis", arch: ["x64"] }], icon: "resources/icon.png" },
  nsis: {
    artifactName: "xlsx-copilot-${version}-instalador.${ext}",
    oneClick: false,
    // Só para o usuário atual, o que dispensa a senha de administrador.
    perMachine: false,
    allowElevation: false,
    allowToChangeInstallationDirectory: true,
    installerLanguages: ["pt_BR"],
    language: "1046",
    shortcutName: "xlsx-copilot",
  },
  publish: null,
};
