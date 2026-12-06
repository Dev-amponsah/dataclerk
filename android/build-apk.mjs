// Builds the DataClerk Android app (a Trusted Web Activity around https://dev-amponsah.github.io/dataclerk/app/).
// Run by .github/workflows/build-apk.yml – the signing key comes from the repository's secrets, never from files here.
import { TwaManifest, TwaGenerator, ConsoleLog } from "@bubblewrap/core";

const manifest = await TwaManifest.fromWebManifest("https://dev-amponsah.github.io/dataclerk/app/manifest.webmanifest");
manifest.packageId = "io.github.devamponsah.dataclerk";
manifest.name = "DataClerk";
manifest.launcherName = "DataClerk";
manifest.appVersionName = process.env.VERSION_NAME || "1.0.0";
manifest.appVersionCode = Number(process.env.VERSION_CODE || 1);
manifest.signingKey = { path: "../android.keystore", alias: "dataclerk" };
manifest.fallbackType = "customtabs";
manifest.enableNotifications = false;
manifest.themeColor = manifest.themeColor;
await new TwaGenerator().createTwaProject("twa", manifest, new ConsoleLog("dataclerk"));
console.log("Android project made for", manifest.startUrl, "version", manifest.appVersionName, manifest.appVersionCode);
