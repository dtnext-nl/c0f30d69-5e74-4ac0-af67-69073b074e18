# Deploying to Azure App Service (Linux, Node)

The app is a static single-page app: `vite build` produces `dist/`, and the
browser signs in with MSAL and calls SharePoint and Microsoft Graph directly.
App Service only has to serve the files, with every unknown path falling back
to `index.html` so deep links such as `/zendingen/12` work.

## One-time setup

1. **Runtime**: Linux App Service, stack *Node 24 LTS*.
2. **Startup command** (Configuration → General settings → Startup Command):

   ```
   pm2 serve /home/site/wwwroot --no-daemon --spa
   ```

   PM2 ships with the App Service Node images; `--spa` gives the
   `index.html` fallback.
3. **App setting** `SCM_DO_BUILD_DURING_DEPLOYMENT=false`: the build happens
   before deploying, so Oryx should not try to build `dist/`.
4. **Entra ID app registration** (client id `ffb848e7-609d-4d88-895e-efccbea5727b`):
   under *Authentication → Single-page application*, add the site's URL with a
   trailing slash as a redirect URI, currently `https://eudr-grootlemmer-fye4cagbabf5cpgn.westeurope-01.azurewebsites.net/`
   (use the exact default domain shown on the App Service overview page, plus
   any custom domain).

Azure CLI equivalent for steps 1–3:

```sh
az webapp config set -g grootlemmer -n eudr-grootlemmer \
  --linux-fx-version "NODE|24-lts" \
  --startup-file "pm2 serve /home/site/wwwroot --no-daemon --spa"
az webapp config appsettings set -g grootlemmer -n eudr-grootlemmer \
  --settings SCM_DO_BUILD_DURING_DEPLOYMENT=false
```

## Deploying

Build with the Azure mode, which sets an absolute `/` base (see `.env.azure`):

```sh
npm ci
npm run build:azure
```

Then deploy the **contents of `dist/`**:

- **VS Code** (Azure App Service extension): *Deploy to Web App*. The workspace
  settings run `npm: build:azure` first and deploy the `dist` folder.
- **CLI**:

  ```sh
  cd dist && zip -r ../dist.zip . && cd ..
  az webapp deploy -g grootlemmer -n eudr-grootlemmer --src-path dist.zip --type zip
  ```

Do not use plain `npm run build` for App Service: its relative `./` base
breaks the MSAL redirect URI and deep links when hosted at the domain root.
