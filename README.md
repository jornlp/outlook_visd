# VISD Signature for Outlook for Mac

Use Outlook’s regular **Reply** or **Reply All**. If the original message has the Outlook category **VISD**, the add-in replaces the draft’s default signature with your saved VISD signature. Other replies, forwards, and new emails follow your Outlook signature settings. The add-in checks the category on the specific message you reply to.

## Publish the GitHub Pages project

This repository is configured as a separate `outlook_visd` project under the same GitHub account that owns the Pages site at `jorn.lapon.eu`. The built files in `docs/` target `https://jorn.lapon.eu/outlook_visd/`. GitHub Pages inherits the custom domain from the account’s main Pages site. [GitHub’s custom domain documentation](https://docs.github.com/en/pages/configuring-a-custom-domain-for-your-github-pages-site/about-custom-domains-and-github-pages#using-a-custom-domain-across-multiple-repositories)

1. Push `main` to the `outlook_visd` repository on that account.
2. In the project repository’s **Settings → Pages**, choose **Deploy from a branch** and select **main → /docs**. Let the project inherit the existing custom domain. [GitHub’s publishing instructions](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)
3. Check that `https://jorn.lapon.eu/outlook_visd/pane.html` loads. In the Microsoft 365 admin center, go to **Settings → Integrated apps → Upload custom apps**, choose **Office Add-in**, upload `docs/manifest.xml`, and assign the add-in to your test mailbox. Remove the localhost test installation first if you previously sideloaded it. [Microsoft’s deployment instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation#admin-managed-deployment)

The Entra registration for this build uses the SPA redirect URI `brk-multihub://jorn.lapon.eu` and the delegated Graph permission `Mail.ReadBasic`. Update `config.pages.json` if you change the app registration or project URL. After changing source or configuration, run `npm ci` and `npm run build:pages`, then commit the updated `docs/` files. [Microsoft’s redirect URI requirements](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in#add-a-trusted-broker-through-spa-redirect)

## Deploy to another host

You need new Outlook for Mac with a Microsoft 365 work or school mailbox, an HTTPS host, and access to a Microsoft Entra app registration. For normal use, a Microsoft 365 administrator deploys the custom add-in. [Microsoft’s deployment instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation#admin-managed-deployment)

1. Register a single-tenant app in Microsoft Entra. Under **Authentication**, add a **Single-page application** redirect URI of `brk-multihub://YOUR-HOST`, using your HTTPS host’s domain and port, if any. Add the Microsoft Graph **delegated** permission `Mail.ReadBasic`. Apply tenant consent if your organization requires it. [Microsoft’s app registration instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in#add-a-trusted-broker-through-spa-redirect)
2. Copy `config.example.json` to `config.json`. Set `baseUrl` to the HTTPS URL where the files will be served, `clientId` to the **Application (client) ID**, and `tenantId` to the **Directory (tenant) ID**. The registration uses a public client ID.
3. Run `npm ci` and `npm run build` with Node.js 20 or later. Publish the contents of `dist/` at the configured base URL.
4. In the Microsoft 365 admin center, go to **Settings → Integrated apps → Upload custom apps**. Choose **Office Add-in**, upload `dist/manifest.xml`, and assign it to the intended mailbox.

## Set up your signature in Outlook

1. Open a received message and choose **VISD Signature** from the message toolbar or its **…** menu.
2. Select **Connect Microsoft 365** and consent if prompted.
3. In a separate Outlook draft, insert the existing **VISD** signature using Outlook’s signature menu. Copy the signature block, paste it into the add-in, and choose **Save signature**. The add-in uses that saved copy on replies. Paste it again if you update the Outlook signature. The editor keeps common text formatting and HTTPS-hosted images. Outlook-hosted inline attachments and embedded clipboard images need a hosted image URL to appear in the add-in.
4. To check the setup, categorize one test message as **VISD** and use **Reply** and **Reply All**. Verify that only the VISD signature appears. Reply to a message without the category and check for the normal signature. Also try a forward and a new message.

On a lookup or sign-in failure, the reply keeps its Outlook signature. If matching mailbox copies of an original message have different categories, the add-in keeps the Outlook signature until the copies agree. The add-in targets the signed-in user’s own Exchange Online mailbox.

## Test locally

Use a trusted localhost HTTPS certificate with the hostname `localhost`. Place its key and certificate in `.local/localhost-key.pem` and `.local/localhost.pem`, or set `VISD_TLS_KEY` and `VISD_TLS_CERT` to your certificate paths. Use `https://localhost:3000` as `baseUrl` with a matching `brk-multihub://localhost:3000` redirect URI. Run `npm run build` and `npm start`, then sideload `dist/manifest.xml` with a test mailbox. [Microsoft’s Outlook sideloading instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing?tabs=xmlmanifest)

A build without a client ID can load the setup pane locally for development. Microsoft 365 connection and automatic signature switching require the Entra registration.
