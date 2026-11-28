# goalie

[![Deploy to S3](https://github.com/andrewmacheret/goalie/actions/workflows/deploy.yml/badge.svg)](https://github.com/andrewmacheret/goalie/actions/workflows/deploy.yml) [![Canary](https://github.com/andrewmacheret/goalie/actions/workflows/canary.yml/badge.svg)](https://github.com/andrewmacheret/goalie/actions/workflows/canary.yml) [![License](https://img.shields.io/badge/license-MIT-lightgray.svg)](https://github.com/andrewmacheret/goalie/blob/master/LICENSE.md)

A daily goal tracker that reads and writes a Google Sheet with the Sheets API.

See it running at [https://andrewmacheret.com/projects/goalie/](https://andrewmacheret.com/projects/goalie/).

Goalie and [Miler Lite](https://github.com/andrewmacheret/miler-lite) sign in with Google as one app, [Daily Tracking - Goalie and Miler Lite](https://andrewmacheret.com/projects/goalie/about.html) (`www/about.html`). They share this [privacy policy](https://andrewmacheret.com/projects/goalie/privacy.html) and these [terms of service](https://andrewmacheret.com/projects/goalie/terms.html), from `www/privacy.html` and `www/terms.html`.

## Deploy

Pushing to `master` runs [GitHub Actions](.github/workflows/deploy.yml), which syncs `www/` to `s3://andrewmacheret.com/projects/goalie` and clears the CloudFront cache. It signs in to AWS with GitHub OIDC using the role in the `AWS_ROLE_ARN` repo variable, and reads the CloudFront distribution ID from the `CLOUDFRONT_DISTRIBUTION_ID` repo variable.

## Run your own copy

Follow the [shared steps](https://github.com/andrewmacheret/andrewmacheret.com#running-your-own-copy-of-a-project) for hosting and the deploy workflow. My Google sign-in only works on `andrewmacheret.com`, so you also need your own Google Cloud project:

1. Turn on the Google Sheets, Google Drive and Google Picker APIs.
2. Set up the OAuth consent screen with the `https://www.googleapis.com/auth/drive.file` scope. It needs a home page, privacy policy and terms of service. `www/about.html`, `privacy.html` and `terms.html` describe my app, so write your own.
3. Make an OAuth client ID of type "Web application", with your site under "Authorized JavaScript origins".
4. Make an API key for the Picker, restricted to your site and to the Picker and Drive APIs.
5. Put the client ID, project number and API key in `CLIENT_ID`, `APP_ID` and `PICKER_API_KEY` at the top of `www/index.js`. [Miler Lite](https://github.com/andrewmacheret/miler-lite) can share the same project.
