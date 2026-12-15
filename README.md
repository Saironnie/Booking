# Sikat Beach House Booking

Website and booking system for the beach house in Liwliwa, San Felipe, Zambales (opening March 2027).

Live site: https://saironnie.github.io/Booking/

## What is in this repo

| File | What it does |
|---|---|
| `index.html` | The public website (homepage). |
| `book.html` | The guest booking page: calendar, booking request form. |
| `owner.html` | The owner app: bookings, payments, reports, settings. Needs the owner login. |
| `owner.webmanifest`, `sw.js` | Make the owner page installable as an app. |
| `firebase-config.js` | Firebase project settings used by the booking page and the owner app. |
| `icon-*.png`, `apple-touch-icon.png` | App icons. |
| `logo-*.png` | Logo files used on the website and in the owner app. |
| `unit-a.jpg`, `unit-b.jpg`, `amenity-*.jpg`, `beach-bg.jpg` | Photos on the website. Currently samples. |

Old files from the first version (`liwliwa-*.html`, `booking-system-v5.gs`, `extract-photo.html`) are not used by the website.

## How booking works

1. A guest picks a unit and dates on `book.html` and sends a request.
2. The request appears in the owner app as **Pending**.
3. The owner sends a down payment request (50% via GCash), which becomes **Awaiting DP**.
4. After payment is recorded, the booking is **Confirmed**.
5. The owner taps **Check in** and **Check out**. These never change by themselves, so check the **Needs attention** list on the owner Home screen.

## How to update the website

On GitHub, open a file, tap the pencil icon, make the change, then tap **Commit changes**. The site updates in 1 to 2 minutes.

To replace a photo, upload a new image with the same file name (Add file, then Upload files).

The owner app keeps a saved copy on the phone, so after an update, close and reopen it a couple of times.

## Before opening

- [ ] Replace `YOURDOMAIN.com` in `index.html` and `book.html` with the real web address.
- [ ] Replace the sample photos with real photos of the resort.
- [ ] Fill in the Unit A and Unit B descriptions and check the amenities list.
- [ ] Review the House Rules and the FAQ answers (check-in and check-out times, cancellation policy).
- [ ] In the owner app, open Settings and set the rates, the 2027 holidays and the payment details.
- [ ] In the Firebase Console, check the Firestore security rules so only the owner account can read bookings.
- [ ] Create a Facebook Page for the resort and set its **Book Now** button to the booking page.
- [ ] Do a test booking from a phone, then cancel it.

## Notes

- This repository is public. Never put passwords, owner emails or private details in any file here.
- Hosting is free through GitHub Pages. Data is stored in Firebase.
