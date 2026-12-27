# Banner Generator

Turns a campaign plan in Excel into banner images for online shops. The program reads the spreadsheet, collects the product pictures from the links in it, and makes one studio picture of those products with AI. It then extends the background to the sizes each shop needs, with empty space left for the text.

It runs on your own computer and opens in the browser.

**Built with:** Python, Flask, openpyxl, BeautifulSoup and Pillow. The images are made with OpenAI (`gpt-image-2`) and two models on [fal.ai](https://fal.ai): BiRefNet and FLUX.1 Fill.

![A campaign read from Excel, with the offer, headline and product pictures of one banner](docs/project.png)

*A made-up campaign, after its product pictures were downloaded.*

## How it works

1. **Upload the Excel file.** Every banner is listed under its shop and brand, with its offer, headline, period and comments.
2. **Download Images.** The program opens each product link, finds the main picture and saves it. It takes them one at a time with short pauses. If a shop is slow or limits requests, it waits and tries again, up to 5 times.
3. **Generate Helper Image.** OpenAI arranges up to 16 products in one square studio picture, with instructions not to change the packaging. BiRefNet then finds where the products are in that picture.
4. **Generate AI Banner.** The products are placed on two canvases, one wide and one small, and FLUX fills in the rest of the background. A soft, wavy edge hides the join.

You see the result after each step. If you don't like it, redo only the banners, or start again from the helper picture.

| Banner | Size in pixels |
|---|---|
| Wide | 1300 × 300 |
| Small | 418 × 567 |

One retailer has larger sizes, 2280 × 660 and 1080 × 990. The names and sizes are set in `generate_banner()` in `app.py`.

## The Excel file

The program reads the sheet that was open when the `.xlsx` file was last saved:

| Column | What goes in it |
|---|---|
| B | Shop (retailer) |
| C | Brand |
| D | Banner name |
| E | Offer (0.3 is shown as 30%) |
| F | Campaign period |
| G | Headline |
| H | Product links, one or more in a cell |
| I | Comments |

Column A isn't used. An empty cell keeps the value from the row above, so one banner can take several rows. The offer, period, headline and comments start empty again at each new banner.

## Run it locally

You need Python 3.11 or newer, an [OpenAI API key](https://platform.openai.com/api-keys) and a [fal.ai key](https://fal.ai/dashboard/keys).

```bash
git clone https://github.com/Jupyyter/banner-generator.git
cd banner-generator
python -m pip install flask requests beautifulsoup4 openpyxl curl_cffi pillow openai
python app.py
```

The page opens at http://127.0.0.1:5000. Paste both keys, press **Save Keys to Browser** and upload your Excel file. The keys are kept in your browser, not in the project files.

Both services are paid. One banner uses one OpenAI image and three fal.ai requests, and every retry is charged again.

## Where the images are saved

```text
projects/
└── 2026-09-04_10-30-00/              one folder for each upload
    └── SHOP/BRAND/1. Banner name/
        ├── Septembrie 2026 - BRAND_Banner name_1300X300.png
        ├── Septembrie 2026 - BRAND_Banner name_418X567.png
        └── unimportant/              product pictures and in-between versions
```

Finished banners are named by month, brand, banner and size. The month is written in Romanian.

- **Continue Existing Project** on the start page opens an earlier project with all its images.
- **Rename Past Images** gives the finished banners of every saved project the same kind of name, with the month when that project was started.

## Good to know

- The headline and the offer are not written on the banner. Their space is left empty, so you can add the text in a design program.
- Compare every banner with the real product before you publish it. The AI is told to keep the packaging unchanged, but it can still make mistakes.
- There is no login, so use it only on your own computer, not on a public server.
- Use only product pictures you have the right to use, and follow each shop's rules on automatic downloads.
- The instructions for the helper picture are in Romanian and describe a cosmetics ad. For another style, change `PROMPT_TEXT` in `app.py`.
