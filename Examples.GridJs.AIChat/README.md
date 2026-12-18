# GridJS AI Chat for Python via .NET

This Flask demo adds **Excel AI** to the spreadsheet editor from `Examples.GridJs` and uses the same file list and upload form as the .NET demo. Choose a workbook from `wb` or upload a local file. You can ask questions, display table replies and attach images.

## Install dependencies

The example uses Python 3.12, Flask and the [GridJS Python package](https://pypi.org/project/aspose-cells-gridjs-net-python/). Create an environment and install the latest compatible releases. The sample was tested with `aspose-cells-gridjs-net-python` 26.11.0.

```shell
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade -r requirements.txt
python -m pip show aspose-cells-gridjs-net-python
```

On Windows, use `py -3.12 -m venv .venv` and activate it in PowerShell with `.venv\Scripts\Activate.ps1` before running the two pip commands.

AI Chat requires the browser package `gridjs-spreadsheet` 26.12.0 or later. This demo loads the matching 26.12.0 CSS and JavaScript from unpkg and serves the other browser dependencies locally.

## Configure the model

Replace the URL and model ID with the values from your provider. Use a Chat Completions model that accepts tools. Set `GRIDJS_CHAT_API_KEY` through your server's secret manager or IDE if the provider requires a bearer token. Keep it out of source control and browser code.

```shell
export GRIDJS_CHAT_MODEL_URL="https://model.example.com/v1/chat/completions"
export GRIDJS_CHAT_MODEL="your-model-id"
```

| Environment variable | Value |
| --- | --- |
| `GRIDJS_CHAT_MODEL_URL` | Full URL for the provider's chat completions endpoint, such as `https://example.com/v1/chat/completions` |
| `GRIDJS_CHAT_MODEL` | Model ID for a model that supports function calling |
| `GRIDJS_CHAT_API_KEY` | API key from the same provider, when required |
| `GRIDJS_CHAT_ENABLE_IMAGE_UNDERSTANDING` | Set to `true` to enable PNG or JPEG questions up to 4 MiB |
| `GRIDJS_CHAT_VISION_MODEL` | Optional image-capable model ID. Defaults to the chat model |
| `GRIDJS_CHAT_MODEL_TIMEOUT_MS` | Optional provider request timeout in milliseconds. Defaults to 30000 |

## Run the demo

```shell
python main.py
```

1. Open `http://localhost:5001/list`. Keep **permanent url load demo** selected. Click **Sample.xlsx** to open the sales workbook in a new tab.
2. Click **Excel AI** beside the formula bar. Ask “Use a workbook tool to read Sales!A2:B4. Which product sold the most units?” Check **Pencil Set** and **15** against A4 and B4.
3. Ask “Read Sales!A1:B4 again and show the four rows as a Markdown table in worksheet order.” Expand **View analysis steps** and check the referenced range. The quantities should be 12, 8 and 15.
4. Return to the list and use the file picker under **Upload a local file to start show workbook** to select a local `.xlsx` file. The form submits automatically. Open **Excel AI** in the uploaded workbook and check a known cell against the reply.
5. Choose **highlight and custom context menu demo** before opening another file. Right-click a cell and choose **add select area or image/shape to highlight**. Check that **Excel AI** is still available.

To list another workbook, place it in `wb` and refresh the list. The default workbook at `/index` is configured in `config.ini` under `FileName`.

Set `GRIDJS_CHAT_ENABLE_IMAGE_UNDERSTANDING=true` and restart the application. Set `GRIDJS_CHAT_VISION_MODEL` if you use a different model at the same endpoint. Otherwise the chat model must accept images. Click **Attach image**, choose a PNG or JPEG up to 4 MiB, and ask about a visible value.

The demo shows the same table controls as the .NET example. The Python 26.11.0 server can report success for a reply table without saving its values. The demo intercepts both write buttons and explains how to copy the table manually. You can still edit worksheet cells directly.

## Workbook access

In permanent mode, `/Uidtml` reuses the ID for a listed workbook in the same session. Highlight mode opens a new ID through `/Xspreadtml`. Each upload to `/upload` also gets a new ID. The server stores each upload in `upload/<uid>/` so two files with the same name stay separate. The workbook loader checks the ID, filename and source against the session. All three chat routes check the ID before using the model. Flask stores up to 12 workbook IDs and path hashes in its signed session cookie. Reopen older workbooks from the list if their grants have expired. Set a persistent random `GRIDJS_SESSION_SECRET` shared by all workers if you use several processes.

Only use workbooks and images you can share with the configured provider. Prompts, selected cells, tool results and attachments may leave your machine. The demo stores uploads and cache files locally. Before deployment, add user authentication, access checks for all file operations, upload limits and a cleanup policy.

## Test screenshots

- [Reading the sales workbook](screenshots/01-workbook-question.png)
- [Formatting workbook data as a table](screenshots/02-workbook-table.png)
- [Answering a question about a sample receipt](screenshots/03-image-question.png)
