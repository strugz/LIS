# LIS Instrument Communication Module Plan

## Purpose

This document defines the first rebuild module for the LIS: instrument communication.
The goal is to communicate with multiple laboratory instruments using different
ports, transmission modes, and instrument models before rebuilding the broader LIS
features.

This is a documentation-only requirements and rebuild blueprint. It describes
what the future C#/.NET communication module should support. It does not require
creating or modifying VB6, C#, or other source code inside this existing LIS
project.

The communication module should support:

- TCP/IP instruments using different IP addresses and ports.
- Serial instruments using different COM ports and serial settings.
- File transfer through a folder watcher/file reader, matching the old LIS
  behavior rather than FTP/SFTP for v1.
- Instrument-model-specific protocol handling through pluggable protocol handlers.
- Text-based instrument driver definition files that describe how each
  instrument should be identified, parsed, processed, and answered.
- A settings screen where users can add, edit, enable/disable, or remove
  instrument communication channels.

## Target Stack and Runtime

- Stack: C#/.NET.
- Runtime: desktop app module.
- File transfer mode: folder watcher/file reader.
- Architecture: settings-driven channel list + transport adapters +
  per-channel sessions + protocol handlers + text-based instrument driver
  definitions.

The module should be written so it can later be moved into a Windows service if
always-on background communication becomes necessary.

## Dynamic Channel Settings

The future system must not have a fixed number of Serial ports, TCP/IP ports, or
folder watcher channels. Communication channels should be managed through
settings.

Settings behavior:

- Users can add, edit, enable/disable, and remove instrument channels.
- Each configured channel represents one instrument connection.
- Each channel selects one transmission mode: Serial, TCP client, TCP server, or
  folder watcher/file reader.
- Each channel has its own instrument model, protocol handler, port/path
  settings, configured driver file path, and logging setting.
- There is no hardcoded limit for the number of Serial, TCP/IP, or folder
  watcher channels except practical operating-system and hardware limits.
- Settings changes are saved first and apply after restarting the communication
  module or desktop app.
- Disabled channels remain saved but do not start.
- Removed channels should not start after the next restart.
- Invalid channel settings should be shown clearly and should not prevent other
  valid enabled channels from starting.

## Core Architecture

The communication module should separate settings, transport, session state, and
protocol logic. This avoids the old VB6 pattern where transport events, protocol
state, request upload, result parsing, and logging all live in one large form.

Instrument-specific behavior should be placed in driver definition files where
possible. The core communication engine should not be rewritten for every new
instrument format. Existing protocol handlers remain supported, but the
text-based driver system is the configurable v1 direction for instrument-specific
message interpretation and response formatting.

On startup, the module should load zero or more configured channels from
settings. Each enabled valid channel should create one active instrument session.

### Main Components

| Component | Responsibility |
| --- | --- |
| `InstrumentChannelSettingsStore` | Target design concept for saving/loading the configured channel list. |
| `InstrumentChannelManager` | Target design concept for validating settings and starting enabled channels after app/module restart. |
| `InstrumentChannelConfig` | Target design concept for one instrument channel's settings. |
| `InstrumentSession` | Target design concept for runtime state for one active instrument channel. |
| `IInstrumentTransport` | Target design concept for a common Serial, TCP/IP, and folder watcher transport contract. |
| `SerialTransport` | Target design concept for serial COM port communication. |
| `TcpClientTransport` | Target design concept for connecting to instruments that act as TCP servers. |
| `TcpServerTransport` | Target design concept for listening for instruments that connect to the LIS. |
| `FolderWatcherTransport` | Target design concept for reading completed result files from a configured folder. |
| `IProtocolHandler` | Target design concept for parsing instrument traffic and formatting instrument replies/requests. |
| `InstrumentDriverFile` | Target design concept for a readable `.txt` file that defines one instrument driver's behavior. |
| `InstrumentDriverDefinition` | Target design concept for the parsed in-memory representation of a driver file. |
| `InstrumentDriverLoader` | Target design concept for loading and validating driver files from configured paths. |
| `InstrumentDriverParser` | Target design concept for extracting normalized LIS fields from raw messages using driver rules. |
| `TransmissionTypeResolver` | Target design concept for detecting whether incoming data is a result, order inquiry, token request, or unknown. |
| `DriverProcessDefinition` | Target design concept for one named driver process section such as `INSTRUMENT_RESULT`. |
| `DriverFormatRule` | Target design concept for one parsing rule such as delimiter index, fixed position, regex, or future format rule. |
| `DriverResponseTemplate` | Target design concept for building outbound LIS messages from templates and placeholders. |
| `DriverValidationResult` | Target design concept for reporting driver file errors without crashing other channels. |
| `TrafficLogger` | Target design concept for logging inbound/outbound traffic with raw bytes and readable control-character tokens. |

### `InstrumentChannelConfig`

`InstrumentChannelConfig` is a target design concept for one configured
instrument channel. It should be persisted in settings and edited through the
future settings UI.

Required configuration fields:

| Field | Purpose |
| --- | --- |
| Channel ID | Stable unique identifier for the configured channel. |
| Display name | User-friendly name shown in settings and diagnostics. |
| Enabled flag | Determines whether the channel starts after restart. |
| Instrument model | Instrument model or family, such as ASTM, STX/ETX, ADVIA, or URISED. |
| Protocol key | Selects the protocol handler for the channel. |
| Driver file path | Selects the text-based instrument driver file used by the channel. |
| Transmission mode | Serial, TCP client, TCP server, or folder watcher/file reader. |
| Host/site ID | Optional LIS host identifier when required by the instrument. |
| Traffic logging flag | Enables or disables detailed traffic logging for the channel. |
| Transport settings | Exactly one settings group matching the selected transmission mode. |

Transport settings must not be hardcoded. Serial COM ports, TCP/IP addresses,
TCP ports, and folder paths must come from the saved channel settings.

### `InstrumentSession`

`InstrumentSession` owns runtime state for one active channel. It should be the
single place that receives bytes/messages from a transport and passes them to the
selected protocol handler.

Recommended responsibilities:

- Keep the selected `InstrumentChannelConfig`.
- Keep the selected `IInstrumentTransport`.
- Keep the selected `IProtocolHandler`.
- Load and keep the selected `InstrumentDriverDefinition` when a driver file is
  configured.
- Store receive buffers and pending request buffers.
- Track connection status and protocol state.
- Emit result, query, request-status, and error events.
- Send outbound frames through the active transport.

### `IInstrumentTransport`

All transport modes should follow the same target behavior contract:

- Expose a transport identifier and current connection status.
- Notify the session when data is received.
- Notify diagnostics when status changes.
- Notify diagnostics when transport errors occur.
- Start and stop cleanly.
- Send outbound protocol frames when the selected transmission mode supports
  outbound traffic.

For folder watcher mode, `SendAsync` may be unsupported or may write outbound
request files only if that behavior is explicitly configured later.

### `IProtocolHandler`

Each instrument model or message family should have a protocol handler. This is
a target design concept for the future project, not source code to add to the
current VB6 application.

Protocol handlers should define:

- A protocol key used by channel settings.
- Control-character settings used by that protocol or instrument model.
- Incoming-data handling for frames, records, batches, or files.
- Request formatting for instrument worklist/order upload.

For v1, protocol handlers may delegate instrument-specific field extraction and
response formatting to a text-based driver definition. This keeps transport and
session behavior stable while allowing many instrument formats to be configured
through driver files.

`ProtocolHandleResult` should allow a handler to return:

- Outbound frames such as ACK, NAK, ENQ, EOT, or formatted request messages.
- Completed result messages.
- Host query messages that require LIS request lookup.
- Protocol errors.
- Request status updates.

## Transmission Modes

### Serial Port

Serial communication should support zero or more configured instruments. Each
Serial channel should use the COM port and serial settings selected in the
settings screen.

Configuration fields:

- COM port, for example `COM1`, `COM3`, `COM12`.
- Baud rate, for example `9600`.
- Parity: none, odd, even, mark, space.
- Data bits, usually `7` or `8`.
- Stop bits, usually `1` or `2`.
- Handshake mode.
- DTR/RTS enabled flags.
- Read/write timeout.
- Buffer size if required by the serial library.

Behavior:

- Open only enabled valid Serial channels after restart.
- Receive bytes from the serial port and pass them to `InstrumentSession`.
- Send outbound protocol frames through the same serial port.
- Report serial errors such as port unavailable, framing error, parity error,
  timeout, or disconnect.
- Adding or removing a Serial COM port must be done through settings, not by
  changing application code.

### TCP/IP

TCP/IP communication should support zero or more configured channels in both
client and server modes. Each TCP/IP channel should use the IP/host and port
selected in the settings screen.

TCP client mode:

- The LIS connects to the instrument's IP/host and port.
- Each instrument may have a different host and port.
- The module should reconnect after disconnect using a configurable retry policy.

TCP server mode:

- The LIS listens on a configured local port.
- The instrument connects to the LIS.
- Each channel may listen on a different port.

Behavior:

- All incoming TCP bytes pass into `InstrumentSession`.
- TCP and serial should share the same protocol handlers.
- Connection status should be visible per channel.
- Logs should identify whether traffic came from TCP client or TCP server mode.
- Adding or removing a TCP/IP port must be done through settings, not by
  changing application code.

### Folder Watcher / File Reader

The old LIS uses a file-reader mode, not true FTP/SFTP, for this feature. The
v1 rebuild should support zero or more configured folder watcher channels that
detect result files and feed their contents into the result pipeline.

Configuration fields:

- Input folder.
- File filter/extension, for example `*.txt`, `*.hl7`, or `*.dat`.
- Archive folder.
- Error folder.
- Polling interval or file-system watcher mode.
- Stable-file wait time before reading.
- Delete-after-process or archive-after-process behavior.

Behavior:

- Detect a matching file.
- Wait until the file is stable and no longer being written.
- Read the file contents.
- Pass the contents to the selected protocol handler or directly to the result
  processor if the file already contains a complete result message.
- Move successful files to archive or delete them based on configuration.
- Move failed files to error folder with error details.
- Adding or removing a folder watcher must be done through settings, not by
  changing application code.

## Protocol Handler Design

Protocol handlers should be independent from transport. The same ASTM handler
should work over serial, TCP/IP, or folder input if the message framing is the
same.

### Control Characters

The old LIS defaults to ASCII control characters but allows instrument plugins
to override them. The rebuild should support per-protocol/per-instrument control
character settings.

Common control characters:

| Token | Decimal | Meaning |
| --- | ---: | --- |
| SOH | 1 | Start of header/session. |
| STX | 2 | Start of text/frame. |
| ETX | 3 | End of text/frame. |
| EOT | 4 | End of transmission/session. |
| ENQ | 5 | Line bid/request to communicate. |
| ACK | 6 | Positive acknowledgement. |
| NAK | 21 | Negative acknowledgement. |
| SYN | 22 | Synchronization/readiness. |
| ETB | 23 | Alternate frame terminator. |
| CR | 13 | Carriage return / record terminator. |
| LF | 10 | Line feed / record terminator. |

### Protocol Events

Protocol handlers should emit events or return results for:

- `SendFrame`: send an ACK, NAK, EOT, ENQ, or request frame.
- `ResultReceived`: a complete result message is ready.
- `QueryReceived`: the instrument asked for sample/order data.
- `RequestProcessed`: an uploaded worklist/request was accepted or completed.
- `ProtocolError`: frame, checksum, timeout, unsupported message, or parser error.

## Driver Environment / Text-Based Instrument Driver Definition

The driver is the instrument-specific interpreter between raw instrument traffic
and LIS database meaning. Transport moves bytes. The driver decides what those
bytes mean, how to extract LIS-ready fields, and what response should be sent
back to the instrument.

Each configured instrument channel should be able to reference one readable
driver definition file, preferably a `.txt` file. The driver file should describe
how the LIS identifies, parses, processes, and responds to messages from that
specific instrument. This avoids changing the core communication engine for
every new instrument or message format.

Required driver file sections:

- `DRIVER`
- `TRANSMISSION_TYPE`
- `INSTRUMENT_RESULT`
- `INSTRUMENT_ORDER_INQUIRY`
- `INSTRUMENT_TOKEN`
- `LIS_ORDER_RESPONSE`
- `LIS_TOKEN_RESPONSE`
- `LIS_RESULT_RESPONSE`

### Driver Processes

`TRANSMISSION_TYPE` is checked first for every received message. It determines
whether the incoming data is an instrument result, an instrument order inquiry,
an instrument token request, or an unknown message.

`INSTRUMENT_RESULT` defines how to parse result messages into normalized LIS
result fields. Expected extracted values may include sample ID, patient ID, test
code, result value, unit, flag, result date/time, instrument ID or instrument
name, and raw message.

`INSTRUMENT_ORDER_INQUIRY` defines how to parse an instrument query for order
data. It should extract the sample ID, barcode, or request identifier needed to
search the LIS database for matching orders.

`INSTRUMENT_TOKEN` defines how to parse a token request. It should extract the
identifier needed for token generation or token lookup.

`LIS_ORDER_RESPONSE` defines the response format sent by the LIS after an order
inquiry. It should use LIS database values and driver-defined templates.

`LIS_TOKEN_RESPONSE` defines the token reply format sent by the LIS after a
token request.

`LIS_RESULT_RESPONSE` defines the response sent after receiving and processing a
result. This may be ACK, NAK, EOT, a custom confirmation message, or another
instrument-specific response.

### Driver Runtime Flow

1. Data is received from an instrument through Serial, TCP/IP, or Folder Watcher.
2. `InstrumentSession` loads the configured driver file for that channel.
3. `InstrumentDriverLoader` validates that the driver file is readable and has
   all required sections.
4. `TransmissionTypeResolver` checks the `TRANSMISSION_TYPE` rules.
5. The system detects `InstrumentResult`, `InstrumentOrderInquiry`,
   `InstrumentToken`, or `Unknown`.
6. `InstrumentDriverParser` uses the matching driver section:
   `INSTRUMENT_RESULT`, `INSTRUMENT_ORDER_INQUIRY`, or `INSTRUMENT_TOKEN`.
7. The parser extracts fields from the raw message and creates normalized LIS
   values or request lookup values.
8. If a response is required, `DriverResponseTemplate` uses
   `LIS_ORDER_RESPONSE`, `LIS_TOKEN_RESPONSE`, or `LIS_RESULT_RESPONSE`.
9. The response is sent through the same active transport when outbound sending
   is supported. Folder watcher mode may remain inbound-only for v1.
10. The full transaction is logged.

Invalid driver files must be reported clearly in diagnostics. One invalid driver
file must not crash the whole communication module or prevent other valid
enabled channels from starting.

### Driver Parsing and Templates

The first supported parsing style should be delimiter-based parsing. The design
should leave room for fixed-position, regex, ASTM record, STX/ETX frame, and
HL7-like parsing later.

The response template engine should support placeholders such as:

- `{SampleId}`
- `{PatientId}`
- `{PatientName}`
- `{TestCode}`
- `{TestCodes}`
- `{ResultValue}`
- `{Unit}`
- `{Token}`
- `{DateTime}`
- `{ACK}`
- `{NAK}`
- `{STX}`
- `{ETX}`
- `{CR}`
- `{LF}`

The driver file should support readable control-character tokens such as
`<STX>`, `<ETX>`, `<ENQ>`, `<ACK>`, `<NAK>`, `<EOT>`, `<CR>`, and `<LF>`.
These tokens should be converted to actual ASCII control characters during
transmission.

### Sample Driver File

```ini
[DRIVER]
NAME=Sample ASTM Driver
VERSION=1.0
INSTRUMENT_MODEL=Generic ASTM
DESCRIPTION=Sample driver definition for LIS communication

[TRANSMISSION_TYPE]
RESULT_CONTAINS=RESULT
ORDER_INQUIRY_CONTAINS=QRY
TOKEN_CONTAINS=TOKEN

[INSTRUMENT_RESULT]
FORMAT=DELIMITED
DELIMITER=|
SAMPLE_ID_INDEX=1
TEST_CODE_INDEX=2
RESULT_VALUE_INDEX=3
UNIT_INDEX=4
FLAG_INDEX=5
DATETIME_INDEX=6

[INSTRUMENT_ORDER_INQUIRY]
FORMAT=DELIMITED
DELIMITER=|
SAMPLE_ID_INDEX=1

[INSTRUMENT_TOKEN]
FORMAT=DELIMITED
DELIMITER=|
TOKEN_REQUEST_ID_INDEX=1

[LIS_ORDER_RESPONSE]
TEMPLATE=<STX>ORDER|{SampleId}|{PatientId}|{PatientName}|{TestCodes}<ETX><CR><LF>

[LIS_TOKEN_RESPONSE]
TEMPLATE=<STX>TOKEN|{SampleId}|{Token}<ETX><CR><LF>

[LIS_RESULT_RESPONSE]
SUCCESS_TEMPLATE=<ACK>
ERROR_TEMPLATE=<NAK>
```

## Request Upload Flow

Request upload is the flow where the LIS sends worklist/order information to the
instrument.

### Query-Based Request Upload

1. Instrument sends a query message.
2. Transport receives the bytes and passes them to `InstrumentSession`.
3. `TransmissionTypeResolver` or the protocol handler identifies the message as
   an order inquiry.
4. The driver parser uses `INSTRUMENT_ORDER_INQUIRY` to extract the sample ID,
   barcode, or request identifier.
5. LIS request service looks up sample/order details.
6. `LIS_ORDER_RESPONSE` formats the order as an instrument-specific response
   frame or message.
7. Session sends the formatted response through the active transport when
   supported.
8. Request status is updated after ACK, completion, or timeout.

### Queued Request Upload

1. User or LIS workflow queues a request for an instrument channel.
2. Session detects pending request while the instrument is ready or after ENQ/ACK
   line bidding.
3. Request service loads sample/order details.
4. Protocol handler or driver response template formats the request frame.
5. Session sends the frame through serial or TCP/IP.
6. Request is marked sent, accepted, failed, or timed out.

### Token-Based Response Flow

1. Instrument sends a token request message.
2. Transport receives the bytes and passes them to `InstrumentSession`.
3. `TransmissionTypeResolver` identifies the message as an instrument token
   request.
4. The driver parser uses `INSTRUMENT_TOKEN` to extract the token request
   identifier.
5. LIS token service generates or looks up the token.
6. `LIS_TOKEN_RESPONSE` formats the token reply.
7. Session sends the token reply through the active transport when supported.

### Folder-Based Request Upload

Folder-based request upload is not required for v1 unless a specific instrument
needs outbound files. If added later, implement it as a separate outbound file
adapter instead of mixing it into inbound result file reading.

## Result Receive Flow

Result receive is the flow where instrument output becomes a normalized LIS
result message.

1. Transport receives data from serial, TCP/IP, or folder watcher.
2. `InstrumentSession` appends it to the channel buffer.
3. `IProtocolHandler` and/or driver rules detect complete frames, records,
   batches, or files.
4. `TransmissionTypeResolver` checks the configured driver file and confirms the
   message is an instrument result.
5. `InstrumentDriverParser` uses `INSTRUMENT_RESULT` to extract normalized
   result fields.
6. Handler validates framing, checksum, and expected message structure when the
   selected protocol requires it.
7. Handler emits `ResultReceived`.
8. Result service maps instrument test codes to LIS exam codes.
9. Result service saves normalized results to the LIS database or sends them to
   the next application layer.
10. `LIS_RESULT_RESPONSE` generates ACK, NAK, EOT, or a custom confirmation
    message if configured.
11. Session logs the full inbound transaction, driver parsing details, and any
    outbound response.

Recommended normalized result shape:

```csharp
public sealed class InstrumentResultMessage
{
    public string ChannelId { get; init; } = "";
    public string InstrumentModel { get; init; } = "";
    public string SampleId { get; init; } = "";
    public DateTimeOffset ReceivedAt { get; init; }
    public string RawMessage { get; init; } = "";
    public IReadOnlyList<InstrumentResultValue> Results { get; init; } = [];
}

public sealed class InstrumentResultValue
{
    public string InstrumentTestCode { get; init; } = "";
    public string? LisExamCode { get; init; }
    public string Value { get; init; } = "";
    public string? Unit { get; init; }
    public string? Flag { get; init; }
}
```

## Logging and Diagnostics

The old LIS communication logs are one of the most useful troubleshooting tools.
The rebuild should preserve this capability from the start.

### Traffic Logs

Each channel should log:

- Timestamp.
- Channel ID.
- Instrument model.
- Transmission mode.
- Direction: inbound or outbound.
- Raw bytes as hex.
- Readable text rendering.
- Control characters rendered as tokens such as `<STX>`, `<ACK>`, `<CR>`,
  `<LF>`.
- Protocol state before and after handling the data.
- Driver file used.
- Detected transmission type.
- Parsed fields returned by the driver parser.
- Generated LIS response.
- Driver validation errors.

### Diagnostics UI

The desktop app should expose:

- Channel status: disabled, starting, connected, disconnected, reconnecting,
  error.
- Last received data timestamp.
- Last sent data timestamp.
- Last error.
- Active protocol state.
- Active driver file and driver validation status.
- Last detected transmission type.
- Recent traffic log preview.
- Manual reconnect/restart channel action.

## Initial Protocol Handlers

### 1. ASTM Protocol Handler

First implementation target for common analyzer communication.

Responsibilities:

- Handle ENQ/ACK/EOT session flow.
- Accumulate ASTM frames.
- Parse H/O/R/L style records.
- Send ACK after valid frames.
- Emit `QueryReceived` for query records when supported.
- Emit `ResultReceived` after a complete message.
- Support checksum validation if required by the instrument model.

### 2. STX/ETX Protocol Handler

General framed-message handler.

Responsibilities:

- Detect STX start.
- Accumulate bytes until ETX or ETB.
- Optionally validate checksum.
- Send ACK/NAK based on validation.
- Emit result or query events based on configured parser rules.

### 3. Folder Result Protocol Handler

Handler for complete result files.

Responsibilities:

- Treat each file as one complete message unless configured otherwise.
- Parse file contents into normalized result messages.
- Support plain text, delimited, or HL7-like file contents if needed.
- Return parse errors clearly so failed files can move to the error folder.

### Future Protocol Handler Placeholders

Create placeholders or design slots for:

- LH750/STKS-style block transfer.
- ADVIA-style message exchange.
- KERMIT packet transfer.
- URISED line-driven protocol.
- LXSYS/CXSYS bracketed-record protocol.

These should be added after collecting sample traffic and confirming each
instrument's required handshake.

## Test Plan

### Documentation Verification

- Confirm this Markdown file remains plain documentation and does not require
  source code changes in the existing LIS project.
- Confirm it includes dynamic add/edit/enable/disable/remove settings for
  Serial, TCP/IP, and folder watcher channels.
- Confirm it states that Serial COM ports, TCP/IP ports, and folder paths are
  loaded from settings instead of being hardcoded.
- Confirm it states settings changes apply after restarting the communication
  module or desktop app.
- Confirm it includes the Driver Environment / Text-Based Instrument Driver
  Definition section.
- Confirm it includes the required driver process names:
  `TRANSMISSION_TYPE`, `INSTRUMENT_RESULT`, `INSTRUMENT_ORDER_INQUIRY`,
  `INSTRUMENT_TOKEN`, `LIS_ORDER_RESPONSE`, `LIS_TOKEN_RESPONSE`, and
  `LIS_RESULT_RESPONSE`.

### Unit Tests

- `InstrumentChannelConfig` validates required settings for each transmission
  mode.
- `SerialTransportOptions` maps parity, stop bits, handshake, DTR, and RTS
  correctly.
- `TcpClientTransport` handles connection failure and reconnect policy.
- `TcpServerTransport` accepts a connection and receives bytes.
- `FolderWatcherTransport` waits for stable files before reading.
- `TrafficLogger` renders control characters as readable tokens.
- ASTM handler responds to ENQ with ACK.
- ASTM handler emits a complete result after H/O/R/L records.
- STX/ETX handler accumulates split frames across multiple receives.
- Folder result handler emits one result message per valid file.
- `InstrumentDriverLoader` loads a valid driver file.
- `InstrumentDriverLoader` rejects driver files missing required sections.
- `TransmissionTypeResolver` resolves result, order inquiry, token request, and
  unknown messages.
- `InstrumentDriverParser` extracts fields from delimiter-based driver rules.
- `DriverResponseTemplate` replaces LIS data placeholders.
- Control-character tokens such as `<STX>`, `<ETX>`, `<ACK>`, and `<CR>` are
  converted to ASCII control characters.

### Integration Tests

- Run multiple simulated channels at the same time:
  - TCP channels using different user-configured ports.
  - Serial channels using different configured COM ports or mocked/virtual
    serial ports.
  - Folder watcher channels using different configured test directories.
- Verify each channel logs independently.
- Verify a TCP simulator can send ASTM traffic and receive ACK responses.
- Verify a folder result file is processed and archived.
- Verify invalid frames produce NAK or protocol errors.
- Verify one valid channel can use a configured driver text file.
- Verify one invalid driver file reports diagnostics and does not block other
  valid enabled channels.
- Verify Serial, TCP/IP, and Folder Watcher input can use the same driver parser
  flow where applicable.
- Verify outbound driver responses are skipped or reported as unsupported for
  inbound-only folder watcher channels in v1.

### Acceptance Criteria

- The future system allows users to add, edit, enable/disable, and remove
  instrument channels through settings.
- The future system can run zero or more enabled valid Serial, TCP/IP, and
  folder watcher channels.
- Each channel can use a different instrument model/protocol handler.
- Each TCP/IP channel can use a different port.
- Each Serial channel can use a different COM port.
- Each folder watcher channel can use a different input/archive/error folder.
- Adding or removing ports is done through settings, not source code changes.
- Settings changes apply after restarting the communication module or desktop
  app.
- Disabled channels remain saved but do not start.
- Invalid channel settings are reported clearly and do not block other valid
  enabled channels.
- The same protocol handler can be used over serial or TCP/IP.
- Traffic logs are readable enough to troubleshoot instrument communication.
- Adding a new instrument model does not require changing transport code.
- A configured instrument channel can reference a driver text file.
- The driver file can define how to detect result, order inquiry, and token
  request messages.
- The system checks `TRANSMISSION_TYPE` before parsing the message.
- The system uses `INSTRUMENT_RESULT` when the received data is a result.
- The system uses `INSTRUMENT_ORDER_INQUIRY` when the received data is an order
  inquiry.
- The system uses `INSTRUMENT_TOKEN` when the received data is a token request.
- The system can generate `LIS_ORDER_RESPONSE` from LIS order data.
- The system can generate `LIS_TOKEN_RESPONSE` from token data.
- The system can generate `LIS_RESULT_RESPONSE` after result processing.
- Control character tokens like `<STX>`, `<ETX>`, `<ACK>`, and `<CR>` are
  supported.
- The driver file is validated before being used.
- A bad driver file does not crash the whole communication module.
- The driver design remains compatible with the existing settings-driven channel
  architecture.
- Driver behavior works with Serial, TCP/IP, and Folder Watcher input where the
  transport supports the required direction.

## Assumptions

- C#/.NET is the target stack.
- The first runtime is a desktop application module.
- This Markdown file is documentation only and is intended to feed another
  project or coding assistant later.
- No VB6 or C# source files in the existing LIS project should be created or
  modified for this documentation update.
- File transfer for v1 means folder watcher/file reader, not FTP/SFTP.
- Communication channels are managed through settings, with changes applied
  after restart.
- The first goal is communication reliability, not the full LIS result-entry UI.
- The first handlers should be ASTM, STX/ETX, and folder result processing.
- More specialized handlers such as LH750/STKS, ADVIA, KERMIT, URISED, and
  LXSYS/CXSYS should be implemented after sample traffic is collected.
- Driver files are plain text `.txt` files for v1.
- Delimiter-based parsing is the first supported driver parsing style.
- Fixed-position, regex, ASTM-record, STX/ETX-frame, and HL7-like parsing are
  future driver parsing expansion points.
- The driver environment update is documentation/design-first unless source code
  implementation is explicitly requested later.
