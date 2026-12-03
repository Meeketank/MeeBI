# pbix-xpress.wasm

WebAssembly build of the Xpress8 and Xpress9 decoders used to unpack the DataModel of a `.pbix`.
The sources are Microsoft's MIT-licensed reference code (the Extensible Storage Engine `_xpress` sources and
Xpress9), as packaged in the MIT-licensed `xpress8-python` and `xpress9-python` projects, with a small C wrapper
(a bump allocator and the `xp_*` entry points). Only decoding is compiled in.

Copyright (c) Microsoft Corporation. Licensed under the MIT License.
