# RM2 Installer Lite

Version 4: deployment assistant with separate installation ZIP packages, configuration, logging, and engineer utilities.

## Running locally

```sh
python rm2installer_lite_v4.py
```

No proprietary application package is included. Supply authorized packages separately. Set RM2_ENGINEER_PASSWORD locally; engineer access remains disabled if it is unset.

## Security

Configure placeholders locally; never commit secrets, generated reports or customer files. This source snapshot has undergone static review; integration and production tests have not been run.
