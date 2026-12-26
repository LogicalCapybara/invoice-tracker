# invoice-tracker

Builds an Excel workbook that answers one question for a small business: who owes me money?

```text
                           _________
                    .__################L_.
                __#########################_
             _J##############################.
            J#################################
            """""""7##########################[
          __J###L______  '"""""###############'
          """"7#############___     J#F7#####F
           ______. """""""""' __J#_#F'  ]#"""
       ._J############L__J##########L   J#_.
     .J##################"  ]########L_#####L
    .#########################################.
    ###"""""7##################################L
    ###.  ._J###################################L
    ###L ]#######################################L
    7### ]########################################[
    '###.'#########################################
     7#"'  """####################################F
     .___.  .__.J################################F'
 .__'7####_#####################################"
 7##['""  """#################################"
  "'                 ]#####################F"
                     J##################""
                     ##############"""
                     '""""""""'
```

## Use it

Open `invoice-tracker.xlsx`, or build a fresh copy:

```
pip install -r requirements.txt
python build.py
```

The customers in it are made up. Delete their first seven columns to start your own.

## What it does

- Add one row per invoice. What's still owed, the status and the days late fill in on their own.
- Late rows turn red and paid rows fade to gray.
- The Summary sheet totals what's owed, what's late and what's been collected.
- The amount boxes only accept numbers.

It isn't tax advice.

## How it was made

I set the requirements, directed AI coding agents to build it, and tested the results.

The tool opens with a short intro. On Windows, press any key to skip it. Set `NO_BANNER=1` to turn it off.

## License

Copyright (c) 2026 James Stewart (DevSlade). All rights reserved. You're welcome to read it and try it, but not to reuse or sell it. See [LICENSE](LICENSE).

More of my work: [jamesstewartdev.github.io](https://jamesstewartdev.github.io/)
