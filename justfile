default: 
    just --list

run:
    uv run python -m teal_csv

test:
    PYTHONPATH=. uv run pytest
