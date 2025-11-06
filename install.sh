#!/bin/env bash

PATH="/usr/bin/"

echo "Installing to directory $PATH"

sudo rm /usr/bin/present

sudo ln -sfn $(pwd)/main.py $PATH/present

chmod +x $PATH/present
