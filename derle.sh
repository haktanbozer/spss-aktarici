#!/bin/sh
# Kullanım: ./derle.sh [linux|win32]   (win32 için PPC386 ve FPC386_UNITS gerekir)
set -e
cd "$(dirname "$0")"
T=${1:-linux}
mkdir -p "build/$T/lib"
if [ "$T" = win32 ]; then
  "$PPC386" -Twin32 -WR -O2 -Xs -XX -vew "-Fu$FPC386_UNITS/*" "-FUbuild/win32/lib" -obuild/win32/spssaktar.exe src/spssaktar.lpr
else
  fpc -O2 -gl -Cr -Co -vew -FUbuild/linux/lib -obuild/linux/spssaktar src/spssaktar.lpr
fi
