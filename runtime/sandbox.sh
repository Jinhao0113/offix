#!/usr/bin/env bash
# Shared host-side sandbox helpers for Office 2024 Home on Linux.
# Uses the self-maintained Wine build installed at $OFFICE_DATA_DIR/wine.

office_data_dir="${OFFICE_DATA_DIR:-$HOME/.local/share/office-for-linux}"
wine_install="${OFFICE_WINE_DIR:-$office_data_dir/wine}"
cache_dir="${OFFICE_CACHE_DIR:-$office_data_dir/cache}"
runtime_dir="$REPO_ROOT/runtime"

options=()
post_options=()
display=(xvfb-run -s "-screen 0 1280x1024x24" -e /work/xvfb.log)
gpu_args=(--setenv __EGL_VENDOR_LIBRARY_FILENAMES /usr/share/glvnd/egl_vendor.d/50_mesa.json --setenv LIBGL_ALWAYS_SOFTWARE 1)
overrides='msxml6,vcruntime140,vcruntime140_1,msvcp140,riched20=n,b;mscoree,winemenubuilder.exe='
debug='err+all,+slc,+eventlog,fixme+efswrt'

office_sandbox() {
  local run=$1
  shift
  local start_script=/runtime/office-start.sh
  if [[ "${1:-}" == "--raw" ]]; then
    shift
    start_script=""
  fi

  local bwrap_cmd=(
    bwrap --unshare-all --die-with-parent --new-session --clearenv
    --ro-bind /usr /usr
    --symlink usr/lib /lib
    --symlink usr/lib64 /lib64
    --symlink usr/bin /bin
    --ro-bind /etc /etc
    --ro-bind /sys/devices/system/cpu /sys/devices/system/cpu
    --proc /proc --dev /dev
    --tmpfs /tmp --tmpfs /dev/shm --dir /tmp/.X11-unix
    "${gpu_args[@]}"
    --dir /var
    --ro-bind "$wine_install" /wine
    --ro-bind "$runtime_dir" /runtime
  )

  if [[ -x /usr/bin/xdg-open ]]; then
    bwrap_cmd+=(--ro-bind "$runtime_dir/sandbox-xdg-open" /usr/bin/xdg-open)
  fi
  if [[ -L /etc/resolv.conf ]]; then
    bwrap_cmd+=(--ro-bind /etc/resolv.conf "$(readlink -f /etc/resolv.conf)")
  fi

  bwrap_cmd+=(
    "${options[@]}"
    --bind "$run" /work
    "${post_options[@]}"
    --chdir /work
    --setenv PATH /wine/bin:/usr/bin
    --setenv HOME /work
    --setenv USER "${USER:-lab}"
    --setenv LANG zh_CN.UTF-8
    --setenv LC_ALL zh_CN.UTF-8
    --setenv WINEPREFIX /work/prefix
    --setenv WINEDLLOVERRIDES "$overrides"
    --setenv WINEDEBUG "$debug"
  )

  if [[ -n "$start_script" ]]; then
    "${bwrap_cmd[@]}" "${display[@]}" bash "$start_script" "$@"
  else
    "${bwrap_cmd[@]}" "${display[@]}" "$@"
  fi
}
