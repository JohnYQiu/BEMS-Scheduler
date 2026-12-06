# Shared file checks for the two macOS setup entry points.
setup_privacy_help() {
  printf '%s\n' 'If Terminal reports Operation not permitted, move the fully extracted folder outside Downloads and try again.' \
    'You can also allow Terminal to access Downloads in System Settings > Privacy & Security > Files and Folders.' \
    'If macOS blocks a launcher, try opening it once, then choose Open Anyway under System Settings > Privacy & Security.' >&2
}

check_setup_source() {
  local folder=$1 file
  shift
  if ! (cd "$folder" && ls -a . >/dev/null); then
    setup_privacy_help
    return 1
  fi
  for file in "$@"; do
    if ! cat -- "$folder/$file" >/dev/null; then
      printf 'Setup could not read %s. If this is an outer folder, open the extracted BEMS Scheduler folder inside it. If a file is missing, extract a fresh, complete ZIP.\n' "$folder/$file" >&2
      setup_privacy_help
      return 1
    fi
  done
}

prepare_launchers() {
  local folder=$1 launcher
  shift
  for launcher in "$@"; do
    if [[ ! -x "$folder/$launcher" ]] && ! chmod +x "$folder/$launcher"; then
      printf 'Could not make this launcher executable: %s\n' "$folder/$launcher" >&2
      setup_privacy_help
      return 1
    fi
  done
}
