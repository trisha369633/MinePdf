import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type PropsWithChildren,
} from 'react'
import { musicPlaylist } from '../config/music'
import { MusicContext } from './music'
import type { MusicContextValue } from './music'

export function MusicProvider({ children }: PropsWithChildren) {
  const audioRef = useRef<HTMLAudioElement>(null)
  const playRequestRef = useRef(0)
  const [currentTrackIndex, setCurrentTrackIndex] = useState(0)
  const [isPlaying, setIsPlaying] = useState(false)
  const [volume, setVolumeValue] = useState(0.28)
  const [error, setError] = useState('')

  const reportPlaybackError = useCallback((reason: unknown, trackIndex: number) => {
    const track = musicPlaylist[trackIndex]
    console.error(`Could not play background music from ${track.src}.`, reason)
    setIsPlaying(false)
    setError(`Add ${track.src.replace(/^\//, 'public/')} to enable this track.`)
  }, [])

  const playTrack = useCallback((trackIndex: number) => {
    const audio = audioRef.current
    if (!audio) return

    const requestId = ++playRequestRef.current
    setError('')
    void audio.play().then(() => {
      if (playRequestRef.current === requestId) setIsPlaying(true)
    }).catch((reason: unknown) => {
      if (playRequestRef.current === requestId) reportPlaybackError(reason, trackIndex)
    })
  }, [reportPlaybackError])

  const selectTrack = useCallback((index: number) => {
    const nextIndex = (index + musicPlaylist.length) % musicPlaylist.length
    const audio = audioRef.current
    const continuePlaying = isPlaying
    setCurrentTrackIndex(nextIndex)
    setError('')

    if (!audio) return
    ++playRequestRef.current
    audio.pause()
    audio.currentTime = 0
    audio.src = musicPlaylist[nextIndex].src
    audio.load()

    if (continuePlaying) {
      playTrack(nextIndex)
    } else {
      setIsPlaying(false)
    }
  }, [isPlaying, playTrack])

  const togglePlayback = useCallback(() => {
    const audio = audioRef.current
    if (!audio) return

    if (isPlaying) {
      ++playRequestRef.current
      audio.pause()
      setIsPlaying(false)
      setError('')
      return
    }
    playTrack(currentTrackIndex)
  }, [currentTrackIndex, isPlaying, playTrack])

  const nextTrack = useCallback(() => {
    selectTrack(currentTrackIndex + 1)
  }, [currentTrackIndex, selectTrack])

  const previousTrack = useCallback(() => {
    selectTrack(currentTrackIndex - 1)
  }, [currentTrackIndex, selectTrack])

  const setVolume = useCallback((nextVolume: number) => {
    const boundedVolume = Math.max(0, Math.min(1, nextVolume))
    setVolumeValue(boundedVolume)
    if (audioRef.current) audioRef.current.volume = boundedVolume
  }, [])

  const handleTrackEnded = () => {
    selectTrack(currentTrackIndex + 1)
  }

  useEffect(() => {
    if (audioRef.current) audioRef.current.volume = volume
  }, [volume])

  useEffect(() => () => {
    ++playRequestRef.current
    audioRef.current?.pause()
  }, [])

  const value = useMemo<MusicContextValue>(() => ({
    currentTrack: musicPlaylist[currentTrackIndex],
    currentTrackIndex,
    error,
    isPlaying,
    nextTrack,
    previousTrack,
    selectTrack,
    setVolume,
    togglePlayback,
    volume,
  }), [
    currentTrackIndex,
    error,
    isPlaying,
    nextTrack,
    previousTrack,
    selectTrack,
    setVolume,
    togglePlayback,
    volume,
  ])

  return (
    <MusicContext.Provider value={value}>
      {children}
      <audio
        ref={audioRef}
        src={musicPlaylist[currentTrackIndex].src}
        hidden
        preload="none"
        onEnded={handleTrackEnded}
        onError={() => {
          if (isPlaying) {
            reportPlaybackError(
              audioRef.current?.error ?? new Error('The audio file could not be decoded.'),
              currentTrackIndex,
            )
          }
        }}
        aria-hidden="true"
        tabIndex={-1}
      />
    </MusicContext.Provider>
  )
}
