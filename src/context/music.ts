import { createContext } from 'react'
import type { MusicTrack } from '../config/music'

export type MusicContextValue = {
  currentTrack: MusicTrack
  currentTrackIndex: number
  error: string
  isPlaying: boolean
  nextTrack: () => void
  previousTrack: () => void
  selectTrack: (index: number) => void
  setVolume: (volume: number) => void
  togglePlayback: () => void
  volume: number
}

export const MusicContext = createContext<MusicContextValue | null>(null)
