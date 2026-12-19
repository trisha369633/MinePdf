import {
  Music,
  Pause,
  Play,
  SkipBack,
  SkipForward,
  Volume2,
  VolumeX,
} from 'lucide-react'
import { useState } from 'react'
import { useMusic } from '../hooks/useMusic'
import { useClickOutside } from '../hooks/useClickOutside'
import { musicPlaylist } from '../config/music'

type MusicControlProps = {
  menuId: string
  buttonClassName: string
}

export function MusicControl({ menuId, buttonClassName }: MusicControlProps) {
  const {
    currentTrack,
    currentTrackIndex,
    error,
    isPlaying,
    nextTrack,
    previousTrack,
    selectTrack,
    setVolume,
    togglePlayback,
    volume,
  } = useMusic()
  const [isOpen, setIsOpen] = useState(false)
  const anchorRef = useClickOutside<HTMLDivElement>(
    menuId,
    isOpen,
    () => setIsOpen(false),
  )
  const SoundIcon = isPlaying && volume > 0 ? Volume2 : VolumeX

  return (
    <div className="popover-anchor music-control-anchor" ref={anchorRef}>
      <button
        className={`${buttonClassName} ${isOpen ? 'selected' : ''}`}
        title={`Study music controls. ${isPlaying && volume > 0 ? 'Playing' : 'Muted'}`}
        aria-label={`Open study music controls. ${isPlaying && volume > 0 ? 'Music playing' : 'Music muted'}`}
        aria-expanded={isOpen}
        aria-haspopup="dialog"
        onClick={() => setIsOpen((open) => !open)}
      >
        <SoundIcon size={18} aria-hidden="true" />
      </button>
      {isOpen && (
        <section className="header-popover music-popover" role="dialog" aria-label="Study music">
          <div className="music-popover-heading">
            <span className="music-popover-icon"><Music size={16} aria-hidden="true" /></span>
            <span>
              <strong>Study music</strong>
              <small>
                {isPlaying ? (volume > 0 ? 'Now playing' : 'Playing muted') : 'Paused by default'}
              </small>
            </span>
          </div>
          <div className="music-playback-controls">
            <button onClick={previousTrack} title="Previous track" aria-label="Previous track">
              <SkipBack size={16} aria-hidden="true" />
            </button>
            <button
              className="music-play-toggle"
              onClick={togglePlayback}
              title={isPlaying ? 'Pause music' : 'Play music'}
              aria-label={isPlaying ? 'Pause music' : 'Play music'}
            >
              {isPlaying ? <Pause size={17} aria-hidden="true" /> : <Play size={17} aria-hidden="true" />}
            </button>
            <button onClick={nextTrack} title="Next track" aria-label="Next track">
              <SkipForward size={16} aria-hidden="true" />
            </button>
          </div>
          <div className="music-track-list" role="list" aria-label="Playlist">
            {musicPlaylist.map((track, index) => (
              <button
                className={`music-track ${index === currentTrackIndex ? 'active' : ''}`}
                key={track.id}
                onClick={() => selectTrack(index)}
                aria-pressed={index === currentTrackIndex}
              >
                <span className="music-track-indicator" aria-hidden="true">
                  {index === currentTrackIndex && isPlaying ? <span /> : <Music size={14} />}
                </span>
                <span>{track.title}</span>
                {index === currentTrackIndex && <small>{isPlaying ? 'Playing' : 'Selected'}</small>}
              </button>
            ))}
          </div>
          <label className="music-volume-control">
            <span><VolumeX size={14} aria-hidden="true" /> Volume</span>
            <input
              type="range"
              min="0"
              max="1"
              step="0.01"
              value={volume}
              onChange={(event) => setVolume(Number(event.currentTarget.value))}
              aria-label="Music volume"
            />
            <Volume2 size={15} aria-hidden="true" />
          </label>
          {error && <p className="music-error" role="status">{error}</p>}
          <span className="visually-hidden" aria-live="polite">
            {currentTrack.title}{isPlaying ? ' is playing' : ' is paused'}
          </span>
        </section>
      )}
    </div>
  )
}
