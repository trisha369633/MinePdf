export type MusicTrack = {
  id: string
  title: string
  src: string
}

export const musicPlaylist: MusicTrack[] = [
  { id: 'study-1', title: 'Study ambience 1', src: '/audio/track1.m4a' },
  { id: 'study-2', title: 'Study ambience 2', src: '/audio/track2.mp3' },
  { id: 'study-3', title: 'Study ambience 3', src: '/audio/track3.mp3' },
  // { id: 'study-4', title: 'Study ambience 4', src: '/audio/track4.mp3' },
  // { id: 'study-5', title: 'Study ambience 5', src: '/audio/track5.mp3' },
  // { id: 'study-6', title: 'Study ambience 6', src: '/audio/track6.mp3' },
]
